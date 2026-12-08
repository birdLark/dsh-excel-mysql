/**
 * Workbook reading and column-type inference for the import page.
 *
 * Every sheet becomes a matrix of normalized cell values (string, number or
 * `null`) exactly once, so the preview route and the import route describe the
 * same data the same way. Dates are formatted without a time zone because an
 * Excel date carries none: the value a user sees in the cell is the value that
 * reaches MySQL.
 */
import XLSX from 'xlsx'
import { UserError } from './errors.js'

/** Sheets beyond this count are not offered: a workbook is a table, not a library. */
export const MAX_SHEETS = 40
/** Header names longer than this are truncated; MySQL identifiers allow 64. */
const MAX_HEADER_LENGTH = 60
/** Strings at or under this length become `VARCHAR`, longer ones `TEXT`. */
const VARCHAR_CEILING = 1000
/** Strings at or under this length can still fit `TEXT` (65 535 bytes / 4 bytes per utf8mb4 char). */
const TEXT_CEILING = 16000
/** Values inspected per column when inferring a type. */
const SAMPLE_SIZE = 500

const DATE_ONLY = /^\d{4}-\d{2}-\d{2}$/
const DATE_TIME = /^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$/

/**
 * Decode the browser's base64 payload (a bare base64 string or a data URL).
 * @param {unknown} input base64 text.
 * @returns {Buffer}
 */
export function decodeBase64(input) {
  const text = String(input ?? '')
  if (text === '') throw new UserError('empty-file', '没有收到 Excel 文件内容。')
  const comma = text.indexOf(',')
  const payload = text.startsWith('data:') && comma !== -1 ? text.slice(comma + 1) : text
  const buffer = Buffer.from(payload, 'base64')
  if (buffer.length === 0) throw new UserError('empty-file', '没有收到 Excel 文件内容。')
  return buffer
}

/** Two-digit zero padding. */
const pad = (value) => String(value).padStart(2, '0')

/**
 * Format one date the way MySQL reads it, in the reader's own local time.
 * @param {Date} date
 * @returns {string} `YYYY-MM-DD HH:mm:ss`
 */
function formatDate(date) {
  return `${String(date.getFullYear()).padStart(4, '0')}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}`
    + ` ${pad(date.getHours())}:${pad(date.getMinutes())}:${pad(date.getSeconds())}`
}

/**
 * Read one workbook from its base64 payload.
 *
 * Cells are walked one by one rather than with `sheet_to_json`, because SheetJS
 * 0.18's `cellDates` option builds a `Date` about 43 seconds before the serial
 * it describes (its serial→Date helper misreads the fractional day). Reading raw
 * serials and formatting them with `SSF.parse_date_code` keeps every date exact,
 * and `cell.z` decides whether a number is a date at all.
 * @param {unknown} fileBase64 browser payload.
 * @returns {{ sheetNames: string[], matrices: Map<string, (string | number | null)[][]> }}
 */
export function readWorkbook(fileBase64) {
  const buffer = decodeBase64(fileBase64)
  let workbook
  try {
    // `cellNF` keeps the number format in `.z`, which is the only signal that a
    // numeric cell is a date rather than a number.
    workbook = XLSX.read(buffer, { type: 'buffer', cellDates: false, cellNF: true })
  } catch (error) {
    throw new UserError('invalid-workbook', '无法解析这个文件，请确认它是未加密的 .xlsx 或 .xls 工作簿。')
  }
  const date1904 = workbook.Workbook?.WBProps?.date1904 === true
  const allSheets = (workbook.SheetNames ?? []).filter(name => workbook.Sheets[name] !== undefined)
  const sheetNames = allSheets.slice(0, MAX_SHEETS)
  if (sheetNames.length === 0) throw new UserError('invalid-workbook', '这个工作簿里没有工作表。')
  const matrices = new Map()
  for (const name of sheetNames) {
    const sheet = workbook.Sheets[name]
    let matrix
    try {
      matrix = readMatrix(sheet, date1904)
    } catch (error) {
      throw new UserError('invalid-workbook', `工作表「${name}」无法读取。`)
    }
    matrices.set(name, matrix)
  }
  return { sheetNames, matrices, totalSheets: allSheets.length }
}

/**
 * Format one Excel serial as the text MySQL reads, without time-zone arithmetic.
 * @param {number} serial day serial in the workbook's date system.
 * @param {boolean} date1904 whether the workbook uses the 1904 date system.
 * @returns {string | null} `YYYY-MM-DD`, or `YYYY-MM-DD HH:mm:ss` when a time is present.
 */
function formatSerial(serial, date1904) {
  const parts = XLSX.SSF.parse_date_code(date1904 ? serial + 1462 : serial)
  if (parts === undefined || parts === null) return null
  const date = `${String(parts.y).padStart(4, '0')}-${pad(parts.m)}-${pad(parts.d)}`
  if (parts.H === 0 && parts.M === 0 && parts.S === 0) return date
  return `${date} ${pad(parts.H)}:${pad(parts.M)}:${pad(parts.S)}`
}

/**
 * Normalize one cell to the value MySQL will receive.
 * @param {{ t?: string, v?: unknown, z?: string } | undefined} cell SheetJS cell.
 * @param {boolean} date1904 workbook date system.
 * @returns {string | number | null}
 */
function cellValue(cell, date1904) {
  if (cell === undefined || cell.v === undefined || cell.v === null) return null
  if (cell.t === 'n') {
    if (typeof cell.v !== 'number') return null
    if (!Number.isFinite(cell.v)) return null
    if (typeof cell.z === 'string' && XLSX.SSF.is_date(cell.z)) return formatSerial(cell.v, date1904)
    return cell.v
  }
  if (cell.t === 'd') {
    // A writer may store an explicit date cell; trust its components as local.
    if (cell.v instanceof Date) return Number.isNaN(cell.v.getTime()) ? null : formatDate(cell.v)
    const text = String(cell.v)
    const match = /^(\d{4}-\d{2}-\d{2})[T ](\d{2}:\d{2}(?::\d{2})?)/u.exec(text)
    if (match !== null) return `${match[1]} ${match[2]}`
    return text
  }
  if (cell.t === 'b') return cell.v ? 1 : 0
  if (cell.t === 'e') return null
  const text = String(cell.v).trim()
  return text === '' ? null : text
}

/**
 * Turn one sheet into a dense matrix covering its used range.
 * @param {import('xlsx').WorkSheet} sheet
 * @param {boolean} date1904
 * @returns {(string | number | null)[][]}
 */
function readMatrix(sheet, date1904) {
  const reference = sheet['!ref']
  if (typeof reference !== 'string' || reference === '') return []
  const range = XLSX.utils.decode_range(reference)
  const rows = []
  for (let rowIndex = range.s.r; rowIndex <= range.e.r; rowIndex += 1) {
    const row = []
    for (let columnIndex = range.s.c; columnIndex <= range.e.c; columnIndex += 1) {
      row.push(cellValue(sheet[XLSX.utils.encode_cell({ r: rowIndex, c: columnIndex })], date1904))
    }
    rows.push(row)
  }
  return rows
}

/**
 * Sanitize one MySQL identifier: keep letters, numbers, `_` and `$`; collapse
 * everything else; never start with a digit; never exceed the identifier limit.
 * @param {unknown} raw
 * @param {string} fallback used when nothing survives.
 * @param {number} [limit]
 * @returns {string}
 */
export function sanitizeIdentifier(raw, fallback, limit = MAX_HEADER_LENGTH) {
  let name = String(raw ?? '').trim()
  name = name.replace(/[^\p{L}\p{N}_$]+/gu, '_').replace(/^_+|_+$/g, '')
  if (name === '') name = fallback
  if (/^\d/.test(name)) name = `_${name}`
  if (name.length > limit) name = name.slice(0, limit)
  return name
}

/**
 * Build unique, sanitized column names from one raw header row.
 * @param {(string | number | null)[]} headerRow
 * @returns {string[]}
 */
function buildColumnNames(headerRow) {
  const seen = new Set()
  const names = headerRow.map((cell, index) => {
    const base = sanitizeIdentifier(cell, `column_${String(index + 1)}`)
    let name = base
    let suffix = 2
    while (seen.has(name.toLowerCase())) {
      name = `${base.slice(0, MAX_HEADER_LENGTH - 3)}_${String(suffix)}`
      suffix += 1
    }
    seen.add(name.toLowerCase())
    return name
  })
  return names
}

/** True when the row carries no value at all. */
function isEmptyRow(row) {
  return row.every(cell => cell === null || cell === undefined)
}

/**
 * Classify one column's values.
 * @param {(string | number | null)[]} values non-null values.
 * @returns {{ kind: string, sqlType: string }}
 */
function inferColumnType(values) {
  const sample = values.slice(0, SAMPLE_SIZE)
  if (sample.length === 0) return { kind: 'text', sqlType: 'VARCHAR(255)' }

  if (sample.every(value => typeof value === 'number')) {
    const integers = sample.every(value => Number.isInteger(value))
    if (!integers) return { kind: 'decimal', sqlType: 'DOUBLE' }
    const magnitude = sample.reduce((max, value) => Math.max(max, Math.abs(value)), 0)
    if (magnitude <= 2147483647) return { kind: 'integer', sqlType: 'INT' }
    if (magnitude <= Number.MAX_SAFE_INTEGER) return { kind: 'integer', sqlType: 'BIGINT' }
    return { kind: 'decimal', sqlType: 'DECIMAL(30,6)' }
  }

  const dates = sample.filter(value => typeof value === 'string' && (DATE_ONLY.test(value) || DATE_TIME.test(value)))
  if (dates.length === sample.length) {
    const hasTime = dates.some(value => DATE_TIME.test(value) && !value.endsWith(' 00:00:00'))
    return hasTime ? { kind: 'datetime', sqlType: 'DATETIME' } : { kind: 'date', sqlType: 'DATE' }
  }

  const numericText = sample.every(value => typeof value === 'string'
    && /^-?(?:0|[1-9]\d*)$/.test(value))
  if (numericText) {
    const magnitude = sample.reduce((max, value) => Math.max(max, Math.abs(Number(value))), 0)
    if (magnitude <= 2147483647) return { kind: 'integer', sqlType: 'INT' }
    if (magnitude <= Number.MAX_SAFE_INTEGER) return { kind: 'integer', sqlType: 'BIGINT' }
  }

  const longest = sample.reduce((max, value) => Math.max(max, String(value).length), 0)
  if (longest > TEXT_CEILING) return { kind: 'text', sqlType: 'MEDIUMTEXT' }
  if (longest > VARCHAR_CEILING) return { kind: 'text', sqlType: 'TEXT' }
  return { kind: 'text', sqlType: `VARCHAR(${String(Math.min(VARCHAR_CEILING, Math.max(32, longest)))})` }
}

/**
 * Split one normalized matrix into headers, typed columns and data rows.
 * @param {(string | number | null)[][]} matrix
 * @param {number} headerRow 0-based index of the header row.
 * @returns {{ headers: string[], columns: { name: string, sqlType: string, kind: string }[],
 *   rows: Record<string, string | number | null>[], rowCount: number }}
 */
export function describeMatrix(matrix, headerRow = 0) {
  if (!Array.isArray(matrix) || matrix.length === 0) {
    throw new UserError('empty-sheet', '这个工作表是空的。')
  }
  if (!Number.isInteger(headerRow) || headerRow < 0 || headerRow >= matrix.length) {
    throw new UserError('invalid-request', '表头行序号超出工作表范围。')
  }
  const width = matrix.reduce((max, row) => Math.max(max, row.length), 0)
  if (width === 0) throw new UserError('empty-sheet', '这个工作表是空的。')

  const rawHeader = Array.from({ length: width }, (_, index) => matrix[headerRow][index] ?? null)
  const names = buildColumnNames(rawHeader)
  const bodyRows = matrix.slice(headerRow + 1).filter(row => !isEmptyRow(row))
  if (bodyRows.length === 0) throw new UserError('empty-sheet', '表头下面没有数据行。')

  const columns = names.map((name, index) => {
    const values = []
    for (const row of bodyRows) {
      const cell = row[index]
      if (cell !== null && cell !== undefined) values.push(cell)
    }
    return { name, ...inferColumnType(values) }
  })

  const rows = bodyRows.map((row) => {
    const record = {}
    for (const [index, column] of columns.entries()) {
      const cell = row[index]
      record[column.name] = cell === undefined ? null : cell
    }
    return record
  })

  return { headers: rawHeader.map(cell => (cell === null ? '' : String(cell))), columns, rows, rowCount: rows.length }
}

/**
 * Coerce one value for its target SQL type.
 * @param {string | number | null} value
 * @param {string} sqlType the type the table declares for this column.
 * @returns {string | number | null}
 */
export function coerceForType(value, sqlType) {
  if (value === null || value === undefined) return null
  const type = sqlType.toUpperCase()
  if (type.startsWith('DATE')) {
    const text = String(value)
    if (type === 'DATE') return DATE_TIME.test(text) ? text.slice(0, 10) : text
    return DATE_ONLY.test(text) ? `${text} 00:00:00` : text
  }
  if (type.startsWith('INT') || type.startsWith('BIGINT') || type.startsWith('DOUBLE')
    || type.startsWith('DECIMAL') || type.startsWith('FLOAT')) {
    if (typeof value === 'number') return value
    const number = Number(String(value).replace(/,/gu, ''))
    return Number.isFinite(number) ? number : value
  }
  return value
}

/**
 * Preview every sheet: its shape, typed columns and a few display rows.
 * @param {string} fileName uploaded name, used for the suggested table name.
 * @param {unknown} fileBase64 browser payload.
 * @param {number} [headerRow] 0-based header row; the sheet list uses it for every sheet.
 * @returns {{ fileName: string, headerRow: number, suggestedTableName: string,
 *   sheets: { name: string, rowCount: number, headerRow: number, headers: string[],
 *     columns: { name: string, sqlType: string, kind: string }[],
 *     previewRows: { cells: (string | number | null)[] }[], empty?: boolean }[] }}
 */
export function previewWorkbook(fileName, fileBase64, headerRow = 0) {
  if (!Number.isInteger(headerRow) || headerRow < 0 || headerRow > 1000) {
    throw new UserError('invalid-request', '表头行序号无效。')
  }
  const { sheetNames, matrices, totalSheets } = readWorkbook(fileBase64)
  const sheets = []
  for (const name of sheetNames) {
    const matrix = matrices.get(name) ?? []
    try {
      const described = describeMatrix(matrix, headerRow)
      sheets.push({
        name,
        rowCount: described.rowCount,
        sheetRows: matrix.length,
        headerRow,
        headers: described.headers,
        columns: described.columns,
        previewRows: described.rows.slice(0, 8).map(row => ({
          cells: described.columns.map(column => row[column.name]),
        })),
      })
    } catch (error) {
      // A blank sheet is a normal workbook companion (a readme tab), and a header
      // row beyond a short sheet is the user's choice on another sheet: both stay
      // in the list so the page can keep its controls and explain what to change.
      if (error instanceof UserError && (error.code === 'empty-sheet' || error.code === 'invalid-request')) {
        sheets.push({
          name,
          rowCount: 0,
          sheetRows: matrix.length,
          headerRow,
          headers: [],
          columns: [],
          previewRows: [],
          empty: true,
          emptyReason: error.code === 'invalid-request' ? 'header-out-of-range' : 'no-rows',
        })
      } else {
        throw error
      }
    }
  }
  return {
    fileName,
    headerRow,
    suggestedTableName: suggestTableName(fileName),
    truncatedSheets: Math.max(0, totalSheets - sheetNames.length),
    sheets,
  }
}

/**
 * Derive a table name from the uploaded file name.
 * @param {string} fileName
 * @returns {string}
 */
export function suggestTableName(fileName) {
  const base = String(fileName ?? '').split(/[\\/]/u).pop() ?? ''
  const stem = base.replace(/\.[^.]+$/u, '')
  return sanitizeIdentifier(stem, 'excel_import', 64)
}
