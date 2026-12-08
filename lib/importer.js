/**
 * One import run: workbook in, table out.
 *
 * The table-existence rule is the feature's contract: an absent table is created
 * from the workbook's own columns, an existing table is appended to through the
 * columns both sides share. Nothing is dropped or altered on an existing table.
 */
import { UserError } from './errors.js'
import { coerceForType, describeMatrix, readWorkbook, sanitizeIdentifier, suggestTableName } from './workbook.js'
import { createTable, insertRows, normalizeConnection, openConnection, readTableColumns } from './mysql.js'

/** One import is one table; a larger sheet is a bulk load, not a page action. */
export const MAX_IMPORT_ROWS = 200000

/**
 * Resolve the table name the import writes to.
 * @param {string} raw user-entered name; falls back to the file name.
 * @param {string} fileName uploaded file name.
 * @returns {string}
 */
function resolveTableName(raw, fileName) {
  const trimmed = raw.trim()
  if (trimmed === '') return suggestTableName(fileName)
  const sanitized = sanitizeIdentifier(trimmed, '', 64)
  if (sanitized === '' || sanitized !== trimmed) {
    throw new UserError('invalid-table', '表名只能包含字母、数字、下划线或汉字，且不能以数字开头。')
  }
  return sanitized
}

/**
 * Map workbook columns onto an existing table's columns.
 * @param {{ name: string, sqlType: string }[]} workbookColumns
 * @param {{ name: string, sqlType: string }[]} tableColumns
 * @returns {{ matched: { source: string, target: string, sqlType: string }[], ignored: string[] }}
 */
function matchColumns(workbookColumns, tableColumns) {
  const byName = new Map(tableColumns.map(column => [column.name.toLowerCase(), column]))
  const matched = []
  const ignored = []
  for (const column of workbookColumns) {
    const target = byName.get(column.name.toLowerCase())
    if (target === undefined) ignored.push(column.name)
    else matched.push({ source: column.name, target: target.name, sqlType: target.sqlType })
  }
  return { matched, ignored }
}

/**
 * Run one import from the browser's payload.
 * @param {Record<string, unknown>} body parsed JSON request.
 * @returns {Promise<Record<string, unknown>>}
 */
export async function runImport(body) {
  const startedAt = Date.now()
  const fileName = String(body.fileName ?? '')
  const sheetName = String(body.sheet ?? '')
  const headerRow = Number(body.headerRow ?? 0)
  const mode = body.mode === 'append' ? 'append' : 'auto'
  if (!Number.isInteger(headerRow) || headerRow < 0) {
    throw new UserError('invalid-request', '表头行序号无效。')
  }
  if (sheetName === '') throw new UserError('unknown-sheet', '请选择要导入的工作表。')

  const form = normalizeConnection(body.connection)
  const table = resolveTableName(String(body.tableName ?? ''), fileName)

  const { matrices } = readWorkbook(body.fileBase64)
  const matrix = matrices.get(sheetName)
  if (matrix === undefined) throw new UserError('unknown-sheet', `工作簿里没有名为「${sheetName}」的工作表。`)
  const described = describeMatrix(matrix, headerRow)
  if (described.rowCount > MAX_IMPORT_ROWS) {
    throw new UserError(
      'too-many-rows',
      `这个工作表有 ${String(described.rowCount)} 行，单次导入最多 ${String(MAX_IMPORT_ROWS)} 行，请拆分后再导入。`,
    )
  }

  const connection = await openConnection(form)
  try {
    const existing = await readTableColumns(connection, form.database, table)
    const created = existing.length === 0

    if (created && mode === 'append') {
      throw new UserError('table-missing', `数据表「${table}」不存在。请改用“自动创建”或先建表。`)
    }

    if (created) {
      await createTable(connection, table, described.columns)
      const inserted = await insertRows(
        connection,
        table,
        described.columns,
        described.rows.map(row => Object.fromEntries(
          described.columns.map(column => [column.name, coerceForType(row[column.name], column.sqlType)]),
        )),
      )
      return {
        table,
        database: form.database,
        created: true,
        inserted,
        rowCount: described.rowCount,
        columns: described.columns.map(column => ({ name: column.name, sqlType: column.sqlType })),
        ignoredColumns: [],
        durationMs: Date.now() - startedAt,
      }
    }

    const { matched, ignored } = matchColumns(described.columns, existing)
    if (matched.length === 0) {
      throw new UserError(
        'no-matching-columns',
        `数据表「${table}」已存在，但没有任何列名与 Excel 表头一致。表里的列：`
        + `${existing.map(column => column.name).join('、')}；Excel 的列：${described.columns.map(column => column.name).join('、')}。`,
      )
    }
    const inserted = await insertRows(
      connection,
      table,
      matched.map(column => ({ name: column.target, sqlType: column.sqlType })),
      described.rows.map(row => Object.fromEntries(
        matched.map(column => [column.target, coerceForType(row[column.source], column.sqlType)]),
      )),
    )
    return {
      table,
      database: form.database,
      created: false,
      inserted,
      rowCount: described.rowCount,
      columns: matched.map(column => ({ name: column.target, sqlType: column.sqlType })),
      ignoredColumns: ignored,
      durationMs: Date.now() - startedAt,
    }
  } finally {
    await connection.end().catch(() => {})
  }
}
