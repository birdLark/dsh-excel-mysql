/**
 * The MySQL side of the import: connection validation, table existence, DDL and
 * batched inserts.
 *
 * Everything the user typed is data here, never SQL text: identifiers are
 * sanitized at the workbook layer and quoted with backticks, values travel as
 * bound parameters, and multi-row inserts use the driver's array expansion.
 */
import mysql from 'mysql2/promise'
import { UserError, toMysqlError } from './errors.js'

/** Rows per INSERT statement; a larger batch risks `max_allowed_packet`. */
const INSERT_BATCH = 200

/**
 * Validate the connection form and build the driver options.
 * @param {unknown} input browser payload.
 * @returns {{ host: string, port: number, user: string, password: string, database: string }}
 */
export function normalizeConnection(input) {
  if (typeof input !== 'object' || input === null) {
    throw new UserError('invalid-connection', '缺少 MySQL 连接信息。')
  }
  const form = /** @type {Record<string, unknown>} */ (input)
  const host = String(form.host ?? '').trim()
  const port = Number(form.port ?? 3306)
  const user = String(form.user ?? '').trim()
  const password = String(form.password ?? '')
  const database = String(form.database ?? '').trim()

  if (host === '') throw new UserError('invalid-connection', '请填写 MySQL 主机地址。')
  if (!Number.isInteger(port) || port < 1 || port > 65535) {
    throw new UserError('invalid-connection', 'MySQL 端口必须是 1 到 65535 之间的整数。')
  }
  if (user === '') throw new UserError('invalid-connection', '请填写 MySQL 用户名。')
  if (database === '') throw new UserError('invalid-connection', '请填写要导入的数据库名。')
  // The driver reads the password only for this call; nothing persists it.
  return { host, port, user, password, database }
}

/**
 * Open one connection, translating driver failures into user-facing errors.
 * @param {{ host: string, port: number, user: string, password: string, database: string }} form
 * @returns {Promise<mysql.Connection>}
 */
async function open(form) {
  try {
    return await mysql.createConnection({
      host: form.host,
      port: form.port,
      user: form.user,
      password: form.password,
      database: form.database,
      charset: 'utf8mb4',
      connectTimeout: 10000,
      // A DATE/DATETIME must arrive exactly as stored, not converted through the
      // process time zone.
      dateStrings: true,
      // One statement per call: a cell value can never become a second statement.
      multipleStatements: false,
    })
  } catch (error) {
    throw toMysqlError(error)
  }
}

/** Quote one already-sanitized identifier. */
export function quoteIdentifier(name) {
  return `\`${String(name).replaceAll('`', '``')}\``
}

/**
 * Report what the given credentials can see.
 * @param {unknown} input browser payload.
 * @returns {Promise<{ database: string, version: string, charset: string, tableCount: number }>}
 */
export async function testConnection(input) {
  const form = normalizeConnection(input)
  const connection = await open(form)
  try {
    const [versionRows] = await connection.query('SELECT VERSION() AS version, DATABASE() AS db, @@character_set_database AS charset')
    const [tableRows] = await connection.query(
      'SELECT COUNT(*) AS total FROM information_schema.TABLES WHERE TABLE_SCHEMA = ?',
      [form.database],
    )
    const row = /** @type {{ version?: string, db?: string, charset?: string }} */ (versionRows[0] ?? {})
    const total = Number(/** @type {{ total?: number }} */ (tableRows[0] ?? {}).total ?? 0)
    return {
      database: String(row.db ?? form.database),
      version: String(row.version ?? ''),
      charset: String(row.charset ?? ''),
      tableCount: total,
    }
  } catch (error) {
    throw toMysqlError(error)
  } finally {
    await connection.end().catch(() => {})
  }
}

/**
 * Read the columns of one table; an empty array means the table does not exist.
 * @param {mysql.Connection} connection
 * @param {string} database
 * @param {string} table
 * @returns {Promise<{ name: string, sqlType: string }[]>}
 */
export async function readTableColumns(connection, database, table) {
  try {
    const [rows] = await connection.query(
      // `LOWER` because a server with `lower_case_table_names=1` stores the
      // catalog name folded: a mixed-case request would look like a missing table
      // and then fail in CREATE TABLE.
      'SELECT COLUMN_NAME AS name, COLUMN_TYPE AS sqlType FROM information_schema.COLUMNS'
      + ' WHERE LOWER(TABLE_SCHEMA) = LOWER(?) AND LOWER(TABLE_NAME) = LOWER(?) ORDER BY ORDINAL_POSITION',
      [database, table],
    )
    return /** @type {{ name: string, sqlType: string }[]} */ (rows).map(row => ({
      name: String(row.name),
      sqlType: String(row.sqlType),
    }))
  } catch (error) {
    throw toMysqlError(error)
  }
}

/**
 * Create the table from the workbook's own columns.
 * @param {mysql.Connection} connection
 * @param {string} table
 * @param {{ name: string, sqlType: string }[]} columns
 * @returns {Promise<void>}
 */
export async function createTable(connection, table, columns) {
  const definitions = columns
    .map(column => `  ${quoteIdentifier(column.name)} ${column.sqlType} NULL`)
    .join(',\n')
  const sql = `CREATE TABLE ${quoteIdentifier(table)} (\n${definitions}\n)`
    + ' ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci'
  try {
    await connection.query(sql)
  } catch (error) {
    throw toMysqlError(error)
  }
}

/**
 * Insert every row, one transaction, batched statements.
 * @param {mysql.Connection} connection
 * @param {string} table
 * @param {{ name: string, sqlType: string }[]} columns columns to write, in order.
 * @param {Record<string, string | number | null>[]} rows
 * @returns {Promise<number>} affected rows as reported by the server.
 */
export async function insertRows(connection, table, columns, rows) {
  const names = columns.map(column => quoteIdentifier(column.name)).join(', ')
  const sql = `INSERT INTO ${quoteIdentifier(table)} (${names}) VALUES ?`
  let inserted = 0
  try {
    await connection.beginTransaction()
    for (let start = 0; start < rows.length; start += INSERT_BATCH) {
      const chunk = rows.slice(start, start + INSERT_BATCH).map(row => columns.map(column => row[column.name] ?? null))
      const [result] = await connection.query(sql, [chunk])
      inserted += Number(/** @type {{ affectedRows?: number }} */ (result).affectedRows ?? chunk.length)
    }
    await connection.commit()
    return inserted
  } catch (error) {
    await connection.rollback().catch(() => {})
    throw toMysqlError(error)
  }
}

/**
 * Open a connection for one import, run the work and always close it.
 * @param {unknown} input browser payload.
 * @param {(connection: mysql.Connection) => Promise<unknown>} work
 * @returns {Promise<unknown>}
 */
export async function withConnection(input, work) {
  const form = normalizeConnection(input)
  const connection = await open(form)
  try {
    return await work(connection)
  } finally {
    await connection.end().catch(() => {})
  }
}

export { open as openConnection }
