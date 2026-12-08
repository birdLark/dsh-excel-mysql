/**
 * Errors the Excel-to-MySQL route maps to a readable browser response.
 *
 * A `UserError` is a fact about the user's input or their database: the
 * message is shown as-is, so it must never interpolate a password or a token.
 * Anything else is an internal defect and reaches the browser as one generic
 * message.
 */

/** @typedef {'invalid-request' | 'empty-file' | 'invalid-workbook' | 'unknown-sheet'
 *   | 'empty-sheet' | 'invalid-connection' | 'invalid-table' | 'table-missing'
 *   | 'no-matching-columns' | 'mysql-error' | 'unsupported-file'} UserErrorCode */

export class UserError extends Error {
  /**
   * @param {UserErrorCode} code stable machine code for the browser.
   * @param {string} message localized-unfriendly plain text shown to the user.
   * @param {Record<string, unknown>} [details] extra context for troubleshooting.
   */
  constructor(code, message, details) {
    super(message)
    this.name = 'UserError'
    this.code = code
    this.details = details
  }
}

/** Codes from the MySQL driver and the socket layer that carry a known cause. */
const MYSQL_CODES = {
  ER_ACCESS_DENIED_ERROR: 'access-denied',
  ER_DBACCESS_DENIED_ERROR: 'database-denied',
  ER_BAD_DB_ERROR: 'unknown-database',
  ER_TABLEACCESS_DENIED_ERROR: 'table-denied',
  ER_NO_DEFAULT_FOR_FIELD: 'missing-required-column',
  ER_DATA_TOO_LONG: 'value-too-long',
  ER_TRUNCATED_WRONG_VALUE: 'value-invalid',
  ER_TRUNCATED_WRONG_VALUE_FOR_FIELD: 'value-invalid',
  ER_LOCK_WAIT_TIMEOUT: 'lock-timeout',
  ER_TABLE_EXISTS_ERROR: 'table-exists',
  ER_NO_SUCH_TABLE: 'table-missing',
  ER_DUP_ENTRY: 'duplicate-entry',
  ECONNREFUSED: 'connection-refused',
  ENOTFOUND: 'host-not-found',
  EAI_AGAIN: 'host-not-found',
  ETIMEDOUT: 'timeout',
  EHOSTUNREACH: 'host-unreachable',
  ENETUNREACH: 'host-unreachable',
  PROTOCOL_SEQUENCE_TIMEOUT: 'timeout',
  PROTOCOL_CONNECTION_LOST: 'connection-lost',
}

/** Plain-language explanation for a mapped MySQL failure. */
const MYSQL_MESSAGES = {
  'access-denied': 'MySQL 用户名或密码不正确，或该账号不允许从当前主机登录。',
  'database-denied': '该 MySQL 账号没有访问这个数据库的权限。',
  'unknown-database': '数据库不存在，请先创建数据库或检查名称。',
  'table-denied': '该 MySQL 账号没有读写这个数据表的权限。',
  'missing-required-column': '目标表存在没有默认值的必填列，Excel 中没有提供对应的列。',
  'value-too-long': '有单元格内容超过目标列的长度限制。',
  'value-invalid': '有单元格的值与目标列的类型不匹配。',
  'lock-timeout': '目标表被其他事务锁定，请稍后重试。',
  'table-exists': '目标表已存在。',
  'table-missing': '目标表不存在。',
  'duplicate-entry': '写入的数据违反目标表的主键或唯一索引。',
  'connection-refused': '无法连接 MySQL：目标主机拒绝连接，请检查地址、端口和 MySQL 是否已启动。',
  'host-not-found': '无法解析 MySQL 主机地址，请检查主机名。',
  timeout: '连接 MySQL 超时，请检查网络、防火墙和白名单。',
  'host-unreachable': '无法访问 MySQL 主机，请检查网络连通性。',
  'connection-lost': '与 MySQL 的连接中断，请重试。',
}

/**
 * Convert one driver failure into a user-facing error.
 * @param {unknown} error whatever the driver threw.
 * @returns {UserError}
 */
export function toMysqlError(error) {
  if (error instanceof UserError) return error
  const source = /** @type {{ code?: unknown, message?: unknown, sqlState?: unknown }} */ (
    typeof error === 'object' && error !== null ? error : {}
  )
  const rawCode = typeof source.code === 'string' ? source.code : ''
  const code = MYSQL_CODES[rawCode] ?? 'mysql-error'
  const message = MYSQL_MESSAGES[code]
    ?? `MySQL 返回了一个错误${rawCode === '' ? '' : `（${rawCode}）`}，请检查账号权限和目标表结构。`
  return new UserError(code, message, { mysqlCode: rawCode, sqlState: source.sqlState })
}
