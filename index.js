/**
 * Host half of the Excel-to-MySQL page.
 *
 * Three exact JSON routes on the composition's `webServer`:
 *   POST /api/excel-mysql/preview  — read the workbook, describe sheets and columns
 *   POST /api/excel-mysql/test     — prove the MySQL credentials and database
 *   POST /api/excel-mysql/import   — create the table when absent, then insert
 *
 * Every route asks the `connection` service for a rejection first, so the
 * Host/Origin fence and the browser's login cookie gate callers before any
 * workbook or database work happens. The workbook travels as base64 inside one
 * bounded JSON body; the password lives only in that request.
 */
import { UserError } from './lib/errors.js'
import { runImport } from './lib/importer.js'
import { testConnection } from './lib/mysql.js'
import { previewWorkbook } from './lib/workbook.js'

/** Cordis function-plugin name. */
export const name = 'excel-mysql'
/** The route carrier and the trust fence every route asks for a rejection. */
export const inject = ['webServer', 'connection']

const ROUTE_PREFIX = '/api/excel-mysql'
/** 32 MB workbook once base64-decoded; the JSON body is about a third larger. */
const MAX_BODY_BYTES = 48 * 1024 * 1024

/** One route: its suffix, and the work its JSON body requests. */
const ROUTES = [
  {
    suffix: '/preview',
    run: body => previewWorkbook(String(body.fileName ?? ''), body.fileBase64, Number(body.headerRow ?? 0)),
  },
  { suffix: '/test', run: body => testConnection(body.connection) },
  { suffix: '/import', run: body => runImport(body) },
]

/**
 * Register the three routes for the life of the plugin.
 * @param {import('@deepseek-ai/cordis').Context} ctx plugin context.
 */
export function apply(ctx) {
  for (const route of ROUTES) {
    const path = `${ROUTE_PREFIX}${route.suffix}`
    ctx.effect(
      () => ctx.webServer.register({
        kind: 'exact',
        path,
        handler: (req, res) => { void handle(ctx, req, res, route.run) },
      }),
      `excel-mysql: POST ${path}`,
    )
  }
}

/** JSON response; never cached, since every answer describes live state. */
function sendJson(res, status, payload) {
  res.statusCode = status
  res.setHeader('content-type', 'application/json; charset=utf-8')
  res.setHeader('cache-control', 'no-store')
  res.end(JSON.stringify(payload))
}

/**
 * Apply the connection service's Host/Origin and authentication fence. A
 * composition without that service has no browser authentication at all, so the
 * route refuses instead of running unauthenticated.
 * @returns true when the request was already answered.
 */
function rejectedForeign(ctx, req, res) {
  const connection = ctx.get('connection')
  if (connection === undefined || typeof connection.requestRejection !== 'function') {
    res.statusCode = 503
    res.end()
    return true
  }
  const rejection = connection.requestRejection(req)
  if (rejection === undefined) return false
  res.statusCode = rejection
  res.end()
  return true
}

/**
 * Collect a bounded body as UTF-8 text; `null` past the ceiling.
 * @param {IncomingMessage} req
 * @returns {Promise<string | null>}
 */
async function readBoundedBody(req) {
  const chunks = []
  let size = 0
  for await (const chunk of req) {
    size += chunk.length
    if (size > MAX_BODY_BYTES) {
      // Drain the remainder so the refusal is a readable response, not a cut socket.
      req.resume()
      return null
    }
    chunks.push(chunk)
  }
  return Buffer.concat(chunks, size).toString('utf8')
}

/**
 * Serve one POST request.
 * @param {import('@deepseek-ai/cordis').Context} ctx
 * @param {IncomingMessage} req
 * @param {ServerResponse} res
 * @param {(body: Record<string, unknown>) => Promise<unknown>} run
 */
async function handle(ctx, req, res, run) {
  if (rejectedForeign(ctx, req, res)) return
  if (req.method !== 'POST') {
    res.statusCode = 405
    res.setHeader('allow', 'POST')
    res.end()
    return
  }
  const essence = String(req.headers['content-type'] ?? '').split(';', 1)[0].trim().toLowerCase()
  if (essence !== 'application/json') {
    sendJson(res, 415, {
      ok: false,
      error: { code: 'unsupported-media-type', message: 'content-type 必须是 application/json。' },
    })
    return
  }

  let text
  try {
    text = await readBoundedBody(req)
  } catch {
    sendJson(res, 400, { ok: false, error: { code: 'bad-request', message: '请求体读取失败。' } })
    return
  }
  if (text === null) {
    sendJson(res, 413, {
      ok: false,
      error: { code: 'payload-too-large', message: '文件太大，单个 Excel 最多 32 MB。' },
    })
    return
  }

  let body
  try {
    body = JSON.parse(text)
  } catch {
    sendJson(res, 400, { ok: false, error: { code: 'invalid-json', message: '请求体不是合法的 JSON。' } })
    return
  }
  if (typeof body !== 'object' || body === null || Array.isArray(body)) {
    sendJson(res, 400, { ok: false, error: { code: 'invalid-json', message: '请求体必须是 JSON 对象。' } })
    return
  }

  try {
    const result = await run(body)
    sendJson(res, 200, { ok: true, result })
  } catch (error) {
    if (error instanceof UserError) {
      sendJson(res, 200, { ok: false, error: { code: error.code, message: error.message, details: error.details } })
      return
    }
    ctx.logger?.warn?.(error instanceof Error ? error : new Error(String(error)))
    sendJson(res, 500, {
      ok: false,
      error: { code: 'internal', message: '导入服务出现内部错误，请查看 DSH 日志了解详情。' },
    })
  }
}
