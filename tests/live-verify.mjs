/**
 * Live verification against the running DSH web server.
 *
 * It speaks to `http://127.0.0.1:3090` with the shared gateway secret a
 * gateway-authenticated browser request carries (read from the gateway's own
 * start script, never printed), then drives the three routes of this plugin
 * against the throwaway MySQL on 127.0.0.1:3307.
 *
 *   node tests/live-verify.mjs
 */
import { readFileSync } from "node:fs"
import mysql from "mysql2/promise"
import XLSX from "xlsx"

const BASE = "http://127.0.0.1:3090"
const DB = { host: "127.0.0.1", port: 3307, user: "root", password: "", database: "xlm_live" }
const GATEWAY = "C:\\Users\\zhenhua\\dsh-auth-gateway\\start.bat"

const secret = (() => {
  const line = readFileSync(GATEWAY, "utf8").split(/\r?\n/u).find(text => text.includes("DSH_GATEWAY_SECRET="))
  const match = /DSH_GATEWAY_SECRET=([0-9a-f]+)/u.exec(line ?? "")
  if (match === null) throw new Error("gateway secret not found in the start script")
  return match[1]
})()

let pass = 0, fail = 0
const check = (label, ok, extra = "") => { console.log(`${ok ? "PASS" : "FAIL"} ${label}${extra ? " :: " + extra : ""}`); ok ? pass++ : fail++ }

const call = async (path, body, headers = {}) => {
  const response = await fetch(`${BASE}${path}`, {
    method: "POST",
    headers: { "content-type": "application/json", "x-dsh-gateway-secret": secret, ...headers },
    body: typeof body === "string" ? body : JSON.stringify(body),
  })
  const text = await response.text()
  let payload = null
  try { payload = JSON.parse(text) } catch { payload = null }
  return { status: response.status, payload, text }
}

// ---- workbook fixture: a header row, text, integers, decimals, dates, blanks
const ws = XLSX.utils.aoa_to_sheet([["编号", "名称", "数量", "单价", "日期", "备注"]])
for (let i = 0; i < 25; i++) {
  XLSX.utils.sheet_add_aoa(ws, [["A" + String(i + 1), "物料 " + String(i + 1), i + 1, (i + 1) * 1.5, null, i % 4 === 0 ? "备注内容" : null]], { origin: i + 1 })
  ws[XLSX.utils.encode_cell({ r: i + 1, c: 4 })] = { t: "n", v: 45293 + i, z: "yyyy-mm-dd" }
}
const wb = XLSX.utils.book_new()
XLSX.utils.book_append_sheet(wb, ws, "数据")
const base64 = XLSX.write(wb, { type: "buffer", bookType: "xlsx" }).toString("base64")

// ---- admin database
const admin = await mysql.createConnection({ host: "127.0.0.1", port: 3307, user: "root", password: "" })
await admin.query("DROP DATABASE IF EXISTS xlm_live")
await admin.query("CREATE DATABASE xlm_live DEFAULT CHARSET utf8mb4")

// ---- 1. connection test
const tested = await call("/api/excel-mysql/test", { connection: DB })
check("test route answers", tested.status === 200 && tested.payload?.ok === true, JSON.stringify(tested.payload).slice(0, 200))
check("test reports the server version", typeof tested.payload?.result?.version === "string", tested.payload?.result?.version)

// ---- 2. preview
const preview = await call("/api/excel-mysql/preview", { fileName: "物料明细.xlsx", fileBase64: base64, headerRow: 0 })
check("preview route answers", preview.status === 200 && preview.payload?.ok === true, String(preview.status))
check("preview names the table", preview.payload?.result?.suggestedTableName === "物料明细", preview.payload?.result?.suggestedTableName)
const sheet = preview.payload?.result?.sheets?.[0]
check("preview reads 25 rows", sheet?.rowCount === 25, String(sheet?.rowCount))
check("preview infers columns", sheet?.columns?.length === 6, JSON.stringify(sheet?.columns))
check("preview previews 8 rows", sheet?.previewRows?.length === 8, String(sheet?.previewRows?.length))
const outOfRange = await call("/api/excel-mysql/preview", { fileName: "物料明细.xlsx", fileBase64: base64, headerRow: 30 })
check(
  "preview survives an out-of-range header row",
  outOfRange.status === 200 && outOfRange.payload?.ok === true
  && outOfRange.payload?.result?.sheets?.[0]?.emptyReason === "header-out-of-range",
  JSON.stringify(outOfRange.payload?.result?.sheets?.[0]?.emptyReason ?? outOfRange.payload?.error),
)

// ---- 3. import (creates the table)
const imported = await call("/api/excel-mysql/import", {
  connection: DB, fileName: "物料明细.xlsx", fileBase64: base64,
  sheet: "数据", headerRow: 0, tableName: "materials", mode: "auto",
})
check("import route answers", imported.status === 200 && imported.payload?.ok === true, JSON.stringify(imported.payload?.error ?? ""))
check("import created the table", imported.payload?.result?.created === true)
check("import wrote 25 rows", imported.payload?.result?.inserted === 25, String(imported.payload?.result?.inserted))
const [rows] = await admin.query("SELECT * FROM xlm_live.materials ORDER BY 数量")
check("rows are in MySQL", rows.length === 25 && rows[0]["名称"] === "物料 1", JSON.stringify(rows[0] ?? {}).slice(0, 160))
const [columns] = await admin.query("SELECT COLUMN_NAME, COLUMN_TYPE FROM information_schema.COLUMNS WHERE TABLE_SCHEMA='xlm_live' AND TABLE_NAME='materials' ORDER BY ORDINAL_POSITION")
check("date column typed as date", columns[4].COLUMN_TYPE === "date", JSON.stringify(columns.map(c => `${c.COLUMN_NAME}:${c.COLUMN_TYPE}`)))

// ---- 4. append into the existing table
const appended = await call("/api/excel-mysql/import", {
  connection: DB, fileName: "物料明细.xlsx", fileBase64: base64,
  sheet: "数据", headerRow: 0, tableName: "materials", mode: "auto",
})
check("second import appends", appended.payload?.result?.created === false && appended.payload?.result?.inserted === 25, JSON.stringify(appended.payload?.result ?? {}))
const [after] = await admin.query("SELECT COUNT(*) n FROM xlm_live.materials")
check("table holds 50 rows", after[0].n === 50, String(after[0].n))

// ---- 5. user-facing failures reach the browser with a code
const wrongPassword = await call("/api/excel-mysql/test", { connection: { ...DB, password: "wrong" } })
check("bad password reports access-denied", wrongPassword.payload?.ok === false && wrongPassword.payload?.error?.code === "access-denied", JSON.stringify(wrongPassword.payload?.error ?? {}))
const appendMissing = await call("/api/excel-mysql/import", {
  connection: DB, fileName: "物料明细.xlsx", fileBase64: base64,
  sheet: "数据", headerRow: 0, tableName: "not_there", mode: "append",
})
check("append to a missing table reports table-missing", appendMissing.payload?.error?.code === "table-missing", JSON.stringify(appendMissing.payload?.error ?? {}))
const badJson = await call("/api/excel-mysql/import", "{oops")
check("malformed JSON is refused", badJson.status === 400, String(badJson.status))
const wrongType = await call("/api/excel-mysql/test", { connection: DB }, { "content-type": "text/plain" })
check("wrong content type is refused", wrongType.status === 415, String(wrongType.status))

// ---- 6. gate: without the shared secret the route must not answer
const noSecret = await fetch(`${BASE}/api/excel-mysql/test`, {
  method: "POST", headers: { "content-type": "application/json" },
  body: JSON.stringify({ connection: DB }),
})
check("requests without the gateway secret are refused", noSecret.status === 403, String(noSecret.status))
const getMethod = await fetch(`${BASE}/api/excel-mysql/test`, { headers: { "x-dsh-gateway-secret": secret } })
check("GET is refused with 405", getMethod.status === 405, String(getMethod.status))

// ---- 7. the client artifact is composed and served
const index = await fetch(`${BASE}/`, { headers: { "x-dsh-gateway-secret": secret } })
const html = await index.text()
check("index is served", index.status === 200 && html.includes("__DSH_BOOT__"), String(index.status))
const bootAt = html.indexOf('globalThis["__DSH_BOOT__"]')
let graph = null
if (bootAt !== -1) {
  const rest = html.slice(html.indexOf("=", bootAt) + 1)
  let depth = 0, end = -1, inString = false, escaped = false
  for (let i = 0; i < rest.length; i += 1) {
    const character = rest[i]
    if (inString) {
      if (escaped) escaped = false
      else if (character === "\\") escaped = true
      else if (character === '"') inString = false
      continue
    }
    if (character === '"') { inString = true; continue }
    if (character === "{") depth += 1
    if (character === "}") {
      depth -= 1
      if (depth === 0) { end = i; break }
    }
  }
  if (end !== -1) graph = JSON.parse(rest.slice(0, end + 1))
}
const entry = (graph?.entries ?? []).find(row => row.id === "dsh-excel-mysql") ?? null
check("boot graph carries the plugin row", entry !== null, String((graph?.entries ?? []).length))
if (entry !== null) {
  const bundle = await fetch(`${BASE}/${entry.url.replace(/^\.?\//u, "")}`, { headers: { "x-dsh-gateway-secret": secret } })
  const source = await bundle.text()
  check("client bundle is served", bundle.status === 200, String(bundle.status))
  check("client bundle registers the factory", source.includes("dsh-excel-mysql") && source.includes("__ModuleLoader__.load"), String(source.length))
  check("client bundle carries the renamed sidebar label", source.includes("Excel 数据导入"), String(source.length))
}

console.log(`\n${pass} passed, ${fail} failed`)
await admin.query("DROP DATABASE xlm_live")
await admin.end()
process.exit(fail === 0 ? 0 : 1)
