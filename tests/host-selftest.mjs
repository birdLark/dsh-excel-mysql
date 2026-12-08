/**
 * Host-half end-to-end check against a throwaway MySQL server.
 *
 * It expects a disposable MySQL on 127.0.0.1:3307 (root, empty password) — for
 * example a separate `mysqld --initialize-insecure` data directory, never a
 * shared or production server. It creates and drops the `xlm_test` database.
 *
 *   node tests/host-selftest.mjs
 */
import mysql from "mysql2/promise"
import XLSX from "xlsx"
import { previewWorkbook } from "../lib/workbook.js"
import { runImport } from "../lib/importer.js"
import { testConnection } from "../lib/mysql.js"

const DB = { host: "127.0.0.1", port: 3307, user: "root", password: "", database: "xlm_test" }
let pass = 0, fail = 0
const check = (label, ok, extra = "") => { console.log(`${ok ? "PASS" : "FAIL"} ${label}${extra ? " :: " + extra : ""}`); ok ? pass++ : fail++ }

/** Excel serial for a local date at midnight (1900 date system). */
const serialOf = (year, month, day) => Math.floor((Date.UTC(year, month - 1, day) - Date.UTC(1899, 11, 30)) / 86400000)

// ---- build a workbook the way Excel stores it: date cells are serial numbers
const header = ["订单编号", "客户名称", "金额", "下单日期", "创建时间", "备注"]
const ws = XLSX.utils.aoa_to_sheet([header])
for (let i = 0; i < 12; i++) {
  const row = i + 1
  const values = ["00" + (100 + i), "客户 " + i, 12.5 + i, null, null, i % 3 === 0 ? "很长的备注".repeat(300) : null]
  XLSX.utils.sheet_add_aoa(ws, [values], { origin: row })
  ws[XLSX.utils.encode_cell({ r: row, c: 3 })] = { t: "n", v: serialOf(2024, 1, 2 + i), z: "yyyy-mm-dd" }
  ws[XLSX.utils.encode_cell({ r: row, c: 4 })] = { t: "n", v: serialOf(2024, 1, 2 + i) + 0.385763888888889, z: "yyyy-mm-dd hh:mm:ss" }
}
const wb = XLSX.utils.book_new()
XLSX.utils.book_append_sheet(wb, ws, "订单")
XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([]), "空表")
const b64 = XLSX.write(wb, { type: "buffer", bookType: "xlsx" }).toString("base64")

// ---- preview
const preview = previewWorkbook("订单导入测试.xlsx", b64)
check("preview suggested table", preview.suggestedTableName === "订单导入测试", preview.suggestedTableName)
check("preview sheet names", preview.sheets.length === 2 && preview.sheets[0].name === "订单")
const s0 = preview.sheets[0]
check("preview rowCount", s0.rowCount === 12, String(s0.rowCount))
check("preview column count", s0.columns.length === 6)
console.log("columns:", s0.columns.map(c => `${c.name}:${c.sqlType}`).join(", "))
check("preview previewRows", s0.previewRows.length === 8)
check("empty sheet flagged", preview.sheets[1].empty === true)
check("empty sheet reason", preview.sheets[1].emptyReason === "no-rows", preview.sheets[1].emptyReason)
check("preview reports sheetRows", s0.sheetRows === 13, String(s0.sheetRows))
check("preview reports no truncation", preview.truncatedSheets === 0, String(preview.truncatedSheets))
const outOfRange = previewWorkbook("订单导入测试.xlsx", b64, 30)
check("out-of-range header row degrades to empty", outOfRange.sheets[0].empty === true && outOfRange.sheets[0].emptyReason === "header-out-of-range", JSON.stringify(outOfRange.sheets[0].emptyReason))
check("date inference", s0.columns[3].sqlType === "DATE", s0.columns[3].sqlType)
check("datetime inference", s0.columns[4].sqlType === "DATETIME", s0.columns[4].sqlType)
check("long text inference", s0.columns[5].sqlType === "TEXT", s0.columns[5].sqlType)

// ---- admin: create database
const admin = await mysql.createConnection({ host: "127.0.0.1", port: 3307, user: "root", password: "" })
await admin.query("DROP DATABASE IF EXISTS xlm_test")
await admin.query("CREATE DATABASE xlm_test DEFAULT CHARSET utf8mb4")
const reader = await mysql.createConnection({ host: "127.0.0.1", port: 3307, user: "root", password: "", database: "xlm_test", dateStrings: true })

// ---- test connection
const t = await testConnection(DB)
check("testConnection version", typeof t.version === "string" && t.version.startsWith("5.7"), t.version)
check("testConnection tableCount", t.tableCount === 0, String(t.tableCount))

// ---- import (creates table)
const r1 = await runImport({ connection: DB, fileName: "订单导入测试.xlsx", fileBase64: b64, sheet: "订单", headerRow: 0, tableName: "orders", mode: "auto" })
check("import created", r1.created === true)
check("import inserted", r1.inserted === 12, String(r1.inserted))
check("import ignored", r1.ignoredColumns.length === 0)
console.log("created columns:", r1.columns.map(c => `${c.name}:${c.sqlType}`).join(", "))

const [ddl] = await admin.query("SELECT COLUMN_NAME, COLUMN_TYPE FROM information_schema.COLUMNS WHERE TABLE_SCHEMA='xlm_test' AND TABLE_NAME='orders' ORDER BY ORDINAL_POSITION")
console.log("DDL:", ddl.map(d => `${d.COLUMN_NAME}:${d.COLUMN_TYPE}`).join(", "))
check("varchar keeps leading zeros type", ddl[0].COLUMN_TYPE.startsWith("varchar"), ddl[0].COLUMN_TYPE)
check("money is double", ddl[2].COLUMN_TYPE === "double", ddl[2].COLUMN_TYPE)
check("date is date", ddl[3].COLUMN_TYPE === "date", ddl[3].COLUMN_TYPE)
check("datetime is datetime", ddl[4].COLUMN_TYPE === "datetime", ddl[4].COLUMN_TYPE)
check("note is text", ddl[5].COLUMN_TYPE === "text", ddl[5].COLUMN_TYPE)

const [data] = await reader.query("SELECT * FROM xlm_test.orders ORDER BY `下单日期`")
check("row count", data.length === 12)
check("leading zeros preserved", data[0]["订单编号"] === "00100", String(data[0]["订单编号"]))
check("date stored", data[0]["下单日期"] === "2024-01-02", String(data[0]["下单日期"]))
check("datetime stored", data[0]["创建时间"] === "2024-01-02 09:15:30", String(data[0]["创建时间"]))
check("text stored", String(data[0]["备注"]).length === 1500, String(String(data[0]["备注"]).length))
check("null preserved", data[1]["备注"] === null, String(data[1]["备注"]))

// ---- import again (append to existing)
const r2 = await runImport({ connection: DB, fileName: "订单导入测试.xlsx", fileBase64: b64, sheet: "订单", headerRow: 0, tableName: "orders", mode: "auto" })
check("second import not created", r2.created === false)
check("second import inserted", r2.inserted === 12)
const [count] = await reader.query("SELECT COUNT(*) n FROM xlm_test.orders")
check("total rows 24", count[0].n === 24, String(count[0].n))

// ---- append mode to missing table
let err = null
try { await runImport({ connection: DB, fileName: "x.xlsx", fileBase64: b64, sheet: "订单", headerRow: 0, tableName: "no_such", mode: "append" }) } catch (e) { err = e }
check("append missing table errors", err?.code === "table-missing", err?.code)

// ---- mismatched headers: create once, then a sheet whose headers do not match
let err2 = null
try { await runImport({ connection: DB, fileName: "x.xlsx", fileBase64: b64, sheet: "订单", headerRow: 0, tableName: "mismatch", mode: "auto" }) } catch (e) { err2 = e }
check("first mismatch import creates", err2 === null, err2?.message)
const wb2 = XLSX.utils.book_new()
XLSX.utils.book_append_sheet(wb2, XLSX.utils.aoa_to_sheet([["a", "b"], [1, 2]]), "S")
const b64b = XLSX.write(wb2, { type: "buffer", bookType: "xlsx" }).toString("base64")
let err3 = null
try { await runImport({ connection: { ...DB }, fileName: "y.xlsx", fileBase64: b64b, sheet: "S", headerRow: 0, tableName: "mismatch", mode: "auto" }) } catch (e) { err3 = e }
check("no matching columns errors", err3?.code === "no-matching-columns", err3?.code)

// ---- bad credentials
let err4 = null
try { await testConnection({ ...DB, password: "definitely-wrong" }) } catch (e) { err4 = e }
check("bad password maps", err4?.code === "access-denied", err4?.code)

// ---- wrong database
let err5 = null
try { await testConnection({ ...DB, database: "missing_db" }) } catch (e) { err5 = e }
check("missing database maps", err5?.code === "unknown-database", err5?.code)

// ---- batch: 4500 rows
const big = [["id", "name", "value"]]
for (let i = 0; i < 4500; i++) big.push([i + 1, "n" + i, i * 1.5])
const wb3 = XLSX.utils.book_new()
XLSX.utils.book_append_sheet(wb3, XLSX.utils.aoa_to_sheet(big), "big")
const b64c = XLSX.write(wb3, { type: "buffer", bookType: "xlsx" }).toString("base64")
const r3 = await runImport({ connection: DB, fileName: "big.xlsx", fileBase64: b64c, sheet: "big", headerRow: 0, tableName: "big", mode: "auto" })
const [bigCount] = await reader.query("SELECT COUNT(*) n FROM xlm_test.big")
check("bulk insert 4500", bigCount[0].n === 4500 && r3.inserted === 4500, String(bigCount[0].n))

// ---- header row is not always the first row
const wb4 = XLSX.utils.book_new()
XLSX.utils.book_append_sheet(wb4, XLSX.utils.aoa_to_sheet([["导出时间：2026-01-01"], [], ["code", "qty"], ["A", 1], ["B", 2]]), "S")
const b64d = XLSX.write(wb4, { type: "buffer", bookType: "xlsx" }).toString("base64")
await runImport({ connection: DB, fileName: "h.xlsx", fileBase64: b64d, sheet: "S", headerRow: 2, tableName: "header_row", mode: "auto" })
const [hrows] = await reader.query("SELECT * FROM xlm_test.header_row")
check("headerRow honored", hrows.length === 2 && hrows[0].code === "A", JSON.stringify(hrows[0]))

// ---- preview honors the requested header row
const preview2 = previewWorkbook("h.xlsx", b64d, 2)
check("preview headerRow honored", preview2.sheets[0].columns[0].name === "code" && preview2.sheets[0].rowCount === 2, JSON.stringify(preview2.sheets[0].columns))

// ---- empty sheet import
let err6 = null
try { await runImport({ connection: DB, fileName: "订单导入测试.xlsx", fileBase64: b64, sheet: "空表", headerRow: 0, tableName: "empty", mode: "auto" }) } catch (e) { err6 = e }
check("empty sheet errors", err6?.code === "empty-sheet", err6?.code)

// ---- invalid table name
let err7 = null
try { await runImport({ connection: DB, fileName: "x.xlsx", fileBase64: b64, sheet: "订单", headerRow: 0, tableName: "bad name!", mode: "auto" }) } catch (e) { err7 = e }
check("invalid table name errors", err7?.code === "invalid-table", err7?.code)

// ---- legacy .xls and the 1904 date system stay exact
const legacy = (bookType, date1904, serial) => {
  const sheet = XLSX.utils.aoa_to_sheet([["名字", "日期"]])
  XLSX.utils.sheet_add_aoa(sheet, [["张三", null]], { origin: 1 })
  sheet["B2"] = { t: "n", v: serial, z: "yyyy-mm-dd" }
  const book = XLSX.utils.book_new()
  if (date1904) book.Workbook = { WBProps: { date1904: true } }
  XLSX.utils.book_append_sheet(book, sheet, "S")
  return XLSX.write(book, { type: "buffer", bookType }).toString("base64")
}
const xlsPreview = previewWorkbook("legacy.xls", legacy("biff8", false, serialOf(2024, 1, 2)))
check("legacy xls parses", xlsPreview.sheets[0].previewRows[0].cells[1] === "2024-01-02", JSON.stringify(xlsPreview.sheets[0].previewRows[0].cells))
const old1904 = previewWorkbook("old.xlsx", legacy("xlsx", true, serialOf(2024, 1, 2) - 1462))
check("1904 date system parses", old1904.sheets[0].previewRows[0].cells[1] === "2024-01-02", JSON.stringify(old1904.sheets[0].previewRows[0].cells))

console.log(`\n${pass} passed, ${fail} failed`)
await admin.query("DROP DATABASE xlm_test")
await admin.end()
await reader.end()
process.exit(fail === 0 ? 0 : 1)
