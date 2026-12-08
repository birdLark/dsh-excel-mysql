import assert from "node:assert/strict"
import { createRequire } from "node:module"

const requireFromWeb = createRequire("C:/Users/zhenhua/deepseek-harness/apps/web/package.json")
const React = requireFromWeb("react")
const { renderToStaticMarkup } = requireFromWeb("react-dom/server")

let captured = null
globalThis.window = { __ModuleLoader__: { load(registration) { captured = registration } } }

await import("../client.js")

let pass = 0, fail = 0
const check = (label, ok, extra = "") => { console.log(`${ok ? "PASS" : "FAIL"} ${label}${extra ? " :: " + extra : ""}`); ok ? pass++ : fail++ }

check("module id", captured?.id === "dsh-excel-mysql", captured?.id)
check("factory is a function", typeof captured?.factory === "function")

const loaded = captured.factory((spec) => {
  if (spec === "react") return React
  throw new Error(`unexpected require ${spec}`)
})
check("inject services", Array.isArray(loaded.inject) && loaded.inject.includes("slots") && loaded.inject.includes("locale"), JSON.stringify(loaded.inject))

const dictionaries = []
const registrations = []
const effects = []
const ctx = {
  effect(fn, label) { effects.push(label); return fn() },
  locale: {
    register(ns, dict) { dictionaries.push({ ns, dict }); return () => {} },
    bind() { return key => key },
  },
  slots: {
    inject(key, callback) { return callback() },
    register(options, component) { registrations.push({ options, component }); return () => {} },
  },
}
loaded.apply(ctx)

check("registers one dictionary", dictionaries.length === 1 && dictionaries[0].ns === "excelMysql")
check("dictionary has en and zh", Boolean(dictionaries[0].dict.en && dictionaries[0].dict.zh))
check("registers two slots", registrations.length === 2, String(registrations.length))
const sidebar = registrations.find(r => r.options.name === "sidebar.panellist")
const main = registrations.find(r => r.options.name === "main")
check("sidebar entry id", sidebar?.options.id === "excel-mysql", sidebar?.options.id)
check("sidebar entry label thunk", typeof sidebar?.options.label === "function")
check("main panel key matches id", main?.options.key === "excel-mysql", main?.options.key)
check("main panel locale", main?.options.locale === "excelMysql")

// The sidebar glyph must render at the requested edge and stay decorative.
const iconHtml = renderToStaticMarkup(React.createElement(sidebar.component, { size: 20, active: false }))
check("icon renders svg", iconHtml.startsWith("<svg") && iconHtml.includes('width="20"') && iconHtml.includes('height="20"'), iconHtml.slice(0, 80))
check("icon is aria-hidden", iconHtml.includes('aria-hidden="true"'))

// The page renders from each dictionary with no data loaded yet.
const zh = dictionaries[0].dict.zh
const html = renderToStaticMarkup(React.createElement(main.component, { t: key => zh[key] ?? key }))
check("page title", html.includes(zh.title))
check("page has connection fields", html.includes('id="xlm-host"') && html.includes('id="xlm-port"') && html.includes('id="xlm-user"') && html.includes('id="xlm-password"') && html.includes('id="xlm-database"'))
check("page has test action", html.includes(zh.test))
check("page has file chooser", html.includes(zh.chooseFile))
check("page has hidden file input", html.includes('type="file"') && html.includes(".xlsx,.xls"))
check("page has style block", html.includes("<style>") && html.includes(".xlm-page"))
check("password field is masked", /type="password"/.test(html))
check("no result card before an import", !html.includes(zh.resultTitle) && !html.includes(zh.errorTitle))
check("no dataset sections before a file", !html.includes('id="xlm-sheet"'))
const css = html.slice(html.indexOf("<style>"), html.indexOf("</style>"))
check("no literal colors in css", !/#[0-9a-f]{3,6}\b/i.test(css) && !/\b(rgb|hsl)a?\(/i.test(css), css.match(/#[0-9a-f]{3,6}\b/i)?.[0] ?? "")

const en = dictionaries[0].dict.en
const htmlEn = renderToStaticMarkup(React.createElement(main.component, { t: key => en[key] ?? key }))
check("english title", htmlEn.includes("Import Excel data into MySQL"))
check("english sidebar label", en.panel === "Excel data import", en.panel)
check("chinese sidebar label", zh.panel === "Excel 数据导入", zh.panel)
check("english file hint", htmlEn.includes("up to 32 MB"))
check("missing translation falls back to key", renderToStaticMarkup(React.createElement(main.component, { t: key => `<<${key}>>` })).includes("&lt;&lt;title&gt;&gt;"))

// Every dictionary key one language defines must exist in the other.
const missing = Object.keys(zh).filter(key => en[key] === undefined).concat(Object.keys(en).filter(key => zh[key] === undefined))
check("dictionaries cover the same keys", missing.length === 0, missing.join(", "))

console.log(`\n${pass} passed, ${fail} failed`)
process.exit(fail === 0 ? 0 : 1)
