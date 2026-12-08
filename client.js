/**
 * Browser half of the Excel-to-MySQL page.
 *
 * It contributes one left-sidebar entry (`sidebar.panellist`) and the main
 * panel that entry selects (`main`, keyed by the same id). The panel is a
 * three-step form: prove the MySQL connection, read the workbook, then import.
 * All workbook and database work happens on the Host behind
 * `/api/excel-mysql/*`; this module holds only form state and rendering, and it
 * keeps the password in memory for the request that needs it.
 *
 * Rendering uses React from the browser module table and the host theme tokens
 * — no Harness Client package is imported, so a change there cannot blank the
 * page.
 */
window.__ModuleLoader__.load({
  id: 'dsh-excel-mysql',
  factory(require) {
    const React = require('react')
    const h = React.createElement
    const { useCallback, useEffect, useRef, useState } = React

    /** Locale namespace owned by this plugin. */
    const NS = 'excelMysql'
    /** Panel id: the sidebar list id and the `main` slot key are the same value. */
    const PANEL_ID = 'excel-mysql'
    /** Host route prefix; exact routes win over the shared `/api` channel. */
    const API = '/api/excel-mysql'
    /** Mirrors the Host's ceiling (32 MB of workbook bytes). */
    const MAX_FILE_BYTES = 32 * 1024 * 1024
    /** Mirrors the Host's per-import row ceiling. */
    const MAX_IMPORT_ROWS = 200000
    /** Header rows the page offers; a report with a longer preamble is rare. */
    const MAX_HEADER_ROW_OPTIONS = 12

    const EN = {
      panel: 'Excel data import',
      title: 'Import Excel data into MySQL',
      subtitle: 'Upload a workbook, check the columns, and write the rows into MySQL. A missing table is created from the sheet.',
      secConnection: 'Connect to MySQL',
      secImport: 'Choose a workbook',
      passwordNote: 'The password is used for this import only and is never saved.',
      connNote: 'MySQL must be reachable from the DSH host; 127.0.0.1 means the DSH host itself.',
      host: 'Host',
      hostPlaceholder: '127.0.0.1',
      port: 'Port',
      user: 'User',
      userPlaceholder: 'root',
      password: 'Password',
      passwordPlaceholder: 'Database password',
      database: 'Database',
      databasePlaceholder: 'database name',
      test: 'Test connection',
      testing: 'Connecting…',
      connIdle: 'Fill in the connection fields, then test the connection once.',
      connMissing: 'Host, user, and database are required.',
      connOk: 'Connected to MySQL {version}; the database has {tables} tables. This only proves connectivity, not CREATE or INSERT rights.',
      chooseFile: 'Choose an Excel file',
      changeFile: 'Choose another',
      dropHint: 'Drop the file here, or click to browse',
      fileHint: '.xlsx or .xls, up to {size}. The first row is the header by default.',
      fileUnsupported: 'Only .xlsx and .xls workbooks are supported.',
      fileTooLarge: 'The file is larger than {size}.',
      fileReadFailed: 'The browser could not read this file.',
      fileReading: 'Reading the workbook…',
      fileReady: 'Read {rows} data rows across {sheets} sheets.',
      sheet: 'Sheet',
      sheetEmptyTag: 'empty',
      headerRow: 'Header row',
      headerRowOption: 'Row {n}',
      headerRowNote: 'Applies to every sheet.',
      table: 'Target table',
      tablePlaceholder: 'table name',
      tableHint: 'Letters, digits, underscore, or Chinese; cannot start with a digit.',
      tableRequired: 'Enter a target table name.',
      mode: 'When the table exists',
      modeAuto: 'Create or append',
      modeAutoHint: 'Create the table when it is missing, otherwise append. An existing table only receives the columns whose names match, and the rest are skipped.',
      modeAppend: 'Append only',
      modeAppendHint: 'Fail when the table does not exist.',
      rows: '{n} rows',
      emptySheet: 'This sheet has no data under the header row.',
      headerOutOfRange: 'The chosen header row is beyond this sheet. Pick a smaller row.',
      preview: 'Preview',
      previewHint: 'First {n} rows; column types come from the workbook values.',
      cellEmpty: '—',
      import: 'Start import',
      importing: 'Importing…',
      runHint: 'Creating the table first when needed, then writing every row in one transaction.',
      runBlocked: 'Choose a workbook first.',
      runBusy: 'Still working on the workbook, one moment.',
      importingNote: 'Importing; keep this page open until it finishes.',
      tooManyRows: 'This sheet has {n} rows; one import writes at most {max}. Split the sheet first.',
      resultAgain: 'Import finished. Dismiss the result before importing again.',
      resultTitle: 'Import finished',
      resultCreated: 'Created table “{table}” in database “{database}”.',
      resultAppended: 'Wrote into the existing table “{table}” in database “{database}”.',
      resultRows: 'Rows written',
      resultDuration: 'Elapsed',
      resultIgnored: 'Columns missing from the table were skipped: {columns}',
      resultMs: '{n} ms',
      errorTitle: 'Import failed',
      errorHttp: 'The server answered with HTTP {status}.',
      errorNetwork: 'Cannot reach the DSH server. Check the page connection and retry.',
      errorCode: 'Code: {code}',
      retry: 'Dismiss',
      truncatedSheets: '{n} more sheets are not listed (40 at most).',
    }

    const ZH = {
      panel: 'Excel 数据导入',
      title: 'Excel 数据导入 MySQL',
      subtitle: '上传 Excel，确认列名和类型，把数据写入 MySQL；目标表不存在时会自动建表。',
      secConnection: '连接 MySQL',
      secImport: '选择 Excel',
      passwordNote: '密码只用于本次导入，不会被保存。',
      connNote: 'MySQL 必须能被 DSH 主机访问；127.0.0.1 指 DSH 主机本身。',
      host: '主机',
      hostPlaceholder: '127.0.0.1',
      port: '端口',
      user: '用户名',
      userPlaceholder: 'root',
      password: '密码',
      passwordPlaceholder: '数据库密码',
      database: '数据库',
      databasePlaceholder: '数据库名',
      test: '测试连接',
      testing: '连接中…',
      connIdle: '填好连接信息后，建议先测试一次连接。',
      connMissing: '主机、用户名和数据库不能为空。',
      connOk: '连接成功：MySQL {version}，该数据库共有 {tables} 张表。只验证了可连通，未校验建表和写入权限。',
      chooseFile: '选择 Excel 文件',
      changeFile: '重新选择',
      dropHint: '把文件拖到这里，或点击选择',
      fileHint: '支持 .xlsx / .xls，单个文件最大 {size}；默认把第一行当表头。',
      fileUnsupported: '只支持 .xlsx 和 .xls 工作簿。',
      fileTooLarge: '文件超过 {size}。',
      fileReadFailed: '浏览器无法读取这个文件。',
      fileReading: '正在读取工作簿…',
      fileReady: '共 {sheets} 个工作表，当前工作表 {rows} 行数据。',
      sheet: '工作表',
      sheetEmptyTag: '空',
      headerRow: '表头行',
      headerRowOption: '第 {n} 行',
      headerRowNote: '对所有工作表生效。',
      table: '目标表名',
      tablePlaceholder: '数据表名',
      tableHint: '可用字母、数字、下划线或汉字，不能以数字开头。',
      tableRequired: '请填写目标表名。',
      mode: '表已存在时',
      modeAuto: '自动创建或追加',
      modeAutoHint: '表不存在就按 Excel 的列建表，已存在就追加；已有表只写入列名对得上的列，其余列会被跳过。',
      modeAppend: '仅追加',
      modeAppendHint: '表不存在时直接报错，不会建表。',
      rows: '{n} 行',
      emptySheet: '这个工作表在表头行下面没有数据。',
      headerOutOfRange: '所选表头行超出这个工作表，请选择更小的行号。',
      preview: '预览',
      previewHint: '显示前 {n} 行；列类型由 Excel 里的值推断。',
      cellEmpty: '—',
      import: '开始导入',
      importing: '正在导入…',
      runHint: '需要时先建表，然后把所有行放在一个事务里写入。',
      runBlocked: '请先选择一个 Excel 文件。',
      runBusy: '正在处理工作簿，请稍候。',
      importingNote: '正在导入，完成前请不要关闭或切换页面。',
      tooManyRows: '这个工作表有 {n} 行，单次最多导入 {max} 行，请先拆分工作表。',
      resultAgain: '导入已完成，如需再次导入请先关闭结果。',
      resultTitle: '导入完成',
      resultCreated: '已在数据库“{database}”中新建数据表“{table}”。',
      resultAppended: '已追加到数据库“{database}”中已有的数据表“{table}”。',
      resultRows: '写入行数',
      resultDuration: '耗时',
      resultIgnored: '目标表中不存在的列已跳过：{columns}',
      resultMs: '{n} 毫秒',
      errorTitle: '导入失败',
      errorHttp: '服务器返回了 HTTP {status}。',
      errorNetwork: '无法连接 DSH 服务，请检查页面连接后重试。',
      errorCode: '错误码：{code}',
      retry: '关闭',
      truncatedSheets: '还有 {n} 个工作表未列出（最多 40 个）。',
    }

    /**
     * Fill `{name}` placeholders in one dictionary string.
     * @param {string} template
     * @param {Record<string, string | number>} [values]
     * @returns {string}
     */
    function fill(template, values) {
      if (values === undefined) return template
      return template.replace(/\{(\w+)\}/gu, (match, name) => (
        Object.prototype.hasOwnProperty.call(values, name) ? String(values[name]) : match
      ))
    }

    /** Human-readable byte size for the file hints. */
    function formatSize(bytes) {
      if (bytes >= 1024 * 1024) return `${String(Math.round(bytes / (1024 * 1024)))} MB`
      return `${String(Math.round(bytes / 1024))} KB`
    }

    /** Read one File as base64 without the data-URL prefix. */
    function fileToBase64(file) {
      return new Promise((resolve, reject) => {
        const reader = new FileReader()
        reader.onerror = () => { reject(reader.error ?? new Error('read failed')) }
        reader.onload = () => {
          const result = String(reader.result ?? '')
          const comma = result.indexOf(',')
          resolve(comma === -1 ? result : result.slice(comma + 1))
        }
        reader.readAsDataURL(file)
      })
    }

    /** One theme token set for the whole panel; nothing here paints a literal color. */
    const CSS = `
.xlm-page {
  display: flex;
  flex-direction: column;
  width: 100%;
  height: 100%;
  min-width: 0;
  min-height: 0;
  overflow: auto;
  background: var(--dsw-alias-bg-base);
  color: var(--dsw-alias-label-primary);
  font-size: 14px;
  line-height: 1.6;
}
.xlm-content {
  width: 100%;
  max-width: 960px;
  margin: 0 auto;
  box-sizing: border-box;
  padding: calc(28px + var(--dsh-frame-top-clearance, 0px)) clamp(20px, 4vw, 48px) 48px;
}
.xlm-head { margin-bottom: 24px; }
.xlm-head h1 { margin: 0 0 6px; font-size: 20px; line-height: 28px; font-weight: 500; }
.xlm-head p { margin: 0; color: var(--dsw-alias-label-tertiary); font-size: 13px; line-height: 20px; }
.xlm-card {
  margin-bottom: 16px;
  padding: 20px;
  border: 0.5px solid var(--dsw-alias-border-l3);
  border-radius: 16px;
  background: var(--dsw-alias-bg-layer-1);
}
.xlm-card-head { display: flex; flex-wrap: wrap; align-items: baseline; justify-content: space-between; gap: 8px 16px; margin-bottom: 16px; }
.xlm-card-title { margin: 0; font-size: 14px; line-height: 22px; font-weight: 500; }
.xlm-card-note { color: var(--dsw-alias-label-tertiary); font-size: 12px; line-height: 18px; }
.xlm-grid { display: grid; grid-template-columns: repeat(6, minmax(0, 1fr)); gap: 14px 16px; }
.xlm-field { display: flex; flex-direction: column; gap: 6px; min-width: 0; }
.xlm-span-2 { grid-column: span 2; }
.xlm-span-3 { grid-column: span 3; }
.xlm-span-4 { grid-column: span 4; }
.xlm-span-6 { grid-column: 1 / -1; }
.xlm-fieldset { grid-column: 1 / -1; display: flex; flex-direction: column; gap: 8px; min-width: 0; margin: 0; padding: 0; border: 0; }
.xlm-fieldset legend { padding: 0; }
.xlm-label { color: var(--dsw-alias-label-secondary); font-size: 12px; line-height: 18px; }
.xlm-hint { color: var(--dsw-alias-label-tertiary); font-size: 11px; line-height: 16px; }
.xlm-control { display: flex; flex-direction: column; gap: 4px; min-width: 0; }
.xlm-box {
  display: flex;
  align-items: center;
  height: 32px;
  padding: 0 8px;
  box-sizing: border-box;
  border: 0.5px solid var(--dsw-alias-border-l4);
  border-radius: var(--dsw-radius-md, 8px);
  background: var(--dsw-alias-bg-layer-1);
}
.xlm-box:focus-within { border-color: var(--dsw-alias-state-business-primary); }
.xlm-input {
  flex: 1;
  min-width: 0;
  border: 0;
  outline: 0;
  background: transparent;
  font: inherit;
  font-size: 14px;
  color: var(--dsw-alias-label-primary);
}
.xlm-input::placeholder { color: var(--dsw-alias-label-dimmed, var(--dsw-alias-label-tertiary)); }
.xlm-input:disabled { color: var(--dsw-alias-label-tertiary); }
.xlm-select {
  height: 32px;
  max-width: 100%;
  padding: 0 8px;
  box-sizing: border-box;
  border: 0.5px solid var(--dsw-alias-border-l4);
  border-radius: var(--dsw-radius-md, 8px);
  background: var(--dsw-alias-bg-layer-1);
  color: var(--dsw-alias-label-primary);
  font: inherit;
  font-size: 14px;
}
.xlm-actions { display: flex; flex-wrap: wrap; align-items: center; gap: 12px; margin-top: 16px; }
.xlm-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 6px;
  height: 32px;
  padding: 0 14px;
  border: 0;
  border-radius: 16px;
  background: transparent;
  color: var(--dsw-alias-label-primary);
  font: inherit;
  font-size: 13px;
  font-weight: 500;
  line-height: 20px;
  cursor: pointer;
}
.xlm-btn:disabled { opacity: 0.45; cursor: not-allowed; }
.xlm-btn-primary { background: var(--dsw-alias-button-primary-fill, var(--dsw-alias-brand-primary)); color: var(--dsw-alias-label-primary-foreground); }
.xlm-btn-outline { box-shadow: inset 0 0 0 0.5px var(--dsw-alias-border-l3); }
@media (hover: hover) {
  .xlm-btn-outline:hover:not(:disabled) { background: var(--dsw-alias-interactive-bg-hover); }
  .xlm-btn-primary:hover:not(:disabled) { background: var(--dsw-alias-button-primary-hover, var(--dsw-alias-brand-primary)); }
}
.xlm-status { display: flex; align-items: flex-start; gap: 6px; margin-top: 12px; color: var(--dsw-alias-label-tertiary); font-size: 12px; line-height: 20px; }
.xlm-status.is-ok { color: var(--dsw-alias-state-success-primary); }
.xlm-status.is-error { color: var(--dsw-alias-state-error-primary); }
.xlm-status.is-busy { color: var(--dsw-alias-label-secondary); }
.xlm-drop {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 6px;
  width: 100%;
  padding: 28px 20px;
  box-sizing: border-box;
  border: 1px dashed var(--dsw-alias-border-l2);
  border-radius: 16px;
  background: var(--dsw-alias-bg-base);
  color: var(--dsw-alias-label-tertiary);
  font: inherit;
  text-align: center;
  cursor: pointer;
}
.xlm-drop.is-over { border-color: var(--dsw-alias-state-business-primary); background: var(--dsw-alias-interactive-bg-hover); }
.xlm-drop-title { color: var(--dsw-alias-label-primary); font-size: 14px; font-weight: 500; }
.xlm-drop-note { font-size: 12px; }
.xlm-file-row { display: flex; flex-wrap: wrap; align-items: center; gap: 8px 12px; padding: 10px 12px; border: 0.5px solid var(--dsw-alias-border-l3); border-radius: 12px; background: var(--dsw-alias-bg-base); }
.xlm-file-name { flex: 1; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; font-size: 13px; }
.xlm-file-size { color: var(--dsw-alias-label-tertiary); font-size: 12px; }
.xlm-section-gap { height: 20px; }
.xlm-preview { margin-top: 16px; border: 0.5px solid var(--dsw-alias-border-l3); border-radius: 12px; overflow: auto; max-height: 320px; }
.xlm-preview table { width: 100%; border-collapse: collapse; font-size: 12px; line-height: 18px; }
.xlm-preview th {
  position: sticky;
  top: 0;
  z-index: 1;
  padding: 8px 10px;
  border-bottom: 0.5px solid var(--dsw-alias-border-l3);
  background: var(--dsw-alias-bg-layer-2);
  color: var(--dsw-alias-label-secondary);
  font-weight: 500;
  text-align: left;
  white-space: nowrap;
}
.xlm-type { display: block; color: var(--dsw-alias-label-caption); font-size: 11px; font-weight: 400; }
.xlm-preview td {
  max-width: 240px;
  padding: 6px 10px;
  overflow: hidden;
  border-bottom: 0.5px solid var(--dsw-alias-border-l1);
  color: var(--dsw-alias-label-secondary);
  text-overflow: ellipsis;
  white-space: nowrap;
}
.xlm-preview tr:last-child td { border-bottom: 0; }
.xlm-preview td.is-empty { color: var(--dsw-alias-label-caption); }
.xlm-preview-head { display: flex; flex-wrap: wrap; align-items: baseline; justify-content: space-between; gap: 4px 12px; margin-top: 20px; }
.xlm-preview-title { margin: 0; font-size: 13px; line-height: 20px; font-weight: 500; }
.xlm-preview-hint { color: var(--dsw-alias-label-tertiary); font-size: 12px; }
.xlm-badge { display: inline-flex; align-items: center; height: 20px; padding: 0 8px; border: 0.5px solid var(--dsw-alias-border-l3); border-radius: 10px; background: var(--dsw-alias-bg-layer-2); color: var(--dsw-alias-label-tertiary); font-size: 11px; }
.xlm-radio-row { display: flex; flex-direction: column; gap: 8px; }
.xlm-radio { display: flex; align-items: flex-start; gap: 8px; padding: 10px 12px; border: 0.5px solid var(--dsw-alias-border-l3); border-radius: 12px; cursor: pointer; }
.xlm-radio.is-on { border-color: var(--dsw-alias-state-business-primary); background: var(--dsw-alias-bg-layer-2); }
.xlm-radio input { flex: none; margin: 3px 0 0; accent-color: var(--dsw-alias-state-business-primary); }
.xlm-radio-body { display: flex; flex-direction: column; gap: 2px; min-width: 0; }
.xlm-radio-title { font-size: 13px; line-height: 20px; }
.xlm-radio-hint { color: var(--dsw-alias-label-tertiary); font-size: 12px; line-height: 18px; }
.xlm-runbar {
  position: sticky;
  bottom: 0;
  z-index: 2;
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 10px 12px;
  margin-top: 16px;
  padding: 10px 12px;
  border: 0.5px solid var(--dsw-alias-border-l3);
  border-radius: 16px;
  background: var(--dsw-alias-bg-layer-1);
}
.xlm-runbar-reason { flex: 1; min-width: 0; color: var(--dsw-alias-label-tertiary); font-size: 12px; line-height: 18px; }
.xlm-kpis { display: flex; flex-wrap: wrap; gap: 12px 32px; margin-top: 12px; }
.xlm-kpi { display: flex; flex-direction: column; gap: 2px; }
.xlm-kpi-label { color: var(--dsw-alias-label-tertiary); font-size: 12px; }
.xlm-kpi-value { font-size: 18px; line-height: 24px; font-weight: 500; }
.xlm-result { border-left-width: 2px; }
.xlm-result.is-ok { border-left-color: var(--dsw-alias-state-success-primary); }
.xlm-result.is-error { border-left-color: var(--dsw-alias-state-error-primary); }
.xlm-result:focus-visible { outline: none; }
.xlm-result-title { display: flex; align-items: center; gap: 8px; margin: 0 0 6px; font-size: 14px; font-weight: 500; }
.xlm-result-text { margin: 0; color: var(--dsw-alias-label-secondary); font-size: 13px; line-height: 21px; overflow-wrap: anywhere; }
.xlm-result-code { margin: 6px 0 0; color: var(--dsw-alias-label-tertiary); font-size: 12px; }
.xlm-sr {
  position: absolute;
  width: 1px;
  height: 1px;
  margin: -1px;
  padding: 0;
  overflow: hidden;
  clip: rect(0 0 0 0);
  white-space: nowrap;
  border: 0;
}
.xlm-page :focus-visible { outline: 2px solid var(--dsw-focus-ring-color, var(--dsw-alias-state-business-primary)); outline-offset: 2px; }
.xlm-page .xlm-input:focus-visible { outline: none; }
@media (max-width: 720px) {
  .xlm-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); }
  .xlm-span-2, .xlm-span-3, .xlm-span-4 { grid-column: span 1; }
  .xlm-runbar { position: static; }
}
@media (pointer: coarse) {
  .xlm-input, .xlm-select { font-size: 16px; }
}
`

    /** One labeled form field inside the six-column grid. */
    function Field({ id, label, span = 3, children }) {
      return h('div', { className: `xlm-field xlm-span-${String(span)}` },
        h('label', { className: 'xlm-label', htmlFor: id }, label),
        children)
    }

    /** One bordered text box, the Input atom's visual language. */
    function TextBox({ id, value, onChange, placeholder, type = 'text', disabled = false, autoComplete = 'off' }) {
      return h('span', { className: 'xlm-box' },
        h('input', {
          id,
          className: 'xlm-input',
          type,
          value,
          placeholder,
          disabled,
          autoComplete,
          spellCheck: false,
          onChange: event => { onChange(event.target.value) },
        }))
    }

    /** The sidebar glyph: a 2×2 sheet with an import arrow. */
    function PanelIcon({ size }) {
      const edge = typeof size === 'number' ? size : 20
      return h('svg', {
        width: edge,
        height: edge,
        viewBox: '0 0 24 24',
        fill: 'none',
        stroke: 'currentColor',
        strokeWidth: 1.6,
        strokeLinecap: 'round',
        strokeLinejoin: 'round',
        'aria-hidden': true,
        focusable: false,
      },
      h('rect', { x: 4.5, y: 3, width: 15, height: 11.5, rx: 2 }),
      h('path', { d: 'M9.5 3v11.5M14.5 3v11.5M4.5 8.75h15' }),
      h('path', { d: 'M12 16.4v4.3M9.6 18.3 12 20.7l2.4-2.4' }))
    }

    /** The preview grid of one sheet. */
    function PreviewTable({ sheet, t }) {
      const columns = sheet.columns
      return h('div', { className: 'xlm-preview' },
        h('table', null,
          h('thead', null,
            h('tr', null, columns.map(column => h('th', { key: column.name },
              column.name,
              h('span', { className: 'xlm-type' }, column.sqlType))))),
          h('tbody', null, sheet.previewRows.map((row, rowIndex) => h('tr', { key: String(rowIndex) },
            row.cells.map((cell, cellIndex) => {
              const empty = cell === null || cell === undefined || cell === ''
              const text = empty ? t('cellEmpty') : String(cell)
              return h('td', {
                key: String(cellIndex),
                className: empty ? 'is-empty' : '',
                title: empty ? '' : text,
              }, text.length > 120 ? `${text.slice(0, 120)}…` : text)
            }))))))
    }

    /**
     * The page: connection form, workbook picker, import action and its result.
     * @param {object} props slot props; `t` is bound to this plugin's namespace.
     */
    function ExcelMysqlPage(props) {
      const translate = typeof props.t === 'function' ? props.t : key => key
      const t = useCallback(key => String(translate(key)), [translate])
      const text = useCallback((key, values) => fill(t(key), values), [t])

      const [form, setForm] = useState({ host: '127.0.0.1', port: '3306', user: '', password: '', database: '' })
      const [connMessage, setConnMessage] = useState({ kind: 'idle', text: '' })
      const [busy, setBusy] = useState(null)
      const [file, setFile] = useState(null)
      const [fileError, setFileError] = useState('')
      const [dataset, setDataset] = useState(null)
      const [sheetName, setSheetName] = useState('')
      const [headerRow, setHeaderRow] = useState(0)
      const [tableName, setTableName] = useState('')
      const [mode, setMode] = useState('auto')
      const [result, setResult] = useState(null)
      const [dragging, setDragging] = useState(false)
      const [statusMessage, setStatusMessage] = useState('')

      const mounted = useRef(true)
      const abort = useRef(null)
      const resultRef = useRef(null)
      useEffect(() => () => {
        mounted.current = false
        abort.current?.abort()
      }, [])

      // A live import keeps committing on the Host even if this page goes away,
      // so warn before the browser unloads it.
      useEffect(() => {
        if (busy !== 'import') return undefined
        const warn = (event) => {
          event.preventDefault()
          event.returnValue = ''
        }
        window.addEventListener('beforeunload', warn)
        return () => { window.removeEventListener('beforeunload', warn) }
      }, [busy])

      /**
       * POST one JSON body to a Host route.
       * @returns {Promise<{ ok: boolean, result?: any, error?: { code: string, message: string } }>}
       */
      const request = async (path, body) => {
        abort.current?.abort()
        const controller = new AbortController()
        abort.current = controller
        try {
          const response = await fetch(`${API}${path}`, {
            method: 'POST',
            headers: { 'content-type': 'application/json' },
            body: JSON.stringify(body),
            signal: controller.signal,
          })
          if (!response.ok) {
            let payload = null
            try { payload = await response.json() } catch { payload = null }
            const failure = payload !== null && typeof payload === 'object' ? payload.error : null
            return {
              ok: false,
              error: {
                code: failure !== null && failure !== undefined ? String(failure.code) : `http-${String(response.status)}`,
                message: failure !== null && failure !== undefined
                  ? String(failure.message)
                  : text('errorHttp', { status: response.status }),
              },
            }
          }
          return await response.json()
        } catch (error) {
          const name = error !== null && typeof error === 'object' ? error.name : ''
          return {
            ok: false,
            error: {
              code: name === 'AbortError' ? 'aborted' : 'network',
              message: text('errorNetwork'),
            },
          }
        }
      }

      const connectionBody = () => ({
        host: form.host.trim(),
        port: Number.parseInt(form.port, 10) || 3306,
        user: form.user.trim(),
        password: form.password,
        database: form.database.trim(),
      })

      const missingConnection = () => form.host.trim() === '' || form.user.trim() === '' || form.database.trim() === ''

      /**
       * Edit one connection field. The previous test result describes the old
       * values, so it returns to the neutral hint instead of reading as current.
       */
      const updateForm = (patch) => {
        setForm(current => ({ ...current, ...patch }))
        setConnMessage(current => (current.kind === 'idle' || current.kind === 'busy'
          ? current
          : { kind: 'idle', text: '' }))
      }

      const currentSheet = dataset === null ? null : dataset.sheets.find(sheet => sheet.name === sheetName) ?? null

      /** The single reason the import cannot run, or '' when it can. */
      const importBlockedReason = () => {
        if (busy === 'import') return text('importingNote')
        if (busy !== null) return text('runBusy')
        if (missingConnection()) return text('connMissing')
        if (file === null || dataset === null) return text('runBlocked')
        if (currentSheet === null) return text('runBlocked')
        if (currentSheet.empty === true) {
          return currentSheet.emptyReason === 'header-out-of-range' ? text('headerOutOfRange') : text('emptySheet')
        }
        if (tableName.trim() === '') return text('tableRequired')
        if (currentSheet.rowCount > MAX_IMPORT_ROWS) {
          return text('tooManyRows', { n: currentSheet.rowCount, max: MAX_IMPORT_ROWS })
        }
        if (result !== null && result.ok === true) return text('resultAgain')
        return ''
      }
      const blockedReason = importBlockedReason()
      const canImport = blockedReason === ''

      /** Header rows the current sheet offers, always including the chosen one. */
      const headerOptionCount = Math.max(1, Math.min(
        MAX_HEADER_ROW_OPTIONS,
        Math.max(headerRow + 1, currentSheet?.sheetRows ?? 1),
      ))

      const showResult = (response) => {
        setResult(response)
        setStatusMessage(response.ok === true ? text('resultTitle') : text('errorTitle'))
        window.setTimeout(() => {
          const node = resultRef.current
          if (node === null) return
          node.scrollIntoView({ block: 'center' })
          node.focus()
        }, 0)
      }

      const testConnection = async () => {
        if (busy !== null) return
        if (missingConnection()) {
          setConnMessage({ kind: 'error', text: text('connMissing') })
          setStatusMessage(text('connMissing'))
          return
        }
        setBusy('test')
        setConnMessage({ kind: 'busy', text: text('testing') })
        setStatusMessage(text('testing'))
        const response = await request('/test', { connection: connectionBody() })
        if (!mounted.current) return
        setBusy(null)
        if (response.ok !== true) {
          const message = String(response.error?.message ?? '')
          setConnMessage({ kind: 'error', text: message })
          setStatusMessage(message)
          return
        }
        const message = text('connOk', { version: response.result.version, tables: response.result.tableCount })
        setConnMessage({ kind: 'ok', text: message })
        setStatusMessage(message)
      }

      /**
       * Adopt one preview result.
       * @param {object} next the Host's preview payload.
       * @param {boolean} keepTable keep the user's table name.
       * @param {boolean} keepSheet keep the selected sheet when it still exists.
       */
      const applyDataset = (next, keepTable, keepSheet) => {
        setDataset(next)
        setHeaderRow(next.headerRow)
        if (keepTable !== true) setTableName(next.suggestedTableName)
        const preferred = keepSheet === true ? next.sheets.find(sheet => sheet.name === sheetName) : undefined
        const fallback = next.sheets.find(sheet => sheet.empty !== true) ?? next.sheets[0] ?? null
        setSheetName((preferred ?? fallback)?.name ?? '')
      }

      const readFile = async (picked) => {
        if (picked === undefined || picked === null) return
        setFileError('')
        if (!/\.(xlsx|xls)$/iu.test(picked.name)) {
          const message = text('fileUnsupported')
          setFileError(message)
          setStatusMessage(message)
          return
        }
        if (picked.size > MAX_FILE_BYTES) {
          const message = text('fileTooLarge', { size: formatSize(MAX_FILE_BYTES) })
          setFileError(message)
          setStatusMessage(message)
          return
        }
        setBusy('preview')
        setStatusMessage(text('fileReading'))
        let base64
        try {
          base64 = await fileToBase64(picked)
        } catch {
          if (!mounted.current) return
          setBusy(null)
          const message = text('fileReadFailed')
          setFileError(message)
          setStatusMessage(message)
          return
        }
        if (!mounted.current) return
        const response = await request('/preview', { fileName: picked.name, fileBase64: base64, headerRow: 0 })
        if (!mounted.current) return
        setBusy(null)
        if (response.ok !== true) {
          // Keep the workbook already loaded: a failed pick must not erase it.
          const message = String(response.error?.message ?? '')
          setFileError(message)
          setStatusMessage(message)
          return
        }
        setResult(null)
        setFile({ name: picked.name, size: picked.size, base64 })
        applyDataset(response.result, false, false)
        const first = response.result.sheets.find(sheet => sheet.empty !== true) ?? null
        setStatusMessage(text('fileReady', { sheets: response.result.sheets.length, rows: first?.rowCount ?? 0 }))
        window.setTimeout(() => { document.getElementById('xlm-sheet')?.focus() }, 0)
      }

      const changeHeaderRow = async (nextHeaderRow) => {
        if (busy !== null || file === null) return
        setResult(null)
        setBusy('preview')
        const response = await request('/preview', { fileName: file.name, fileBase64: file.base64, headerRow: nextHeaderRow })
        if (!mounted.current) return
        setBusy(null)
        if (response.ok !== true) {
          const message = String(response.error?.message ?? '')
          setFileError(message)
          setStatusMessage(message)
          return
        }
        applyDataset(response.result, true, true)
      }

      const changeSheet = (name) => {
        setSheetName(name)
        setResult(null)
      }

      const changeTableName = (value) => {
        setTableName(value)
        setResult(null)
      }

      const changeMode = (value) => {
        setMode(value)
        setResult(null)
      }

      const runImport = async () => {
        if (!canImport || currentSheet === null || file === null) return
        setBusy('import')
        setResult(null)
        setStatusMessage(text('importingNote'))
        const response = await request('/import', {
          connection: connectionBody(),
          fileName: file.name,
          fileBase64: file.base64,
          sheet: sheetName,
          headerRow,
          tableName: tableName.trim(),
          mode,
        })
        if (!mounted.current) return
        setBusy(null)
        showResult(response)
      }

      const onDrop = (event) => {
        event.preventDefault()
        setDragging(false)
        const picked = event.dataTransfer?.files?.[0]
        void readFile(picked)
      }

      const chooseFile = () => { document.getElementById('xlm-file-input')?.click() }

      return h('div', { className: 'xlm-page' },
        h('style', null, CSS),
        // One persistent live region announces every status change; a region that
        // appears together with its text is not reliably read.
        h('div', { className: 'xlm-sr', role: 'status', 'aria-live': 'polite' }, statusMessage),
        h('div', { className: 'xlm-content' },
          h('header', { className: 'xlm-head' },
            h('h1', null, t('title')),
            h('p', null, t('subtitle'))),

          // ---- connection
          h('section', { className: 'xlm-card' },
            h('div', { className: 'xlm-card-head' },
              h('h2', { className: 'xlm-card-title' }, t('secConnection')),
              h('span', { className: 'xlm-card-note' }, t('passwordNote'))),
            h('div', { className: 'xlm-grid' },
              h(Field, { id: 'xlm-host', label: t('host'), span: 4 },
                h(TextBox, {
                  id: 'xlm-host',
                  disabled: busy === 'test',
                  value: form.host,
                  placeholder: t('hostPlaceholder'),
                  onChange: value => { updateForm({ host: value }) },
                })),
              h(Field, { id: 'xlm-port', label: t('port'), span: 2 },
                h(TextBox, {
                  id: 'xlm-port',
                  disabled: busy === 'test',
                  value: form.port,
                  placeholder: '3306',
                  onChange: value => { updateForm({ port: value }) },
                })),
              h(Field, { id: 'xlm-user', label: t('user'), span: 2 },
                h(TextBox, {
                  id: 'xlm-user',
                  disabled: busy === 'test',
                  value: form.user,
                  placeholder: t('userPlaceholder'),
                  onChange: value => { updateForm({ user: value }) },
                })),
              h(Field, { id: 'xlm-password', label: t('password'), span: 2 },
                h(TextBox, {
                  id: 'xlm-password',
                  type: 'password',
                  disabled: busy === 'test',
                  value: form.password,
                  placeholder: t('passwordPlaceholder'),
                  onChange: value => { updateForm({ password: value }) },
                })),
              h(Field, { id: 'xlm-database', label: t('database'), span: 2 },
                h(TextBox, {
                  id: 'xlm-database',
                  disabled: busy === 'test',
                  value: form.database,
                  placeholder: t('databasePlaceholder'),
                  onChange: value => { updateForm({ database: value }) },
                }))),
            h('div', { className: 'xlm-actions' },
              h('button', {
                type: 'button',
                className: 'xlm-btn xlm-btn-outline',
                disabled: busy !== null,
                onClick: () => { void testConnection() },
              }, busy === 'test' ? t('testing') : t('test'))),
            h('div', {
              className: `xlm-status${connMessage.kind === 'ok' ? ' is-ok' : ''}${connMessage.kind === 'error' ? ' is-error' : ''}${connMessage.kind === 'busy' ? ' is-busy' : ''}`,
            }, connMessage.kind === 'idle' ? t('connIdle') : connMessage.text),
            h('div', { className: 'xlm-status' }, t('connNote'))),

          // ---- workbook
          h('section', { className: 'xlm-card', 'aria-busy': busy === 'preview' || busy === 'import' },
            h('div', { className: 'xlm-card-head' },
              h('h2', { className: 'xlm-card-title' }, t('secImport')),
              h('span', { className: 'xlm-card-note' },
                dataset !== null && dataset.truncatedSheets > 0
                  ? text('truncatedSheets', { n: dataset.truncatedSheets })
                  : text('fileHint', { size: formatSize(MAX_FILE_BYTES) }))),
            file === null
              ? h('button', {
                type: 'button',
                className: `xlm-drop${dragging ? ' is-over' : ''}`,
                disabled: busy !== null,
                onClick: chooseFile,
                onDragOver: event => { event.preventDefault(); setDragging(true) },
                onDragLeave: () => { setDragging(false) },
                onDrop: onDrop,
              },
              h('span', { className: 'xlm-drop-title' }, t('chooseFile')),
              h('span', { className: 'xlm-drop-note' }, t('dropHint')))
              : h('div', { className: 'xlm-file-row' },
                h('span', { className: 'xlm-file-name', title: file.name }, file.name),
                h('span', { className: 'xlm-file-size' }, formatSize(file.size)),
                h('button', {
                  type: 'button',
                  className: 'xlm-btn xlm-btn-outline',
                  disabled: busy !== null,
                  onClick: chooseFile,
                }, t('changeFile'))),
            h('input', {
              id: 'xlm-file-input',
              type: 'file',
              accept: '.xlsx,.xls',
              style: { display: 'none' },
              onChange: event => {
                const picked = event.target.files?.[0]
                event.target.value = ''
                void readFile(picked)
              },
            }),
            fileError !== '' ? h('div', { className: 'xlm-status is-error' }, fileError) : null,
            busy === 'preview' ? h('div', { className: 'xlm-status is-busy' }, t('fileReading')) : null,
            dataset !== null
              ? h('div', null,
                h('div', { className: 'xlm-section-gap' }),
                h('div', { className: 'xlm-grid' },
                  h(Field, { id: 'xlm-sheet', label: t('sheet'), span: 2 },
                    h('select', {
                      id: 'xlm-sheet',
                      className: 'xlm-select',
                      value: sheetName,
                      disabled: busy !== null,
                      onChange: event => { changeSheet(event.target.value) },
                    }, dataset.sheets.map(sheet => h('option', {
                      key: sheet.name,
                      value: sheet.name,
                      disabled: sheet.empty === true,
                    }, sheet.empty === true ? `${sheet.name} (${t('sheetEmptyTag')})` : sheet.name)))),
                  h(Field, { id: 'xlm-header-row', label: t('headerRow'), span: 2 },
                    h('div', { className: 'xlm-control' },
                      h('select', {
                        id: 'xlm-header-row',
                        className: 'xlm-select',
                        value: String(headerRow),
                        disabled: busy !== null,
                        'aria-describedby': 'xlm-header-row-note',
                        onChange: event => { void changeHeaderRow(Number.parseInt(event.target.value, 10) || 0) },
                      }, Array.from({ length: headerOptionCount }, (_unused, index) => h(
                        'option', { key: index, value: String(index) }, text('headerRowOption', { n: index + 1 }),
                      ))),
                      h('span', { className: 'xlm-hint', id: 'xlm-header-row-note' }, t('headerRowNote')))),
                  h(Field, { id: 'xlm-table', label: t('table'), span: 2 },
                    h('div', { className: 'xlm-control' },
                      h(TextBox, {
                        id: 'xlm-table',
                        value: tableName,
                        placeholder: t('tablePlaceholder'),
                        onChange: value => { changeTableName(value) },
                      }),
                      h('span', { className: 'xlm-hint' }, t('tableHint'))))),
                h('fieldset', { className: 'xlm-fieldset', style: { marginTop: '14px' } },
                  h('legend', { className: 'xlm-label' }, t('mode')),
                  h('div', { className: 'xlm-radio-row' },
                    h('label', { className: `xlm-radio${mode === 'auto' ? ' is-on' : ''}` },
                      h('input', {
                        type: 'radio',
                        name: 'xlm-mode',
                        checked: mode === 'auto',
                        disabled: busy !== null,
                        onChange: () => { changeMode('auto') },
                      }),
                      h('span', { className: 'xlm-radio-body' },
                        h('span', { className: 'xlm-radio-title' }, t('modeAuto')),
                        h('span', { className: 'xlm-radio-hint' }, t('modeAutoHint')))),
                    h('label', { className: `xlm-radio${mode === 'append' ? ' is-on' : ''}` },
                      h('input', {
                        type: 'radio',
                        name: 'xlm-mode',
                        checked: mode === 'append',
                        disabled: busy !== null,
                        onChange: () => { changeMode('append') },
                      }),
                      h('span', { className: 'xlm-radio-body' },
                        h('span', { className: 'xlm-radio-title' }, t('modeAppend')),
                        h('span', { className: 'xlm-radio-hint' }, t('modeAppendHint')))))),

                currentSheet === null || currentSheet.empty === true
                  ? h('div', { className: 'xlm-status is-error' },
                    currentSheet?.emptyReason === 'header-out-of-range' ? t('headerOutOfRange') : t('emptySheet'))
                  : h('div', null,
                    h('div', { className: 'xlm-preview-head' },
                      h('h3', { className: 'xlm-preview-title' },
                        t('preview'),
                        h('span', { className: 'xlm-badge', style: { marginLeft: '8px' } },
                          text('rows', { n: currentSheet.rowCount }))),
                      h('span', { className: 'xlm-preview-hint' }, text('previewHint', { n: 8 }))),
                    h(PreviewTable, { sheet: currentSheet, t })),

                h('div', { className: 'xlm-runbar' },
                  h('button', {
                    type: 'button',
                    className: 'xlm-btn xlm-btn-primary',
                    disabled: !canImport,
                    'aria-describedby': 'xlm-run-reason',
                    onClick: () => { void runImport() },
                  }, busy === 'import' ? t('importing') : t('import')),
                  h('span', { className: 'xlm-runbar-reason', id: 'xlm-run-reason' },
                    blockedReason === '' ? t('runHint') : blockedReason)))
              : null),

          // ---- result
          result === null ? null : h('section', {
            className: `xlm-card xlm-result${result.ok === true ? ' is-ok' : ' is-error'}`,
            ref: resultRef,
            tabIndex: -1,
          },
          h('h2', { className: 'xlm-result-title' }, result.ok === true ? t('resultTitle') : t('errorTitle')),
          result.ok === true
            ? h('div', null,
              h('p', { className: 'xlm-result-text' },
                result.result.created === true
                  ? text('resultCreated', { table: result.result.table, database: result.result.database })
                  : text('resultAppended', { table: result.result.table, database: result.result.database })),
              h('div', { className: 'xlm-kpis' },
                h('div', { className: 'xlm-kpi' },
                  h('span', { className: 'xlm-kpi-label' }, t('resultRows')),
                  h('span', { className: 'xlm-kpi-value' }, String(result.result.inserted))),
                h('div', { className: 'xlm-kpi' },
                  h('span', { className: 'xlm-kpi-label' }, t('resultDuration')),
                  h('span', { className: 'xlm-kpi-value' }, text('resultMs', { n: result.result.durationMs })))),
              Array.isArray(result.result.ignoredColumns) && result.result.ignoredColumns.length > 0
                ? h('p', { className: 'xlm-result-code' }, text('resultIgnored', { columns: result.result.ignoredColumns.join(', ') }))
                : null,
              h('div', { className: 'xlm-actions' },
                h('button', {
                  type: 'button',
                  className: 'xlm-btn xlm-btn-outline',
                  onClick: () => { setResult(null) },
                }, t('retry'))))
            : h('div', null,
              h('p', { className: 'xlm-result-text' }, String(result.error?.message ?? '')),
              h('p', { className: 'xlm-result-code' }, text('errorCode', { code: String(result.error?.code ?? '') })),
              h('div', { className: 'xlm-actions' },
                h('button', {
                  type: 'button',
                  className: 'xlm-btn xlm-btn-outline',
                  onClick: () => { setResult(null) },
                }, t('retry')))))))
    }

    return {
      /** The panel needs the slot registry and its dictionaries. */
      inject: ['slots', 'locale'],
      /**
       * Register the dictionaries, the sidebar entry and its main panel.
       * @param {object} ctx client context.
       */
      apply(ctx) {
        const t = ctx.locale.bind(NS)
        ctx.effect(() => ctx.locale.register(NS, { en: EN, zh: ZH }), 'excel-mysql: dictionaries')
        ctx.effect(() => ctx.slots.inject('sidebar.panellist', () => ctx.slots.register({
          name: 'sidebar.panellist',
          id: PANEL_ID,
          order: 20,
          locale: NS,
          label: () => String(t('panel')),
        }, PanelIcon)), 'excel-mysql: sidebar entry')
        ctx.effect(() => ctx.slots.inject('main', () => ctx.slots.register({
          name: 'main',
          key: PANEL_ID,
          locale: NS,
        }, ExcelMysqlPage)), 'excel-mysql: import page')
      },
    }
  },
})
