# dsh-excel-mysql

An Excel data import plugin for [DeepSeek Harness](https://github.com/deepseek-ai/deepseek-harness) (DSH).
给 DSH 用的 Excel 导入插件：左侧栏「Excel 数据导入」入口，上传工作簿、填写 MySQL 连接，
目标表不存在就自动建表，然后把数据写进去。

> 由 **广州数开科技有限公司** 开发与维护。

![Excel 数据写入 MySQL](docs/preview.svg)

## 安装

要求 DSH `>=0.2.0 <0.3.0`（见 `package.json` 的 `engines.dsh`，不满足会拒绝安装/启用），
并且宿主能执行 pnpm、能访问 npm registry——安装时会拉取 `mysql2` 和 `xlsx`，仓库里不带 `node_modules`。

任选一种方式：

**让 DSH 里的 agent 装**

> 安装插件：`github:birdLark/dsh-excel-mysql`

**Web 界面**

插件（Plugins）→ 添加插件 → 填 `https://github.com/birdLark/dsh-excel-mysql` → 安装。

**命令行**

```bash
dsh plugin --profile web add github:birdLark/dsh-excel-mysql
```

固定某个版本：`github:birdLark/dsh-excel-mysql#v0.1.1`。

安装完成后**刷新一次页面**，左侧栏会出现「Excel 数据导入」。

更新：在插件页重新安装，或 `dsh plugin --profile web remove dsh-excel-mysql` 后再 `add`。
卸载：插件页卸载，或 `dsh plugin --profile web remove dsh-excel-mysql`。

## 使用

1. 打开左侧栏 **Excel 数据导入**。
2. 填主机、端口、用户名、密码、数据库，点 **测试连接**。
   测试只证明能连通，不校验建表/写入权限。
3. 选 `.xlsx` 或 `.xls` 文件。文件在 DSH 主机上解析，页面会列出所有工作表、推断的列类型和前几行。
4. 选工作表、表头行（1–12，对所有工作表生效）、目标表名，以及「表已存在时」的行为：
   - **自动创建或追加**：表不存在就按 Excel 的列建表，存在就追加；
   - **仅追加**：表不存在直接报错。
5. 点 **开始导入**。结果会说明是新建还是追加、写了多少行、耗时、以及哪些列被跳过。
   关闭结果前不要重复点导入，避免同一批数据被追加两次。

## 行为与边界

- 默认把第一行当表头，可选第 1–12 行。
- 表名/列名会清洗成字母、数字、`_`、`$` 和汉字；所有值都走参数绑定，`multipleStatements` 关闭。
- 推断类型：整数 `INT`/`BIGINT`、小数 `DOUBLE`、Excel 日期 `DATE`/`DATETIME`（按 Excel 序列号换算，不做时区偏移）、
  文本 `VARCHAR(n)`/`TEXT`/`MEDIUMTEXT`；带前导零的编号保留为文本。
- 已有表只追加列名能对上的列（大小写不敏感），其余列和值会被跳过并在结果里列出；不会删表或改表结构。
- 密码只随请求发送，不写入任何配置或凭据；导入在 DSH 主机上执行，所以 **MySQL 必须能被 DSH 主机访问**
  （`127.0.0.1` 指 DSH 主机本身，不是浏览器所在的电脑）。
- 限制：单个工作簿 32 MB、单次导入 20 万行、最多列出 40 个工作表。
- 接口只接受带 DSH 登录态的请求（`connection.requestRejection`），未认证的请求会被拒绝。

## 开发

本仓库没有构建步骤：`index.js` 是 ESM 的 Host 插件，`client.js` 按 DSH 浏览器模块格式手写，
`lib/` 是解析与 MySQL 写入逻辑，`cordis.patch.yml` 插入插件行。

本地联调可以直接按绝对路径安装（DSH 会把它做成 `link:`）：

> 安装插件：`D:\plugins\dsh-excel-mysql`

这样改完代码刷新页面即可；从 GitHub 安装的是打包副本，改完需要重新安装。

测试脚本（需要一台一次性 MySQL，见各文件头部说明）：

```bash
node tests/host-selftest.mjs   # 解析、类型推断、建表、追加、错误映射
node tests/client-test.mjs     # 客户端注册与 SSR 渲染
node tests/live-verify.mjs     # 运行中的 DSH 上的三条 HTTP 路由与客户端 bundle
```

## 关于我们

本插件由 **广州数开科技有限公司** 开发与维护。

广州数开科技有限公司是一家立足于广东省广州市的科技企业。自 2025 年成立以来，公司以数据中台为核心，结合大模型知识库技术与多元化的智慧场景应用，为各行业提供全面的数据化转型。我们也承接各种外包和大模型应用的开发。

## License

[MIT](LICENSE)
