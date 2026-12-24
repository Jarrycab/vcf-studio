# VCF Studio

一个支持 **vCard (`.vcf`) 导入解析、重复号码归一化查重/合并、在线字段编辑与按文件类型导出** 的工具，提供 **浏览器离线模式（GitHub Pages）** 与 **Node.js / Express 后端 API 模式** 双轨自动切换。

## ✨ 核心特性

- **双模式自动切换**
  - **前端离线模式（GitHub Pages）**：无需服务器即可直接在浏览器中解析 `.vcf`、查重合并、编辑联系人并导出大部分格式。
  - **后端 API 模式（本地 / 自托管）**：连接 Express 后端后，解锁完整流式导出能力（包括分批/逐条/头像 `ZIP` 与 `XLSX` 工作簿）。
  - 页面启动时会自动检测后端（`/api/health`）；在 `github.io` 域名下未填自定义 API 基址时，直接进入离线模式，避免控制台 `404` / `405` 报错。
- **vCard 清洗与解析**
  - 支持 `vCard 2.1 / 3.0 / 4.0` 折叠行展开（`unfold`）与 `Quoted-Printable` 解码。
  - 可选剥离内嵌 `PHOTO` 头像、清理 `X-` 扩展字段。
  - 缺少 `FN` 时自动由 `N`、电话或邮箱补齐。
- **查重与在线整理**
  - 号码归一化（去非数字字符、去除中国区号 `86` 前缀）后自动标记重复号码。
  - 支持关键词搜索、仅看重复号码、一键合并重复号码、条目上移/下移、新增/删除与全字段在线编辑。
- **按文件类型导出（支持自定义文件名）**
  - **VCF**：vCard 3.0 / 4.0 / 2.1（`.vcf`）
  - **ZIP**（需后端）：分批 VCF 压缩包、逐条独立 VCF 压缩包、头像图片提取包（`.zip`）
  - **表格**：Excel 工作簿（`.xlsx`，需后端）、完整联系人 / 电话提取 / 邮箱提取（`.csv`）、`.tsv`
  - **结构化数据**：`.json`、`.yaml`、`.xml`
  - **文档 / 日历 / 目录**：`.html`、`.md`、`.ics`（生日提醒）、`.ldif`、`.tex`、`.sql`
  - **纯文本提取**：去重电话 / 邮箱 / 网址 / 摘要（`.txt`）

## 📁 仓库结构

```text
vcf-studio/
├── .github/
│   └── workflows/
│       └── pages.yml          # GitHub Actions 自动发布 Pages
├── docs/
│   └── index.html             # GitHub Pages / Express 默认静态入口
├── public/
│   └── index.html             # 兼容副本
├── server.js                  # Express 后端服务（含 CORS 与 /api/health）
├── package.json
├── .gitignore
└── README.md
