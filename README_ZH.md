# AgentPulse Office MCP（零依赖本地 Office 文档 MCP 服务器）

[English README](./README.md) · [官方 MCP Registry (`v1.2.2`)](https://registry.modelcontextprotocol.io/v0/servers?search=agentpulse-office-mcp) · [Creem 公开店面](https://www.creem.io/stores/chat2office)

[![Indexed on TensorBlock MCP Index](https://mcp-index.tensorblock.co/v1/servers/github-lang-d-agentpulse-office-mcp-3fc7f124/badge.svg)](https://www.tensorblock.co/mcp/servers/github-lang-d-agentpulse-office-mcp-3fc7f124)

> **🎉 2027 新年首发直降（截至 1 月 6 日，免输码即享）：**全家桶终身买断现价 **`$14.90` 含税一口价**，叠加优惠码 **`NEWYEAR27`** 再享 **8 折 → `$11.92`**（单品 `$4.90` 起，限 25 名）。
> **内置每日免费额度（免登录、免 API Key）。** 需要不限页数/行数/表数/类型数与全部 4 套主题？**[全家桶终身买断 — $14.90（用码 `NEWYEAR27` 折后 `$11.92`）](https://www.creem.io/product/prod_7CgK5zqZ88SZP57m7xjuJk)**（无月付 · 支持国际卡 / Apple Pay / 支付宝 · 14 天退款 · 一码解锁 MCP + 六合一离线 HTML 套件 + 全部浏览器/VS Code 插件）。

**让 Claude Desktop、Cursor、Windsurf、Cline 与 VS Code Copilot 直接在本地生成原生可编辑的 PowerPoint (`.pptx`)、防丢前导零与长单号的多工作表 Excel (`.xlsx`)、带原生可编辑 OMML 数学公式的 Word (`.docx`)、OpenAPI/Swagger/Postman 接口文档、SQL DDL / Prisma / DBML 数据库字典与 Mermaid ER 图，以及 JSON Schema / TypeScript / Zod 字段规格书与 Mermaid `classDiagram` —— 无需 Python、无需 Docker、无需安装 Microsoft Office、无需 `npm install`。**

只需 **Node.js `>=18`**，全部 OOXML 文档在本地纯内存编译输出（总计约 180 KB），零文件上传。

## 7 个内置工具

| 工具名 | 输出产物 | 核心保证 |
| :--- | :--- | :--- |
| `markdown_to_pptx` | 原生 16:9 PowerPoint (`.pptx`) | 可编辑文本框、KPI 卡片、`<a:tbl>` 原生表格、深色代码块、演讲者备注与 4 套高管主题 |
| `data_to_xlsx` | 多工作表 Excel (`.xlsx`) | 强制保护前导零 SKU（如 `004819`）与 18 位单号（如 `123456789012345678`）不被科学计数法破坏 |
| `markdown_latex_to_docx` | Word (`.docx`) | `$LaTeX$` 公式转为 Word/WPS 原生可双击编辑的 OMML 公式（`<m:oMath>`），非模糊图片 |
| `openapi_to_office` | Word 接口文档 + 4 表 Excel 测试矩阵 + Markdown | 支持 OpenAPI 3.x（JSON/YAML）、Swagger 2.0、Postman v2.1 |
| `schema_to_office` | Word 数据库说明书 + 4 表 Excel 字典 + Markdown + Mermaid `erDiagram` | 支持 MySQL / PostgreSQL / SQLite DDL、Prisma `schema.prisma` 与 DBML |
| `types_to_office` | Word 字段规格书 + 4 表 Excel 矩阵 + Markdown + Mermaid `classDiagram` | 支持 JSON Schema（Draft-07/2020-12）、TypeScript 接口/枚举与 Zod schema |
| `activate_pro_license` | 额度查询 / 激活 Creem 永久密钥 | 一码解锁全端无限导出与全部 Pro 主题 |

## 一键安装包与快速接入

- **Claude Desktop 一键扩展包（`.mcpb`）**：[下载 `agentpulse-office-mcp-1.2.2.mcpb`](https://github.com/lang-d/agentpulse-office-mcp/releases/download/v1.2.2/agentpulse-office-mcp-1.2.2.mcpb)
- **源码压缩包**：[下载 `v1.2.2` Release](https://github.com/lang-d/agentpulse-office-mcp/releases/latest)

在 Claude Desktop / Cursor / Windsurf / VS Code 的 MCP 配置中加入：

```json
{
  "mcpServers": {
    "agentpulse-office": {
      "command": "node",
      "args": ["/你的绝对路径/agentpulse-office-mcp/index.js"],
      "env": {
        "AGENTPULSE_OUTPUT_DIR": "/你的输出目录"
      }
    }
  }
}
```

可选：在 `env` 中添加 `"AGENTPULSE_LICENSE_KEY": "你的Creem密钥"`，即可跨会话自动解锁 Pro 无限额度。

## 免费额度与永久买断定价

- **免费每日额度（免登录、免绑卡）**：
  - `openapi_to_office` Markdown、`schema_to_office` Markdown / Mermaid ER 与 `types_to_office` Markdown / Mermaid `classDiagram` **不限次数**
  - 每日原生 `.pptx`（2 份，≤8 页）、`.xlsx`（3 份，单表 ≤100 行）、`.docx`（2 份）、OpenAPI Office 套装（2 份，≤8 接口）、数据库字典套装（2 份，≤6 张表）、类型规格书套装（2 份，≤8 个类型）
- **全家桶终身买断（`$14.90` 一次买断，用码 `NEWYEAR27` 折后 `$11.92`；赠送 SpecSnap、SchemaSnap 与 TypeSnap）**：
  - 一枚 Creem 密钥同时解锁本 **7 工具 MCP 服务器**、[六合一离线单文件 HTML 套件 v1.2.1 + CLI](https://lang-d.github.io/agentpulse-suite/)、全部 7 个在线 Web 工具、Edge/Firefox 浏览器扩展及 VS Code 插件（支持国际卡/支付宝结账通道，取决于地区）→ **[前往购买全家桶（$14.90 永久买断）](https://www.creem.io/product/prod_7CgK5zqZ88SZP57m7xjuJk)**

## 配套工具矩阵

- **六合一离线单文件 HTML v1.2.1 + 零依赖 CLI**：https://lang-d.github.io/agentpulse-suite/
- **SlideSnap（PPTX）**：[Web](https://slidesnap.doushahelp.win/) · [Edge 商店](https://microsoftedge.microsoft.com/addons/detail/ebnaglgofhehjlhjbkelanbhbnkljkjp) · [VS Code](https://marketplace.visualstudio.com/items?itemName=agentpulsestudio.slidesnap-pptx)
- **TableSnap（安全 Excel）**：[Web](https://tablesnap.doushahelp.win/) · [Edge 商店](https://microsoftedge.microsoft.com/addons/detail/mgcbgaiglliaoaccajflippglcknllco) · [VS Code](https://marketplace.visualstudio.com/items?itemName=agentpulsestudio.tablesnap-xlsx)
- **Chat2Office（Word 原生公式）**：[Web](https://chat2office.doushahelp.win/) · [Edge 商店](https://microsoftedge.microsoft.com/addons/detail/ajikefgbneajdcgdaogkfiflieachjco) · [VS Code](https://marketplace.visualstudio.com/items?itemName=agentpulsestudio.chat2office-docx)
- **SpecSnap（API 文档）**：[Web](https://lang-d.github.io/specsnap/) · [Edge 商店](https://microsoftedge.microsoft.com/addons/detail/jfaclaalhbdfppnmmooedmpfmlkheifh) · [VS Code](https://marketplace.visualstudio.com/items?itemName=agentpulsestudio.specsnap-api)
- **SchemaSnap（数据库字典）**：[Web](https://lang-d.github.io/schemasnap/) · [Edge 商店](https://microsoftedge.microsoft.com/addons/detail/lhghldagbiokkcllepdnbmpihjdghldf) · [VS Code](https://marketplace.visualstudio.com/items?itemName=agentpulsestudio.schemasnap-db) · [Release `v1.0.0`](https://github.com/lang-d/schemasnap/releases/tag/v1.0.0)
- **TypeSnap（JSON Schema/TS/Zod 字段文档）**：[Web](https://lang-d.github.io/typesnap/) · [Edge 商店](https://microsoftedge.microsoft.com/addons/detail/gohlogpfblkbjkdegbpdldmpplngelck) · [Release `v1.0.0`](https://github.com/lang-d/typesnap/releases/tag/v1.0.0) · Firefox 商店审核中

## 隐私与许可说明

所有文档严格在本地 Node.js 内存中编译并仅写入您指定的本地目录，绝不上传任何业务数据、SQL 或接口文档。仅当您主动调用 `activate_pro_license`（或配置 `AGENTPULSE_LICENSE_KEY`）时，才会向 `api.creem.io/v1/client/licenses/activate` 发起一次无密钥授权校验。

Copyright © 2026 AgentPulse Studio (`lang-d`). 允许免费每日使用；未经许可禁止商业转售或重新分发。
