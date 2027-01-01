# AgentPulse Office MCP (`zero-dependency`)
[中文文档](./README_ZH.md) · [Official MCP Registry (`v1.2.1`)](https://registry.modelcontextprotocol.io/v0/servers?search=agentpulse-office-mcp) · [LobeHub MCP](https://lobehub.com/mcp/lang-d-agentpulse-office-mcp) · [Portable Suite on itch.io](https://lang-d.itch.io/agentpulse-portable-suite) · [Creem Storefront](https://www.creem.io/stores/chat2office)

[![Indexed on TensorBlock MCP Index](https://mcp-index.tensorblock.co/v1/servers/github-lang-d-agentpulse-office-mcp-3fc7f124/badge.svg)](https://www.tensorblock.co/mcp/servers/github-lang-d-agentpulse-office-mcp-3fc7f124)

> **🎉 New Year 2027 Price Drop (through Jan 6, no code needed):** All-Access Pro Bundle is now **`$14.90` one-time** (was `$24.90` · tax included · extra 20% off w/ `NEWYEAR27` → **`$11.92`**). Singles from **`$4.90`**.
> **Free daily tier included (no login, no API key).** Need unlimited slides, rows, tables, types & all 4 themes? **[All-Access Lifetime Pro Bundle — $14.90 one-time (`$11.92` w/ `NEWYEAR27`)](https://www.creem.io/product/prod_7CgK5zqZ88SZP57m7xjuJk)** (Cards · Apple Pay · Alipay · 14-day refund · unlocks MCP + 6-in-1 Offline HTML Suite + all browser/VS Code extensions) · [Portable Suite on itch.io](https://lang-d.itch.io/agentpulse-portable-suite) · [LobeHub MCP](https://lobehub.com/mcp/lang-d-agentpulse-office-mcp).


**Let Claude Desktop, Cursor, Windsurf, Cline, or VS Code Copilot generate native editable PowerPoint (`.pptx`), safe Excel (`.xlsx`), Word (`.docx`) with editable OMML math equations, OpenAPI/Swagger/Postman docs, SQL DDL / Prisma / DBML Data Dictionaries + Mermaid ER, and JSON Schema / TypeScript / Zod Field Specs + Mermaid `classDiagram` — 100% locally with ZERO Python, ZERO Docker, ZERO Office, and ZERO `npm install`.**

Unlike Python/COM Office MCP servers that require `pywin32`, `python-pptx`, `openpyxl`, `LibreOffice`, or Docker containers, `agentpulse-office-mcp` runs anywhere **Node.js `>=18`** is installed using pure JavaScript OOXML generators (~180 KB total).

## 7 Included Tools

| Tool | What It Generates | Key Guarantee |
| :--- | :--- | :--- |
| `markdown_to_pptx` | Editable 16:9 PowerPoint (`.pptx`) | Native KPI cards, `<a:tbl>` tables, dark code blocks, speaker notes & 4 themes |
| `data_to_xlsx` | Multi-sheet Excel (`.xlsx`) | Protects leading-zero SKUs (`004819`) & 18-digit IDs (`123456789012345678`) as text |
| `markdown_latex_to_docx` | Word (`.docx`) | Double-click editable OMML equations (`<m:oMath>`), never blurry PNG images |
| `openapi_to_office` | Word spec (`.docx`) + 4-sheet Excel QA (`.xlsx`) + `.md` | OpenAPI 3.x (JSON/YAML), Swagger 2.0 & Postman v2.1 |
| `schema_to_office` | Word Data Dictionary (`.docx`) + 4-sheet Excel (`.xlsx`) + `.md` + Mermaid `erDiagram` | MySQL, PostgreSQL, SQLite DDL, Prisma `schema.prisma` & DBML |
| `types_to_office` | Word Field Spec (`.docx`) + 4-sheet Excel (`.xlsx`) + `.md` + Mermaid `classDiagram` | JSON Schema (Draft-07/2020-12), TypeScript interfaces/enums & Zod schemas |
| `activate_pro_license` | Quota status / Creem key check | Unlocks unlimited daily exports, slides, rows, endpoints, tables, types & all themes |

## Official MCP Registry & One-Click `.mcpb` Bundle

- **Official MCP Registry**: **`io.github.lang-d/agentpulse-office-mcp` `v1.2.1` (`active`)** — [Verify live API](https://registry.modelcontextprotocol.io/v0/servers?search=agentpulse-office-mcp)
- **One-Click Claude Desktop Bundle (`.mcpb`)**: [Download `agentpulse-office-mcp-1.2.1.mcpb`](https://github.com/lang-d/agentpulse-office-mcp/releases/download/v1.2.1/agentpulse-office-mcp-1.2.1.mcpb)

## Quick Setup (Claude Desktop / Cursor / Windsurf / VS Code)

Clone this repo (or grab the [v1.2.1 release ZIP](https://github.com/lang-d/agentpulse-office-mcp/releases/latest)) and add:

```json
{
  "mcpServers": {
    "agentpulse-office": {
      "command": "node",
      "args": ["/absolute/path/to/agentpulse-office-mcp/index.js"],
      "env": {
        "AGENTPULSE_OUTPUT_DIR": "/path/to/output-folder"
      }
    }
  }
}
```

Optional: add `"AGENTPULSE_LICENSE_KEY": "YOUR-CREEM-KEY"` to `env` to unlock unlimited Pro exports automatically across sessions.

## Free Tier & Lifetime Pro Pricing

- **Free Daily Tier (no login, no key)**: unlimited `openapi_to_office` Markdown, `schema_to_office` Markdown & Mermaid ER, `types_to_office` Markdown & Mermaid `classDiagram` + daily native `.pptx` (2/day, max 8 slides), `.xlsx` (3/day, max 100 rows/sheet), `.docx` (2/day), OpenAPI Office packs (2/day, max 8 endpoints), Database Data Dictionaries (2/day, max 6 tables), and Type Spec packs (2/day, max 8 types).
- **All-Access Pro Lifetime Bundle (`$14.90` one-time, SpecSnap, SchemaSnap & TypeSnap included)**: one Creem license key unlocks unlimited exports across this **7-tool MCP server**, the [6-in-1 Portable Offline HTML Suite v1.2.0](https://lang-d.github.io/agentpulse-suite/), all 7 live web apps, Edge/Firefox extensions, and VS Code extensions → **[Get Pro Bundle ($14.90)](https://www.creem.io/product/prod_7CgK5zqZ88SZP57m7xjuJk)**.

## Glama & MCP Inspector

We maintain compatibility with [Glama MCP Servers](https://glama.ai/mcp/servers) (including `glama.json` and a root `Dockerfile`) so you can browse tool schemas and test the server using [MCP Inspector](https://glama.ai/mcp/inspector) once indexed.

## Companion Tools

- **Portable Single-File Offline HTML Suite + CLI**: https://lang-d.github.io/agentpulse-suite/
- **SlideSnap Web**: https://slidesnap.doushahelp.win/ · **Edge (Live)**: https://microsoftedge.microsoft.com/addons/detail/ebnaglgofhehjlhjbkelanbhbnkljkjp · **VS Code**: https://marketplace.visualstudio.com/items?itemName=agentpulsestudio.slidesnap-pptx
- **TableSnap Web**: https://tablesnap.doushahelp.win/ · **Edge (Live)**: https://microsoftedge.microsoft.com/addons/detail/mgcbgaiglliaoaccajflippglcknllco · **VS Code**: https://marketplace.visualstudio.com/items?itemName=agentpulsestudio.tablesnap-xlsx
- **Chat2Office Web**: https://chat2office.doushahelp.win/ · **Edge (Live)**: https://microsoftedge.microsoft.com/addons/detail/ajikefgbneajdcgdaogkfiflieachjco · **VS Code**: https://marketplace.visualstudio.com/items?itemName=agentpulsestudio.chat2office-docx
- **SpecSnap Web**: https://lang-d.github.io/specsnap/ · **Edge (Live)**: https://microsoftedge.microsoft.com/addons/detail/jfaclaalhbdfppnmmooedmpfmlkheifh · **VS Code (Live)**: https://marketplace.visualstudio.com/items?itemName=agentpulsestudio.specsnap-api
- **SchemaSnap Web**: https://lang-d.github.io/schemasnap/ · **Edge (Live)**: https://microsoftedge.microsoft.com/addons/detail/lhghldagbiokkcllepdnbmpihjdghldf · **VS Code (Live)**: https://marketplace.visualstudio.com/items?itemName=agentpulsestudio.schemasnap-db · Firefox AMO in review · **Release (v1.0.0 `.vsix` / `.zip`)**: https://github.com/lang-d/schemasnap/releases/tag/v1.0.0
- **TypeSnap Web**: https://lang-d.github.io/typesnap/ · **Edge (Live)**: https://microsoftedge.microsoft.com/addons/detail/gohlogpfblkbjkdegbpdldmpplngelck · **Release (v1.0.0 `.zip`)**: https://github.com/lang-d/typesnap/releases/tag/v1.0.0 · Firefox AMO in review (JSON Schema / TypeScript / Zod → Word/Excel/Mermaid `classDiagram`)

## License & Privacy

Documents are compiled strictly locally inside Node.js memory and written only to the path you specify. Zero external uploads. The only outbound network request happens if you explicitly pass a license key to `activate_pro_license` (or set `AGENTPULSE_LICENSE_KEY`), which performs a one-time keyless activation check against `api.creem.io/v1/client/licenses/activate`.

Copyright © 2026 AgentPulse Studio (`lang-d`). Free daily use permitted; commercial redistribution without permission prohibited.
