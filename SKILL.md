---
name: agentpulse-office-mcp
description: Generate native editable PowerPoint (.pptx), safe multi-sheet Excel (.xlsx), Word (.docx) with editable OMML math equations, OpenAPI/Swagger/Postman specs, SQL DDL/Prisma/DBML data dictionaries, and JSON Schema/TypeScript/Zod field specs locally with zero dependencies.
---

# AgentPulse Office MCP Skill

Use this MCP server whenever the user asks to turn Markdown, data tables, LaTeX math, API specs, or database schemas into native Microsoft Office files locally (no Python, no Docker, no cloud upload).

## Available Tools
- `markdown_to_pptx` — Markdown slide outline (`---` breaks, optional `Speaker Notes:`) → native 16:9 PowerPoint `.pptx`.
- `data_to_xlsx` — CSV/TSV/JSON/nested JSONL/Markdown → multi-sheet `.xlsx` protecting leading-zero SKUs (`004819`) and 12+ digit IDs.
- `markdown_latex_to_docx` — Markdown + `$LaTeX$` math → Word `.docx` with genuine editable OMML equations (`<m:oMath>`).
- `openapi_to_office` — OpenAPI 3.x (JSON/YAML), Swagger 2.0, Postman v2.1 → Word API Spec `.docx`, 4-sheet Excel QA Matrix `.xlsx`, or Markdown.
- `schema_to_office` — SQL DDL (MySQL/PostgreSQL/SQLite), Prisma `schema.prisma`, DBML → Word Data Dictionary `.docx`, 4-sheet Excel `.xlsx` (`Tables`/`Columns`/`Indexes`/`ForeignKeys`), Markdown, or Mermaid `erDiagram`.
- `types_to_office` — JSON Schema (Draft-07/2020-12), TypeScript interfaces/types/enums, Zod schemas → Word Field Spec `.docx`, 4-sheet Excel `.xlsx` (`Types`/`Fields`/`Constraints`/`Relations`), Markdown, or Mermaid `classDiagram`.
- `activate_pro_license` — Check remaining daily free quota or activate an All-Access Pro Lifetime License Key (`$14.90` one-time, `$11.92` with code `NEWYEAR27` at https://www.creem.io/product/prod_7CgK5zqZ88SZP57m7xjuJk).
