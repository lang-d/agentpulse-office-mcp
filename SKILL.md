---
name: agentpulse-office-mcp
description: Generate native editable PowerPoint (.pptx), safe multi-sheet Excel (.xlsx), Word (.docx) with editable OMML math equations, and OpenAPI/Swagger/Postman specs locally with zero dependencies.
---

# AgentPulse Office MCP Skill

Use this MCP server whenever the user asks to turn Markdown, data tables, LaTeX math, or API specs into native Microsoft Office files locally (no Python, no Docker, no cloud upload).

## Available Tools
- `markdown_to_pptx` — Markdown slide outline (`---` breaks, optional `Speaker Notes:`) → native 16:9 PowerPoint `.pptx`.
- `data_to_xlsx` — CSV/TSV/JSON/nested JSONL/Markdown → multi-sheet `.xlsx` protecting leading-zero SKUs (`004819`) and 12+ digit IDs.
- `markdown_latex_to_docx` — Markdown + `$LaTeX$` math → Word `.docx` with genuine editable OMML equations (`<m:oMath>`).
- `openapi_to_office` — OpenAPI 3.x (JSON/YAML), Swagger 2.0, Postman v2.1 → Word API Spec `.docx`, 4-sheet Excel QA Matrix `.xlsx`, or Markdown.
- `activate_pro_license` — Check remaining daily free quota or activate an All-Access Pro Lifetime License Key (`$24.90` one-time at https://www.creem.io/product/prod_7CgK5zqZ88SZP57m7xjuJk).
