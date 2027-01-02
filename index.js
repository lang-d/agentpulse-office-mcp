#!/usr/bin/env node
/**
 * AgentPulse Office MCP — Zero-Dependency Local stdio MCP Server (Node >= 18)
 *
 * Generates native editable Microsoft Office documents 100% locally with ZERO
 * Python, Docker, LibreOffice, Microsoft Office, or npm dependencies:
 *   1. markdown_to_pptx       -> Editable 16:9 PowerPoint (.pptx)
 *   2. data_to_xlsx           -> Safe multi-sheet Excel (.xlsx) preserving leading zeros & 18-digit IDs
 *   3. markdown_latex_to_docx -> Word (.docx) with double-click editable OMML equations
 *   4. openapi_to_office      -> OpenAPI/Swagger/Postman -> Word (.docx) + 4-sheet Excel (.xlsx) + Markdown
 *   5. schema_to_office       -> SQL DDL/Prisma/DBML -> Word Data Dictionary (.docx) + 4-sheet Excel (.xlsx) + Mermaid ER
 *   6. types_to_office        -> JSON Schema/TypeScript/Zod -> Word Spec (.docx) + 4-sheet Excel (.xlsx) + Mermaid classDiagram
 *   7. activate_pro_license   -> One-time keyless Creem license activation ($14.90 one-time ($11.92 with code NEWYEAR27) All-Access Bundle)
 *
 * Optional env vars:
 *   AGENTPULSE_LICENSE_KEY  - Creem All-Access Pro license key (unlocks unlimited daily exports & Pro themes)
 *   AGENTPULSE_OUTPUT_DIR   - Default directory when output_path is relative or omitted
 */
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import readline from "node:readline";
import { parseMarkdownToDeck } from "./lib/slideParser.js";
import { buildPptxBytes } from "./lib/pptxBuilder.js";
import { fileToSheets } from "./lib/dataImporters.js";
import { buildXlsxBytes } from "./lib/xlsxBuilder.js";
import { parseMarkdownToBlocks } from "./lib/parsers.js";
import { buildDocxBytes } from "./lib/docxBuilder.js";
import { parseApiSpec, specToSheets, specToMarkdown, specToDocxConversation } from "./lib/apiSpecParser.js";
import { parseSchema, schemaToSheets, schemaToMarkdown, schemaToDocxConversation, schemaToMermaidEr } from "./lib/schemaParser.js";
import { parseTypes, typesToSheets, typesToMarkdown, typesToDocxConversation, typesToMermaidClass } from "./lib/typeParser.js";

const SERVER_NAME = "agentpulse-office-mcp";
const SERVER_VERSION = "1.2.2";
const BUNDLE_URL = "https://www.creem.io/product/prod_7CgK5zqZ88SZP57m7xjuJk";
const ACTIVATE_URL = "https://api.creem.io/v1/client/licenses/activate";
const STATE_PATH = path.join(os.homedir(), ".agentpulse-mcp-state.json");

const FREE_DAILY_LIMITS = { pptx: 2, xlsx: 3, docx: 2, spec: 2, schema: 2, types: 2 };
const FREE_CAPS = { slidesMax: 8, rowsMax: 100, endpointsMax: 8, tablesMax: 6, typesMax: 8 };

function todayKey() {
  return new Date().toISOString().slice(0, 10);
}

function loadState() {
  const fresh = { isPro: false, licenseKey: "", date: todayKey(), used: { pptx: 0, xlsx: 0, docx: 0, spec: 0, schema: 0, types: 0 } };
  try {
    if (!fs.existsSync(STATE_PATH)) return fresh;
    const raw = JSON.parse(fs.readFileSync(STATE_PATH, "utf8"));
    if (raw.date !== todayKey()) {
      raw.date = todayKey();
      raw.used = { pptx: 0, xlsx: 0, docx: 0, spec: 0, schema: 0, types: 0 };
    }
    return { ...fresh, ...raw, used: { ...fresh.used, ...(raw.used || {}) } };
  } catch {
    return fresh;
  }
}

function saveState(st) {
  try {
    fs.writeFileSync(STATE_PATH, JSON.stringify(st, null, 2), "utf8");
  } catch {
    // Non-fatal in read-only containers
  }
}

let state = loadState();
let envChecked = false;

async function verifyLicenseKey(key) {
  const cleanKey = String(key || "").trim();
  if (cleanKey.length < 8) {
    return { ok: false, error: "Please provide a valid license key (at least 8 characters)." };
  }
  try {
    const res = await fetch(ACTIVATE_URL, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ key: cleanKey, instance_name: "AgentPulse Office MCP" }),
    });
    const data = await res.json().catch(() => ({}));
    if (res.ok && (data.status === "active" || data.activated === true || data.id)) {
      state.isPro = true;
      state.licenseKey = cleanKey;
      saveState(state);
      return { ok: true, status: "active", licensePrefix: cleanKey.slice(0, 8) + "..." };
    }
    const msg = Array.isArray(data.message)
      ? data.message.join("; ")
      : (data.message || data.error || `Invalid license key (HTTP ${res.status})`);
    return { ok: false, error: msg };
  } catch (err) {
    return { ok: false, error: `Network error verifying license: ${err.message}` };
  }
}

async function ensureEnvLicense() {
  if (envChecked) return;
  envChecked = true;
  const envKey = String(process.env.AGENTPULSE_LICENSE_KEY || "").trim();
  if (envKey && !state.isPro) {
    await verifyLicenseKey(envKey);
  }
}

function checkQuota(tool) {
  if (state.isPro) return { allowed: true, remaining: Infinity };
  if (state.date !== todayKey()) {
    state.date = todayKey();
    state.used = { pptx: 0, xlsx: 0, docx: 0, spec: 0, schema: 0, types: 0 };
  }
  const remaining = Math.max(0, FREE_DAILY_LIMITS[tool] - Number(state.used[tool] || 0));
  return { allowed: remaining > 0, remaining };
}

function recordUsage(tool) {
  if (state.isPro) return;
  if (state.date !== todayKey()) {
    state.date = todayKey();
    state.used = { pptx: 0, xlsx: 0, docx: 0, spec: 0, schema: 0, types: 0 };
  }
  state.used[tool] = Number(state.used[tool] || 0) + 1;
  saveState(state);
}

function freeMeta(tool, truncated, capDetail) {
  if (state.isPro) return {};
  const rem = checkQuota(tool).remaining;
  const meta = { remainingFreeToday: rem };
  if (truncated) {
    meta.upgradeNotice = `Output truncated to free-tier limit (${capDetail}). Unlock unlimited exports, full length, and all themes with a one-time Lifetime Pro key ($14.90 one-time ($11.92 with code NEWYEAR27)): ${BUNDLE_URL}`;
  } else if (rem === 0) {
    meta.upgradeNotice = `Daily free quota for this tool is now 0 remaining today. Unlock unlimited lifetime exports ($14.90 one-time ($11.92 with code NEWYEAR27)): ${BUNDLE_URL}`;
  }
  return meta;
}

function resolveOutputPath(requested, fallbackName) {
  const baseDir = process.env.AGENTPULSE_OUTPUT_DIR
    ? path.resolve(process.env.AGENTPULSE_OUTPUT_DIR)
    : process.cwd();
  const target = requested ? (path.isAbsolute(requested) ? requested : path.join(baseDir, requested)) : path.join(baseDir, fallbackName);
  fs.mkdirSync(path.dirname(target), { recursive: true });
  return target;
}

function safeName(raw, fallback) {
  return String(raw || fallback).replace(/[\\/:*?"<>|]+/g, "_").replace(/\s+/g, "_").slice(0, 64) || fallback;
}

const TOOLS = [
  {
    name: "markdown_to_pptx",
    description: "Convert a Markdown presentation outline (use --- between slides) into a native editable 16:9 PowerPoint (.pptx) with KPI cards, native tables, code blocks, and speaker notes. Free tier: 2 decks/day (max 8 slides, navy theme). Pro unlocks unlimited decks/slides and all 4 themes.",
    inputSchema: {
      type: "object",
      required: ["markdown"],
      properties: {
        markdown: { type: "string", description: "Slide outline in Markdown (separate slides with ---; optional 'Speaker Notes: ...')." },
        title: { type: "string", description: "Optional deck title used for metadata and default filename." },
        theme: { type: "string", enum: ["navy", "slate", "editorial", "emerald"], description: "Slide color theme (navy is free; slate/editorial/emerald require Pro)." },
        include_notes: { type: "boolean", description: "Include PowerPoint speaker notes (default true)." },
        output_path: { type: "string", description: "Optional output .pptx file path." },
        return_base64: { type: "boolean", description: "Set true to include base64 bytes in response instead of only writing to disk." },
      },
      additionalProperties: false,
    },
  },
  {
    name: "data_to_xlsx",
    description: "Convert CSV, TSV, JSON, nested JSONL, or Markdown tables into a clean multi-sheet Excel (.xlsx) workbook while preserving leading-zero SKUs (e.g. 004819) and 12+ digit order IDs as strict text strings. Free tier: 3 .xlsx exports/day (max 100 rows/sheet).",
    inputSchema: {
      type: "object",
      required: ["data"],
      properties: {
        data: { type: "string", description: "Raw CSV, TSV, JSON, JSONL, or Markdown table content." },
        format_hint: { type: "string", enum: ["csv", "tsv", "json", "jsonl", "md"], description: "Input format hint (default csv)." },
        preserve_leading_zeros: { type: "boolean", description: "Protect leading-zero SKUs and 12+ digit numeric IDs as exact text (default true)." },
        parse_numbers: { type: "boolean", description: "Convert standard numbers, currency, and percentages to typed Excel numbers (default true)." },
        freeze_header: { type: "boolean", description: "Freeze header row in every sheet (default true)." },
        output_path: { type: "string", description: "Optional output .xlsx file path." },
        return_base64: { type: "boolean", description: "Set true to include base64 bytes in response." },
      },
      additionalProperties: false,
    },
  },
  {
    name: "markdown_latex_to_docx",
    description: "Convert Markdown containing inline ($...$) or display ($$...$$) LaTeX math equations, tables, and code blocks into a native Word (.docx) document with genuine double-click editable OMML equations (<m:oMath>). Free tier: 2 exports/day (academic template).",
    inputSchema: {
      type: "object",
      required: ["markdown"],
      properties: {
        markdown: { type: "string", description: "Markdown content with optional LaTeX math equations, tables, and fenced code blocks." },
        title: { type: "string", description: "Optional document title." },
        template: { type: "string", enum: ["academic", "executive", "compact"], description: "Word styling template (academic is free; executive/compact require Pro)." },
        output_path: { type: "string", description: "Optional output .docx file path." },
        return_base64: { type: "boolean", description: "Set true to include base64 bytes in response." },
      },
      additionalProperties: false,
    },
  },
  {
    name: "openapi_to_office",
    description: "Convert an OpenAPI 3.x (JSON/YAML), Swagger 2.0, or Postman Collection v2.1 spec into a client-ready Word API specification (.docx), a 4-sheet Excel QA matrix (.xlsx: Endpoints, Parameters, Responses, Schemas), and/or Markdown (unlimited free). Free tier: 2 Office exports/day (max 8 endpoints).",
    inputSchema: {
      type: "object",
      required: ["spec"],
      properties: {
        spec: { type: "string", description: "OpenAPI 3.x JSON/YAML, Swagger 2.0 JSON/YAML, or Postman Collection v2.1 JSON." },
        format: { type: "string", enum: ["both", "docx", "xlsx", "markdown"], description: "Output format (default both = .docx + .xlsx)." },
        output_prefix: { type: "string", description: "Optional path prefix without extension (produces <prefix>.docx / <prefix>.xlsx)." },
        return_base64: { type: "boolean", description: "Set true to include base64 bytes for generated binary files." },
      },
      additionalProperties: false,
    },
  },
  {
    name: "schema_to_office",
    description: "Convert SQL DDL (MySQL, PostgreSQL, SQLite), Prisma schema.prisma, or DBML into a client-ready Word Data Dictionary (.docx), a 4-sheet Excel Data Dictionary (.xlsx: Tables, Columns, Indexes, ForeignKeys), Markdown, or Mermaid erDiagram (Markdown/Mermaid unlimited free). Free tier: 2 Office exports/day (max 6 tables).",
    inputSchema: {
      type: "object",
      required: ["schema"],
      properties: {
        schema: { type: "string", description: "SQL DDL (CREATE TABLE...), Prisma schema.prisma, or DBML Table definitions." },
        format: { type: "string", enum: ["both", "docx", "xlsx", "markdown", "mermaid"], description: "Output format (default both = .docx + .xlsx)." },
        output_prefix: { type: "string", description: "Optional path prefix without extension (produces <prefix>.docx / <prefix>.xlsx)." },
        return_base64: { type: "boolean", description: "Set true to include base64 bytes for generated binary files." },
      },
      additionalProperties: false,
    },
  },
  {
    name: "types_to_office",
    description: "Convert JSON Schema (Draft-07/2020-12), TypeScript interfaces/types/enums, or Zod schemas into a client-ready Word Field Spec (.docx), a 4-sheet Excel Field Matrix (.xlsx: Types, Fields, Constraints, Relations), Markdown, or Mermaid classDiagram (Markdown/Mermaid unlimited free). Free tier: 2 Office exports/day (max 8 types).",
    inputSchema: {
      type: "object",
      required: ["source"],
      properties: {
        source: { type: "string", description: "JSON Schema JSON, TypeScript interface/type/enum source, or Zod z.object/z.enum source." },
        format: { type: "string", enum: ["both", "docx", "xlsx", "markdown", "mermaid"], description: "Output format (default both = .docx + .xlsx)." },
        output_prefix: { type: "string", description: "Optional path prefix without extension (produces <prefix>.docx / <prefix>.xlsx)." },
        return_base64: { type: "boolean", description: "Set true to include base64 bytes for generated binary files." },
      },
      additionalProperties: false,
    },
  },
  {
    name: "activate_pro_license",
    description: "Activate or inspect an AgentPulse All-Access Pro Lifetime License Key ($14.90 one-time ($11.92 with code NEWYEAR27) at Creem) to unlock unlimited daily exports, slides, rows, endpoints, and all themes.",
    inputSchema: {
      type: "object",
      properties: {
        license_key: { type: "string", description: "Optional Creem license key to activate. Omit to check current license status and daily free quota." },
      },
      additionalProperties: false,
    },
  },
];

function okText(payload) {
  return { content: [{ type: "text", text: typeof payload === "string" ? payload : JSON.stringify(payload, null, 2) }] };
}

function errText(msg) {
  return { isError: true, content: [{ type: "text", text: String(msg) }] };
}

async function handleToolCall(name, args = {}) {
  await ensureEnvLicense();

  if (name === "activate_pro_license") {
    if (args.license_key) {
      const res = await verifyLicenseKey(args.license_key);
      if (!res.ok) return errText(`${res.error}\nGet a lifetime key ($14.90 one-time ($11.92 with code NEWYEAR27)): ${BUNDLE_URL}`);
      return okText({ ok: true, isPro: true, message: "AgentPulse Pro activated! Unlimited exports and all themes unlocked.", ...res });
    }
    return okText({
      isPro: state.isPro,
      dailyFreeRemaining: state.isPro ? "unlimited" : Object.fromEntries(Object.keys(FREE_DAILY_LIMITS).map((k) => [k, checkQuota(k).remaining])),
      upgradeUrl: BUNDLE_URL,
    });
  }

  if (name === "markdown_to_pptx") {
    const q = checkQuota("pptx");
    if (!q.allowed) return errText(`Daily free limit (${FREE_DAILY_LIMITS.pptx} .pptx decks/day) reached. Upgrade once ($14.90 one-time ($11.92 with code NEWYEAR27)) at ${BUNDLE_URL}`);
    const deck = parseMarkdownToDeck(String(args.markdown || ""), { deckTitle: args.title || "" });
    const themeId = state.isPro ? (args.theme || "navy") : "navy";
    const truncated = !state.isPro && deck.slides.length > FREE_CAPS.slidesMax;
    const outDeck = truncated ? { ...deck, slides: deck.slides.slice(0, FREE_CAPS.slidesMax) } : deck;
    const bytes = buildPptxBytes(outDeck, { themeId, includeNotes: args.include_notes !== false });
    const filePath = resolveOutputPath(args.output_path, `${safeName(outDeck.title, "slidesnap_deck")}.pptx`);
    fs.writeFileSync(filePath, bytes);
    recordUsage("pptx");
    const result = { ok: true, outputPath: filePath, bytes: bytes.length, slides: outDeck.slides.length, theme: themeId, truncatedToFreeCap: truncated, ...freeMeta("pptx", truncated, `max ${FREE_CAPS.slidesMax} slides, navy theme`) };
    if (args.return_base64) result.base64 = Buffer.from(bytes).toString("base64");
    return okText(result);
  }

  if (name === "data_to_xlsx") {
    const q = checkQuota("xlsx");
    if (!q.allowed) return errText(`Daily free limit (${FREE_DAILY_LIMITS.xlsx} .xlsx exports/day) reached. Upgrade once ($14.90 one-time ($11.92 with code NEWYEAR27)) at ${BUNDLE_URL}`);
    const ext = args.format_hint || "csv";
    const sheets = fileToSheets(String(args.data || ""), `input.${ext}`);
    let truncated = false;
    const outSheets = state.isPro ? sheets : sheets.map((sh) => {
      if (sh.rows.length > FREE_CAPS.rowsMax + 1) {
        truncated = true;
        return { ...sh, rows: sh.rows.slice(0, FREE_CAPS.rowsMax + 1) };
      }
      return sh;
    });
    const bytes = buildXlsxBytes(outSheets, {
      preserveLeadingZeros: args.preserve_leading_zeros !== false,
      parseNumbers: args.parse_numbers !== false,
      freezeHeader: args.freeze_header !== false,
    });
    const filePath = resolveOutputPath(args.output_path, "tablesnap_safe_export.xlsx");
    fs.writeFileSync(filePath, bytes);
    recordUsage("xlsx");
    const result = {
      ok: true,
      outputPath: filePath,
      bytes: bytes.length,
      sheets: outSheets.map((s) => ({ name: s.name, rows: Math.max(0, s.rows.length - 1) })),
      truncatedToFreeCap: truncated,
      ...freeMeta("xlsx", truncated, `max ${FREE_CAPS.rowsMax} rows/sheet`),
    };
    if (args.return_base64) result.base64 = Buffer.from(bytes).toString("base64");
    return okText(result);
  }

  if (name === "markdown_latex_to_docx") {
    const q = checkQuota("docx");
    if (!q.allowed) return errText(`Daily free limit (${FREE_DAILY_LIMITS.docx} .docx exports/day) reached. Upgrade once ($14.90 one-time ($11.92 with code NEWYEAR27)) at ${BUNDLE_URL}`);
    const blocks = parseMarkdownToBlocks(String(args.markdown || ""));
    const title = args.title || blocks.find((b) => b.type === "heading")?.text || "Chat2Office_Document";
    const conv = { title, platform: SERVER_NAME, blocks, messages: [{ id: "m1", role: "assistant", blocks }] };
    const template = state.isPro ? (args.template || "academic") : "academic";
    const bytes = buildDocxBytes(conv, { template, includePrompts: false });
    const filePath = resolveOutputPath(args.output_path, `${safeName(title, "chat2office_doc")}.docx`);
    fs.writeFileSync(filePath, bytes);
    recordUsage("docx");
    const result = { ok: true, outputPath: filePath, bytes: bytes.length, template, ommlEnabled: true, ...freeMeta("docx", false, "academic template") };
    if (args.return_base64) result.base64 = Buffer.from(bytes).toString("base64");
    return okText(result);
  }

  if (name === "openapi_to_office") {
    const spec = parseApiSpec(String(args.spec || ""));
    const fmt = args.format || "both";
    if (fmt === "markdown") {
      return okText(specToMarkdown(spec));
    }
    const q = checkQuota("spec");
    if (!q.allowed) return errText(`Daily free limit (${FREE_DAILY_LIMITS.spec} SpecSnap exports/day) reached. Upgrade once ($14.90 one-time ($11.92 with code NEWYEAR27)) at ${BUNDLE_URL}`);
    const cap = state.isPro ? Infinity : FREE_CAPS.endpointsMax;
    const prefix = resolveOutputPath(args.output_prefix, `${safeName(spec.title, "api_spec")}`);
    const out = { ok: true, format: spec.format, title: spec.title, totalEndpoints: spec.endpoints.length, truncatedToFreeCap: !state.isPro && spec.endpoints.length > FREE_CAPS.endpointsMax, files: {} };
    if (fmt === "both" || fmt === "docx") {
      const conv = specToDocxConversation(spec, parseMarkdownToBlocks, { maxEndpoints: cap });
      const docxBytes = buildDocxBytes(conv, { template: "executive", includePrompts: false });
      const docxPath = `${prefix}.docx`;
      fs.writeFileSync(docxPath, docxBytes);
      out.files.docx = { path: docxPath, bytes: docxBytes.length, ...(args.return_base64 ? { base64: Buffer.from(docxBytes).toString("base64") } : {}) };
    }
    if (fmt === "both" || fmt === "xlsx") {
      const sheets = specToSheets(spec, { maxEndpoints: cap });
      const xlsxBytes = buildXlsxBytes(sheets, { preserveLeadingZeros: true, parseNumbers: true, freezeHeader: true });
      const xlsxPath = `${prefix}.xlsx`;
      fs.writeFileSync(xlsxPath, xlsxBytes);
      out.files.xlsx = { path: xlsxPath, bytes: xlsxBytes.length, sheets: sheets.map((s) => s.name), ...(args.return_base64 ? { base64: Buffer.from(xlsxBytes).toString("base64") } : {}) };
    }
    recordUsage("spec");
    Object.assign(out, freeMeta("spec", out.truncatedToFreeCap, `max ${FREE_CAPS.endpointsMax} endpoints`));
    return okText(out);
  }

  if (name === "schema_to_office") {
    const schema = parseSchema(String(args.schema || ""));
    const fmt = args.format || "both";
    if (fmt === "markdown") return okText(schemaToMarkdown(schema));
    if (fmt === "mermaid") return okText(schemaToMermaidEr(schema));
    const q = checkQuota("schema");
    if (!q.allowed) return errText(`Daily free limit (${FREE_DAILY_LIMITS.schema} SchemaSnap exports/day) reached. Upgrade once ($14.90 one-time ($11.92 with code NEWYEAR27)) at ${BUNDLE_URL}`);
    const cap = state.isPro ? Infinity : FREE_CAPS.tablesMax;
    const prefix = resolveOutputPath(args.output_prefix, `${safeName(schema.title, "data_dictionary")}`);
    const out = {
      ok: true,
      format: schema.format,
      title: schema.title,
      totalTables: schema.tables.length,
      totalForeignKeys: schema.foreignKeys.length,
      truncatedToFreeCap: !state.isPro && schema.tables.length > FREE_CAPS.tablesMax,
      mermaidEr: schemaToMermaidEr(schema, { maxTables: cap }),
      files: {},
    };
    if (fmt === "both" || fmt === "docx") {
      const conv = schemaToDocxConversation(schema, parseMarkdownToBlocks, { maxTables: cap });
      const docxBytes = buildDocxBytes(conv, { template: "academic", includePrompts: false });
      const docxPath = `${prefix}.docx`;
      fs.writeFileSync(docxPath, docxBytes);
      out.files.docx = { path: docxPath, bytes: docxBytes.length, ...(args.return_base64 ? { base64: Buffer.from(docxBytes).toString("base64") } : {}) };
    }
    if (fmt === "both" || fmt === "xlsx") {
      const sheets = schemaToSheets(schema, { maxTables: cap });
      const xlsxBytes = buildXlsxBytes(sheets, { preserveLeadingZeros: true, parseNumbers: true, freezeHeader: true });
      const xlsxPath = `${prefix}.xlsx`;
      fs.writeFileSync(xlsxPath, xlsxBytes);
      out.files.xlsx = { path: xlsxPath, bytes: xlsxBytes.length, sheets: sheets.map((s) => s.name), ...(args.return_base64 ? { base64: Buffer.from(xlsxBytes).toString("base64") } : {}) };
    }
    recordUsage("schema");
    Object.assign(out, freeMeta("schema", out.truncatedToFreeCap, `max ${FREE_CAPS.tablesMax} tables`));
    return okText(out);
  }

  if (name === "types_to_office") {
    const spec = parseTypes(String(args.source || ""));
    const fmt = args.format || "both";
    if (fmt === "markdown") return okText(typesToMarkdown(spec));
    if (fmt === "mermaid") return okText(typesToMermaidClass(spec));
    const q = checkQuota("types");
    if (!q.allowed) return errText(`Daily free limit (${FREE_DAILY_LIMITS.types} TypeSnap exports/day) reached. Upgrade once ($14.90 one-time ($11.92 with code NEWYEAR27)) at ${BUNDLE_URL}`);
    const cap = state.isPro ? Infinity : FREE_CAPS.typesMax;
    const prefix = resolveOutputPath(args.output_prefix, `${safeName(spec.title, "types_spec")}`);
    const out = {
      ok: true,
      format: spec.format,
      title: spec.title,
      totalTypes: spec.types.length,
      totalRelations: spec.relations.length,
      truncatedToFreeCap: !state.isPro && spec.types.length > FREE_CAPS.typesMax,
      mermaidClass: typesToMermaidClass(spec, { maxTypes: cap }),
      files: {},
    };
    if (fmt === "both" || fmt === "docx") {
      const conv = typesToDocxConversation(spec, parseMarkdownToBlocks, { maxTypes: cap });
      const docxBytes = buildDocxBytes(conv, { template: "academic", includePrompts: false });
      const docxPath = `${prefix}.docx`;
      fs.writeFileSync(docxPath, docxBytes);
      out.files.docx = { path: docxPath, bytes: docxBytes.length, ...(args.return_base64 ? { base64: Buffer.from(docxBytes).toString("base64") } : {}) };
    }
    if (fmt === "both" || fmt === "xlsx") {
      const sheets = typesToSheets(spec, { maxTypes: cap });
      const xlsxBytes = buildXlsxBytes(sheets, { preserveLeadingZeros: true, parseNumbers: true, freezeHeader: true });
      const xlsxPath = `${prefix}.xlsx`;
      fs.writeFileSync(xlsxPath, xlsxBytes);
      out.files.xlsx = { path: xlsxPath, bytes: xlsxBytes.length, sheets: sheets.map((s) => s.name), ...(args.return_base64 ? { base64: Buffer.from(xlsxBytes).toString("base64") } : {}) };
    }
    recordUsage("types");
    Object.assign(out, freeMeta("types", out.truncatedToFreeCap, `max ${FREE_CAPS.typesMax} types`));
    return okText(out);
  }

  return errText(`Unknown tool: ${name}`);
}

function send(msg) {
  process.stdout.write(JSON.stringify(msg) + "\n");
}

const rl = readline.createInterface({ input: process.stdin, crlfDelay: Infinity });
rl.on("line", async (line) => {
  const trimmed = line.trim();
  if (!trimmed) return;
  let req;
  try {
    req = JSON.parse(trimmed);
  } catch {
    send({ jsonrpc: "2.0", id: null, error: { code: -32700, message: "Parse error" } });
    return;
  }

  const { id, method, params } = req;
  if (method === "notifications/initialized" || method === "notifications/cancelled") return;

  try {
    if (method === "initialize") {
      send({
        jsonrpc: "2.0",
        id,
        result: {
          protocolVersion: "2024-11-05",
          capabilities: { tools: {} },
          serverInfo: { name: SERVER_NAME, version: SERVER_VERSION },
        },
      });
      return;
    }
    if (method === "ping") {
      send({ jsonrpc: "2.0", id, result: {} });
      return;
    }
    if (method === "tools/list") {
      send({ jsonrpc: "2.0", id, result: { tools: TOOLS } });
      return;
    }
    if (method === "tools/call") {
      const result = await handleToolCall(params?.name, params?.arguments || {});
      send({ jsonrpc: "2.0", id, result });
      return;
    }
    if (id !== undefined) {
      send({ jsonrpc: "2.0", id, error: { code: -32601, message: `Method not found: ${method}` } });
    }
  } catch (err) {
    if (id !== undefined) {
      send({ jsonrpc: "2.0", id, result: errText(err?.message || String(err)) });
    }
  }
});
