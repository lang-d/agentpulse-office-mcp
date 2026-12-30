import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import fs from "node:fs";
import path from "node:path";
import readline from "node:readline";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(__dirname, "..");
const outDir = process.env.AP_TEST_OUT || path.join("E:\\Temp\\CodexTests", `mcp_test_${Date.now()}`);
fs.mkdirSync(outDir, { recursive: true });

// Isolate USERPROFILE / HOME so quota state file stays inside temp dir!
const child = spawn(process.execPath, [path.join(ROOT, "index.js")], {
  env: { ...process.env, USERPROFILE: outDir, HOME: outDir, AGENTPULSE_OUTPUT_DIR: outDir },
  stdio: ["pipe", "pipe", "pipe"],
});

const rl = readline.createInterface({ input: child.stdout });
const pending = new Map();
let seq = 1;

rl.on("line", (line) => {
  const msg = JSON.parse(line);
  const res = pending.get(msg.id);
  if (res) {
    pending.delete(msg.id);
    res(msg);
  }
});

function rpc(method, params) {
  const id = seq++;
  return new Promise((resolve) => {
    pending.set(id, resolve);
    child.stdin.write(JSON.stringify({ jsonrpc: "2.0", id, method, params }) + "\n");
  });
}

try {
  const init = await rpc("initialize", { protocolVersion: "2024-11-05", clientInfo: { name: "test", version: "1.0" }, capabilities: {} });
  assert.equal(init.result.serverInfo.name, "agentpulse-office-mcp");
  child.stdin.write(JSON.stringify({ jsonrpc: "2.0", method: "notifications/initialized" }) + "\n");

  const list = await rpc("tools/list", {});
  const names = list.result.tools.map((t) => t.name).sort();
  assert.deepEqual(names, ["activate_pro_license", "data_to_xlsx", "markdown_latex_to_docx", "markdown_to_pptx", "openapi_to_office", "schema_to_office", "types_to_office"]);

  const ppt = await rpc("tools/call", {
    name: "markdown_to_pptx",
    arguments: { markdown: "# Q4 Deck\nSubtitle\n\n---\n\n## KPIs\n- +48%: Growth\n- 18K: Users\n\nSpeaker Notes: Strong quarter.", output_path: "deck.pptx" },
  });
  const pptJson = JSON.parse(ppt.result.content[0].text);
  assert.equal(pptJson.ok, true);
  assert.ok(fs.statSync(pptJson.outputPath).size > 10000);

  const xls = await rpc("tools/call", {
    name: "data_to_xlsx",
    arguments: { data: "SKU,OrderID,Price\n004819,123456789012345678,$49.90\n", output_path: "orders.xlsx" },
  });
  const xlsJson = JSON.parse(xls.result.content[0].text);
  assert.equal(xlsJson.ok, true);
  assert.ok(fs.statSync(xlsJson.outputPath).size > 3000);

  const doc = await rpc("tools/call", {
    name: "markdown_latex_to_docx",
    arguments: { markdown: "# Math Notes\n\n$$\\int_0^\\infty e^{-x^2}dx = \\frac{\\sqrt{\\pi}}{2}$$\n", output_path: "math.docx" },
  });
  const docJson = JSON.parse(doc.result.content[0].text);
  assert.equal(docJson.ok, true);
  assert.ok(fs.statSync(docJson.outputPath).size > 4000);

  const spec = await rpc("tools/call", {
    name: "openapi_to_office",
    arguments: {
      spec: JSON.stringify({ openapi: "3.0.3", info: { title: "MCP Orders API", version: "1.0.0" }, paths: { "/orders": { get: { summary: "List", responses: { "200": { description: "OK" } } } } } }),
      format: "both",
      output_prefix: "spec_out",
    },
  });
  const specJson = JSON.parse(spec.result.content[0].text);
  assert.equal(specJson.ok, true);
  assert.ok(fs.statSync(specJson.files.docx.path).size > 5000);
  assert.ok(fs.statSync(specJson.files.xlsx.path).size > 5000);

  const sqlSample = `
    CREATE TABLE users (
      id BIGINT PRIMARY KEY AUTO_INCREMENT COMMENT 'User ID',
      sku VARCHAR(16) NOT NULL DEFAULT '004819' COMMENT 'Account code',
      email VARCHAR(120) UNIQUE NOT NULL COMMENT 'Login email'
    ) ENGINE=InnoDB COMMENT='Core users';
    CREATE TABLE orders (
      id BIGINT PRIMARY KEY AUTO_INCREMENT,
      user_id BIGINT NOT NULL COMMENT 'Owner user',
      amount DECIMAL(10,2) DEFAULT 0.00,
      FOREIGN KEY (user_id) REFERENCES users(id)
    ) ENGINE=InnoDB COMMENT='Customer orders';
  `;
  const sch = await rpc("tools/call", {
    name: "schema_to_office",
    arguments: { schema: sqlSample, format: "both", output_prefix: "schema_out" },
  });
  const schJson = JSON.parse(sch.result.content[0].text);
  assert.equal(schJson.ok, true);
  assert.equal(schJson.totalTables, 2);
  assert.equal(schJson.totalForeignKeys, 1);
  assert.ok(schJson.mermaidEr.includes("users ||--o{ orders"));
  assert.ok(fs.statSync(schJson.files.docx.path).size > 5000);
  assert.ok(fs.statSync(schJson.files.xlsx.path).size > 5000);
  assert.deepEqual(schJson.files.xlsx.sheets, ["Tables", "Columns", "Indexes", "ForeignKeys"]);

  const prismaSample = [
    "model User {",
    "  id Int @id @default(autoincrement())",
    "  email String @unique",
    "  posts Post[]",
    "}",
    "model Post {",
    "  id Int @id @default(autoincrement())",
    "  authorId Int",
    "  author User @relation(fields: [authorId], references: [id])",
    "}",
  ].join("\n");
  const schMermaid = await rpc("tools/call", {
    name: "schema_to_office",
    arguments: { schema: prismaSample, format: "mermaid" },
  });
  assert.ok(schMermaid.result.content[0].text.includes("erDiagram"));
  assert.ok(schMermaid.result.content[0].text.includes("User ||--o{ Post"));

  const tsRes = await rpc("tools/call", {
    name: "types_to_office",
    arguments: {
      source: "export interface Order { /** ID */ id: string; sku: string; items?: Item[]; }\nexport interface Item { code: string; qty: number; }",
      format: "both",
      output_prefix: "types_out",
    },
  });
  const tsJson = JSON.parse(tsRes.result.content[0].text);
  assert.equal(tsJson.ok, true);
  assert.equal(tsJson.totalTypes, 2);
  assert.ok(tsJson.mermaidClass.includes("Order --> Item"));
  assert.ok(fs.statSync(tsJson.files.docx.path).size > 5000);
  assert.ok(fs.statSync(tsJson.files.xlsx.path).size > 5000);
  assert.deepEqual(tsJson.files.xlsx.sheets, ["Types", "Fields", "Constraints", "Relations"]);

  const lic = await rpc("tools/call", { name: "activate_pro_license", arguments: {} });
  const licJson = JSON.parse(lic.result.content[0].text);
  assert.equal(licJson.isPro, false);
  assert.equal(licJson.dailyFreeRemaining.pptx, 1);
  assert.equal(licJson.dailyFreeRemaining.schema, 1);
  assert.equal(licJson.dailyFreeRemaining.types, 1);

  console.log(`MCP_TEST_PASS tools=${names.length} pptx=${pptJson.bytes} xlsx=${xlsJson.bytes} docx=${docJson.bytes} spec_docx=${specJson.files.docx.bytes} spec_xlsx=${specJson.files.xlsx.bytes} schema_docx=${schJson.files.docx.bytes} schema_xlsx=${schJson.files.xlsx.bytes} types_docx=${tsJson.files.docx.bytes} types_xlsx=${tsJson.files.xlsx.bytes}`);
} finally {
  child.kill();
}
