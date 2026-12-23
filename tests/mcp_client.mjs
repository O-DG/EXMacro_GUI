// 공식 MCP 클라이언트로 exmacro.exe --mcp에 접속해 본다.
// 사용: node tests/mcp_client.mjs <exmacro.exe> <@modelcontextprotocol/sdk가 있는 폴더>
import { createRequire } from "node:module";
import { pathToFileURL } from "node:url";
import assert from "node:assert";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
const [exe, sdk] = process.argv.slice(2);
const req = createRequire(path.resolve(sdk, "x.js"));
const load = (p) => import(pathToFileURL(req.resolve(p)));
const { Client } = await load("@modelcontextprotocol/sdk/client/index.js");
const { StdioClientTransport } = await load("@modelcontextprotocol/sdk/client/stdio.js");
const client = new Client({ name: "test", version: "1" });
await client.connect(new StdioClientTransport({ command: path.resolve(exe), args: ["--mcp"] }));
console.log("접속:", JSON.stringify(client.getServerVersion()));
const { tools } = await client.listTools();
console.log("도구:", tools.map((t) => t.name).join(", "));
const dir = fs.mkdtempSync(path.join(os.tmpdir(), "exmacro-mcp-"));
const call = async (name, args = {}) => {
  const r = await client.callTool({ name, arguments: args });
  return { text: r.content[0].text, bad: r.isError };
};
try {
  const project = JSON.parse((await call("get_template", { id: "06_low_stock" })).text);
  const output = path.join(dir, "재고 관리.xlsm");
  const made = await call("apply_to_excel", { project, output });
  assert(!made.bad && fs.existsSync(output), made.text);
  assert((await call("apply_to_excel", { project, output })).bad);
  const code = await call("generate_code", { project, language: "vba" });
  assert(code.text.includes("Public Sub 재고_부족_알림"));
  const wrong = await call("validate_macro", { project: { name: "a", macros: [{ name: "b", steps: [{ action: "sort" }] }] } });
  assert(wrong.bad && wrong.text.includes("올바른 예"));
  console.log("통과");
} finally {
  await client.close();
  fs.rmSync(dir, { recursive: true });
}
