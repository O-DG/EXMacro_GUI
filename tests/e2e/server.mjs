// exmacro.exe를 MCP 서버로 띄워 도구를 부른다.
import { spawn } from "node:child_process";
import { createInterface } from "node:readline";
import assert from "node:assert";

const tryJson = (t) => { try { return JSON.parse(t); } catch { return t; } };

export class Server {
  constructor(exe) {
    this.p = spawn(exe, ["--mcp"], { stdio: ["pipe", "pipe", "inherit"] });
    this.wait = new Map();
    this.id = 0;
    createInterface({ input: this.p.stdout }).on("line", (l) => {
      const m = JSON.parse(l);
      this.wait.get(m.id)(m);
    });
  }
  call(name, args) {
    const id = ++this.id;
    const done = new Promise((ok) => this.wait.set(id, ok));
    this.p.stdin.write(JSON.stringify({ jsonrpc: "2.0", id, method: "tools/call", params: { name, arguments: args } }) + "\n");
    return done.then((m) => {
      const text = m.result.content[0].text;
      return { bad: m.result.isError, text, json: m.result.isError ? null : tryJson(text), content: m.result.content };
    });
  }
  async ok(name, args) {
    const r = await this.call(name, args);
    assert(!r.bad, `${name}: ${r.text}`);
    return r.json;
  }
  async fails(name, args, part) {
    const r = await this.call(name, args);
    assert(r.bad && r.text.includes(part), `'${part}' 오류가 아님: ${r.text.slice(0, 400)}`);
  }
  end() {
    this.p.stdin.end();
  }
}

/** 일을 서버 n개에 나눠 맡긴다. Excel을 여러 개 띄워도 서로 영향이 없다. */
export async function each(exe, n, list, work) {
  const queue = [...list];
  await Promise.all(Array.from({ length: Math.min(n, queue.length) }, async () => {
    const s = new Server(exe);
    while (queue.length) await work(s, queue.shift());
    s.end();
  }));
}
