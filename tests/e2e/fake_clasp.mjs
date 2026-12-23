// clasp 대역: 원격 스크립트를 FAKE_CLASP_REMOTE 폴더로 흉내 낸다.
import fs from "node:fs";
import path from "node:path";
const [cmd, ...a] = process.argv.slice(2);
const remote = process.env.FAKE_CLASP_REMOTE;
const cfg = () => JSON.parse(fs.readFileSync(".clasp.json", "utf8"));
const arg = (n) => a[a.indexOf(n) + 1];
const pull = (id) => {
  fs.writeFileSync(".clasp.json", JSON.stringify({ scriptId: id, rootDir: "" }));
  for (const f of fs.readdirSync(path.join(remote, id))) fs.copyFileSync(path.join(remote, id, f), f);
};
if (cmd === "show-authorized-user") console.log(JSON.stringify({ loggedIn: true }, null, 2));
else if (cmd === "create-script") {
  const id = "newscript_" + arg("--parentId").slice(0, 20);
  fs.mkdirSync(path.join(remote, id), { recursive: true });
  fs.writeFileSync(path.join(remote, id, "appsscript.json"), JSON.stringify({ timeZone: "America/New_York", runtimeVersion: "V8" }));
  pull(id);
} else if (cmd === "clone-script") {
  if (!fs.existsSync(path.join(remote, a[0]))) { console.error("Error: Requested entity was not found."); process.exit(1); }
  pull(a[0]);
} else if (cmd === "push") {
  if (process.env.FAKE_CLASP_API_OFF) {
    console.error("User has not enabled the Apps Script API. Enable it by visiting https://script.google.com/home/usersettings then retry.");
    process.exit(1);
  }
  const dir = path.join(remote, cfg().scriptId);
  // 실제 push처럼 원격 내용을 통째로 바꾼다.
  fs.rmSync(dir, { recursive: true });
  fs.mkdirSync(dir);
  for (const f of fs.readdirSync(".")) if (/\.(js|gs|html|json)$/.test(f) && f !== ".clasp.json") fs.copyFileSync(f, path.join(dir, f));
} else process.exit(2);
