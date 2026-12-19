import assert from "node:assert/strict";
import test from "node:test";
import { apply as applyPlugin } from "../index.mjs";
import { generate } from "../server/generator.mjs";
import { scanText } from "../server/scanner.mjs";

test("scanner catches all 5 Office OOXML macro & XXE flaws", () => {
  const dirty = [
    "const allowed = ['.docx', '.docm'];",
    "<Relationship Target='https://evil.example.com/t.dotm' TargetMode='External'/>",
    "const root = etree.fromstring(xmlBytes);",
    "const zip = await JSZip.loadAsync(buf);",
    "res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');",
  ].join("\n");
  const rules = new Set(scanText(dirty, "office.ts").map((f) => f.ruleId));
  assert.equal(rules.size, 5);
  assert.equal(scanText("const allowed = ['.docx', '.xlsx'];\n", "ok.ts").length, 0);
});

test("generator rejects .docm macros and vbaProject.bin payloads", async () => {
  assert.equal(generate({ input: "maxMb=0" }).ok, false);
  const res = generate({ input: "maxMb=5 maxXmlEntries=50" });
  assert.equal(res.ok, true);
  const mod = await import("data:text/javascript;base64," + Buffer.from(res.code).toString("base64"));
  assert.equal(mod.validateOfficeEntries("evil.docm", []).ok, false);
  assert.equal(mod.validateOfficeEntries("resume.docx", [{ name: "word/vbaProject.bin", uncompressedSize: 100 }]).ok, false);
  assert.equal(mod.validateOfficeEntries("resume.docx", [{ name: "word/document.xml", uncompressedSize: 1024 }]).ok, true);
});

test("Cordis plugin owner gate works", async () => {
  const routes = []; const tools = new Map();
  applyPlugin({
    inject: (deps, fn) => {
      if (deps.includes("tools")) fn({ tools: { register: (t) => tools.set(t.name, t) } });
      if (deps.includes("webServer")) fn({ connection: { ownerId: "u1" }, webServer: { register: (r) => routes.push(r) } });
    },
  });
  let status = 0;
  const resMock = { headersSent: false, writeHead: (s) => { status = s; }, end: () => {} };
  await routes[0].handler({ method: "GET", url: "/dsh-docx-macro-shield/api/state", headers: {} }, resMock, { principal: { kind: "guest" } });
  assert.equal(status, 403);
  await routes[0].handler({ method: "GET", url: "/dsh-docx-macro-shield/api/state", headers: {} }, resMock, { principal: { kind: "owner" } });
  assert.equal(status, 200);
  assert.equal(tools.size, 2);
});
