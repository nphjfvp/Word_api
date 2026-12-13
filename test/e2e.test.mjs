// Browser smoke test: real task pane + fake Office/Word object model + mocked Venice SSE.
// Skips when Playwright is not installed (npm i -D playwright to run it locally).
import { test } from "node:test";
import assert from "node:assert/strict";
import { createRequire } from "node:module";
import { readFile } from "node:fs/promises";
import { fileURLToPath } from "node:url";

let chromium;
try { ({ chromium } = createRequire(import.meta.url)("playwright")); } catch {}
const ROOT = fileURLToPath(new URL("..", import.meta.url));

const FAKE_OFFICE = `(() => {
window.__doc = { paragraphs: ["Titel", "Hallo Welt", "Ende"], selected: null, tracking: "Off" };
const D = window.__doc;
class Range {
  constructor(p, s, e) { this.p = p; this.s = s; this.e = e; this.font = {}; }
  get text() { return this.p < 0 ? "" : D.paragraphs[this.p].slice(this.s, this.e); }
  load() {}
  search(q) {
    const t = D.paragraphs[this.p], items = [];
    for (let i = t.indexOf(q, this.s); i >= 0 && i + q.length <= this.e; i = t.indexOf(q, i + 1)) items.push(new Range(this.p, i, i + q.length));
    return { items, load() {} };
  }
  insertText(txt, loc) {
    const t = D.paragraphs[this.p];
    if (loc === "Replace") { D.paragraphs[this.p] = t.slice(0, this.s) + txt + t.slice(this.e); this.e = this.s + txt.length; }
    return this;
  }
  expandTo(r) { return new Range(this.p, this.s, r.e); }
  select() { D.selected = [this.p, this.s, this.e]; }
  compareLocationWith(o) { return { value: this.p === o.p ? "Contains" : this.p < o.p ? "Before" : "After" }; }
}
class Paragraph {
  constructor(i) { Object.assign(this, { i, style: "Normal", styleBuiltIn: "Normal", isListItem: false, tableNestingLevel: 0 }); }
  get text() { return D.paragraphs[this.i]; }
  load() {}
  getRange() { return new Range(this.i, 0, this.text.length); }
}
const paragraphs = () => { const items = D.paragraphs.map((_, i) => new Paragraph(i)); return { items, load() {}, getFirst: () => items[0], getLast: () => items.at(-1) }; };
const document = {
  load() {},
  get changeTrackingMode() { return D.tracking; }, set changeTrackingMode(v) { D.tracking = v; },
  get body() { return { get paragraphs() { return paragraphs(); }, getComments: () => ({ items: [], load() {} }), search: (q) => new Range(1, 0, D.paragraphs[1].length).search(q) }; },
  getSelection: () => new Range(0, 0, 0),
};
window.Word = { run: (fn) => fn({ document, sync: async () => {} }), BuiltInStyleName: { normal: "Normal", heading1: "Heading1" } };
window.Office = {
  onReady: (cb) => setTimeout(() => cb({ host: "Word" })),
  context: { document: { url: "Test.docx" }, requirements: { isSetSupported: (n, v) => parseFloat(v) <= 1.4 } },
};
})();`;

const sse = (...chunks) => chunks.map((c) => `data: ${JSON.stringify(c)}\n\n`).join("") + "data: [DONE]\n\n";
const toolCall = (id, name, args) => sse({ choices: [{ delta: { tool_calls: [{ index: 0, id, function: { name, arguments: JSON.stringify(args) } }] } }] }, { choices: [{ delta: {}, finish_reason: "tool_calls" }] });
const say = (text) => sse({ choices: [{ delta: { content: text.slice(0, 5) } }] }, { choices: [{ delta: { content: text.slice(5) }, finish_reason: "stop" }] });

test("task pane edits the document through a Venice tool call", { skip: !chromium && "playwright not installed", timeout: 90000 }, async () => {
  const browser = await chromium.launch();
  try { await scenario(await browser.newPage({ viewport: { width: 360, height: 720 } })); } finally { await browser.close(); }
});

async function scenario(page) {
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  if (process.env.DEBUG) { page.on("console", (m) => console.log("console:", m.text())); page.on("pageerror", (e) => console.log("pageerror:", e.message)); page.on("requestfailed", (r) => console.log("failed:", r.url())); }
  const requests = [];
  const replies = [
    toolCall("c1", "edit_text", { edits: [{ paragraph_index: 1, find: "Welt", replace: "Venice" }] }),
    say("Erledigt: Absatz geändert [¶1]."),
    toolCall("c2", "run_word_js", { code: "const p = context.document.body.paragraphs; p.load('text'); await context.sync(); return p.items.length;", explanation: "Absätze zählen" }),
    say("Das Dokument hat 3 Absätze."),
  ];

  await page.route("https://appsforoffice.microsoft.com/**", (r) => r.fulfill({ contentType: "text/javascript", body: FAKE_OFFICE }));
  await page.route("https://addin.test/venice/**", async (r) => {
    const url = r.request().url();
    if (url.includes("/models")) {
      const data = url.includes("type=image") ? [{ id: "img-1" }] : [{ id: "no-tools", model_spec: { capabilities: {} } }, { id: "tool-model", model_spec: { name: "Tool Model", availableContextTokens: 64000, capabilities: { supportsFunctionCalling: true } } }];
      return r.fulfill({ contentType: "application/json", body: JSON.stringify({ data }) });
    }
    requests.push(r.request().postDataJSON());
    return r.fulfill({ contentType: "text/event-stream", body: replies.shift() });
  });
  await page.route("https://addin.test/src/**", async (r) => {
    const path = new URL(r.request().url()).pathname;
    const type = path.endsWith(".css") ? "text/css" : path.endsWith(".html") ? "text/html" : "text/javascript";
    r.fulfill({ contentType: type, body: await readFile(ROOT + path.slice(1)) });
  });
  await page.addInitScript(() => localStorage.setItem("venice-word.settings", JSON.stringify({ apiKey: "test-key" })));

  await page.goto("https://addin.test/src/taskpane.html");
  await page.waitForFunction(() => document.querySelector("#model option[value='tool-model']"));
  assert.equal(await page.locator("#model option").count(), 1, "only function-calling models are offered");

  await page.fill("#input", "Ersetze Welt durch Venice");
  await page.press("#input", "Enter");
  await page.getByText("Erledigt: Absatz geändert").waitFor();
  assert.equal(await page.evaluate(() => window.__doc.paragraphs[1]), "Hallo Venice");

  const first = requests[0];
  assert.equal(first.model, "tool-model");
  assert.equal(first.stream, true);
  assert.equal(first.venice_parameters.include_venice_system_prompt, false);
  assert.ok(first.tools.some((t) => t.function.name === "run_word_js"));
  assert.match(first.messages[0].content, /Venice for Word/);
  assert.match(first.messages[1].content, /<word_context>[\s\S]*Cursor in Absatz 0/);
  assert.equal(requests[1].messages.at(-1).role, "tool");

  await page.click("a.cite");
  await page.waitForFunction(() => window.__doc.selected?.[0] === 1);

  // Risky tool: needs explicit approval in the pane.
  await page.fill("#input", "Wie viele Absätze?");
  await page.press("#input", "Enter");
  await page.getByText("Bestätigung nötig").waitFor();
  await page.getByRole("button", { name: "Ausführen" }).click();
  await page.getByText("Das Dokument hat 3 Absätze.").waitFor();
  assert.match(requests[3].messages.at(-1).content, /^3$/);

  // History survives a reload of the pane.
  await page.reload();
  await page.getByText("Das Dokument hat 3 Absätze.").waitFor();
  if (process.env.SCREENSHOT) await page.screenshot({ path: process.env.SCREENSHOT });
  assert.deepEqual(errors, []);
}
