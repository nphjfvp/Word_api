import { test } from "node:test";
import assert from "node:assert/strict";
import { parseSSE, newAccumulator, addChunk, finish, stripThinking } from "../src/venice.js";
import { runAgent, compactionCut, closeDanglingToolCalls } from "../src/agent.js";
import { renderMarkdown } from "../src/markdown.js";
import { markdownToBlocks, parseInline } from "../src/tools.js";
import { expandSkill, parseUserSkills, BUILTIN_SKILLS } from "../src/prompts.js";

const sse = (...events) => new Response(events.map((e) => `data: ${typeof e === "string" ? e : JSON.stringify(e)}\r\n\r\n`).join("")).body;

test("SSE stream with split tool-call deltas assembles one message", async () => {
  const acc = newAccumulator();
  let text = "";
  for await (const c of parseSSE(sse(
    { choices: [{ delta: { content: "Ich " } }] },
    { choices: [{ delta: { content: "lese." } }] },
    { choices: [{ delta: { tool_calls: [{ index: 0, id: "c1", function: { name: "get_", arguments: '{"start' } }] } }] },
    { choices: [{ delta: { tool_calls: [{ index: 0, function: { name: "document", arguments: '_index":0}' } }] } }] },
    { venice_parameters: { web_search_citations: [{ url: "https://x", title: "X" }] }, choices: [{ delta: {}, finish_reason: "tool_calls" }] },
    "[DONE]",
    { choices: [{ delta: { content: "nach DONE ignoriert" } }] },
  ))) text += addChunk(acc, c);
  const { message, citations, finishReason } = finish(acc);
  assert.equal(text, "Ich lese.");
  assert.deepEqual(message.tool_calls, [{ id: "c1", type: "function", function: { name: "get_document", arguments: '{"start_index":0}' } }]);
  assert.equal(citations[0].url, "https://x");
  assert.equal(finishReason, "tool_calls");
});

test("missing tool-call ids are generated", () => {
  const acc = newAccumulator();
  addChunk(acc, { choices: [{ delta: { tool_calls: [{ index: 0, function: { name: "select", arguments: "{}" } }] } }] });
  assert.match(finish(acc).message.tool_calls[0].id, /^call_/);
});

test("thinking blocks are stripped, also while still open", () => {
  assert.equal(stripThinking("<think>hmm</think>Antwort"), "Antwort");
  assert.equal(stripThinking("<think>noch am Denken"), "");
});

test("runAgent executes tools and loops until a text answer", async () => {
  const replies = [
    { message: { role: "assistant", content: null, tool_calls: [{ id: "a", type: "function", function: { name: "edit_text", arguments: '{"edits":[]}' } }] }, citations: [] },
    { message: { role: "assistant", content: "<think>x</think>Fertig [¶1]" }, citations: [] },
  ];
  const client = { streamChat: async () => replies.shift() };
  const messages = [{ role: "system", content: "s" }, { role: "user", content: "hi" }];
  const calls = [];
  const final = await runAgent({ client, model: "m", messages, tools: [], execTool: async (n, a) => (calls.push([n, a]), { ok: true }) });
  assert.deepEqual(calls, [["edit_text", { edits: [] }]]);
  assert.equal(final.content, "Fertig [¶1]");
  assert.deepEqual(messages.map((m) => m.role), ["system", "user", "assistant", "tool", "assistant"]);
});

test("runAgent reports bad JSON arguments to the model instead of crashing", async () => {
  const replies = [
    { message: { role: "assistant", content: null, tool_calls: [{ id: "a", type: "function", function: { name: "x", arguments: "{kaputt" } }] } },
    { message: { role: "assistant", content: "ok" } },
  ];
  const messages = [{ role: "system", content: "" }, { role: "user", content: "u" }];
  await runAgent({ client: { streamChat: async () => replies.shift() }, model: "m", messages, tools: [], execTool: async () => assert.fail("not called") });
  assert.match(messages[3].content, /kein gültiges JSON/);
});

test("compaction summarises earlier turns and keeps the current one", async () => {
  const big = "x".repeat(4000);
  const messages = [
    { role: "system", content: "s" },
    { role: "user", content: big }, { role: "assistant", content: big },
    { role: "user", content: "aktuelle Frage" },
  ];
  assert.equal(compactionCut(messages), 3);
  const client = {
    chat: async () => ({ choices: [{ message: { content: "Zusammenfassung" } }] }),
    streamChat: async () => ({ message: { role: "assistant", content: "Antwort" } }),
  };
  await runAgent({ client, model: "m", messages, tools: [], execTool: async () => ({}), contextTokens: 1000 });
  assert.match(messages[1].content, /Zusammenfassung/);
  assert.equal(messages[3].content, "aktuelle Frage");
  assert.equal(messages.at(-1).content, "Antwort");
});

test("aborted tool calls get placeholder results", () => {
  const messages = [{ role: "user", content: "u" }, { role: "assistant", tool_calls: [{ id: "1" }, { id: "2" }] }, { role: "tool", tool_call_id: "1", content: "{}" }];
  closeDanglingToolCalls(messages);
  assert.deepEqual(messages.slice(3), [{ role: "tool", tool_call_id: "2", content: '{"error":"Vom Nutzer abgebrochen"}' }]);
});

test("chat markdown escapes HTML and links citations", () => {
  const html = renderMarkdown('<img src=x onerror=alert(1)> **fett** siehe [¶3-5] und [Seite](javascript:alert(1))\n\n| A | B |\n|---|---|\n| 1 | 2 |');
  assert.ok(!html.includes("<img"));
  assert.match(html, /<strong>fett<\/strong>/);
  assert.match(html, /class="cite" data-p="3" data-e="5"/);
  assert.ok(!html.includes('href="javascript'));
  assert.match(html, /<th>A<\/th>.*<td>2<\/td>/);
});

test("markdown → Word blocks: headings, nested lists, quotes, tables, inline runs", () => {
  const blocks = markdownToBlocks("# Titel\n\nText mit **fett** und *kursiv*.\n- Punkt\n  - Unterpunkt\n1. Eins\n> Zitat\n| a | b |\n|---|---|\n| 1 |");
  assert.deepEqual(blocks.map((b) => b.style ?? b.type), ["Heading1", "p", "ListBullet", "ListBullet2", "ListNumber", "Quote", "table"]);
  assert.deepEqual(blocks[1].runs, [{ text: "Text mit " }, { text: "fett", bold: true }, { text: " und " }, { text: "kursiv", italic: true }, { text: "." }]);
  assert.deepEqual(blocks[6].rows, [["a", "b"], ["1", ""]]);
  assert.deepEqual(parseInline("[Venice](https://venice.ai)"), [{ text: "Venice", link: "https://venice.ai" }]);
});

test("skills: built-ins, user skills and expansion", () => {
  const user = parseUserSkills("/nda: Prüfe die NDA\nZeile zwei\n/kurz: Kürze");
  assert.deepEqual(user.map((s) => s.name), ["nda", "kurz"]);
  assert.equal(user[0].prompt, "Prüfe die NDA\nZeile zwei");
  const all = [...user, ...BUILTIN_SKILLS];
  assert.equal(expandSkill("/NDA Fokus Laufzeit", all), "Prüfe die NDA\nZeile zwei\nFokus Laufzeit");
  assert.equal(expandSkill("/unbekannt x", all), "/unbekannt x");
  assert.equal(new Set(BUILTIN_SKILLS.map((s) => s.name)).size, BUILTIN_SKILLS.length);
});
