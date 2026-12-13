/* global Office, Word */
import { Venice, stripThinking } from "./venice.js";
import { runAgent, closeDanglingToolCalls } from "./agent.js";
import { toolSchemas, findTool, selectionInfo } from "./tools.js";
import { renderMarkdown } from "./markdown.js";
import { systemPrompt, BUILTIN_SKILLS, parseUserSkills, expandSkill } from "./prompts.js";

const $ = (id) => document.getElementById(id);
const SETTINGS_KEY = "venice-word.settings";
const CTX_MARK = "\n\n<word_context>";
const TOOL_LABELS = {
  get_document: "Dokument gelesen", get_selection: "Auswahl gelesen", search_document: "Gesucht", edit_text: "Text bearbeitet",
  insert_content: "Inhalt eingefügt", delete_paragraphs: "Absätze gelöscht", format_text: "Formatiert", list_comments: "Kommentare gelesen",
  add_comment: "Kommentar hinzugefügt", update_comment: "Kommentar aktualisiert", set_track_changes: "Nachverfolgung umgeschaltet",
  list_tracked_changes: "Änderungen gelesen", review_tracked_changes: "Änderungen geprüft", read_document_parts: "Dokumentteile gelesen",
  update_table: "Tabelle geändert", insert_note: "Fußnote eingefügt", set_header_footer: "Kopf-/Fußzeile gesetzt", select: "Markiert",
  insert_image: "Bild erzeugt", run_word_js: "Word-Skript ausgeführt",
};

const state = {
  settings: { apiKey: "", baseUrl: "/venice", model: "", imageModel: "", web: "off", instructions: "", skills: "", autoApprove: false },
  models: [],
  messages: [{ role: "system", content: "" }],
  attachments: [],
  busy: null, // AbortController while a turn runs
  docKey: "venice-word.chat:unbenannt",
};

const venice = () => new Venice({ baseUrl: state.settings.baseUrl || "/venice", apiKey: state.settings.apiKey });
const skills = () => [...parseUserSkills(state.settings.skills), ...BUILTIN_SKILLS];

// ---------- persistence ----------

function loadSettings() {
  try { Object.assign(state.settings, JSON.parse(localStorage.getItem(SETTINGS_KEY) || "{}")); } catch {}
}
function saveSettings() { localStorage.setItem(SETTINGS_KEY, JSON.stringify(state.settings)); }

function saveChat() {
  // Images are not persisted: they would exceed localStorage quickly.
  const msgs = state.messages.slice(1).map((m) => Array.isArray(m.content)
    ? { ...m, content: m.content.map((p) => (p.type === "image_url" ? { type: "text", text: "[Bild-Anhang]" } : p)) } : m);
  try { localStorage.setItem(state.docKey, JSON.stringify({ saved: Date.now(), messages: msgs })); }
  catch { try { localStorage.setItem(state.docKey, JSON.stringify({ saved: Date.now(), messages: msgs.slice(-20) })); } catch {} }
}

function restoreChat() {
  try {
    const saved = JSON.parse(localStorage.getItem(state.docKey) || "null");
    if (!saved?.messages?.length) return;
    state.messages = [{ role: "system", content: "" }, ...saved.messages];
    renderHistory();
    notice("Letzter Chat zu diesem Dokument wiederhergestellt. „＋“ startet einen neuen Chat.");
  } catch {}
}

// ---------- rendering ----------

const chat = () => $("chat");
const scroll = () => { chat().scrollTop = chat().scrollHeight; };

function notice(text, ms = 6000) {
  const n = $("notice");
  n.textContent = text; n.hidden = false;
  clearTimeout(notice.t);
  if (ms) notice.t = setTimeout(() => { n.hidden = true; }, ms);
}

function el(tag, cls, html) {
  const e = document.createElement(tag);
  if (cls) e.className = cls;
  if (html != null) e.innerHTML = html;
  return e;
}

function userText(m) {
  const text = Array.isArray(m.content) ? m.content.filter((p) => p.type === "text").map((p) => p.text).join("\n") : m.content || "";
  const cut = text.indexOf(CTX_MARK);
  return cut >= 0 ? text.slice(0, cut) : text;
}

function addUserBubble(text, files = []) {
  const b = el("div", "msg user");
  b.textContent = text;
  if (files.length) b.append(el("div", "files", files.map((f) => `📎 ${escapeHtml(f)}`).join(" ")));
  chat().append(b); scroll();
}

const escapeHtml = (s) => s.replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]);

// An assistant turn is one bubble with text segments and tool chips in order.
function assistantBubble() {
  const b = el("div", "msg assistant");
  chat().append(b);
  let seg = null, raw = "";
  const api = {
    el: b,
    text(delta) {
      if (!seg) { seg = el("div", "md"); b.append(seg); raw = ""; }
      raw += delta;
      seg.innerHTML = renderMarkdown(stripThinking(raw));
      scroll();
    },
    endSegment() { seg = null; },
    tool(name, args) {
      api.endSegment();
      const chip = el("details", "tool running");
      chip.innerHTML = `<summary>⏳ ${escapeHtml(TOOL_LABELS[name] || name)}</summary><pre></pre>`;
      chip.querySelector("pre").textContent = JSON.stringify(args, null, 2).slice(0, 4000);
      b.append(chip); scroll();
      return chip;
    },
    toolDone(chip, name, result) {
      const failed = result?.error || result?.results?.some?.((r) => !r.ok);
      chip.classList.remove("running");
      chip.classList.toggle("failed", !!failed);
      chip.querySelector("summary").textContent = `${failed ? "⚠" : "✓"} ${TOOL_LABELS[name] || name}${failed ? " – Fehler" : ""}`;
      chip.querySelector("pre").textContent += "\n\n→ " + JSON.stringify(result, null, 2).slice(0, 4000);
    },
    error(msg) { b.append(el("div", "error", escapeHtml(msg))); scroll(); },
    citations(list) {
      b.append(el("div", "sources", "Quellen: " + list.map((c, i) => `<a href="${escapeHtml(c.url || "#")}" target="_blank" rel="noopener">[${i + 1}] ${escapeHtml(c.title || c.url || "")}</a>`).join(" ")));
    },
    actions(text) {
      if (!text?.trim()) return;
      const bar = el("div", "actions");
      const ins = el("button", "", "In Dokument einfügen");
      ins.title = "Antwort an der Auswahl/Cursorposition einfügen";
      ins.onclick = () => insertIntoDocument(text);
      const copy = el("button", "", "Kopieren");
      copy.onclick = () => copyText(text);
      bar.append(ins, copy);
      b.append(bar);
    },
  };
  return api;
}

function renderHistory() {
  chat().innerHTML = "";
  let bubble = null, lastText = "";
  for (const m of state.messages.slice(1)) {
    if (m.role === "user") {
      if (bubble) bubble.actions(lastText);
      bubble = null;
      addUserBubble(userText(m));
    } else if (m.role === "assistant") {
      bubble ||= assistantBubble();
      if (m.content) { bubble.text(m.content); bubble.endSegment(); lastText = m.content; }
      for (const c of m.tool_calls || []) {
        const chip = bubble.tool(c.function.name, safeJson(c.function.arguments));
        chip.classList.remove("running");
        chip.querySelector("summary").textContent = `✓ ${TOOL_LABELS[c.function.name] || c.function.name}`;
      }
    }
  }
  if (bubble) bubble.actions(lastText);
  scroll();
}

const safeJson = (s) => { try { return JSON.parse(s || "{}"); } catch { return s; } };

// ---------- Word helpers used by the UI ----------

async function insertIntoDocument(markdown) {
  try {
    const sel = await selectionInfo();
    await findTool("insert_content").run({ markdown: stripThinking(markdown), location: sel.text?.trim() ? "replace" : "after" });
    notice("Eingefügt.");
  } catch (e) { notice("Einfügen fehlgeschlagen: " + e.message); }
}

async function copyText(text) {
  try { await navigator.clipboard.writeText(text); }
  catch {
    const t = el("textarea"); t.value = text; document.body.append(t); t.select(); document.execCommand("copy"); t.remove();
  }
  notice("Kopiert.", 2000);
}

async function trackMode() {
  if (!Office.context.requirements.isSetSupported("WordApi", "1.4")) return null;
  return Word.run(async (ctx) => { ctx.document.load("changeTrackingMode"); await ctx.sync(); return ctx.document.changeTrackingMode; }).catch(() => null);
}

async function refreshTrackButton() {
  const mode = await trackMode();
  const btn = $("track");
  btn.hidden = mode == null;
  btn.setAttribute("aria-pressed", String(mode && mode !== "Off"));
  btn.classList.toggle("on", !!mode && mode !== "Off");
  return mode;
}

// ---------- agent turn ----------

function confirmAction(summary, args) {
  return new Promise((resolve) => {
    const card = el("div", "confirm");
    card.innerHTML = `<strong>Bestätigung nötig:</strong> ${escapeHtml(summary)}`;
    if (args.code) { const pre = el("pre"); pre.textContent = args.code; card.append(pre); }
    const ok = el("button", "primary", "Ausführen"), no = el("button", "", "Ablehnen");
    const done = (v) => { card.remove(); resolve(v); };
    ok.onclick = () => done(true); no.onclick = () => done(false);
    state.busy?.signal.addEventListener("abort", () => done(false));
    card.append(el("div", "row")); card.lastChild.append(ok, no);
    chat().append(card); scroll();
  });
}

async function execTool(name, args) {
  const tool = findTool(name);
  if (!tool) return { error: `Unbekanntes Werkzeug ${name}` };
  const risk = tool.risky?.(args);
  if (risk && !state.settings.autoApprove && !(await confirmAction(risk, args))) return { error: "Vom Nutzer abgelehnt." };
  const result = await tool.run(args, { venice: venice(), imageModel: state.settings.imageModel || state.imageModels?.[0]?.id });
  if (name === "set_track_changes") refreshTrackButton();
  return result;
}

async function buildContext() {
  const parts = [];
  try {
    const sel = await selectionInfo();
    parts.push(`Dokument: ${Office.context.document.url || "unbenannt"} (${sel.paragraph_count} Absätze)`);
    parts.push(sel.text?.trim()
      ? `Auswahl (Absatz ${sel.paragraph_start}–${sel.paragraph_end}): """${sel.text.slice(0, 4000)}"""`
      : `Keine Auswahl; Cursor in Absatz ${sel.paragraph_start ?? "?"}`);
  } catch (e) { parts.push(`Auswahl nicht lesbar: ${e.message}`); }
  return `${CTX_MARK}\n${parts.join("\n")}\n</word_context>`;
}

async function send(raw) {
  const text = raw.trim();
  if (!text || state.busy) return;
  if (!state.settings.apiKey) { openSettings(); notice("Bitte zuerst den Venice-API-Schlüssel eintragen."); return; }

  const files = state.attachments.splice(0);
  renderAttachments();
  $("input").value = "";
  $("slash").hidden = true;
  addUserBubble(text, files.map((f) => f.name));

  const prompt = expandSkill(text, skills());
  const textFiles = files.filter((f) => f.text != null).map((f) => `\n\n<attachment name="${f.name}">\n${f.text}\n</attachment>`).join("");
  const body = prompt + textFiles + (await buildContext());
  const images = files.filter((f) => f.url);
  state.messages.push({ role: "user", content: images.length ? [{ type: "text", text: body }, ...images.map((f) => ({ type: "image_url", image_url: { url: f.url } }))] : body });

  const mode = await refreshTrackButton();
  state.messages[0] = { role: "system", content: systemPrompt({ instructions: state.settings.instructions, trackMode: mode }) };

  const bubble = assistantBubble();
  const chips = new Map();
  setBusy(new AbortController());
  let final = null;
  try {
    const model = state.models.find((m) => m.id === state.settings.model);
    final = await runAgent({
      client: venice(),
      model: state.settings.model || state.models[0]?.id,
      messages: state.messages,
      tools: toolSchemas(),
      execTool,
      contextTokens: model?.model_spec?.availableContextTokens || 32000,
      veniceParameters: { include_venice_system_prompt: false, enable_web_search: state.settings.web },
      signal: state.busy.signal,
      onDelta: (d) => bubble.text(d),
      onTool: ({ phase, call, args, result }) => {
        if (phase === "start") chips.set(call.id, bubble.tool(call.function.name, args));
        else bubble.toolDone(chips.get(call.id), call.function.name, result);
      },
      onCitations: (c) => bubble.citations(c),
      onCompact: () => notice("Langer Chat: ältere Teile wurden zusammengefasst."),
    });
  } catch (e) {
    closeDanglingToolCalls(state.messages);
    bubble.error(e.name === "AbortError" ? "Abgebrochen." : e.message);
  } finally {
    setBusy(null);
    bubble.actions(final?.content);
    saveChat();
  }
}

function setBusy(ctrl) {
  state.busy = ctrl;
  $("send").textContent = ctrl ? "Stopp" : "Senden";
  $("send").classList.toggle("stop", !!ctrl);
}

// ---------- settings, models, skills ----------

function openSettings() {
  const s = state.settings;
  $("apiKey").value = s.apiKey; $("baseUrl").value = s.baseUrl; $("instructions").value = s.instructions;
  $("skills").value = s.skills; $("autoApprove").checked = s.autoApprove;
  $("settings").hidden = false;
}

async function loadModels() {
  if (!state.settings.apiKey) return;
  try {
    const [text, images] = await Promise.all([venice().listModels("text"), venice().listModels("image").catch(() => [])]);
    const withTools = text.filter((m) => m.model_spec?.capabilities?.supportsFunctionCalling);
    state.models = withTools.length ? withTools : text;
    state.imageModels = images;
    fillSelect($("model"), state.models, state.settings.model);
    fillSelect($("imageModel"), images, state.settings.imageModel);
    if (!state.models.some((m) => m.id === state.settings.model)) state.settings.model = state.models[0]?.id || "";
  } catch (e) { notice("Modelle konnten nicht geladen werden: " + e.message, 0); }
}

function fillSelect(sel, models, current) {
  sel.innerHTML = "";
  for (const m of models) {
    const o = el("option");
    o.value = m.id;
    o.textContent = m.model_spec?.name ? `${m.model_spec.name}` : m.id;
    o.title = m.id;
    o.selected = m.id === current;
    sel.append(o);
  }
}

function renderChips() {
  const box = $("chips");
  box.innerHTML = "";
  for (const s of skills().filter((k) => k.chip)) {
    const b = el("button", "chip");
    b.textContent = s.chip;
    b.onclick = () => send("/" + s.name);
    box.append(b);
  }
  $("builtinList").innerHTML = BUILTIN_SKILLS.map((s) => `<li><code>/${escapeHtml(s.name)}</code> – ${escapeHtml(s.prompt)}</li>`).join("");
}

function updateSlash() {
  const m = $("input").value.match(/^\/(\S*)$/);
  const box = $("slash");
  const hits = m ? skills().filter((s) => s.name.toLowerCase().startsWith(m[1].toLowerCase())).slice(0, 12) : [];
  box.hidden = !hits.length;
  box.innerHTML = "";
  for (const s of hits) {
    const item = el("button", "slash-item", `<code>/${escapeHtml(s.name)}</code> <span>${escapeHtml(s.prompt.slice(0, 90))}</span>`);
    item.onclick = () => { $("input").value = `/${s.name} `; box.hidden = true; $("input").focus(); };
    box.append(item);
  }
}

// ---------- attachments ----------

function renderAttachments() {
  const box = $("attachments");
  box.innerHTML = "";
  state.attachments.forEach((f, i) => {
    const chip = el("span", "file-chip", `📎 ${escapeHtml(f.name)} `);
    const x = el("button", "", "×");
    x.title = "Entfernen";
    x.onclick = () => { state.attachments.splice(i, 1); renderAttachments(); };
    chip.append(x); box.append(chip);
  });
}

async function addFiles(fileList) {
  for (const f of fileList) {
    if (f.type.startsWith("image/")) {
      const url = await new Promise((r) => { const fr = new FileReader(); fr.onload = () => r(fr.result); fr.readAsDataURL(f); });
      state.attachments.push({ name: f.name, url });
    } else if (f.type.startsWith("text/") || /\.(md|csv|json|xml|html?|txt|tsv|ya?ml)$/i.test(f.name)) {
      state.attachments.push({ name: f.name, text: (await f.text()).slice(0, 200000) });
    } else {
      notice(`${f.name}: nur Text- und Bilddateien werden unterstützt (PDF/DOCX bitte als Text einfügen).`);
    }
  }
  renderAttachments();
}

// ---------- wiring ----------

function wire() {
  $("send").onclick = () => (state.busy ? state.busy.abort() : send($("input").value));
  $("input").addEventListener("keydown", (e) => {
    if (e.key === "Enter" && !e.shiftKey && !e.isComposing) { e.preventDefault(); send($("input").value); }
    if (e.key === "Tab" && !$("slash").hidden) { e.preventDefault(); $("slash").firstChild?.click(); }
    if (e.key === "Escape") $("slash").hidden = true;
  });
  $("input").addEventListener("input", updateSlash);
  $("attach").onclick = () => $("file").click();
  $("file").onchange = (e) => { addFiles(e.target.files); e.target.value = ""; };
  $("newChat").onclick = () => {
    if (state.busy) return;
    state.messages = [{ role: "system", content: "" }];
    localStorage.removeItem(state.docKey);
    chat().innerHTML = "";
    $("notice").hidden = true;
  };
  $("settingsBtn").onclick = () => ($("settings").hidden ? openSettings() : ($("settings").hidden = true));
  $("closeSettings").onclick = () => { $("settings").hidden = true; };
  $("saveSettings").onclick = async () => {
    Object.assign(state.settings, {
      apiKey: $("apiKey").value.trim(), baseUrl: $("baseUrl").value.trim() || "/venice", instructions: $("instructions").value,
      skills: $("skills").value, autoApprove: $("autoApprove").checked, imageModel: $("imageModel").value,
    });
    saveSettings(); renderChips();
    $("settings").hidden = true;
    notice("Gespeichert.", 2000);
    await loadModels();
  };
  $("clearHistory").onclick = () => {
    Object.keys(localStorage).filter((k) => k.startsWith("venice-word.chat:")).forEach((k) => localStorage.removeItem(k));
    state.messages = [{ role: "system", content: "" }];
    chat().innerHTML = "";
    notice("Alle Chatverläufe gelöscht.", 2000);
  };
  $("model").onchange = (e) => { state.settings.model = e.target.value; saveSettings(); };
  $("web").onchange = (e) => { state.settings.web = e.target.value; saveSettings(); };
  $("track").onclick = async () => {
    const mode = await trackMode();
    await findTool("set_track_changes").run({ mode: mode && mode !== "Off" ? "off" : "all" }).catch((e) => notice(e.message));
    refreshTrackButton();
  };
  // Citations jump to the referenced paragraphs.
  chat().addEventListener("click", (e) => {
    const a = e.target.closest("a.cite");
    if (!a) return;
    e.preventDefault();
    findTool("select").run({ paragraph_index: +a.dataset.p, end_index: +a.dataset.e }).catch((err) => notice(err.message));
  });
}

Office.onReady(async () => {
  loadSettings();
  state.docKey = "venice-word.chat:" + (Office.context.document?.url || "unbenannt");
  wire();
  $("web").value = state.settings.web;
  renderChips();
  refreshTrackButton();
  restoreChat();
  if (!state.settings.apiKey) { openSettings(); notice("Willkommen! Venice-API-Schlüssel eintragen, um zu starten.", 0); }
  await loadModels();
});
