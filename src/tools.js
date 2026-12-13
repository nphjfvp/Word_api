/* global Word, Office */
// Word tools the model can call. Every tool takes JSON args and returns JSON-serialisable data.
// Paragraph indices refer to document.body.paragraphs (0-based, table cells included).

const int = (description) => ({ type: "integer", description });
const str = (description, extra) => ({ type: "string", description, ...extra });
const bool = (description) => ({ type: "boolean", description });
const obj = (properties, required = []) => ({ type: "object", properties, required });

const TARGET = {
  paragraph_index: int("Paragraph index from get_document. Omit to use the user's current selection (or, with find, the whole document)."),
  end_index: int("Optional last paragraph index to span a range of paragraphs."),
  find: str("Exact text inside the target to act on (copy it verbatim from get_document)."),
  occurrence: int("Which match of find to use, 0-based (default 0)."),
};

const run = (fn) => Word.run(async (ctx) => { const r = await fn(ctx); await ctx.sync(); return r ?? { ok: true }; });

function need(version) {
  if (!Office.context.requirements.isSetSupported("WordApi", version)) throw new Error(`Diese Word-Version unterstützt das nicht (WordApi ${version} nötig).`);
}

async function loadParas(ctx, props = "text") {
  const ps = ctx.document.body.paragraphs;
  ps.load(props);
  await ctx.sync();
  return ps.items;
}

function at(items, i) {
  if (!Number.isInteger(i) || i < 0 || i >= items.length) throw new Error(`Absatz ${i} existiert nicht (gültig: 0–${items.length - 1}). Rufe get_document erneut auf.`);
  return items[i];
}

// Word's search is limited to 255 characters: longer text is located by its start and end.
async function findIn(ctx, scope, rawFind, occurrence = 0) {
  const opts = { matchCase: true };
  const find = rawFind.replace(/\^/g, "^^"); // Word search treats ^ as a control prefix
  let range;
  if (find.length <= 250) {
    const r = scope.search(find, opts);
    r.load("items");
    await ctx.sync();
    range = r.items[occurrence];
  } else {
    const h = scope.search(find.slice(0, 200), opts), t = scope.search(find.slice(-200), opts);
    h.load("items"); t.load("items");
    await ctx.sync();
    range = h.items[occurrence] && t.items[occurrence] && h.items[occurrence].expandTo(t.items[occurrence]);
  }
  if (!range) throw new Error(`Text nicht gefunden: "${rawFind.slice(0, 80)}". Exakt aus get_document kopieren.`);
  return range;
}

async function resolveRange(ctx, a = {}) {
  if (a.paragraph_index == null) {
    return a.find ? findIn(ctx, ctx.document.body, a.find, a.occurrence) : ctx.document.getSelection();
  }
  const items = await loadParas(ctx);
  let range = at(items, a.paragraph_index).getRange("Content");
  if (a.end_index != null) range = range.expandTo(at(items, a.end_index).getRange("Content"));
  return a.find ? findIn(ctx, range, a.find, a.occurrence) : range;
}

const builtinStyles = () => Object.values(Word.BuiltInStyleName || Word.Style || {});
function applyStyle(p, style) {
  if (!style) return;
  const key = style.replace(/\s+/g, "").toLowerCase();
  const builtin = builtinStyles().find((b) => typeof b === "string" && b.toLowerCase() === key);
  if (builtin) p.styleBuiltIn = builtin; else p.style = style;
}

// ---------- markdown → Word blocks ----------

export function parseInline(text) {
  const runs = [];
  const re = /\*\*([^*]+)\*\*|\*([^*\s][^*]*)\*|`([^`]+)`|\[([^\]]+)\]\(([^)\s]+)\)/g;
  let last = 0, m;
  while ((m = re.exec(text))) {
    if (m.index > last) runs.push({ text: text.slice(last, m.index) });
    if (m[1]) runs.push({ text: m[1], bold: true });
    else if (m[2]) runs.push({ text: m[2], italic: true });
    else if (m[3]) runs.push({ text: m[3], code: true });
    else runs.push({ text: m[4], link: m[5] });
    last = re.lastIndex;
  }
  if (last < text.length) runs.push({ text: text.slice(last) });
  return runs.length ? runs : [{ text: "" }];
}

export function markdownToBlocks(md) {
  const blocks = [];
  const lines = md.replace(/\r/g, "").split("\n");
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    if (!line.trim()) continue;
    if (/^\s*\|.*\|\s*$/.test(line)) {
      const rows = [];
      for (; i < lines.length && /^\s*\|.*\|\s*$/.test(lines[i]); i++) {
        if (/^\s*\|[\s:|-]+\|\s*$/.test(lines[i])) continue; // separator row
        rows.push(lines[i].trim().slice(1, -1).split("|").map((c) => c.trim().replace(/\*\*/g, "")));
      }
      i--;
      const cols = Math.max(...rows.map((r) => r.length));
      blocks.push({ type: "table", rows: rows.map((r) => [...r, ...Array(cols - r.length).fill("")]) });
      continue;
    }
    let m, style = null, text = line.trim();
    const depth = Math.min(3, Math.floor((line.match(/^ */)[0].length) / 2) + 1);
    const suffix = depth > 1 ? String(depth) : "";
    if ((m = line.match(/^(#{1,6})\s+(.*)$/))) { style = "Heading" + m[1].length; text = m[2]; }
    else if ((m = line.match(/^\s*[-*+]\s+(.*)$/))) { style = "ListBullet" + suffix; text = m[1]; }
    else if ((m = line.match(/^\s*\d+[.)]\s+(.*)$/))) { style = "ListNumber" + suffix; text = m[1]; }
    else if ((m = line.match(/^>\s?(.*)$/))) { style = "Quote"; text = m[1]; }
    blocks.push({ type: "p", style, runs: parseInline(text) });
  }
  return blocks;
}

// Inserts blocks; plain paragraphs take the anchor's body style (headings/lists fall back to Normal).
async function insertBlocks(ctx, blocks, location, anchor) {
  let ref;
  if (location === "start_of_document") ref = ctx.document.body.paragraphs.getFirst();
  else if (location === "end_of_document") ref = ctx.document.body.paragraphs.getLast();
  else ref = anchor.paragraphs ? anchor.paragraphs.getFirst() : anchor;
  ref.load("style,styleBuiltIn,isListItem");
  await ctx.sync();
  const plainStyle = /^(Heading|Title|Subtitle|List|Quote)/.test(ref.styleBuiltIn) || ref.isListItem ? "Normal" : ref.style;

  let cursor = location === "start_of_document" || location === "end_of_document" ? ctx.document.body : anchor;
  let how = { start_of_document: "Start", end_of_document: "End", before: "Before" }[location] || "After";
  const plain = [];
  for (const b of blocks) {
    let item;
    if (b.type === "table") {
      item = cursor.insertTable(b.rows.length, b.rows[0].length, how, b.rows);
      item.headerRowCount = 1;
      if (Word.BuiltInStyleName?.gridTable4_Accent1) item.styleBuiltIn = Word.BuiltInStyleName.gridTable4_Accent1;
    } else {
      item = cursor.insertParagraph("", how);
      if (b.style) applyStyle(item, b.style); else { applyStyle(item, plainStyle); plain.push(item); }
      for (const r of b.runs) {
        if (!r.text) continue;
        const rr = item.insertText(r.text, "End");
        rr.font.bold = !!r.bold;
        rr.font.italic = !!r.italic;
        if (r.code) rr.font.name = "Consolas";
        if (r.link) rr.hyperlink = r.link;
      }
    }
    // After the first block everything follows the previously inserted one.
    if (how === "Start" || how === "Before") { cursor = item; how = "After"; }
    else if (how === "End") { /* keep appending to body */ }
    else cursor = item;
  }
  plain.forEach((p) => p.load("isListItem"));
  await ctx.sync();
  plain.filter((p) => p.isListItem).forEach((p) => p.detachFromList());
  return blocks.length;
}

// ---------- tool definitions ----------

export const TOOLS = [
  {
    name: "get_document",
    description: "Read the document: one line per paragraph as `[index] {style} text`. Call this before answering questions about or editing the document. Large documents are abbreviated – then read ranges with start_index/end_index.",
    parameters: obj({ start_index: int("First paragraph (default 0)."), end_index: int("Last paragraph (default: last).") }),
    run: (a) => run(async (ctx) => {
      const items = await loadParas(ctx, "text,style,isListItem,tableNestingLevel");
      const s = Math.max(0, a.start_index ?? 0), e = Math.min(items.length - 1, a.end_index ?? items.length - 1);
      const slice = items.slice(s, e + 1);
      const total = slice.reduce((n, p) => n + p.text.length, 0);
      const ranged = a.start_index != null || a.end_index != null;
      const max = !ranged && total > 60000 ? 200 : Infinity;
      const content = slice.map((p, k) => {
        const tags = [p.style, p.isListItem && "Liste", p.tableNestingLevel > 0 && "Tabelle"].filter(Boolean).join(", ");
        const t = p.text.length > max ? p.text.slice(0, max) + " …[gekürzt]" : p.text;
        return `[${s + k}] {${tags}} ${t}`;
      }).join("\n");
      const info = { paragraph_count: items.length, range: [s, e], content };
      if (max !== Infinity) info.note = "Absätze gekürzt. Für den vollen Text get_document mit start_index/end_index aufrufen.";
      if (Office.context.requirements.isSetSupported("WordApi", "1.4")) {
        ctx.document.load("changeTrackingMode");
        const comments = ctx.document.body.getComments(); comments.load("items");
        await ctx.sync();
        info.change_tracking = ctx.document.changeTrackingMode;
        info.comment_count = comments.items.length;
      }
      return info;
    }),
  },
  {
    name: "get_selection",
    description: "Get the text the user has selected and which paragraphs it spans.",
    parameters: obj({}),
    run: () => selectionInfo(),
  },
  {
    name: "search_document",
    description: "Find paragraphs containing a text or regular expression. Returns paragraph indices with snippets.",
    parameters: obj({ query: str("Text or regex to search for."), regex: bool("Treat query as a JavaScript regular expression."), case_sensitive: bool("Default false.") }, ["query"]),
    run: (a) => run(async (ctx) => {
      const items = await loadParas(ctx);
      const flags = a.case_sensitive ? "g" : "gi";
      const re = new RegExp(a.regex ? a.query : a.query.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), flags);
      const hits = [];
      items.forEach((p, i) => {
        for (const m of p.text.matchAll(re)) {
          hits.push({ paragraph_index: i, match: m[0], snippet: p.text.slice(Math.max(0, m.index - 60), m.index + m[0].length + 60) });
          if (hits.length >= 100) break;
        }
      });
      return { count: hits.length, hits: hits.slice(0, 100) };
    }),
  },
  {
    name: "edit_text",
    description: "Replace text in place, keeping surrounding formatting. Prefer small, precise edits (find = the exact words to change) so tracked changes stay minimal. Without find, the whole paragraph (or selection) is replaced. Use replace \"\" to delete text.",
    parameters: obj({
      edits: { type: "array", items: obj({ ...TARGET, replace: str("New text.") }, ["replace"]) },
    }, ["edits"]),
    run: async (a) => {
      const results = [];
      for (const e of a.edits) {
        try {
          await run(async (ctx) => (await resolveRange(ctx, e)).insertText(e.replace, "Replace") && null);
          results.push({ ok: true, paragraph_index: e.paragraph_index });
        } catch (err) { results.push({ ok: false, paragraph_index: e.paragraph_index, error: err.message }); }
      }
      return { results };
    },
  },
  {
    name: "insert_content",
    description: "Insert new content written in Markdown: # headings, - bullets, 1. numbered lists, > quotes, | tables |, **bold**, *italic*, [links](url). New content uses the document's own styles.",
    parameters: obj({
      markdown: str("Content to insert."),
      location: str("Where to insert relative to paragraph_index (or the selection if omitted).", { enum: ["after", "before", "replace", "start_of_document", "end_of_document"] }),
      paragraph_index: int("Anchor paragraph. Omit to use the selection."),
      end_index: int("With location=replace: last paragraph to replace."),
    }, ["markdown", "location"]),
    run: (a) => run(async (ctx) => {
      const blocks = markdownToBlocks(a.markdown);
      if (!blocks.length) throw new Error("Kein Inhalt.");
      let anchor = null;
      if (!a.location.endsWith("_document")) {
        if (a.paragraph_index == null) anchor = ctx.document.getSelection();
        else {
          const items = await loadParas(ctx);
          anchor = at(items, a.location === "replace" && a.end_index != null ? a.end_index : a.paragraph_index);
          if (a.location === "replace") anchor = at(items, a.paragraph_index).getRange("Whole").expandTo(anchor.getRange("Whole"));
        }
      }
      if (a.location === "replace" && blocks.length === 1 && blocks[0].type === "p" && !blocks[0].style && a.paragraph_index == null) {
        // Replace selected words inline instead of creating a new paragraph.
        let r = null;
        for (const run of blocks[0].runs.filter((x) => x.text)) {
          r = r ? r.insertText(run.text, "After") : anchor.insertText(run.text, "Replace");
          r.font.bold = !!run.bold; r.font.italic = !!run.italic;
          if (run.link) r.hyperlink = run.link;
        }
        return { inserted: 1 };
      }
      const n = await insertBlocks(ctx, blocks, a.location === "replace" ? "after" : a.location, anchor);
      if (a.location === "replace") anchor.delete();
      return { inserted_blocks: n, note: "Absatzindizes haben sich verschoben – bei Bedarf get_document erneut aufrufen." };
    }),
  },
  {
    name: "delete_paragraphs",
    description: "Delete whole paragraphs start_index..end_index (inclusive).",
    parameters: obj({ start_index: int("First paragraph."), end_index: int("Last paragraph (default start_index).") }, ["start_index"]),
    risky: (a) => (a.end_index ?? a.start_index) - a.start_index >= 5 && `${(a.end_index ?? a.start_index) - a.start_index + 1} Absätze löschen`,
    run: (a) => run(async (ctx) => {
      const items = await loadParas(ctx);
      at(items, a.start_index).getRange("Whole").expandTo(at(items, a.end_index ?? a.start_index).getRange("Whole")).delete();
      return { deleted: (a.end_index ?? a.start_index) - a.start_index + 1 };
    }),
  },
  {
    name: "format_text",
    description: "Format text (character) and/or paragraphs. Target a paragraph range, an exact text (find) or the selection. Only given properties change.",
    parameters: obj({
      ...TARGET,
      bold: bool(""), italic: bool(""), underline: bool(""), strikethrough: bool(""),
      font_name: str(""), font_size: { type: "number" }, color: str("e.g. #C00000 or red"),
      highlight_color: str("e.g. yellow, #FFFF00, or none to remove"),
      style: str("Paragraph style, e.g. Heading 1, Normal, Title, Quote, List Bullet or a custom style name."),
      alignment: str("", { enum: ["left", "centered", "right", "justified"] }),
      line_spacing: { type: "number", description: "Points (12 = single at 12pt)." },
      space_before: { type: "number" }, space_after: { type: "number" },
      left_indent: { type: "number" }, first_line_indent: { type: "number" },
    }),
    run: (a) => run(async (ctx) => {
      const range = await resolveRange(ctx, a);
      const f = range.font;
      if (a.bold != null) f.bold = a.bold;
      if (a.italic != null) f.italic = a.italic;
      if (a.underline != null) f.underline = a.underline ? "Single" : "None";
      if (a.strikethrough != null) f.strikeThrough = a.strikethrough;
      if (a.font_name) f.name = a.font_name;
      if (a.font_size) f.size = a.font_size;
      if (a.color) f.color = a.color;
      if (a.highlight_color) f.highlightColor = a.highlight_color === "none" ? null : a.highlight_color;
      const paraProps = ["style", "alignment", "line_spacing", "space_before", "space_after", "left_indent", "first_line_indent"];
      if (paraProps.some((k) => a[k] != null)) {
        const ps = range.paragraphs; ps.load("items"); await ctx.sync();
        for (const p of ps.items) {
          if (a.style) applyStyle(p, a.style);
          if (a.alignment) p.alignment = a.alignment[0].toUpperCase() + a.alignment.slice(1);
          if (a.line_spacing != null) p.lineSpacing = a.line_spacing;
          if (a.space_before != null) p.spaceBefore = a.space_before;
          if (a.space_after != null) p.spaceAfter = a.space_after;
          if (a.left_indent != null) p.leftIndent = a.left_indent;
          if (a.first_line_indent != null) p.firstLineIndent = a.first_line_indent;
        }
      }
    }),
  },
  {
    name: "list_comments",
    description: "List comment threads with id, author, text, replies, resolved state, the anchored text and its paragraph index.",
    parameters: obj({ include_resolved: bool("Default false.") }),
    run: (a) => run(async (ctx) => {
      need("1.4");
      const cs = ctx.document.body.getComments();
      cs.load("items/id,items/authorName,items/content,items/creationDate,items/resolved,items/replies/items/content,items/replies/items/authorName");
      const items = await loadParas(ctx);
      const ranges = cs.items.map((c) => { const r = c.getRange(); r.load("text"); return r; });
      await ctx.sync();
      const texts = items.map((p) => p.text);
      return cs.items.map((c, k) => ({
        id: c.id, author: c.authorName, date: c.creationDate, text: c.content, resolved: c.resolved,
        anchor_text: ranges[k].text,
        paragraph_index: texts.findIndex((t) => ranges[k].text && t.includes(ranges[k].text.slice(0, 80))),
        replies: c.replies.items.map((r) => ({ author: r.authorName, text: r.content })),
      })).filter((c) => a.include_resolved || !c.resolved);
    }),
  },
  {
    name: "add_comment",
    description: "Add a comment anchored to a paragraph, an exact text, or the selection.",
    parameters: obj({ ...TARGET, text: str("Comment text.") }, ["text"]),
    run: (a) => run(async (ctx) => { need("1.4"); const c = (await resolveRange(ctx, a)).insertComment(a.text); c.load("id"); await ctx.sync(); return { id: c.id }; }),
  },
  {
    name: "update_comment",
    description: "Reply to, resolve, reopen or delete a comment thread. After editing text for a comment, reply explaining what changed.",
    parameters: obj({ comment_id: str("Id from list_comments."), action: str("", { enum: ["reply", "resolve", "reopen", "delete"] }), text: str("Reply text (for reply).") }, ["comment_id", "action"]),
    run: (a) => run(async (ctx) => {
      need("1.4");
      const cs = ctx.document.body.getComments(); cs.load("items/id"); await ctx.sync();
      const c = cs.items.find((x) => x.id === a.comment_id);
      if (!c) throw new Error(`Kommentar ${a.comment_id} nicht gefunden.`);
      if (a.action === "reply") c.reply(a.text || "");
      else if (a.action === "delete") c.delete();
      else c.resolved = a.action === "resolve";
    }),
  },
  {
    name: "set_track_changes",
    description: "Turn Word's Track Changes on or off. Turn it on before editing when the user wants redlines / tracked changes / suggestions.",
    parameters: obj({ mode: str("", { enum: ["off", "all", "mine"] }) }, ["mode"]),
    run: (a) => run(async (ctx) => { need("1.4"); ctx.document.changeTrackingMode = { off: "Off", all: "TrackAll", mine: "TrackMineOnly" }[a.mode]; return { change_tracking: a.mode }; }),
  },
  {
    name: "list_tracked_changes",
    description: "List tracked changes (redlines) with index, type, author, date and text.",
    parameters: obj({}),
    run: () => run(async (ctx) => {
      need("1.6");
      const tc = ctx.document.body.getTrackedChanges(); tc.load("items/type,items/author,items/date,items/text"); await ctx.sync();
      return tc.items.map((t, index) => ({ index, type: t.type, author: t.author, date: t.date, text: t.text }));
    }),
  },
  {
    name: "review_tracked_changes",
    description: "Accept or reject tracked changes by index (from list_tracked_changes) or all at once if indices is omitted.",
    parameters: obj({ action: str("", { enum: ["accept", "reject"] }), indices: { type: "array", items: { type: "integer" } } }, ["action"]),
    risky: (a) => !a.indices?.length && `Alle Änderungen ${a.action === "accept" ? "annehmen" : "ablehnen"}`,
    run: (a) => run(async (ctx) => {
      need("1.6");
      const tc = ctx.document.body.getTrackedChanges(); tc.load("items"); await ctx.sync();
      if (!a.indices?.length) { a.action === "accept" ? tc.acceptAll() : tc.rejectAll(); return { count: tc.items.length }; }
      for (const i of a.indices) { const t = at(tc.items, i); a.action === "accept" ? t.accept() : t.reject(); }
      return { count: a.indices.length, note: "Indizes haben sich geändert – list_tracked_changes erneut aufrufen." };
    }),
  },
  {
    name: "read_document_parts",
    description: "Read parts not shown by get_document: tables (as cell grids with table_index), footnotes, endnotes, headers_footers, properties.",
    parameters: obj({ parts: { type: "array", items: { type: "string", enum: ["tables", "footnotes", "endnotes", "headers_footers", "properties"] } } }, ["parts"]),
    run: (a) => run(async (ctx) => {
      const out = {};
      const body = ctx.document.body;
      let tables, foot, end, secs, props;
      if (a.parts.includes("tables")) { tables = body.tables; tables.load("items/values,items/rowCount"); }
      if (a.parts.includes("footnotes")) { need("1.5"); foot = body.footnotes; foot.load("items/body/text"); }
      if (a.parts.includes("endnotes")) { need("1.5"); end = body.endnotes; end.load("items/body/text"); }
      if (a.parts.includes("properties")) { props = ctx.document.properties; props.load("title,subject,author,keywords,comments,lastAuthor,creationDate,lastSaveTime"); }
      if (a.parts.includes("headers_footers")) { secs = ctx.document.sections; secs.load("items"); }
      await ctx.sync();
      if (tables) out.tables = tables.items.map((t, table_index) => ({ table_index, rows: t.values }));
      if (foot) out.footnotes = foot.items.map((n, i) => ({ i, text: n.body.text }));
      if (end) out.endnotes = end.items.map((n, i) => ({ i, text: n.body.text }));
      if (props) out.properties = props.toJSON();
      if (secs) {
        const parts = secs.items.map((s) => ["Primary", "FirstPage", "EvenPages"].flatMap((type) => ["header", "footer"].map((kind) => {
          const b = kind === "header" ? s.getHeader(type) : s.getFooter(type); b.load("text"); return { kind, type, b };
        })));
        await ctx.sync();
        out.headers_footers = parts.map((list, section) => ({ section, ...Object.fromEntries(list.filter((x) => x.b.text.trim()).map((x) => [`${x.kind}_${x.type}`, x.b.text])) }));
      }
      return out;
    }),
  },
  {
    name: "update_table",
    description: "Change existing tables in place (table_index from read_document_parts): set cell texts, append rows, delete rows.",
    parameters: obj({
      table_index: int("Table index."),
      cells: { type: "array", items: obj({ row: int(""), column: int(""), text: str("") }, ["row", "column", "text"]) },
      add_rows: { type: "array", items: { type: "array", items: { type: "string" } }, description: "Rows to append at the end." },
      delete_rows: { type: "array", items: { type: "integer" }, description: "Row indices to delete." },
    }, ["table_index"]),
    run: (a) => run(async (ctx) => {
      const ts = ctx.document.body.tables; ts.load("items/rowCount"); await ctx.sync();
      const t = at(ts.items, a.table_index);
      for (const c of a.cells || []) t.getCell(c.row, c.column).value = c.text;
      if (a.delete_rows?.length) { t.rows.load("items"); await ctx.sync(); [...a.delete_rows].sort((x, y) => y - x).forEach((r) => at(t.rows.items, r).delete()); }
      if (a.add_rows?.length) t.addRows("End", a.add_rows.length, a.add_rows);
    }),
  },
  {
    name: "insert_note",
    description: "Insert a footnote or endnote at the end of the target text.",
    parameters: obj({ ...TARGET, text: str("Note text."), kind: str("", { enum: ["footnote", "endnote"] }) }, ["text"]),
    run: (a) => run(async (ctx) => { need("1.5"); const r = await resolveRange(ctx, a); a.kind === "endnote" ? r.insertEndnote(a.text) : r.insertFootnote(a.text); }),
  },
  {
    name: "set_header_footer",
    description: "Set or append text in the header or footer of every section.",
    parameters: obj({ kind: str("", { enum: ["header", "footer"] }), text: str(""), type: str("Default primary.", { enum: ["primary", "first_page", "even_pages"] }), mode: str("Default replace.", { enum: ["replace", "append"] }) }, ["kind", "text"]),
    run: (a) => run(async (ctx) => {
      const secs = ctx.document.sections; secs.load("items"); await ctx.sync();
      const type = { primary: "Primary", first_page: "FirstPage", even_pages: "EvenPages" }[a.type || "primary"];
      for (const s of secs.items) (a.kind === "footer" ? s.getFooter(type) : s.getHeader(type)).insertText(a.text, a.mode === "append" ? "End" : "Replace");
    }),
  },
  {
    name: "select",
    description: "Select and scroll to a paragraph or text in the document (navigation for the user).",
    parameters: obj(TARGET),
    run: (a) => run(async (ctx) => (await resolveRange(ctx, a)).select() && null),
  },
  {
    name: "insert_image",
    description: "Generate an image with Venice from a prompt and insert it as its own paragraph.",
    parameters: obj({
      prompt: str("Detailed image description."),
      location: str("", { enum: ["after", "before", "end_of_document"] }),
      paragraph_index: int("Anchor paragraph (default: selection)."),
      width: int("Pixel width (default 1024)."), height: int("Pixel height (default 768)."),
    }, ["prompt"]),
    run: async (a, env) => {
      const b64 = await env.venice.generateImage({ model: env.imageModel, prompt: a.prompt, width: a.width, height: a.height });
      return run(async (ctx) => {
        const loc = a.location || "after";
        let p;
        if (loc === "end_of_document") p = ctx.document.body.insertParagraph("", "End");
        else {
          const anchor = a.paragraph_index == null ? ctx.document.getSelection() : at(await loadParas(ctx), a.paragraph_index);
          p = anchor.insertParagraph("", loc === "before" ? "Before" : "After");
        }
        const pic = p.insertInlinePictureFromBase64(b64, "Start");
        pic.lockAspectRatio = true;
        pic.width = 440;
        pic.altTextDescription = a.prompt;
        p.alignment = "Centered";
        return { inserted: true };
      });
    },
  },
  {
    name: "run_word_js",
    description: "Escape hatch for anything the other tools cannot do (page/section breaks, fields, table of contents, bookmarks, content controls, page setup, lists, styles, etc.). Runs the async body of `(context, Word) => {...}` inside Word.run with the Office.js Word API. Load properties and `await context.sync()` before reading them; `return` a JSON-serialisable result. The user must approve the code.",
    parameters: obj({ code: str("JavaScript function body."), explanation: str("One sentence for the user: what the code does.") }, ["code", "explanation"]),
    risky: (a) => a.explanation || "JavaScript in Word ausführen",
    run: (a) => Word.run(async (ctx) => {
      const AsyncFunction = Object.getPrototypeOf(async () => {}).constructor;
      const result = await new AsyncFunction("context", "Word", a.code)(ctx, Word);
      await ctx.sync();
      return result === undefined ? { ok: true } : JSON.parse(JSON.stringify(result));
    }),
  },
];

export const toolSchemas = () => TOOLS.map((t) => ({ type: "function", function: { name: t.name, description: t.description, parameters: t.parameters } }));
export const findTool = (name) => TOOLS.find((t) => t.name === name);

// Selected text plus the paragraph indices it touches (used for every user turn).
export function selectionInfo() {
  return Word.run(async (ctx) => {
    const sel = ctx.document.getSelection(); sel.load("text");
    const ps = ctx.document.body.paragraphs; ps.load("text");
    await ctx.sync();
    const rel = ps.items.length <= 5000 ? ps.items.map((p) => p.getRange("Whole").compareLocationWith(sel)) : [];
    await ctx.sync();
    const idx = rel.flatMap((r, i) => (["Before", "After", "AdjacentBefore", "AdjacentAfter", "Unrelated"].includes(r.value) ? [] : [i]));
    return { text: sel.text, paragraph_start: idx[0] ?? null, paragraph_end: idx.at(-1) ?? null, paragraph_count: ps.items.length };
  });
}
