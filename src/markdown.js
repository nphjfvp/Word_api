// Safe Markdown → HTML for chat bubbles. Everything is escaped first; model output may echo document text.

const esc = (s) => s.replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]);

export function inline(s) {
  return esc(s)
    .replace(/`([^`]+)`/g, "<code>$1</code>")
    .replace(/\*\*([^*]+)\*\*/g, "<strong>$1</strong>")
    .replace(/(^|[^*])\*([^*\s][^*]*)\*/g, "$1<em>$2</em>")
    .replace(/\[([^\]]+)\]\((https?:\/\/[^)\s]+)\)/g, '<a href="$2" target="_blank" rel="noopener">$1</a>')
    // Paragraph citations like [¶12] or [¶12-14] become links that select the text in Word.
    .replace(/\[¶\s?(\d+)(?:\s?[–-]\s?(\d+))?\]/g, (_, a, b) => `<a href="#" class="cite" data-p="${a}" data-e="${b || a}">¶${a}${b ? "–" + b : ""}</a>`);
}

export function renderMarkdown(md) {
  const out = [];
  let list = null, code = null, table = null;
  const close = () => {
    if (list) { out.push(`</${list}>`); list = null; }
    if (table) { out.push(`<table>${table.join("")}</table>`); table = null; }
  };
  for (const line of (md || "").replace(/\r/g, "").split("\n")) {
    if (line.trim().startsWith("```")) {
      if (code) { out.push(`<pre><code>${esc(code.join("\n"))}</code></pre>`); code = null; } else { close(); code = []; }
      continue;
    }
    if (code) { code.push(line); continue; }
    let m;
    if (/^\s*\|.*\|\s*$/.test(line)) {
      if (list) close();
      if (/^\s*\|[\s:|-]+\|\s*$/.test(line)) continue;
      table ||= [];
      const tag = table.length ? "td" : "th";
      table.push(`<tr>${line.trim().slice(1, -1).split("|").map((c) => `<${tag}>${inline(c.trim())}</${tag}>`).join("")}</tr>`);
    } else if ((m = line.match(/^(#{1,6})\s+(.*)/))) {
      close(); out.push(`<h4>${inline(m[2])}</h4>`);
    } else if ((m = line.match(/^\s*([-*+]|\d+[.)])\s+(.*)/))) {
      const tag = /\d/.test(m[1]) ? "ol" : "ul";
      if (table) close();
      if (list !== tag) { if (list) out.push(`</${list}>`); out.push(`<${tag}>`); list = tag; }
      out.push(`<li>${inline(m[2])}</li>`);
    } else if (!line.trim()) {
      close();
    } else {
      close(); out.push(`<p>${inline(line)}</p>`);
    }
  }
  if (code) out.push(`<pre><code>${esc(code.join("\n"))}</code></pre>`);
  close();
  return out.join("");
}
