// Minimal client for the OpenAI-compatible Venice API (https://docs.venice.ai).

export class Venice {
  constructor({ baseUrl, apiKey }) {
    this.baseUrl = baseUrl.replace(/\/$/, "");
    this.apiKey = apiKey;
  }

  async request(path, { method = "GET", body, signal } = {}) {
    if (!this.apiKey) throw new Error("Kein Venice-API-Schlüssel hinterlegt (Einstellungen ⚙).");
    const res = await fetch(this.baseUrl + path, {
      method,
      signal,
      headers: { "Content-Type": "application/json", Authorization: `Bearer ${this.apiKey}` },
      body: body && JSON.stringify(body),
    });
    if (!res.ok) {
      const text = await res.text();
      let msg = text;
      try { const j = JSON.parse(text); msg = j.error?.message || j.error || j.message || text; } catch {}
      throw new Error(`Venice-API ${res.status}: ${typeof msg === "string" ? msg : JSON.stringify(msg)}`);
    }
    return res;
  }

  async listModels(type = "text") {
    return (await (await this.request(`/models?type=${type}`)).json()).data || [];
  }

  async chat(body, signal) {
    return (await this.request("/chat/completions", { method: "POST", body: { ...body, stream: false }, signal })).json();
  }

  // Streams one assistant turn; returns the assembled assistant message plus any web citations.
  async streamChat(body, { signal, onDelta } = {}) {
    const res = await this.request("/chat/completions", { method: "POST", body: { ...body, stream: true }, signal });
    const acc = newAccumulator();
    for await (const chunk of parseSSE(res.body)) {
      const delta = addChunk(acc, chunk);
      if (delta) onDelta?.(delta);
    }
    return finish(acc);
  }

  async generateImage({ model, prompt, width = 1024, height = 768 }) {
    const res = await this.request("/image/generate", {
      method: "POST",
      body: { model, prompt, width, height, format: "png", return_binary: false, safe_mode: false, hide_watermark: true },
    });
    const j = await res.json();
    const img = j.images?.[0] ?? j.data?.[0]?.b64_json;
    if (!img) throw new Error("Venice hat kein Bild geliefert.");
    return img.replace(/^data:image\/\w+;base64,/, "");
  }
}

// Server-sent events → JSON chunks.
export async function* parseSSE(stream) {
  const reader = stream.getReader();
  const decoder = new TextDecoder();
  let buf = "";
  for (;;) {
    const { done, value } = await reader.read();
    buf += decoder.decode(value || new Uint8Array(), { stream: !done });
    let nl;
    while ((nl = buf.indexOf("\n")) >= 0) {
      const line = buf.slice(0, nl).trim();
      buf = buf.slice(nl + 1);
      if (!line.startsWith("data:")) continue;
      const data = line.slice(5).trim();
      if (data === "[DONE]") return;
      try { yield JSON.parse(data); } catch { /* keep-alive or partial garbage */ }
    }
    if (done) return;
  }
}

export function newAccumulator() {
  return { content: "", toolCalls: [], citations: [], finishReason: null, usage: null };
}

// Merges one streamed chunk (content + tool_call deltas) and returns the new visible text, if any.
export function addChunk(acc, chunk) {
  const cites = chunk.venice_parameters?.web_search_citations;
  if (cites?.length) acc.citations = cites;
  if (chunk.usage) acc.usage = chunk.usage;
  const choice = chunk.choices?.[0];
  if (!choice) return "";
  if (choice.finish_reason) acc.finishReason = choice.finish_reason;
  const d = choice.delta || choice.message || {};
  for (const tc of d.tool_calls || []) {
    const i = tc.index ?? acc.toolCalls.length;
    const slot = (acc.toolCalls[i] ||= { id: "", type: "function", function: { name: "", arguments: "" } });
    if (tc.id) slot.id = tc.id;
    if (tc.function?.name) slot.function.name += tc.function.name;
    if (tc.function?.arguments) slot.function.arguments += typeof tc.function.arguments === "string" ? tc.function.arguments : JSON.stringify(tc.function.arguments);
  }
  if (d.content) { acc.content += d.content; return d.content; }
  return "";
}

export function finish(acc) {
  const message = { role: "assistant", content: acc.content || null };
  const calls = acc.toolCalls.filter(Boolean);
  if (calls.length) message.tool_calls = calls.map((c, i) => ({ ...c, id: c.id || `call_${Date.now()}_${i}` }));
  return { message, citations: acc.citations, finishReason: acc.finishReason, usage: acc.usage };
}

// Reasoning models may emit <think>…</think>; never show or persist it.
export const stripThinking = (s) => (s || "").replace(/<think>[\s\S]*?(<\/think>|$)/g, "").trimStart();
