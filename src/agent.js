// Tool-calling loop: model ↔ Word tools, with context compaction for long sessions.
import { stripThinking } from "./venice.js";

const MAX_STEPS = 40;
const MAX_TOOL_RESULT = 40000;

export async function runAgent({ client, model, messages, tools, execTool, veniceParameters, contextTokens = 32000, signal, onDelta, onTool, onCitations, onCompact }) {
  let compacted = false;
  for (let step = 0; step < MAX_STEPS; step++) {
    if (estimateTokens(messages) > contextTokens * 0.7) {
      // Summarise once per turn; within a single long turn only old tool results can shrink.
      if (!compacted) compacted = await compact({ client, model, messages, signal }).catch(() => false);
      if (estimateTokens(messages) > contextTokens * 0.7) shrinkToolResults(messages);
      onCompact?.();
    }
    const { message, citations } = await client.streamChat(
      { model, messages, tools, tool_choice: "auto", venice_parameters: veniceParameters },
      { signal, onDelta },
    );
    message.content = stripThinking(message.content) || (message.tool_calls ? null : "");
    messages.push(message);
    if (citations?.length) onCitations?.(citations);
    if (!message.tool_calls) return message;

    for (const call of message.tool_calls) {
      if (signal?.aborted) throw new DOMException("Abgebrochen", "AbortError");
      let args, result;
      try { args = JSON.parse(call.function.arguments || "{}"); } catch { result = { error: "Argumente sind kein gültiges JSON." }; }
      if (!result) {
        onTool?.({ phase: "start", call, args });
        try { result = await execTool(call.function.name, args); } catch (e) { result = { error: e.message || String(e) }; }
        onTool?.({ phase: "end", call, args, result });
      }
      messages.push({ role: "tool", tool_call_id: call.id, content: clip(JSON.stringify(result ?? { ok: true })) });
    }
  }
  throw new Error(`Nach ${MAX_STEPS} Schritten abgebrochen.`);
}

const clip = (s) => (s.length > MAX_TOOL_RESULT ? s.slice(0, MAX_TOOL_RESULT) + `… [gekürzt, ${s.length} Zeichen – Bereich eingrenzen]` : s);

export const estimateTokens = (messages) => Math.ceil(JSON.stringify(messages).length / 3.5);

// Index of the last user message: everything between the system prompt and it can be summarised
// without splitting an assistant tool_call from its tool results.
export function compactionCut(messages) {
  for (let i = messages.length - 1; i > 0; i--) if (messages[i].role === "user") return i > 1 ? i : -1;
  return -1;
}

export async function compact({ client, model, messages, signal }) {
  const cut = compactionCut(messages);
  if (cut < 0) return false;
  const transcript = messages.slice(1, cut).map((m) => {
    const tools = m.tool_calls ? ` [Werkzeuge: ${m.tool_calls.map((c) => c.function.name).join(", ")}]` : "";
    const text = typeof m.content === "string" ? m.content : JSON.stringify(m.content ?? "");
    return `${m.role}${tools}: ${text.slice(0, 3000)}`;
  }).join("\n");
  const r = await client.chat({
    model,
    messages: [
      { role: "system", content: "Summarize this conversation between a user and a Word assistant. Keep every decision, instruction, open task, document fact and edit that was made (with paragraph numbers). Be concise. Use the user's language." },
      { role: "user", content: transcript },
    ],
    venice_parameters: { include_venice_system_prompt: false },
  }, signal);
  const summary = stripThinking(r.choices?.[0]?.message?.content);
  if (!summary) return false;
  messages.splice(1, cut - 1,
    { role: "user", content: `[Zusammenfassung des bisherigen Gesprächs]\n${summary}` },
    { role: "assistant", content: "Verstanden, ich mache auf dieser Grundlage weiter." });
  return true;
}

// Fallback when one turn alone is too long: shorten old tool results, keep the most recent ones.
export function shrinkToolResults(messages, keepLast = 6) {
  messages.slice(0, -keepLast).forEach((m) => {
    if (m.role === "tool" && m.content.length > 600) m.content = m.content.slice(0, 500) + "… [gekürzt]";
  });
}

// After an abort, every tool_call still needs a tool result or the next request is rejected.
export function closeDanglingToolCalls(messages) {
  const i = messages.findLastIndex((m) => m.role === "assistant" && m.tool_calls);
  if (i < 0) return;
  const answered = new Set(messages.slice(i + 1).filter((m) => m.role === "tool").map((m) => m.tool_call_id));
  for (const c of messages[i].tool_calls) {
    if (!answered.has(c.id)) messages.push({ role: "tool", tool_call_id: c.id, content: '{"error":"Vom Nutzer abgebrochen"}' });
  }
}
