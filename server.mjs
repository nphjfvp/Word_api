// Dev server: serves the add-in over HTTPS (Office requires it) and proxies /venice/* to the Venice API,
// so the task pane never depends on CORS headers from api.venice.ai.
import https from "node:https";
import http from "node:http";
import { readFile } from "node:fs/promises";
import { extname, join, normalize, sep } from "node:path";
import { fileURLToPath } from "node:url";

const ROOT = fileURLToPath(new URL(".", import.meta.url));
const PORT = Number(process.env.PORT || 3000);
const UPSTREAM = "https://api.venice.ai/api/v1";
const PUBLIC = ["src", "assets", "README.md", "manifest.xml"];
const TYPES = { ".html": "text/html", ".js": "text/javascript", ".mjs": "text/javascript", ".css": "text/css",
  ".png": "image/png", ".svg": "image/svg+xml", ".json": "application/json", ".md": "text/markdown", ".xml": "text/xml" };

function proxy(req, res) {
  const target = UPSTREAM + req.url.slice("/venice".length);
  const headers = { "content-type": req.headers["content-type"] || "application/json" };
  if (req.headers.authorization) headers.authorization = req.headers.authorization;
  const up = https.request(target, { method: req.method, headers }, (upRes) => {
    res.writeHead(upRes.statusCode, { "content-type": upRes.headers["content-type"] || "application/json", "cache-control": "no-cache" });
    upRes.pipe(res);
  });
  up.on("error", (e) => { res.writeHead(502, { "content-type": "application/json" }); res.end(JSON.stringify({ error: `Proxy: ${e.message}` })); });
  req.pipe(up);
}

async function handler(req, res) {
  if (req.url.startsWith("/venice/")) return proxy(req, res);
  const path = normalize(join(ROOT, decodeURIComponent(req.url.split("?")[0])));
  const rel = path.slice(ROOT.length);
  if (!path.startsWith(ROOT) || !PUBLIC.some((p) => rel === p || rel.startsWith(p + sep))) {
    res.writeHead(404); return res.end("Not found");
  }
  try {
    const body = await readFile(path);
    res.writeHead(200, { "content-type": TYPES[extname(path)] || "application/octet-stream", "cache-control": "no-cache" });
    res.end(body);
  } catch {
    res.writeHead(404); res.end("Not found");
  }
}

let server;
try {
  const devCerts = (await import("office-addin-dev-certs")).default;
  server = https.createServer(await devCerts.getHttpsServerOptions(), handler);
} catch (e) {
  // Word only loads https add-ins; plain http is useful for automated tests only.
  console.warn(`HTTPS-Zertifikate nicht verfügbar (${e.message}). Starte nur HTTP – für Word "npx office-addin-dev-certs install" ausführen.`);
  server = http.createServer(handler);
}
server.listen(PORT, "localhost", () => console.log(`Venice for Word läuft auf ${server instanceof https.Server ? "https" : "http"}://localhost:${PORT}/src/taskpane.html`));
