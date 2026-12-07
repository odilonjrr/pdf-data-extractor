// Servidor local (opcional): `npm start` e abra http://localhost:3000 (rode a partir da pasta do projeto)
// Fica fora da raiz de propósito: a Vercel trata um server.js na raiz como o app inteiro.
// Na Vercel a pasta public/ vira o site e api/extrair.js vira a função.
import http from "node:http";
import { readFile } from "node:fs/promises";
import { existsSync, readFileSync } from "node:fs";
import path from "node:path";

// Carrega .env simples, se existir
if (existsSync(".env")) {
  for (const linha of readFileSync(".env", "utf8").split(/\r?\n/)) {
    const m = linha.match(/^\s*([A-Z_]+)\s*=\s*(.*)\s*$/);
    if (m && !process.env[m[1]]) process.env[m[1]] = m[2];
  }
}
const { default: extrair } = await import("../api/extrair.js");

const PUBLIC = path.resolve("public");
const TIPOS = { ".html": "text/html; charset=utf-8", ".js": "text/javascript; charset=utf-8",
  ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document", ".css": "text/css" };

http.createServer(async (req, res) => {
  // adaptador mínimo no formato das funções da Vercel
  res.status = (c) => { res.statusCode = c; return res; };
  res.json = (o) => { res.setHeader("Content-Type", "application/json"); res.end(JSON.stringify(o)); };

  if (req.url.startsWith("/api/extrair")) {
    let tam = 0; const partes = [];
    for await (const p of req) { tam += p.length; if (tam > 4.5e6) return res.status(413).json({ success: false, error: "Arquivo grande demais." }); partes.push(p); }
    try { req.body = JSON.parse(Buffer.concat(partes).toString() || "{}"); } catch { req.body = {}; }
    return extrair(req, res);
  }
  const url = decodeURIComponent(req.url.split("?")[0]);
  const arq = path.join(PUBLIC, url === "/" ? "index.html" : url);
  if (!arq.startsWith(PUBLIC)) return res.status(403).end();
  try {
    const dados = await readFile(arq);
    res.setHeader("Content-Type", TIPOS[path.extname(arq)] || "application/octet-stream");
    res.end(dados);
  } catch { res.status(404).end("Não encontrado"); }
}).listen(process.env.PORT || 3000, () => console.log("Extrator SEAP em http://localhost:" + (process.env.PORT || 3000)));
