// 첨부 원본 보내기·서버 파일 받기(페이지 24.11판, 2026-12-04) — 업무 에이전트 페이지 전용(hidden, relay_call로만 부름).
// 2026-12-12 사용자 결정: 첨부는 답변 작업을 위해 서버(번역 서버 보관소)에 3시간만 보관하고 삭제한다 — 문서 번역뿐 아니라 bg_xfer를 켠 에이전트의 클라우드 실행도 이 경로로 원본을 올린다.
// (그 전: 첨부는 페이지가 브라우저 안에서만 읽고 어디에도 보내지 않는다. 문서 번역(번역 레이아웃 서버)만 예외로,
// 사용자가 번역을 맡긴 첨부의 원본 바이트를 번역 서버 임시 보관소로 넘긴다(그 서버가 3시간 뒤 자동 삭제, doc_close면 즉시 — 2026-12-04 사용자 결정).
// - tl_put: 페이지가 원본을 조각(base64)으로 보내면 첫 조각에서 번역 서버 doc_upload로 서명된 올리기 주소를 받고,
//   조각마다 그 주소에 &part=N으로 바로 올린다. 이 서버에는 아무것도 남기지 않는다.
// - tl_get: 번역 서버 doc_build가 돌려준 받기 주소(1시간 유효)의 파일을 받아, 페이지가 file_chunk로 이어 받게 조각으로 잠시(10분) 둔다.
//   받기 주소는 번역 서버 주소로 시작하는 것만 받는다(다른 곳을 대신 받아 주는 통로가 되지 않게).
// 조각 크기·최대 크기는 설정 features.xfer(받는 조각 글자 수 get_chunk, 최대 MB max_mb)로 바꾼다 — 페이지를 고치지 않는다.

const crypto = require("crypto");
const CATALOG = require("./agents.json");

const TTL_SEC = 600;
const PUT_PART_MAX = 1000000;   // 페이지가 한 번에 보내는 base64 글자 수 상한(번역 서버 한 조각 4MB보다 작게)
const MAX_PARTS = 64;           // 번역 서버가 받는 조각 수(0~63)
const MIME = {
  pdf: "application/pdf", docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", hwpx: "application/hwp+zip",
  eml: "message/rfc822", html: "text/html", htm: "text/html"
};

const cfg = () => {
  const f = CATALOG.features && typeof CATALOG.features === "object" ? CATALOG.features : {};
  const x = f.xfer && typeof f.xfer === "object" ? f.xfer : {};
  const n = (v, d, lo, hi) => { const k = Number(v); return isFinite(k) ? Math.min(hi, Math.max(lo, k)) : d; };
  return { getChunk: n(x.get_chunk, 400000, 20000, 900000), maxMb: n(x.max_mb, 40, 1, 60) };
};

const TOOLS = [
  {
    name: "tl_put",
    description: "업무 에이전트 페이지 전용: 첨부 원본을 번역 서버 임시 보관소로 올린다. 첫 조각(part 0)은 filename·size를 주고 put 없이 부르면 upload_id·put을 돌려준다. 나머지 조각은 그 put을 함께 준다.",
    inputSchema: { type: "object", required: ["part", "data"], properties: {
      filename: { type: "string" }, size: { type: "integer" }, part: { type: "integer" },
      data: { type: "string", description: "조각 바이트(base64)" }, put: { type: "string" }, upload_id: { type: "string" } } }
  },
  {
    name: "tl_get",
    description: "업무 에이전트 페이지 전용: 번역 서버가 만든 파일(doc_build 결과의 받기 주소)을 받아 조각으로 잠시 두고 id·chunks를 돌려준다. file_chunk로 이어 받는다.",
    inputSchema: { type: "object", required: ["urls"], properties: {
      urls: { type: "array", items: { type: "string" }, description: "받기 주소(조각이 여럿이면 순서대로)" },
      filename: { type: "string" },
      chunk: { type: "integer", description: "조각 글자 수(빼면 설정값 — 페이지가 큰 조각을 받지 못했을 때 줄여 다시 부름)" } } }
  }
];
const NAMES = TOOLS.map(t => t.name);

function translateBase() {
  const { BACKENDS } = require("./backends");
  const b = BACKENDS.translate;
  if (!b || !b.url) throw new Error("번역 서버가 설정돼 있지 않습니다");
  return b;
}
function originOf(u) { try { return new URL(u).origin; } catch (e) { return ""; } }

async function rpc(name, args, caller) {
  const b = translateBase();
  const k = process.env.BACKEND_KEY || "";
  const url = k ? `${b.url}${b.url.includes("?") ? "&" : "?"}k=${encodeURIComponent(k)}` : b.url;
  const r = await fetch(url, { method: "POST", headers: { "Content-Type": "application/json", "Accept": "application/json, text/event-stream",
    "X-Relay-Caller": String(caller || "").slice(0, 64) },
    body: JSON.stringify({ jsonrpc: "2.0", id: 1, method: "tools/call", params: { name, arguments: args } }) });
  const text = await r.text();
  if (!r.ok) throw new Error(`번역 서버 응답 HTTP ${r.status}`);
  let msg = null; try { msg = JSON.parse(text); } catch (e) { const m = text.match(/^data:\s*(\{.*\})\s*$/m); if (m) msg = JSON.parse(m[1]); }
  if (!msg || msg.error) throw new Error(`번역 서버 오류: ${(msg && msg.error && msg.error.message) || "응답 없음"}`);
  const res = msg.result || {};
  const t = (res.content || []).filter(c => c && c.type === "text").map(c => c.text).join("\n");
  if (res.isError) throw new Error(String(t || "번역 서버 오류").slice(0, 400));
  let j = null; try { j = JSON.parse(t); } catch (e) { j = null; }
  return j || res.structuredContent || {};
}

async function tlPut(args, caller) {
  const part = Number(args.part);
  const data = String(args.data || "");
  if (!Number.isInteger(part) || part < 0 || part >= MAX_PARTS) throw new Error(`part는 0~${MAX_PARTS - 1}`);
  if (!data || data.length > PUT_PART_MAX || !/^[A-Za-z0-9+/=]+$/.test(data)) throw new Error(`data는 base64 글자 ${PUT_PART_MAX}자 이하여야 합니다`);
  let put = String(args.put || ""), uid = String(args.upload_id || "");
  const base = originOf(translateBase().url);
  if (!put) {
    if (part !== 0) throw new Error("첫 조각(part 0)에서 받은 put을 함께 주세요");
    const size = Number(args.size) || 0;
    if (size > cfg().maxMb * 1024 * 1024) throw new Error(`파일이 ${cfg().maxMb}MB를 넘습니다`);
    const up = await rpc("doc_upload", { filename: String(args.filename || "file").slice(0, 200), size_bytes: size }, caller);
    put = String(up.put_url || ""); uid = String(up.upload_id || "");
    if (!put || !uid) throw new Error("번역 서버가 올리기 주소를 주지 않았습니다");
  }
  if (originOf(put) !== base) throw new Error("올리기 주소가 번역 서버 주소가 아닙니다");
  const bytes = Buffer.from(data, "base64");
  const r = await fetch(`${put}&part=${part}`, { method: "PUT", body: bytes });
  if (!r.ok) {
    let m = ""; try { m = (await r.json()).error || ""; } catch (e) { m = ""; }
    throw new Error(`올리기 실패 HTTP ${r.status}${m ? ` — ${m}` : ""}`);
  }
  return { structuredContent: { ok: true, upload_id: uid, put, part, bytes: bytes.length } };
}

function kv() {
  const url = process.env.KV_REST_API_URL || process.env.UPSTASH_REDIS_REST_URL;
  const token = process.env.KV_REST_API_TOKEN || process.env.UPSTASH_REDIS_REST_TOKEN;
  return url && token ? { url: url.replace(/\/$/, ""), token } : null;
}
async function kvSet(key, val) {
  const c = kv();
  if (!c) throw new Error("파일 조각 저장소가 설정되지 않았습니다");
  const r = await fetch(`${c.url}/pipeline`, { method: "POST", headers: { Authorization: `Bearer ${c.token}`, "Content-Type": "application/json" },
    body: JSON.stringify([["SET", key, val, "EX", String(TTL_SEC)]]) });
  if (!r.ok) throw new Error(`조각 저장소 응답 HTTP ${r.status}`);
}

async function tlGet(args) {
  const urls = (Array.isArray(args.urls) ? args.urls : [args.urls]).map(String).filter(Boolean);
  if (!urls.length || urls.length > 20) throw new Error("urls(받기 주소 1~20개)가 필요합니다");
  const base = originOf(translateBase().url);
  if (urls.some(u => originOf(u) !== base)) throw new Error("번역 서버가 만든 파일 주소만 받습니다");
  const max = cfg().maxMb * 1024 * 1024, bufs = [];
  let total = 0;
  for (const u of urls) {
    const r = await fetch(u);
    if (!r.ok) throw new Error(r.status === 403 || r.status === 404 ? "받기 주소가 만료됐습니다(1시간) — doc_build를 다시 불러 주세요" : `파일 받기 실패 HTTP ${r.status}`);
    const b = Buffer.from(await r.arrayBuffer());
    total += b.length;
    if (total > max) throw new Error(`파일이 ${cfg().maxMb}MB를 넘습니다`);
    bufs.push(b);
  }
  const b64 = Buffer.concat(bufs).toString("base64");
  const name = String(args.filename || "").replace(/[\\/:*?"<>|\u0000-\u001f]/g, "_").slice(0, 150);
  const ext = (name.match(/\.([a-z0-9]+)$/i) || [])[1] || "";
  const base2 = { ok: true, format: ext.toLowerCase(), mime: MIME[ext.toLowerCase()] || "application/octet-stream", title: name.replace(/\.[a-z0-9]+$/i, ""), filename: name, size: total };
  const want = Number(args.chunk);
  const chunk = Number.isInteger(want) && want >= 20000 ? Math.min(want, 900000) : cfg().getChunk;
  const id = crypto.randomBytes(12).toString("hex");
  const n = Math.ceil(b64.length / chunk);
  for (let i = 0; i < n; i++) await kvSet(`f:${id}:${i}`, b64.slice(i * chunk, (i + 1) * chunk));   // 저장소 요청 1MB 상한 — 한 조각씩
  return { structuredContent: Object.assign(base2, { id, chunks: n }) };
}

async function call(name, args, caller) {
  const res = name === "tl_put" ? await tlPut(args || {}, caller) : name === "tl_get" ? await tlGet(args || {}) : null;
  if (!res) throw new Error(`알 수 없는 도구: ${name}`);
  const sc = res.structuredContent;
  const txt = name === "tl_put" ? `조각 ${sc.part} 올림(${sc.bytes}바이트)` : `파일 ${sc.filename} ${sc.size}바이트 · 조각 ${sc.chunks}개`;
  return { content: [{ type: "text", text: txt }], structuredContent: sc };
}

module.exports = { TOOLS, NAMES, call, _test: { tlPut, tlGet, cfg } };
