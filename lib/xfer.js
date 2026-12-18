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
// 2026-12-13: 번역 결과 Word·PPT·엑셀을 Office 화면으로 확인(doc_office). 번역 서버의 결과 파일 받기 주소(doc_files — 열쇠 없이 1시간)를
// Office 화면 확인 서버(render_office url)에 넘겨 쪽 그림을 받는다. 두 서버 모두 계정이 쓰는 것과 같은 서버이고, 계정은 커넥터
// render_office(url)로 같은 일을 한다(ref-report-common-style 4절, 2026-12-13 커넥터 등록). 에이전트는 Word·PPT를 doc_preview(PDF만)로 볼 수 없어 Word에서만 생기는 넘침·겹침을 놓쳤다(답변 비교 40).
TOOLS.push({
  name: "doc_office",
  description: "번역 결과 Word·PPT·엑셀(doc_build·doc_combine으로 만든 파일)을 마이크로소프트 Office 화면으로 그린 쪽 그림을 돌려준다 — Word에서만 생기는 글 넘침·겹침·잘림, 글꼴·줄바꿈 차이를 확인한다(doc_preview는 PDF만 보여 준다). 파일은 Office 변환을 위해 잠시 거쳐 바로 지워진다. 한 번에 8쪽(sheet로 모아 보면 18쪽). upload_id를 주면 원문 첨부(Word·PPT·엑셀)를 같은 방식으로 그려 결과와 서식을 대조한다.",
  inputSchema: { type: "object", properties: {
    doc_id: { type: "string", description: "doc_build·doc_combine 결과의 doc_id(결과 파일을 볼 때)" },
    upload_id: { type: "string", description: "원문 첨부의 upload_id — doc_id 대신 주면 원문 Word·PPT·엑셀을 그린다(결과와 서식 대조용)" },
    filename: { type: "string", description: "upload_id로 원문을 볼 때 그 파일 이름(확장자로 형식 판단 — 첨부 목록의 name)" },
    format: { type: "string", enum: ["docx", "pptx", "xlsx"], description: "볼 형식(빼면 그 문서의 Word·PPT·엑셀 중 첫 형식)" },
    pages: { type: "string", description: "쪽 범위(예: '1-3', '2,5'). 빼면 앞에서부터 8쪽" },
    dpi: { type: "integer", description: "해상도(기본 90, 40~150 — 작은 그림 글을 볼 때 120 이상)" },
    sheet: { type: "integer", description: "여러 쪽을 한 장에 모아 보기(2~9쪽씩). 쪽이 많을 때 먼저 훑어보는 용도" } } }
});
const NAMES = TOOLS.map(t => t.name);

async function officeRpc(name, args) {
  const { BACKENDS } = require("./backends");
  const b = BACKENDS.office;
  if (!b || !b.url) throw new Error("Office 화면 확인 서버가 설정돼 있지 않습니다");
  const k = process.env.BACKEND_KEY || "";
  const url = k ? `${b.url}${b.url.includes("?") ? "&" : "?"}k=${encodeURIComponent(k)}` : b.url;
  const ctl = new AbortController(); const timer = setTimeout(() => ctl.abort(), 170000);
  try {
    const r = await fetch(url, { method: "POST", signal: ctl.signal, headers: { "Content-Type": "application/json", "Accept": "application/json, text/event-stream" },
      body: JSON.stringify({ jsonrpc: "2.0", id: 1, method: "tools/call", params: { name, arguments: args } }) });
    const text = await r.text();
    if (!r.ok) throw new Error(`Office 화면 확인 서버 응답 HTTP ${r.status}`);
    let msg = null; try { msg = JSON.parse(text); } catch (e) { const m = text.match(/^data:\s*(\{.*\})\s*$/m); if (m) msg = JSON.parse(m[1]); }
    if (!msg || msg.error) throw new Error(`Office 화면 확인 서버 오류: ${(msg && msg.error && msg.error.message) || "응답 없음"}`);
    return msg.result || {};
  } finally { clearTimeout(timer); }
}

async function docOffice(args, caller) {
  // 2026-12-19: 원문(첨부 upload_id)도 같은 Office 화면으로 — 결과에서 서식이 이상해 보일 때 원문과 쪽끼리 대조(답변 비교 시험 41:
  // 문단 전체가 기울어진 결과를 원문 서식이라 짐작함. doc_preview는 PDF만이라 Word 원문을 볼 길이 없었다. 계정은 render_office로 원문도 봄)
  const up = String(args.upload_id || "").trim();
  if (up && !args.doc_id) {
    if (!/^u[a-z0-9]{6,40}$/i.test(up)) throw new Error("upload_id가 올바르지 않습니다");
    const lk = await rpc("doc_link", { upload_id: up, filename: args.filename || undefined }, caller);
    const fname = String(lk.filename || args.filename || "");
    const fm = (fname.match(/\.(docx|pptx|xlsx)$/i) || [])[1];
    if (!lk.url || !fm) throw new Error("원문이 Word·PPT·엑셀(docx·pptx·xlsx)일 때만 그릴 수 있습니다 — PDF 원문은 doc_preview(view=original)로 봅니다");
    const call = { url: lk.url, filename: fname, image_format: "jpeg", dpi: Math.max(40, Math.min(150, Number(args.dpi) || 90)) };
    if (args.pages) call.pages = String(args.pages).slice(0, 40);
    if (args.sheet) call.sheet = Math.max(0, Math.min(9, Number(args.sheet) || 0));
    const res = await officeRpc("render_office", call);
    const cont = Array.isArray(res.content) ? res.content : [];
    if (res.isError || !cont.some(c => c && c.type === "image")) {
      const t = cont.filter(c => c && c.type === "text").map(c => c.text).join(" ").slice(0, 400);
      return { isError: true, content: [{ type: "text", text: `Office 화면 확인 실패(원문): ${t || "그림이 없습니다"}` }] };
    }
    let info = {}; try { info = JSON.parse((cont.find(c => c && c.type === "text") || {}).text || "{}"); } catch (e) { info = {}; }
    const lo = info.engine === "libreoffice";
    return { content: [{ type: "text", text: `원문 ${fname} — ${lo ? "★ Office 화면이 아님(LibreOffice로 대신 그림)" : "마이크로소프트 Office 화면"}. 결과 화면(doc_office(doc_id))의 같은 쪽과 서식(굵게·기울임·색·글머리·표)을 대조한다.` }].concat(cont) };
  }
  const did = String(args.doc_id || "").trim();
  if (!/^[a-z0-9]{6,40}$/i.test(did)) throw new Error("doc_id가 올바르지 않습니다");
  const got = await rpc("doc_files", { doc_id: did }, caller);
  const rows = (got.files || []).filter(r => ["docx", "pptx", "xlsx"].includes(r.format));
  if (!rows.length) throw new Error("이 문서에는 Word·PPT·엑셀 결과 파일이 없습니다 — doc_build(formats=[\"docx\"] 등)로 먼저 만드세요");
  const fmt = args.format ? String(args.format) : rows[0].format;
  const row = rows.find(r => r.format === fmt);
  if (!row) throw new Error(`이 문서에는 ${fmt} 결과 파일이 없습니다(있는 형식: ${rows.map(r => r.format).join(", ")})`);
  const url = row.url || (Array.isArray(row.part_urls) && row.part_urls.length === 1 ? row.part_urls[0] : null);
  if (!url) throw new Error("결과 파일이 4MB를 넘어 Office 화면으로 볼 수 없습니다 — 쪽을 나눠(doc_build pages) 만든 파일로 보세요");
  const call = { url, filename: row.filename || `review.${fmt}`, image_format: "jpeg", dpi: Math.max(40, Math.min(150, Number(args.dpi) || 90)) };
  if (args.pages) call.pages = String(args.pages).slice(0, 40);
  if (args.sheet) call.sheet = Math.max(0, Math.min(9, Number(args.sheet) || 0));
  const res = await officeRpc("render_office", call);
  const cont = Array.isArray(res.content) ? res.content : [];
  if (res.isError || !cont.some(c => c && c.type === "image")) {
    const t = cont.filter(c => c && c.type === "text").map(c => c.text).join(" ").slice(0, 400);
    return { isError: true, content: [{ type: "text", text: `Office 화면 확인 실패: ${t || "그림이 없습니다"}` }] };
  }
  let info = {}; try { info = JSON.parse((cont.find(c => c && c.type === "text") || {}).text || "{}"); } catch (e) { info = {}; }
  const lo = info.engine === "libreoffice";
  return { content: [{ type: "text", text: lo ? `${row.filename} — ★ Office 화면이 아님: 마이크로소프트 변환이 실패해 LibreOffice로 대신 그린 화면(${fmt}). 내용·배치 확인에만 쓰고, 답변에는 'Office 화면 확인 못 함(LibreOffice로 대신 봄)'이라고 밝힌다.` : `${row.filename} — 마이크로소프트 Office 화면(${fmt}). 원문과 대조해 넘침·겹침·잘림과 서식(굵게·기울임·색) 차이를 찾는다 — 원문이 PDF면 doc_preview(view=original), Word·PPT·엑셀이면 doc_office(upload_id).` }].concat(cont) };
}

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
  if (name === "doc_office") return await docOffice(args || {}, caller);
  const res = name === "tl_put" ? await tlPut(args || {}, caller) : name === "tl_get" ? await tlGet(args || {}) : null;
  if (!res) throw new Error(`알 수 없는 도구: ${name}`);
  const sc = res.structuredContent;
  const txt = name === "tl_put" ? `조각 ${sc.part} 올림(${sc.bytes}바이트)` : `파일 ${sc.filename} ${sc.size}바이트 · 조각 ${sc.chunks}개`;
  return { content: [{ type: "text", text: txt }], structuredContent: sc };
}

module.exports = { TOOLS, NAMES, call, _test: { tlPut, tlGet, cfg, docOffice } };
