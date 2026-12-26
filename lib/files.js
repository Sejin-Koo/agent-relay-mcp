// 파일 만들기 — 업무 에이전트 페이지가 원고(마크다운)를 보내면 이 서버가 파일을 만들어 돌려준다.
// 페이지는 파일 형식별 변환 코드를 갖지 않아도 된다. 변환기 원본은 계정 스킬 sys-file-builder이고 이 서버는 사본(lib/filebuilder/)을 쓴다.
// - 어떤 형식을 서버가 만들지는 설정 features.server_files(형식 목록)로 정한다. 목록 밖 형식은 unsupported를
//   돌려주고, 페이지는 자기 변환 코드로 만든다(대체 경로).
// - 결과가 크면 조각으로 나눠 잠시(10분) 저장소에 두고 file_chunk로 이어 받게 한다. 마지막 조각을 받으면 지운다.
//   원고와 파일 내용은 그 밖에는 저장하지 않는다.

const crypto = require("crypto");
const CATALOG = require("./agents.json");
// 변환 라이브러리는 파일을 만들 때만 불러온다(다른 도구 호출의 시작 시간을 늘리지 않게)
const lazy = () => require("./filebuilder/build");

const MIME = {
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  hwpx: "application/hwp+zip",
  pdf: "application/pdf",
  md: "text/markdown"
};
const TTL_SEC = 600;

const feat = () => (CATALOG.features && typeof CATALOG.features === "object" ? CATALOG.features : {});
const supported = () => (Array.isArray(feat().server_files) ? feat().server_files : []).filter(f => MIME[f]);
const inlineMax = () => { const n = Number(feat().file_inline_max); return isFinite(n) && n >= 4000 ? Math.min(n, 4000000) : 24000; };

const TOOLS = [
  {
    name: "build_file",
    description: "업무 에이전트 페이지 전용: 문서 원고(마크다운)로 파일을 만들어 base64로 돌려준다. 크면 id·chunks를 돌려주고 file_chunk로 이어 받는다. 서버가 만들지 않는 형식이면 unsupported를 돌려준다.",
    inputSchema: {
      type: "object",
      properties: {
        format: { type: "string", enum: ["xlsx", "docx", "pptx", "hwpx", "pdf", "md"] },
        markdown: { type: "string", description: "문서 원고(마크다운)" },
        meta: { type: "object", description: "subtitle·header·fallbackTitle·agent·date·brand·dept·estimate·figures_only(xlsx — 그래프마다 그림 시트만 담은 그림자료 엑셀)" },
        figures: { type: "array", items: {}, description: "원고의 그림 블록 순서대로 페이지가 그린 PNG {data(base64), w, h} 또는 null. fig_put으로 올린 그림은 {up(조각 수), w, h}" },
        fig_id: { type: "string", description: "fig_put으로 그림을 올릴 때 쓴 id(24자리 16진수)" },
        keep: { type: "boolean", description: "만든 파일을 10분 보관하고 keep {id, parts}를 함께 돌려준다 — 파일 확인 단계(file_render)용" }
      },
      required: ["format", "markdown"],
      additionalProperties: false
    }
  },
  {
    name: "fig_put",
    description: "업무 에이전트 페이지 전용: 파일에 넣을 그림(PNG base64)을 한 장씩(크면 조각으로) 잠시(10분) 올려 둔다. build_file에 fig_id와 figures[k] = {up: 조각 수, w, h}로 가리킨다.",
    inputSchema: { type: "object", properties: { id: { type: "string" }, k: { type: "integer", minimum: 0 }, part: { type: "integer", minimum: 0 }, data: { type: "string" } }, required: ["id", "k", "part", "data"], additionalProperties: false }
  },
  {
    name: "chart_draw",
    description: "업무 에이전트 페이지 전용(24.3판~): ```chart 블록을 차트 서버로 그려 PNG(base64)를 돌려준다 — 서버 차트(engine \"server\" 또는 차트 코드)와, 기본 그래프(막대·꺾은선·영역·원·도넛·혼합·양쪽 가로 막대 — 계정 Word 그래프와 같은 코드). 크면 id·chunks를 돌려주고 file_chunk로 이어 받는다. ok false에 page true면 페이지가 직접 그린다. type \"book_figure\"(figure_id)는 거래소 해설서의 원본 그림을 돌려준다.",
    inputSchema: { type: "object", properties: { spec: { type: "object", description: "```chart 블록의 JSON(type·data·title·unit·options·source)" } }, required: ["spec"], additionalProperties: false }
  },
  {
    name: "diagram_layout",
    description: "업무 에이전트 페이지 전용(24.4판~): ```diagram 블록을 파일 변환기의 도식 엔진으로 배치해 돌려준다 — 상자마다 윤곽 경로(path)·글자 자리(tr)·색, 선의 점, 묶음. 페이지는 모양 이름을 몰라도 이 배치대로 그린다(새 도식 종류를 넣어도 페이지를 고치지 않게).",
    inputSchema: { type: "object", properties: { spec: { type: "object", description: "```diagram 블록의 JSON" }, colors: { type: "object", description: "서식 설정의 colors(title·h2·sub) — 없으면 기본 남색" } }, required: ["spec"], additionalProperties: false }
  },
  {
    name: "file_render",
    description: "업무 에이전트 페이지 전용(24.9판~): build_file(keep true)로 잠시 보관한 파일을 Office 화면 확인 서버(office-render-mcp — 마이크로소프트 Office 변환)로 보내 쪽 그림을 받는다. 그림은 크면 id·chunks로 돌려주고 file_chunk로 이어 받는다(이어 붙인 글이 JSON {images:[{data,mime,pages,w,h}]}).",
    inputSchema: { type: "object", properties: {
      keep_id: { type: "string", description: "build_file이 돌려준 keep.id" },
      parts: { type: "integer", minimum: 1, description: "keep.parts" },
      format: { type: "string", enum: ["docx", "pptx", "xlsx", "pdf"], description: "pdf면 변환 전 Word·PPT를 확인한다" },
      pages: { type: "string", description: "쪽 범위(예: '1-8')" },
      dpi: { type: "integer", minimum: 40, maximum: 150 },
      sheet: { type: "integer", minimum: 0, maximum: 9, description: "여러 쪽을 한 장에 모아 보기(2~9), 0이면 쪽마다" },
      image_format: { type: "string", enum: ["png", "jpeg"] }
    }, required: ["keep_id", "parts", "format"], additionalProperties: false }
  },
  {
    name: "file_review_log",
    description: "업무 에이전트 페이지 전용(24.9판~): 파일 확인 단계에서 원고로 고칠 수 없었던 문제(변환기 결함 후보)를 '개선 필요 오류' 목록에 올린다. 질문·답변 내용은 받지 않는다(종류·위치만).",
    inputSchema: { type: "object", properties: {
      format: { type: "string" },
      issues: { type: "array", items: { type: "string" }, maxItems: 10, description: "'종류 | 위치' 한 줄씩(200자까지)" },
      pages: { type: "integer" },
      fixed: { type: "integer", description: "원고를 고쳐 해결한 건수" }
    }, required: ["format", "issues"], additionalProperties: false }
  },
  {
    name: "file_chunk",
    description: "업무 에이전트 페이지 전용: build_file이 나눠 둔 파일 조각을 받는다.",
    inputSchema: { type: "object", properties: { id: { type: "string" }, index: { type: "integer", minimum: 0 } }, required: ["id", "index"], additionalProperties: false }
  }
];
const NAMES = TOOLS.map(t => t.name);

// ---------- 차트 서버(2026-11-24, 페이지 24.3판) ----------
// 보고서 차트 75종(생존곡선·포레스트·생키·지도·간트 등)은 독립 서버 chart-mcp(계정 커넥터와 같은 서버)가 그린다. 이 서버는 그 서버를 부르기만 한다.
// 주소는 backends.js의 chart 항목, 접근 키는 BACKEND_KEY(그 서버의 MCP_GATE_KEYS에 중계 서버 내부 키가 등록돼 있다).
const CHART_TIMEOUT_MS = 55000;
async function chartRpc(name, args) {
  const { BACKENDS } = require("./backends");
  const b = BACKENDS.chart;
  if (!b || !b.url) throw new Error("차트 서버가 설정돼 있지 않습니다");
  const k = process.env.BACKEND_KEY || "";
  const url = k ? `${b.url}${b.url.includes("?") ? "&" : "?"}k=${encodeURIComponent(k)}` : b.url;
  const ctl = new AbortController(); const timer = setTimeout(() => ctl.abort(), CHART_TIMEOUT_MS);
  try {
    const r = await fetch(url, { method: "POST", signal: ctl.signal,
      headers: { "Content-Type": "application/json", "Accept": "application/json, text/event-stream" },
      body: JSON.stringify({ jsonrpc: "2.0", id: 1, method: "tools/call", params: { name, arguments: args } }) });
    const text = await r.text();
    if (!r.ok) throw new Error(`차트 서버 응답 HTTP ${r.status}`);
    let msg = null; try { msg = JSON.parse(text); } catch (e) { const m = text.match(/^data:\s*(\{.*\})\s*$/m); if (m) msg = JSON.parse(m[1]); }
    if (!msg || msg.error) throw new Error(`차트 서버 오류: ${(msg && msg.error && msg.error.message) || "응답 없음"}`);
    const res = msg.result || {};
    const t = (res.content || []).filter(c => c && c.type === "text").map(c => c.text).join("\n");
    let j = null; try { j = JSON.parse(t); } catch (e) { j = null; }
    if (res.isError) throw new Error(String((j && j.message) || t || "차트 서버 오류").slice(0, 400));
    return j || {};
  } catch (e) {
    if (e.name === "AbortError") throw new Error(`차트 서버가 ${Math.round(CHART_TIMEOUT_MS / 1000)}초 안에 응답하지 않았습니다`);
    throw e;
  } finally { clearTimeout(timer); }
}
// ```chart 명세 → draw_chart 인자. 그림 제목은 페이지·문서가 캡션으로 따로 쓰므로 그림 안에는 넣지 않는다(options.show_title을 주면 넣음)
function chartArgs(spec) {
  const sp = spec && typeof spec === "object" ? spec : {};
  return { type: String(sp.type || sp.code || ""), data: sp.data !== undefined ? sp.data : {}, title: sp.title ? String(sp.title) : undefined,
    subtitle: sp.subtitle ? String(sp.subtitle) : undefined, unit: sp.unit ? String(sp.unit) : undefined,
    options: sp.options && typeof sp.options === "object" ? sp.options : undefined };
}
const isServerChart = (sp) => !!sp && typeof sp === "object" && (sp.engine === "server" || /^[A-Z]-\d{2}$/.test(String(sp.type || "")));
function pngSize(b64) {
  try { const b = Buffer.from(String(b64).slice(0, 64), "base64"); return { w: b.readUInt32BE(16), h: b.readUInt32BE(20) }; } catch (e) { return { w: 0, h: 0 }; }
}
// 기본 그래프(막대·꺾은선·영역·원·도넛·혼합·양쪽 가로 막대 — 2026-11-26, 페이지 24.6판 이후): 계정 Word 그래프와 같은 코드로 그린다.
// 명세 → 파일 변환기 사본의 pngInput(계정 chart.js png와 같은 입력) → 차트 서버 acct_basic(계정 chart-png.py 사본).
// 그래프 규칙은 계정 스킬(sys-file-builder)을 고쳐 두 사본(이 저장소 lib/filebuilder, chart-mcp chartkit/acct)을 옮기면 페이지 수정 없이 바뀐다.
// page: true는 "페이지가 직접 그려라"(ECharts) — 기능을 껐거나 그리지 않는 명세(scatter·option 등)일 때.
function basicInput(spec) {
  try { return require("./filebuilder/png-input").pngInput(spec); } catch (e) { return null; }
}
async function chartDraw(args) {
  if (feat().chart_server === false) return { structuredContent: { ok: false, page: true, message: "차트 서버 그림이 꺼져 있습니다" } };
  const spec = args.spec;
  if (!spec || typeof spec !== "object") throw new Error("spec이 없습니다");
  // 책 속 그림(2026-12-26): 해설서 도식 원본을 PDF 저장소 서버(get_book_figure — 계정 채팅과 같은 도구)에서 받아 그대로 보여 준다
  if (isBookFigure(spec)) return bookFigure(spec);
  let call;
  if (isServerChart(spec)) call = Object.assign(chartArgs(spec), { output: "base64" });
  else {
    if (feat().chart_basic_server === false) return { structuredContent: { ok: false, page: true, message: "기본 그래프 서버 그림이 꺼져 있습니다" } };
    const inp = basicInput(spec);
    if (inp) call = { type: "acct_basic", data: inp, output: "base64" };
    else if (feat().chart_compat_server !== false && (spec.option || spec.type === "scatter")) {
      // 옛 형식(ECharts option·기본 산점도)은 차트 서버 compat이 서버 차트로 바꿔 그린다(chart-mcp 1.6.0) — 못 바꾸면 페이지가 그린다
      call = { type: "compat", data: spec, output: "base64" };
    } else return { structuredContent: { ok: false, page: true, message: "서버가 그리지 않는 그래프 명세입니다" } };
  }
  let j;
  try { j = await chartRpc("draw_chart", call); }
  catch (e) {
    // 기본 그래프·옛 형식은 서버가 못 그리면 페이지가 그린다(page: true). 서버 차트 명세는 전처럼 오류만 알린다
    return { structuredContent: { ok: false, page: call.type === "acct_basic" || call.type === "compat" ? true : undefined, message: (call.type === "compat" ? "서버가 그리지 않는 그래프 명세입니다 — " : "") + String(e.message || e).slice(0, 500) } };
  }
  const b64 = String(j.png_base64 || "");
  if (!b64) return { structuredContent: { ok: false, message: "차트 서버가 그림을 돌려주지 않았습니다" } };
  return pngResult(b64, { type: j.type, name: j.name, notes: Array.isArray(j.notes) ? j.notes.slice(0, 8) : [] });
}
const isBookFigure = (sp) => !!sp && typeof sp === "object" && sp.type === "book_figure";
async function bookFigure(spec) {
  const id = String(spec.figure_id || "").trim();
  if (!/^[A-Za-z0-9_-]{3,60}$/.test(id)) return { structuredContent: { ok: false, message: "figure_id는 해설서 검색 결과에 나온 값을 그대로 넣어야 합니다" } };
  let res;
  try { res = await backendRpc("krxdoc", "get_book_figure", { figure_id: id }, CHART_TIMEOUT_MS); }
  catch (e) { return { structuredContent: { ok: false, message: String(e.message || e).slice(0, 400) } }; }
  const img = (Array.isArray(res.content) ? res.content : []).find(c => c && c.type === "image" && c.data);
  if (res.isError || !img) return { structuredContent: { ok: false, message: `책 그림 ${id}을(를) 찾지 못했습니다` } };
  return pngResult(String(img.data), { type: "book_figure", name: id, notes: [] });
}
async function pngResult(b64, info) {
  const sz = pngSize(b64);
  const base = Object.assign({ ok: true }, info, { w: sz.w, h: sz.h, size: b64.length });
  const max = inlineMax();
  if (b64.length <= max) return { structuredContent: Object.assign(base, { inline: b64 }) };
  const id = crypto.randomBytes(12).toString("hex");
  const n = Math.ceil(b64.length / max);
  const cmds = [];
  for (let i = 0; i < n; i++) cmds.push(["SET", `f:${id}:${i}`, b64.slice(i * max, (i + 1) * max), "EX", String(TTL_SEC)]);
  for (let i = 0; i < cmds.length; i += 20) await pipeline(cmds.slice(i, i + 20));
  return { structuredContent: Object.assign(base, { id, chunks: n }) };
}
// 도식 배치(2026-11-24, 페이지 24.4판): 계정과 같은 도식 엔진(filebuilder/diagram.js)으로 배치하고 색까지 적어 돌려준다.
// 페이지는 이 배치를 범용 그리기(Diagram.toCanvas)로 칠하기만 한다 — 새 도식 종류·모양은 변환기 원본을 고쳐 사본을 옮기면 페이지 수정 없이 쓰인다
async function diagramLayout(args) {
  if (feat().diagram_server === false) return { structuredContent: { ok: false, message: "서버 도식 배치가 꺼져 있습니다" } };
  const spec = args.spec;
  if (!spec || typeof spec !== "object") throw new Error("spec이 없습니다");
  const D = require("./filebuilder/diagram");
  const c = args.colors && typeof args.colors === "object" ? args.colors : null;
  const st = c && c.title ? { colors: { title: String(c.title), h2: String(c.h2 || c.title), sub: String(c.sub || "595959") } } : null;
  try {
    const lay = D.serverLayout(spec, st);
    return { structuredContent: { ok: true, lay, describe: D.describe(spec) } };
  } catch (e) { return { structuredContent: { ok: false, message: String(e.message || e).slice(0, 500) } }; }
}
// 차트 서버 그림의 엑셀 원본(그림자료) — 서버 차트마다 '그림N' 시트(N = Word 그림 번호). 페이지 24.3판이 meta.figures_only = "server"로 부른다
async function buildServerChartsXlsx(md, meta) {
  const figs = require("./filebuilder/chart-spec").figuresFromMarkdown(md).filter(f => f.kind === "chart" && isServerChart(f.spec));
  if (!figs.length) throw new Error("차트 서버 그림이 없습니다");
  const h1 = (String(md).match(/^#\s+(.+)$/m) || [])[1];
  const title = `${String(h1 || meta.fallbackTitle || "보고서").replace(/[\\/:*?"<>|]/g, " ").trim().slice(0, 80)}_차트원본`;
  const j = await chartRpc("draw_charts_xlsx", { title, charts: figs.slice(0, 40).map(f => Object.assign(chartArgs(f.spec), { fig_no: f.no })) });
  if (!j.ok || !j.xlsx_base64) throw new Error(`차트 원본 엑셀을 만들지 못했습니다: ${(j.warnings || []).join(" / ").slice(0, 300)}`);
  return { buffer: Buffer.from(j.xlsx_base64, "base64"), title, kind: "chart_xlsx", warnings: Array.isArray(j.warnings) ? j.warnings : [] };
}

// ---------- 임시 저장소(조각) ----------
function kv() {
  const url = process.env.KV_REST_API_URL || process.env.UPSTASH_REDIS_REST_URL;
  const token = process.env.KV_REST_API_TOKEN || process.env.UPSTASH_REDIS_REST_TOKEN;
  return url && token ? { url: url.replace(/\/$/, ""), token } : null;
}
async function pipeline(cmds) {
  const c = kv();
  if (!c) throw new Error("파일 조각 저장소가 설정되지 않았습니다");
  const r = await fetch(`${c.url}/pipeline`, { method: "POST", headers: { Authorization: `Bearer ${c.token}`, "Content-Type": "application/json" }, body: JSON.stringify(cmds) });
  if (!r.ok) throw new Error(`조각 저장소 응답 HTTP ${r.status}`);
  const j = await r.json();
  return j.map(x => { if (x && x.error) throw new Error(x.error); return x ? x.result : null; });
}

// ---------- 원고 → 파일 ----------
// 변환기는 계정 스킬 sys-file-builder가 원본이고, lib/filebuilder/는 그 사본이다(scripts/sync-filebuilder.js로 복사).
// 여기서는 문서 서식 설정(doc_style)만 넘기고 변환은 사본에 맡긴다.
const docStyle = () => (CATALOG.doc_style && typeof CATALOG.doc_style === "object" ? CATALOG.doc_style : null);
const buildXlsx = (md, meta) => lazy().buildXlsx(md, meta, docStyle());
const buildHwpxFile = (md, meta, figures) => lazy().buildHwpx(md, meta, figures, docStyle());
// Word·PowerPoint·PDF(2026-10-26 서버로 이전 — 문서 서식을 바꿀 때 사본을 다시 만들지 않게). 그림은 페이지가 그린 PNG(figures)
const buildDocFile = (fmt, md, meta, figures) => {
  const b = lazy();
  const fn = { docx: b.buildDocx, pptx: b.buildPptx, pdf: b.buildPdf }[fmt];
  // 명령줄용 옵션(파일 경로 그림)은 받지 않는다
  const m = Object.assign({}, meta); delete m.images; delete m.base;
  return fn(md, m, figures, docStyle());
};

// 질문지가 정한 답안 파일 이름(2026-12-22). 결과의 title로 돌려주고 본문에서는 뺀다 — 페이지 fileName()이 title 뒤에 _날짜(YYYYMMDD)와
// 확장자를 붙이므로 이름 끝의 확장자·날짜는 뗀다. 원고 정리(모델 호출)가 실패하면 페이지가 답변 원문을 그대로 보내므로(같은 날 set11 재시험)
// 정리한 원고의 '파일 이름: ○○' 줄뿐 아니라 답변 원문 끝의 안내 문장에서도 이름을 찾고, 화면에서만 쓰는 안내 줄은 파일에서 뺀다.
const NAME_RE = /^[*_\s]*파일\s*이름\s*[:：]\s*[‘'"“`]?(.+?)[’'"”`]?[*_\s]*$/;
const NAME_SAID_RE = /(?:질문지|양식|시험지)[^\n]{0,20}파일\s*이름[^\n‘'"“`]{0,12}[‘'"“`]([^’'"”`\n]{3,120}\.(?:docx?|pptx?|xlsx?|pdf|hwpx?|md))[’'"”`]/i;
const GUIDE_RES = [/^[*_\s]*(?:이\s*)?답변\s*아래[^\n]*(?:파일|보고서)로\s*받기/, /^[*_\s]*검토한\s*분야\s*[*_]*\s*[:：]/, /^[*_\s]*출처\s*[*_]*\s*[:：][^\n]*[‘'"“]근거[’'"”]\s*열에/];
function cleanName(x) {
  return String(x).replace(/\.(docx?|pptx?|xlsx?|pdf|hwpx?|md)$/i, "").replace(/[_\s-]*20\d{2}[-.]?\d{2}[-.]?\d{2}$/, "").replace(/[\\/:*?"<>|]/g, " ").trim().slice(0, 80);
}
function takeFileName(md, keepGuide) {
  const lines = String(md).split("\n"), full = lines.map((l, i) => (l.trim() && !/^\s*\|/.test(l) ? i : -1)).filter(i => i >= 0);
  const tail = full.slice(-8), cand = Array.from(new Set(full.slice(0, 6).concat(full.slice(-4)))); // 본문 중간의 '파일 이름:' 항목은 건드리지 않는다
  const drop = new Set(); let name = "";
  for (const i of cand) { const m = !name && lines[i].match(NAME_RE); if (m && (name = cleanName(m[1]))) drop.add(i); }
  for (const i of tail) {
    if (!name) { const m = lines[i].match(NAME_SAID_RE); if (m) name = cleanName(m[1]); }
    if (!keepGuide && GUIDE_RES.some(r => r.test(lines[i]))) drop.add(i);
  }
  return { md: drop.size ? lines.filter((_, i) => !drop.has(i)).join("\n") : String(md), name };
}

// ---------- PDF = 완성한 Word(슬라이드는 PPT)를 변환(2026-12-23 사용자 결정) ----------
// 전에는 PDF를 본고딕으로 따로 조립해(filebuilder/pdf.js) 같은 원고라도 Word와 글꼴·줄바꿈·쪽 나눔이 달랐다. 이제 Word를 먼저 만들고
// Office 변환 서버(office-render-mcp convert_pdf — 계정 커넥터와 같은 서버, 마이크로소프트 엔진)로 PDF를 받는다.
// - 원고 제목 끝에 '[슬라이드]'가 있으면 PPT를 만들어 변환한다(표시는 어느 형식에서든 떼고 만든다).
// - 목차가 있으면 변환한 PDF에서 실제 쪽을 재고, 번호가 다르면 Word를 다시 만들어 한 번 더 변환한다(변환 엔진은 목차 번호를 갱신하지 않음).
// - 마이크로소프트 변환이 실패하면 그 서버가 LibreOffice로 대신 변환하고(안내), 그것도 안 되면 전처럼 따로 조립한 PDF를 준다(안내).
// 끄기 features.pdf_from_office: false
const PDF_TIMEOUT_MS = 118000, PDF_SRC_MAX = 3000000;
const SLIDE_RE = /^(\s*#\s+[^\n]*?)[ \t]*\[슬라이드\][ \t]*$/m;
function takeSlideMark(md) { return SLIDE_RE.test(md) ? { md: md.replace(SLIDE_RE, "$1"), slides: true } : { md, slides: false }; }
async function officePdf(buf, fmt, wantTexts) {
  if (buf.length > PDF_SRC_MAX) throw new Error("파일이 3MB를 넘어 변환하지 못했습니다");
  const res = await backendRpc("office", "convert_pdf", { file_base64: buf.toString("base64"), filename: `report.${fmt}`, page_texts: !!wantTexts }, PDF_TIMEOUT_MS);
  const cont = Array.isArray(res.content) ? res.content : [];
  const t = String((cont.find(c => c && c.type === "text") || {}).text || "");
  let info = {}; try { info = JSON.parse(t); } catch (e) { info = {}; }
  if (res.isError || !info.ok) throw new Error(String(info.error || t || "PDF 변환 실패").slice(0, 300));
  const rs = cont.find(c => c && c.type === "resource" && c.resource && c.resource.blob);
  let pdf = rs ? Buffer.from(rs.resource.blob, "base64") : null;
  if (!pdf && Array.isArray(info.pdf_urls)) {
    const parts = [];
    for (const u of info.pdf_urls) { const r = await fetch(u); if (!r.ok) throw new Error(`변환한 PDF를 받지 못했습니다(HTTP ${r.status})`); parts.push(Buffer.from(await r.arrayBuffer())); }
    pdf = Buffer.concat(parts);
  }
  if (!pdf || pdf.slice(0, 4).toString() !== "%PDF") throw new Error("변환한 PDF가 비어 있습니다");
  return { pdf, engine: info.engine, pages: info.pdf_pages, texts: Array.isArray(info.page_texts) ? info.page_texts : null };
}
async function buildPdfFromOffice(md, meta, figures, slides) {
  const Toc = require("./filebuilder/toc"), t0 = Date.now(), src = slides ? "pptx" : "docx";
  let d = await buildDocFile(src, md, meta, figures);
  const ents = slides ? [] : await Toc.entries(d.buffer);
  let v = await officePdf(d.buffer, src, ents.length > 0);
  if (ents.length && v.texts) {
    const hp = Toc.headPages(ents, v.texts);
    // 다시 만들기는 앞 변환이 오래 걸리지 않았을 때만(호출 시간 한도)
    if (hp && hp.some((p, i) => p !== ents[i].page) && Date.now() - t0 < 70000) {
      try {
        const d2 = await buildDocFile(src, md, Object.assign({}, meta, { estimate: { cover: true, headPages: hp } }), figures);
        const v2 = await officePdf(d2.buffer, src, false);
        d = d2; v = v2;
      } catch (e) { d.warnings = (d.warnings || []).concat("목차의 쪽 번호가 실제 쪽과 다를 수 있습니다"); }
    }
  }
  // Word에만 뜻이 있는 안내(도식을 그림으로 넣음 등)는 PDF에 붙이지 않는다
  const warnings = (d.warnings || []).filter(w => !/고칠 수 있는 도형/.test(w));
  if (v.engine !== "office") warnings.unshift(`마이크로소프트 변환이 되지 않아 다른 변환기로 만든 PDF입니다. ${slides ? "PowerPoint" : "Word"}에서 저장한 PDF와 줄바꿈이 조금 다를 수 있습니다`);
  return { buffer: v.pdf, title: d.title, kind: d.kind, warnings, pages: v.pages, source: d.buffer };
}
async function buildPdfFile(md, meta, figures, slides) {
  if (feat().pdf_from_office === false) return buildDocFile("pdf", md, meta, figures);
  try { return await buildPdfFromOffice(md, meta, figures, slides); }
  catch (e) {
    console.log(`[pdf] Office 변환 실패, 따로 조립: ${String(e.message || e).slice(0, 200)}`);
    const r = await buildDocFile("pdf", md, meta, figures);
    r.warnings = ["Word 파일을 PDF로 변환하지 못해 PDF를 따로 만들었습니다. 글꼴과 쪽 나눔이 Word와 다릅니다"].concat(r.warnings || []);
    return r;
  }
}

async function buildFile(args) {
  const fmt = String(args.format || "").toLowerCase();
  const named = takeFileName(args.markdown || "", fmt === "md"); // MD는 답변 원문을 받으려는 것이라 안내 줄도 둔다
  const mark = takeSlideMark(named.md);
  const md = mark.md;
  let meta = args.meta && typeof args.meta === "object" ? args.meta : {};
  // 받은 보고서를 바로 공유할 수 있게 표지·머리글·바닥글·파일 속성에 '업무 에이전트'·에이전트 이름·질의를 쓰지 않는다
  // (2026-11-13 사용자 결정 — 변환기 옵션 no_author, 원고의 '표지 작성자: 없음'과 같음). 끄기: features.file_no_author = false
  const feat = CATALOG.features || {};
  if (feat.file_no_author !== false) {
    meta = Object.assign({}, meta, { no_author: true, header: "", subtitle: "", brand: "", agent: "", dept: "", question: "" });
    if (!meta.fallbackTitle || /답변$/.test(String(meta.fallbackTitle))) meta.fallbackTitle = "보고서";
  }
  if (!supported().includes(fmt)) {
    return { structuredContent: { ok: false, unsupported: true, format: fmt, message: `서버에서 만들지 않는 형식입니다: ${fmt}` } };
  }
  if (!md.trim()) throw new Error("markdown이 비어 있습니다");
  if (Array.isArray(args.figures) && args.figures.some(f => f && f.up)) args = Object.assign({}, args, { figures: await resolveFigures(args.figures, args.fig_id) });
  let r;
  if (fmt === "xlsx" && meta.figures_only === "server") r = await buildServerChartsXlsx(md, meta);
  else if (fmt === "xlsx") r = await buildXlsx(md, meta);
  else if (fmt === "hwpx") r = await buildHwpxFile(md, meta, args.figures);
  else if (fmt === "pdf") r = await buildPdfFile(md, meta, args.figures, mark.slides);
  else if (fmt === "docx" || fmt === "pptx") r = await buildDocFile(fmt, md, meta, args.figures);
  // md: 그림 블록은 자료 표, 도식은 관계 글로 바꾼 원고(서식 설정을 쓰지 않는다)
  else if (fmt === "md") r = await lazy().buildMd(md, meta);
  else return { structuredContent: { ok: false, unsupported: true, format: fmt, message: `준비 중인 형식입니다: ${fmt}` } };
  const b64 = r.buffer.toString("base64");
  const base = { ok: true, format: fmt, mime: MIME[fmt], title: named.name && meta.figures_only === undefined ? named.name : r.title, kind: r.kind, size: r.buffer.length, warnings: r.warnings };
  // PDF는 변환 전 Word·PPT를 보관한다 — 확인 단계(file_render)가 같은 Office 화면을 그린다. 따로 조립한 PDF는 확인할 원본이 없어 보관하지 않는다
  const keepBuf = fmt === "pdf" ? r.source : r.buffer;
  if (args.keep === true && keepBuf && keepBuf.length <= KEEP_MAX) {
    try { base.keep = await keepPut(fmt === "pdf" ? keepBuf.toString("base64") : b64); } catch (e) { base.keep_error = String(e.message || e).slice(0, 200); }
  }
  const max = inlineMax();
  if (b64.length <= max) return { structuredContent: Object.assign(base, { inline: b64 }) };
  const id = crypto.randomBytes(12).toString("hex");
  const n = Math.ceil(b64.length / max);
  const cmds = [];
  for (let i = 0; i < n; i++) cmds.push(["SET", `f:${id}:${i}`, b64.slice(i * max, (i + 1) * max), "EX", String(TTL_SEC)]);
  for (let i = 0; i < cmds.length; i += 20) await pipeline(cmds.slice(i, i + 20));
  return { structuredContent: Object.assign(base, { id, chunks: n }) };
}

// ---------- 그림 올리기(2026-11-13) ----------
// 페이지가 그림 PNG를 build_file 한 번에 다 실으면 요청이 너무 커져, 페이지는 그림 합계 900,000자(base64)에서 뒤 그림을 빼 왔다
// (차트 6개 뒤의 도식이 Word에서 빠진 사고). 25판부터 그림을 한 장씩 fig_put으로 올리고 build_file은 id만 받는다.
const FIG_PART_MAX = 1000000, FIG_MAX_K = 200, FIG_MAX_PART = 30;
async function figPut(args) {
  const id = String(args.id || ""), k = Number(args.k), part = Number(args.part), data = String(args.data || "");
  if (!/^[0-9a-f]{24}$/.test(id) || !Number.isInteger(k) || k < 0 || k >= FIG_MAX_K || !Number.isInteger(part) || part < 0 || part >= FIG_MAX_PART) throw new Error("id·k·part가 올바르지 않습니다");
  if (!data || data.length > FIG_PART_MAX || !/^[A-Za-z0-9+/=]+$/.test(data)) throw new Error(`data는 base64 글자 ${FIG_PART_MAX}자 이하여야 합니다`);
  await pipeline([["SET", `g:${id}:${k}:${part}`, data, "EX", String(TTL_SEC)]]);
  return { structuredContent: { ok: true, id, k, part, size: data.length } };
}
// figures 중 {up: n}인 항목을 올려 둔 그림으로 바꾼다(받은 뒤 지운다). 못 찾은 그림은 null(관계 문장·표로 대신 들어감)
async function resolveFigures(figures, figId) {
  if (!Array.isArray(figures)) return figures;
  if (!/^[0-9a-f]{24}$/.test(String(figId || ""))) return figures.map(f => (f && f.up ? null : f));
  const out = figures.slice(), keys = [];
  figures.forEach((f, k) => { const n = f && Number(f.up); if (n > 0 && n <= FIG_MAX_PART && k < FIG_MAX_K) for (let p = 0; p < n; p++) keys.push([k, p]); });
  if (!keys.length) return out;
  const vals = [];
  for (let i = 0; i < keys.length; i += 20) vals.push(...await pipeline(keys.slice(i, i + 20).map(([k, p]) => ["GET", `g:${figId}:${k}:${p}`])));
  const parts = {};
  keys.forEach(([k, p], i) => { (parts[k] = parts[k] || [])[p] = vals[i]; });
  Object.keys(parts).forEach(k => {
    const ps = parts[k], f = figures[k];
    out[k] = ps.every(x => typeof x === "string") ? { data: ps.join(""), w: f.w, h: f.h } : null;
  });
  pipeline(keys.map(([k, p]) => ["DEL", `g:${figId}:${k}:${p}`])).catch(() => {});
  return out;
}

// ---------- 파일 확인 단계(2026-11-28, 페이지 24.9판) ----------
// 페이지는 build_file(keep: true)로 받은 keep {id, parts}를 file_render에 넘긴다. 이 서버가 보관한 파일을
// Office 화면 확인 서버(office-render-mcp)로 보내 쪽 그림(모아 보기 jpeg)을 받아 돌려준다. 무엇을 몇 쪽, 어떤 해상도로
// 볼지와 그 뒤 단계(모델 검토·원고 고쳐 다시 만들기·기록·안내)는 설정 features.file_steps가 정하고 페이지는 그 단계를 차례로 실행한다.
// 이 서버의 MCP_GATE_KEYS에 중계 서버 내부 키(BACKEND_KEY)가 등록돼 있어야 한다. 파일은 사용자 개인 OneDrive를 잠시 거쳐 바로 영구 삭제된다.
const KEEP_PART = 500000, KEEP_MAX = 3000000, RENDER_TIMEOUT_MS = 150000;
async function keepPut(b64) {
  const id = crypto.randomBytes(12).toString("hex");
  const n = Math.ceil(b64.length / KEEP_PART);
  for (let i = 0; i < n; i++) await pipeline([["SET", `k:${id}:${i}`, b64.slice(i * KEEP_PART, (i + 1) * KEEP_PART), "EX", String(TTL_SEC)]]);
  return { id, parts: n };
}
async function keepGet(id, parts) {
  if (!/^[0-9a-f]{24}$/.test(String(id || "")) || !Number.isInteger(parts) || parts < 1 || parts > 8) throw new Error("keep_id·parts가 올바르지 않습니다");
  const vals = await pipeline(Array.from({ length: parts }, (_, i) => ["GET", `k:${id}:${i}`]));
  if (vals.some(v => typeof v !== "string")) throw new Error("보관한 파일이 없거나 보관 시간(10분)이 지났습니다");
  return vals.join("");
}
async function backendRpc(bid, name, args, timeoutMs) {
  const { BACKENDS } = require("./backends");
  const b = BACKENDS[bid];
  if (!b || !b.url) throw new Error(`담당 서버(${bid})가 설정돼 있지 않습니다`);
  // strictKey 서버(범위 제한 키)는 그 서버 전용 키로만 부른다(api/mcp.js backendKey와 같은 규칙)
  const own = (b.keyEnv && process.env[b.keyEnv]) || "";
  if (b.strictKey && !own) throw new Error(`${b.label} 접속 키가 설정돼 있지 않습니다`);
  const k = own || process.env.BACKEND_KEY || "";
  if (b.forceArgs) args = Object.assign({}, args, b.forceArgs);
  const url = k ? `${b.url}${b.url.includes("?") ? "&" : "?"}k=${encodeURIComponent(k)}` : b.url;
  const ctl = new AbortController(); const timer = setTimeout(() => ctl.abort(), timeoutMs);
  try {
    const r = await fetch(url, { method: "POST", signal: ctl.signal,
      headers: { "Content-Type": "application/json", "Accept": "application/json, text/event-stream" },
      body: JSON.stringify({ jsonrpc: "2.0", id: 1, method: "tools/call", params: { name, arguments: args } }) });
    const text = await r.text();
    if (!r.ok) throw new Error(`${b.label} 응답 HTTP ${r.status}`);
    let msg = null; try { msg = JSON.parse(text); } catch (e) { const m = text.match(/^data:\s*(\{.*\})\s*$/m); if (m) msg = JSON.parse(m[1]); }
    if (!msg || msg.error) throw new Error(`${b.label} 오류: ${(msg && msg.error && msg.error.message) || "응답 없음"}`);
    return msg.result || {};
  } catch (e) {
    if (e.name === "AbortError") throw new Error(`${b.label}가 ${Math.round(timeoutMs / 1000)}초 안에 응답하지 않았습니다`);
    throw e;
  } finally { clearTimeout(timer); }
}
async function fileRender(args) {
  if (feat().file_review === false) return { structuredContent: { ok: false, message: "파일 확인 단계가 꺼져 있습니다" } };
  let fmt = String(args.format || "");
  if (!["docx", "pptx", "xlsx", "pdf"].includes(fmt)) throw new Error("format은 docx·pptx·xlsx·pdf");
  const b64 = await keepGet(args.keep_id, Number(args.parts));
  if (fmt === "pdf") fmt = Buffer.from(b64, "base64").includes("ppt/slides/") ? "pptx" : "docx";
  // fallback:false — 파일 확인 단계는 Office 화면으로만 판정한다(office-render 1.5.0의 LibreOffice 대체 그림은 받지 않음)
  const call = { file_base64: b64, filename: `review.${fmt}`, fallback: false };
  if (args.pages) call.pages = String(args.pages).slice(0, 40);
  if (args.dpi) call.dpi = Math.max(40, Math.min(150, Number(args.dpi) || 60));
  if (args.sheet) call.sheet = Math.max(0, Math.min(9, Number(args.sheet) || 0));
  if (args.image_format) call.image_format = args.image_format === "jpeg" ? "jpeg" : "png";
  let res;
  try { res = await backendRpc("office", "render_office", call, RENDER_TIMEOUT_MS); }
  catch (e) { return { structuredContent: { ok: false, message: String(e.message || e).slice(0, 400) } }; }
  const cont = Array.isArray(res.content) ? res.content : [];
  let info = {}; try { info = JSON.parse((cont.find(c => c && c.type === "text") || {}).text || "{}"); } catch (e) { info = {}; }
  if (res.isError || !info.ok) return { structuredContent: { ok: false, message: String(info.error || "Office 변환에 실패했습니다").slice(0, 400) } };
  const images = [];
  let label = "";
  cont.forEach(c => {
    if (c && c.type === "text" && /쪽/.test(String(c.text)) && !/^\{/.test(String(c.text))) label = String(c.text);
    if (c && c.type === "image" && c.data) {
      const m = label.match(/^(\d+)(?:~(\d+))?쪽.*\((\d+)×(\d+)\)/);
      images.push({ data: c.data, mime: c.mimeType || "image/png", pages: m ? [Number(m[1]), Number(m[2] || m[1])] : null, w: m ? Number(m[3]) : 0, h: m ? Number(m[4]) : 0 });
    }
  });
  if (!images.length) return { structuredContent: { ok: false, message: "Office 변환 그림이 없습니다" } };
  const base = { ok: true, pdf_pages: info.pdf_pages, shown_pages: info.shown_pages, n: images.length, time: info.time };
  const payload = JSON.stringify({ images });
  const max = inlineMax();
  if (payload.length <= max) return { structuredContent: Object.assign(base, { inline: payload }) };
  const id = crypto.randomBytes(12).toString("hex");
  const n = Math.ceil(payload.length / max);
  const cmds = [];
  for (let i = 0; i < n; i++) cmds.push(["SET", `f:${id}:${i}`, payload.slice(i * max, (i + 1) * max), "EX", String(TTL_SEC)]);
  for (let i = 0; i < cmds.length; i += 20) await pipeline(cmds.slice(i, i + 20));
  return { structuredContent: Object.assign(base, { id, chunks: n }) };
}
// 원고로 고칠 수 없었던 문제를 '개선 필요 오류'(relay_usage group_by=issues)에 올린다 — 종류가 같으면 한 원인으로 묶이도록
// 오류 문구는 '형식 종류'만, 위치는 인자 요약에 둔다. 질문·답변 내용은 받지 않는다(페이지 지침이 위치·종류만 쓰게 함)
async function fileReviewLog(args, caller) {
  const usage = require("./usage");
  const fmt = String(args.format || "").replace(/[^a-z]/g, "").slice(0, 6);
  const list = (Array.isArray(args.issues) ? args.issues : []).slice(0, 10).map(x => String(x || "").replace(/\s+/g, " ").trim().slice(0, 200)).filter(Boolean);
  for (const it of list) {
    const kind = it.split("|")[0].trim().slice(0, 30) || "기타";
    await usage.recordFailure({ caller: caller || "", tool: "file_review", backend: "files", agent: "", ms: 0, err: `Office 화면 확인 ${fmt}: ${kind}`, args: `${it} (확인 ${Number(args.pages) || 0}쪽, 원고로 고침 ${Number(args.fixed) || 0}건)`.slice(0, 300) });
  }
  return { structuredContent: { ok: true, logged: list.length } };
}

async function fileChunk(args) {
  const id = String(args.id || "");
  const i = Number(args.index);
  if (!/^[0-9a-f]{24}$/.test(id) || !Number.isInteger(i) || i < 0) throw new Error("id·index가 올바르지 않습니다");
  const [data] = await pipeline([["GET", `f:${id}:${i}`]]);
  if (data == null) throw new Error("파일 조각이 없거나 보관 시간(10분)이 지났습니다. 파일을 다시 만들어 주세요.");
  // 받은 조각은 바로 지운다
  pipeline([["DEL", `f:${id}:${i}`]]).catch(() => {});
  return { structuredContent: { id, index: i, data } };
}

async function call(name, args, caller) {
  const res = name === "file_render" ? await fileRender(args || {}) : name === "file_review_log" ? await fileReviewLog(args || {}, caller) : name === "build_file" ? await buildFile(args || {}) : name === "file_chunk" ? await fileChunk(args || {}) : name === "fig_put" ? await figPut(args || {}) : name === "chart_draw" ? await chartDraw(args || {}) : name === "diagram_layout" ? await diagramLayout(args || {}) : null;
  if (!res) throw new Error(`알 수 없는 도구: ${name}`);
  const sc = res.structuredContent;
  const txt = name === "file_render" ? (sc.ok ? `Office 화면 ${sc.n}장(${(sc.shown_pages || []).length}쪽/${sc.pdf_pages}쪽)${sc.inline ? "" : ` 조각 ${sc.chunks}개`}` : `Office 화면 확인 실패: ${sc.message}`) : name === "file_review_log" ? `기록 ${sc.logged}건` : name === "fig_put" ? `그림 ${sc.k}-${sc.part} 받음` : name === "diagram_layout" ? (sc.ok ? `도식 ${sc.lay.nodes.length}상자 ${sc.lay.W}x${sc.lay.H}` : `도식 실패: ${sc.message}`) : name === "chart_draw" ? (sc.ok ? `차트 ${sc.type || ""} ${sc.w}x${sc.h}${sc.inline ? "" : ` 조각 ${sc.chunks}개`}` : `차트 실패: ${sc.message}`) : sc.inline ? `파일 ${sc.format} ${sc.size}바이트(본문 생략)` : sc.data ? `조각 ${sc.index}` : JSON.stringify(sc).slice(0, 400);
  return { content: [{ type: "text", text: txt }], structuredContent: sc };
}

module.exports = { takeFileName, takeSlideMark, buildPdfFile, TOOLS, NAMES, call, buildXlsx, buildHwpxFile, buildDocFile, _test: { fileRender, fileReviewLog, keepPut, keepGet, buildXlsx, buildFile, resolveFigures, chartDraw, isBookFigure, diagramLayout, chartArgs, isServerChart, buildServerChartsXlsx } };
