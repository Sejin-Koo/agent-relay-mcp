// lib/agents.json(에이전트 설정)이 쓰는 도구가 모두 lib/backends.js 허용 목록에 있는지 확인한다.
// push 전에 node scripts/check-catalog.js 로 돌린다. 어긋나면 종료코드 1.
const { ROUTE } = require("../lib/backends");
const cat = require("../lib/agents.json");
const errs = [];
const ids = new Set();
const SAFE_ID = /^[a-z0-9_-]{1,40}$/, COLOR = /^#[0-9a-fA-F]{3,8}$/;
const BUILTIN_ICONS = ["weather", "naver", "dart", "law", "rfp", "bid", "award", "company", "legal"];
for (const a of cat.agents) {
  if (!a.id || !a.name) errs.push(`id·name 누락: ${JSON.stringify(a).slice(0, 60)}`);
  if (a.id && !SAFE_ID.test(a.id)) errs.push(`${a.id}: id는 영문 소문자·숫자·-·_만 (40자 이내)`);
  const ik = a.icon || a.id;
  if (!(cat.icons && cat.icons[ik]) && !BUILTIN_ICONS.includes(ik)) console.warn(`(참고) ${a.id}: 아이콘 '${ik}'이 icons에 없어 기본 문서 아이콘으로 나옴`);
  if (a.color) for (const k of ["hue", "tint", "hue_dark", "tint_dark"]) if (a.color[k] && !COLOR.test(a.color[k])) errs.push(`${a.id}: color.${k}는 #RRGGBB 형식`);
  if (ids.has(a.id)) errs.push(`id 중복: ${a.id}`);
  ids.add(a.id);
  if (!cat.groups.some(g => g.id === a.group)) errs.push(`${a.id}: 없는 group ${a.group}`);
  const names = [];
  if (a.use) {
    for (const k of Object.keys(a.use)) {
      const S = cat.servers[k];
      if (!S) { errs.push(`${a.id}: servers에 없는 묶음 ${k}`); continue; }
      for (const t of a.use[k]) { names.push(t); if (!S.tools[t]) errs.push(`${a.id}: servers.${k}에 설명 없는 도구 ${t}`); }
    }
  } else if (Array.isArray(a.tools)) {
    a.tools.forEach(t => names.push(t.name));
  } else errs.push(`${a.id}: tools·use 둘 다 없음`);
  // 종료된 옛 설정은 어느 페이지에도 내려가지 않으므로 도구가 열려 있는지는 보지 않는다(2026-12-26 — 도구를 닫을 때 고칠 수 없는 옛 설정에 걸림)
}
for (const k of ["single", "composite", "doc_on", "doc_off"]) if (cat.prompts && cat.prompts[k] && !Array.isArray(cat.prompts[k])) errs.push(`prompts.${k}는 줄 배열이어야 함`);
for (const [k, v] of Object.entries(cat.icons || {})) if (!/^\s*<svg[\s>]/i.test(v) || v.length > 8000) errs.push(`icons.${k}: <svg>로 시작하는 8000자 이내 SVG여야 함`);
if (errs.length) { console.error(errs.join("\n")); process.exit(1); }
console.log(`catalog ${cat.version}: 옛 설정 형식 확인(에이전트 ${cat.agents.length}개)`);

// 옛 페이지 설정은 2026-10-24에 종료돼 어느 화면에도 가지 않는다. 여기를 고치면 '고쳤는데 반영되지 않은' 상태가 된다
// (2026-12-19 공통 원칙 한 줄이 prompts.single·composite에만 들어가 사흘간 적용되지 않음). 공통 지침은 prompts_v2.base를 고친다.
{
  const sha = require("crypto").createHash("sha256").update(JSON.stringify(["ui", "theme", "groups", "agents", "servers", "prompts", "digests"].map(k => cat[k]))).digest("hex").slice(0, 16);
  if (sha !== "479367482977b4b0") { console.error(`종료된 옛 페이지 설정(ui·theme·groups·agents·servers·prompts·digests)이 바뀌었습니다(${sha}). 새 페이지는 *_v2 키만 씁니다 — prompts_v2·agents_v2 등을 고치세요.`); process.exit(1); }
}

// ---------- 새 페이지(v2) 설정 검사 ----------
if (cat.agents_v2) {
  const e2 = [];
  const gids = new Set((cat.groups_v2 || []).map(g => g.id));
  const v2ids = new Set();
  const src = cat.sources || {};
  (cat.sections_v2 || []).forEach(s => (s.groups || []).forEach(g => { if (!gids.has(g)) e2.push(`sections_v2.${s.id}: 없는 그룹 ${g}`); }));
  const FMT = ["docx", "pptx", "pdf", "xlsx", "hwpx", "html"], KINDS = ["doc", "sheet", "slide", "image", "zip"];
  for (const a of cat.agents_v2) {
    if (!a.id || !SAFE_ID.test(a.id)) e2.push(`agents_v2: 잘못된 id ${a.id}`);
    if (v2ids.has(a.id)) e2.push(`agents_v2: id 중복 ${a.id}`);
    v2ids.add(a.id);
    if (!gids.has(a.group)) e2.push(`${a.id}: groups_v2에 없는 group ${a.group}`);
    if (!["live", "soon", "demo"].includes(a.status || "live")) e2.push(`${a.id}: status는 live|soon|demo`);
    (a.src || []).forEach(k => { if (!src[k]) e2.push(`${a.id}: sources에 없는 출처 키 ${k}`); });
    if (a.color) for (const k of ["hue", "tint", "hue_dark", "tint_dark"]) if (a.color[k] && !COLOR.test(a.color[k])) e2.push(`${a.id}: color.${k} 형식`);
    (a.out || []).forEach(f => { if (!FMT.includes(f)) e2.push(`${a.id}: out 형식 ${f}`); });
    if (a.attach && a.attach.types) a.attach.types.forEach(t => { if (!KINDS.includes(t)) e2.push(`${a.id}: attach.types ${t}`); });
    const use = a.use || {};
    let n = 0;
    for (const k of Object.keys(use)) for (const t of use[k]) {
      n++;
      if (!ROUTE[t]) e2.push(`${a.id}: 허용 목록에 없는 도구 ${t}`);
      else if (ROUTE[t] !== k) e2.push(`${a.id}: 도구 ${t}는 묶음 ${ROUTE[t]} 소속인데 ${k}에 적힘`);
    }
    if (a.status === "soon" && !n) e2.push(`${a.id}: 준비 중 에이전트에 도구가 비어 있음`);
    if ((a.status || "live") === "live" && !n && a.attach === false) e2.push(`${a.id}: 도구도 첨부도 없음`);
    if ((a.status || "live") !== "soon" && typeof a.rules !== "string") e2.push(`${a.id}: rules 없음`);
    if (a.tier && !["quick", "default", "complex"].includes(a.tier)) e2.push(`${a.id}: tier는 quick|default|complex`);
    const OUTL = (cat.prompts_v2 && cat.prompts_v2.outlines) || {};
    (a.outlines || []).forEach(t => { if (!OUTL[t]) e2.push(`${a.id}: prompts_v2.outlines에 없는 골격 ${t}`); });
    if (a.rules && /\bMCP\b|plk_|vercel/i.test(a.rules)) e2.push(`${a.id}: 규칙에 내부 서버·키 표기`);
    if (a.hub !== undefined && typeof a.hub !== "boolean") e2.push(`${a.id}: hub는 true|false`);
    // 24.11판(2026-12-04): 첨부 원본을 서버로 넘기는 에이전트(문서 번역)
    for (const k of ["xfer", "bg", "bg_xfer"]) if (a[k] !== undefined && typeof a[k] !== "boolean") e2.push(`${a.id}: ${k}는 true|false`);
    if (a.bg_xfer && !a.xfer) e2.push(`${a.id}: bg_xfer는 xfer와 함께 씁니다`);
    // 지침 줄 앞 [bg]·[!bg]는 클라우드 실행·이 창 실행에서만 쓰는 줄(페이지 24.12판이 거름, 그 전 판에는 중계 서버가 [bg] 줄을 빼고 보냄)
    if (typeof a.rules === "string" && /^\[!?b?g?\s*\]|^\[\s*bg|^\[!\s+bg/m.test(a.rules.replace(/^\[!?bg\]/gm, ""))) e2.push(`${a.id}: 지침 줄 앞 [bg]·[!bg] 표시가 깨졌습니다`);
    if (a.page_min !== undefined && !/^\d+(\.\d+)?$/.test(String(a.page_min))) e2.push(`${a.id}: page_min은 판 번호(예: 24.11)`);
    if (a.files !== undefined && !(a.files && typeof a.files === "object" && ["read", "make", "note"].every(k => a.files[k] === undefined || (typeof a.files[k] === "string" && a.files[k].length <= 400)))) e2.push(`${a.id}: files는 {read, make, note} 400자 이내 글`);
    if (a.xfer && a.attach === false) e2.push(`${a.id}: xfer인데 첨부가 꺼져 있음`);
    // xfer_optional: 옛 사본(24.10판 이하)에서는 원본 보내기 도구 없이 다른 일을 계속하는 에이전트(지침에 도구가 없을 때의 안내가 있음 — 논문 2026-12-09)
    if (a.xfer && !a.page_min && a.xfer_optional !== true) e2.push(`${a.id}: xfer 에이전트는 page_min(24.11 이상) 또는 xfer_optional: true(지침에 옛 사본 안내)가 있어야 함(옛 사본에는 원본 보내기 도구가 없음)`);
    if (a.attach && typeof a.attach === "object") {
      if (a.attach.read !== undefined && typeof a.attach.read !== "boolean") e2.push(`${a.id}: attach.read는 true|false`);
      if (a.attach.raw_ext !== undefined && !(Array.isArray(a.attach.raw_ext) && a.attach.raw_ext.every(e => /^[a-z0-9]{1,6}$/.test(e)))) e2.push(`${a.id}: attach.raw_ext는 확장자(영소문자·숫자 1~6자) 배열`);
      if (a.attach.note !== undefined && !(typeof a.attach.note === "string" && a.attach.note.length <= 400)) e2.push(`${a.id}: attach.note는 400자 이내 글`);
    }
    if (a.consultable !== undefined && typeof a.consultable !== "boolean") e2.push(`${a.id}: consultable은 true|false`);
    if (a.hub === true && a.consultable !== false) e2.push(`${a.id}: 통합 에이전트(hub)는 consultable false여야 함(다른 에이전트가 되묻는 고리 방지)`);
  }
  // 첨부 형식 두 곳 대조(2026-12-22): 공통 지침의 '첨부 읽는 법'이 읽는다고 적은 형식은 페이지가 첨부로 받는 목록(attach.raw_ext)에도 있어야 한다.
  // 지침만 고치면 페이지가 그 파일을 '지원하지 않는 형식'으로 빼고 첨부 없는 질문으로 보낸다(2026-12-19 RTF·DWG·동영상 실제 사고)
  {
    const how = (((cat.prompts_v2 || {}).base || {}).system || []).find(l => typeof l === "string" && l.includes("첨부 읽는 법")) || "";
    const KNOWN = ["7z", "rar", "eml", "rtf", "dwg", "dxf", "tiff", "mp3", "m4a", "wav", "aac", "ogg", "flac", "opus", "mp4", "mov", "webm"];
    const said = KNOWN.filter(e => new RegExp("(^|[^a-z0-9])" + e + "([^a-z0-9]|$)", "i").test(how));
    for (const a of cat.agents_v2) {
      const raw = a.attach && a.attach.raw_ext;
      if (!a.bg_xfer || !Array.isArray(raw) || !raw.includes("7z")) continue; // 공통 목록을 쓰는 에이전트만(문서 번역·영업 증빙은 자체 목록)
      const miss = said.filter(e => !raw.includes(e));
      if (miss.length) e2.push(`${a.id}: 지침은 읽는다고 하는데 첨부로 받지 않는 형식 ${miss.join("·")} — attach.raw_ext에 더하세요`);
    }
  }
  if (cat.prompts_v2 && cat.prompts_v2.report && !Array.isArray(cat.prompts_v2.report)) e2.push("prompts_v2.report는 문장 배열");
  const P2 = cat.prompts_v2 || {};
  // 질문지 형식 우선 규칙은 답변 지침(base.system)과 파일 원고 정리 지침(doc.rules) 두 곳에 있어야 한다. 답변만 지키고 'Word로 받기'가
  // 보고서로 다시 써서 표·열·시각 줄이 바뀐 사고(2026-12-22 set11). 답변 형식을 정하는 규칙을 새로 넣을 때도 doc.rules를 함께 본다.
  {
    const has = a => Array.isArray(a) && a.some(l => typeof l === "string" && l.includes("질문지") && /형식/.test(l));
    if (has((P2.base || {}).system) && !has((P2.doc || {}).rules)) e2.push("질문지 형식 우선 규칙이 prompts_v2.base.system에만 있고 prompts_v2.doc.rules에 없음 — 파일로 받을 때 형식이 바뀝니다");
  }
  if (P2.figure && !(Array.isArray(P2.figure) && P2.figure.every(x => typeof x === "string"))) e2.push("prompts_v2.figure는 문장 배열");
  if (P2.runner) {
    for (const k of ["main", "consult", "doc", "trigger_prompt"]) if (!(Array.isArray(P2.runner[k]) && P2.runner[k].length && P2.runner[k].every(x => typeof x === "string"))) e2.push(`prompts_v2.runner.${k}는 문장 배열`);
    if (P2.runner.main && !P2.runner.main.join("\n").includes("{{job}}")) e2.push("prompts_v2.runner.main에 {{job}} 자리표시자가 없음");
    if (P2.runner.main && !P2.runner.main.some(x => x.includes("{{url_hint}}"))) e2.push("prompts_v2.runner.main에 {{url_hint}} 자리표시자가 없음");
    // 초안 에이전트를 클라우드에서 실행할 때 지침에 넣는 줄(페이지 18판, 없으면 페이지 기본 문구)
    if (P2.runner.draft !== undefined && !(Array.isArray(P2.runner.draft) && P2.runner.draft.length && P2.runner.draft.every(x => typeof x === "string"))) e2.push("prompts_v2.runner.draft는 문장 배열");
  }
  if (cat.features && cat.features.background && !(P2.runner && Array.isArray(P2.runner.main))) e2.push("features.background가 켜져 있는데 prompts_v2.runner가 없음");
  // 다음 질문 예약·답변 중 새 대화(페이지 10판)
  if (cat.features) {
    for (const k of ["queue", "bg_detach"]) if (cat.features[k] !== undefined && typeof cat.features[k] !== "boolean") e2.push(`features.${k}는 true|false`);
    for (const k of ["att_guide", "att_carry_ask"]) if (cat.features[k] !== undefined && typeof cat.features[k] !== "boolean") e2.push(`features.${k}는 true|false`);
    const amf = cat.features.att_max_files, amm = cat.features.att_max_mb;
    if (amf !== undefined && !(Number.isInteger(amf) && amf >= 1 && amf <= 1000)) e2.push("features.att_max_files는 1~1000 정수");
    if (amm !== undefined && !(Number.isInteger(amm) && amm >= 1 && amm <= 200)) e2.push("features.att_max_mb는 1~200 정수");
    if (cat.features.review_once !== undefined && typeof cat.features.review_once !== "boolean") e2.push("features.review_once는 true|false");
    const mss = cat.features.ms_same;
    if (mss !== undefined && mss !== false && !(mss && typeof mss === "object" && !Array.isArray(mss) && Object.entries(mss).every(([k, v]) => ["docx", "pptx", "pdf", "hwpx"].includes(k) && ["docx", "pptx", "pdf", "hwpx"].includes(v) && k !== v))) e2.push("features.ms_same은 false 또는 {형식: 원고를 함께 쓸 형식}");
    if (cat.features.att_local_read !== undefined && !["pc", true, false].includes(cat.features.att_local_read)) e2.push("features.att_local_read는 \"pc\"|true|false");
    if (cat.features.mv_open !== undefined && !["copy", "link", "auto"].includes(cat.features.mv_open)) e2.push("features.mv_open은 copy|link|auto");
    const qm = cat.features.queue_max;
    if (qm !== undefined && !(Number.isInteger(qm) && qm >= 1 && qm <= 10)) e2.push("features.queue_max는 1~10 정수");
    // 통합 에이전트(페이지 16판부터): 작업 배정 칸 켜기, 동시에 진행하는 묻기 수, assign_agents 한 번에 맡기는 수
    if (cat.features.hub_panel !== undefined && typeof cat.features.hub_panel !== "boolean") e2.push("features.hub_panel은 true|false");
    const hp = cat.features.hub_parallel, hm = cat.features.hub_max;
    if (hp !== undefined && !(Number.isInteger(hp) && hp >= 1 && hp <= 8)) e2.push("features.hub_parallel은 1~8 정수");
    if (hm !== undefined && !(Number.isInteger(hm) && hm >= 1 && hm <= 10)) e2.push("features.hub_max는 1~10 정수");
    // 이전 대화 목록 접기(페이지 15판부터): 켜기·처음 상태(true면 접힌 채로 시작)
    // 머리글 판 번호(페이지 20판부터 페이지가 그림, 19판 이하는 서버 applyPageVersion): 끄기
    if (cat.features.version_tag !== undefined && typeof cat.features.version_tag !== "boolean") e2.push("features.version_tag는 true|false");
    // 답변은 작업 실행기에서만(페이지 25.5판부터, 그 전 판은 서버가 지침을 안내문으로 바꿈 — api/mcp.js applyBgOnlyOld)
    {
      const G = cat.ui_v2 && cat.ui_v2.bg_guides, ACT = ["retry", "attach", "drop", "new_chat", "version", "setup", "perms", "history", "jobs", "runner"];
      if (G !== undefined) for (const [k, g] of Object.entries(G)) {
        if (!g || typeof g.title !== "string" || !Array.isArray(g.steps) || !g.steps.length || g.steps.length > 8 || g.steps.some(x => typeof x !== "string" || x.length > 600)) e2.push(`ui_v2.bg_guides.${k}: title과 steps(1~8개, 600자 이내)가 필요`);
        for (const x of (g && g.actions) || []) if (!ACT.includes(x)) e2.push(`ui_v2.bg_guides.${k}: 모르는 단추 ${x}`);
      }
      if (cat.features.bg_only === true) {
        if (!G || !G._default) e2.push("features.bg_only를 켜면 ui_v2.bg_guides._default가 필요");
        const F = cat.prompts_v2 && cat.prompts_v2.fg_block;
        if (!F || ["intro", "files_old", "files", "none"].some(k => !Array.isArray(F[k]) || !F[k].length)) e2.push("features.bg_only를 켜면 prompts_v2.fg_block(intro·files_old·files·none)이 필요");
        if (!cat.prompts_v2.base || !(cat.prompts_v2.base.system || []).some(l => String(l).includes("[!bg]"))) e2.push("prompts_v2.base.system 형식 확인 필요");
      }
    }
    for (const k of ["bg_only", "version_latest", "bg_quiet", "bg_quiet_btns", "bg_late"]) if (cat.features[k] !== undefined && typeof cat.features[k] !== "boolean") e2.push(`features.${k}는 true|false`);
    if (cat.features.bg_warn_min !== undefined && !(Number(cat.features.bg_warn_min) > 0 && (!cat.features.bg_stale_min || Number(cat.features.bg_warn_min) < Number(cat.features.bg_stale_min)))) e2.push("features.bg_warn_min은 0보다 크고 bg_stale_min보다 작은 수");
    // 받지 못한 파일 보관(페이지 19판부터): 켜기·받으면 지우기
    // 24.1판: 질문 넘기기 단계 기록(trace), 보낸 뒤 연결 상태 다시 확인(status_after_send), 휴대폰에서 보낸 뒤 키보드 내리기(blur_after_send)
    for (const k of ["trace", "status_after_send", "blur_after_send", "hist_move", "hist_board_io"]) if (cat.features[k] !== undefined && typeof cat.features[k] !== "boolean") e2.push(`features.${k}는 true/false`);
    if (cat.features.xfer !== undefined) {
      const x = cat.features.xfer;
      if (!x || typeof x !== "object" || Array.isArray(x)) e2.push("features.xfer는 객체");
      else {
        const R = { put_part: [40000, 1000000], get_chunk: [20000, 900000], small_chunk: [20000, 400000], max_mb: [1, 60], max_chunks: [1, 5000] };
        for (const [k, [lo, hi]] of Object.entries(R)) if (x[k] !== undefined && !(typeof x[k] === "number" && x[k] >= lo && x[k] <= hi)) e2.push(`features.xfer.${k}는 ${lo}~${hi} 숫자`);
        for (const k of ["put_tool", "get_tool"]) if (x[k] !== undefined && !ROUTE[x[k]]) e2.push(`features.xfer.${k}: 중계 서버에 없는 도구 ${x[k]}`);
      }
    }
    for (const k of ["hist_fold", "hist_fold_default", "bg_draft", "file_keep", "file_keep_drop_on_get"]) if (cat.features[k] !== undefined && typeof cat.features[k] !== "boolean") e2.push(`features.${k}는 true/false`);
    // 숫자 설정(페이지 14판부터, 페이지 applyNumbers와 같은 범위 — 벗어나면 페이지가 기본값을 쓴다)
    const NUMS = { hist_days: [7, 365], hist_list: [20, 300], hist_board_show: [1, 30], past_scan: [5, 100], past_read: [2000, 60000], convo_in_max: [20000, 400000], ctx_turns: [2, 40], ctx_last_max: [2000, 60000], ctx_prev_max: [500, 20000], draft_days: [1, 365], file_keep_days: [1, 90], file_keep_max: [1, 30], trace_keep_days: [1, 30], mv_hours: [1, 72] };
    for (const [k, [lo, hi]] of Object.entries(NUMS)) { const v = cat.features[k]; if (v !== undefined && !(typeof v === "number" && v >= lo && v <= hi)) e2.push(`features.${k}는 ${lo}~${hi} 숫자(벗어나면 페이지가 기본값을 씀)`); }
  }
  // 최신 판 번호와 옛 사본용 판 번호 문구(2026-11-12). 원본을 새 판으로 게시하면 page_latest를 올린다
  // 작은 변화는 소수점 판(24.1 — 2026-11-21 사용자 결정), 체감되는 큰 변화는 정수 판(25)
  if (cat.page_latest !== undefined && !/^\d{1,3}(\.\d{1,2})?$/.test(String(cat.page_latest))) e2.push("page_latest는 판 번호(숫자 글, 예: \"24\"·\"24.1\")");
  // 최신판 게시 시각(원본을 올릴 때마다 페이지의 PAGE_BUILT와 같은 값으로 고친다)
  if (cat.page_published !== undefined && !/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$/.test(String(cat.page_published))) e2.push("page_published는 'YYYY-MM-DD HH:MM'");
  if (cat.page_version !== undefined) {
    const pv = cat.page_version;
    if (!pv || typeof pv !== "object" || Array.isArray(pv)) e2.push("page_version은 객체");
    else {
      for (const k of ["native_min", "tag", "tag_old", "button", "button_title", "step_title", "step_body", "step_note"]) if (pv[k] !== undefined && typeof pv[k] !== "string") e2.push(`page_version.${k}는 글`);
      if (pv.button && pv.button.replace(/\{\w+\}/g, "99").length > 24) e2.push("page_version.button은 24자 이내(서버 단추 이름 한도)");
      for (const k of ["css", "css_button"]) if (pv[k] !== undefined && !(Array.isArray(pv[k]) && pv[k].every(x => typeof x === "string" && !/url\(|image-set\(|@import|@font-face|expression\(|javascript:|\\/i.test(x)))) e2.push(`page_version.${k}는 CSS 줄 배열(바깥 자원·역슬래시 금지)`);
    }
  }
  if (cat.ui_v2 && cat.ui_v2.version_url !== undefined && !/^https:\/\/[^\s"'<>()]+$/.test(String(cat.ui_v2.version_url))) e2.push("ui_v2.version_url은 https 주소");
  if (cat.features && cat.features.background) for (const k of ["bg_stale_min", "bg_start_min", "bg_keep_days"]) if (!(Number(cat.features[k]) > 0)) e2.push(`features.${k}는 양수`);
  if (P2.convo) {
    for (const k of ["plan", "section"]) if (P2.convo[k] !== undefined && !(Array.isArray(P2.convo[k]) && P2.convo[k].length && P2.convo[k].every(x => typeof x === "string"))) e2.push(`prompts_v2.convo.${k}는 문장 배열`);
    if (P2.convo.sources !== undefined && !["auto", "list", "line", "none"].includes(P2.convo.sources)) e2.push("prompts_v2.convo.sources는 auto·list·line·none 중 하나");
    if (Array.isArray(P2.convo.section) && !P2.convo.section.join("\n").includes("{{h}}")) e2.push("prompts_v2.convo.section에 {{h}}(절 제목) 자리표시자가 없음");
  }
  // 지침 문구(prompts_v2.base)·페이지 자체 도구 설명(prompts_v2.tool_docs), 페이지 14판부터. 페이지 BASE_DEF·TDS와 같은 기준
  if (P2.base !== undefined) {
    if (!P2.base || typeof P2.base !== "object" || Array.isArray(P2.base)) e2.push("prompts_v2.base는 객체");
    else {
      const KNOWN = ["system", "consult_target", "no_rules", "ack", "consult_q", "tool_head", "tool_head_bg", "tool_group", "attach_none", "attach", "attach_more", "notes_head", "doc", "doc_off", "cont", "hist_clip", "hist_skip", "hist_clip_fg", "hist_skip_fg"];
      const FLAGS = ["bg", "by", "consult", "find", "past", "prev", "dl", "att", "folder", "notes", "draft"];
      for (const [k, v] of Object.entries(P2.base)) {
        if (!KNOWN.includes(k)) e2.push(`prompts_v2.base.${k}: 페이지가 쓰지 않는 키`);
        if (!(typeof v === "string" || (Array.isArray(v) && v.every(x => typeof x === "string")))) { e2.push(`prompts_v2.base.${k}는 글 또는 줄 배열`); continue; }
        (Array.isArray(v) ? v : [v]).forEach(l => {
          let m, t = l;
          while ((m = t.match(/^\[(!?)([a-z_]+)\]/))) { if (!FLAGS.includes(m[2])) e2.push(`prompts_v2.base.${k}: 모르는 조건 [${m[1]}${m[2]}] — 페이지는 그 줄을 빼 버림`); t = t.slice(m[0].length); }
        });
      }
      if (P2.base.system !== undefined) {
        const sysT = Array.isArray(P2.base.system) ? P2.base.system.join("\n") : String(P2.base.system);
        for (const ph of ["{{tool_docs}}", "{{agent_rules}}"]) if (!sysT.includes(ph)) e2.push(`prompts_v2.base.system에 ${ph} 자리표시자가 없음`);
      }
    }
  }
  // 다른 에이전트의 질문에 답할 때도 지킬 공통 줄(2026-11-04): [답변 구성](report)은 그때 빠지므로, 웹 검색·근거 확인 줄을
  // base.system에 "[by]" 사본으로 둔다(페이지 14판부터). by_shared는 사본을 둔 report 줄 번호 — report를 고치면 사본도 같이 고친다
  if (P2.by_shared !== undefined) {
    if (!Array.isArray(P2.by_shared) || !P2.by_shared.every(i => Number.isInteger(i) && Array.isArray(P2.report) && P2.report[i] !== undefined)) e2.push("prompts_v2.by_shared는 prompts_v2.report 줄 번호 배열");
    else {
      const sysL = P2.base && Array.isArray(P2.base.system) ? P2.base.system : [];
      P2.by_shared.forEach(i => { if (!sysL.includes("[by]" + P2.report[i])) e2.push(`prompts_v2.report[${i}]와 prompts_v2.base.system의 [by] 사본이 다름 — 둘을 같이 고치거나 by_shared 번호를 맞출 것`); });
    }
  }
  if (P2.tool_docs !== undefined) {
    if (!P2.tool_docs || typeof P2.tool_docs !== "object" || Array.isArray(P2.tool_docs)) e2.push("prompts_v2.tool_docs는 객체");
    else for (const [k, v] of Object.entries(P2.tool_docs)) if (typeof v !== "string" || !v.trim()) e2.push(`prompts_v2.tool_docs.${k}는 빈 글이 아닌 글`);
  }
  // 화면 문구 바꾸기(ui_v2.text, 페이지 14판부터): {"원래 문구": "새 문구"}. 페이지 applyTextMap과 같은 기준
  const utx = cat.ui_v2 && cat.ui_v2.text;
  if (utx !== undefined) {
    if (!utx || typeof utx !== "object" || Array.isArray(utx)) e2.push("ui_v2.text는 {\"원래 문구\": \"새 문구\"} 객체");
    else {
      const ks = Object.keys(utx);
      if (ks.length > 2000) e2.push("ui_v2.text는 2,000개 이내");
      const keys = new Set(ks.map(k => k.trim()));
      ks.forEach(k => {
        const v = utx[k], w = `ui_v2.text["${k.slice(0, 30)}"]`;
        if (!k.trim() || k.length > 2000 || typeof v !== "string" || v.length > 2000) e2.push(`${w}: 원래 문구와 새 문구는 2,000자 이내 글`);
        else if (v && v !== k && keys.has(v.trim())) e2.push(`${w}: 새 문구가 다른 원래 문구와 같아 페이지가 적용하지 않음(되풀이 방지)`);
      });
    }
  }
  // 파일 확인 단계(페이지 24.9판): features.file_steps[형식] = 단계 배열. 동작은 페이지 runFileSteps가 아는 것만
  {
    const FS = cat.features && cat.features.file_steps;
    const DO = ["status", "render", "ask", "revise", "log", "note"];
    const MSG = (cat.ui_v2 && cat.ui_v2.msgs) || {};
    const FR = (P2 && P2.file_review) || {};
    if (FS !== undefined) {
      if (!FS || typeof FS !== "object" || Array.isArray(FS)) e2.push("features.file_steps는 형식 → 단계 배열 객체");
      else for (const [f, list] of Object.entries(FS)) {
        if (!["docx", "pptx", "xlsx", "pdf", "hwpx", "md"].includes(f)) e2.push(`features.file_steps.${f}: 모르는 형식`);
        if (!Array.isArray(list)) { e2.push(`features.file_steps.${f}는 배열`); continue; }
        list.forEach((st, i) => {
          const at = `features.file_steps.${f}[${i}]`;
          if (!st || !DO.includes(st.do)) { e2.push(`${at}: do는 ${DO.join("·")} 중 하나`); return; }
          for (const k of ["msg", "ok_msg", "issues_msg"]) if (st[k] !== undefined && typeof MSG[st[k]] !== "string") e2.push(`${at}: ui_v2.msgs에 없는 문구 키 ${st[k]}`);
          if (st.do === "ask" && !(Array.isArray(FR[st.prompt || "review"]) || typeof FR[st.prompt || "review"] === "string")) e2.push(`${at}: prompts_v2.file_review에 없는 지침 ${st.prompt || "review"}`);
          if (st.do === "ask" && list.findIndex(x => x && x.do === "render") > i) e2.push(`${at}: ask 앞에 render가 있어야 함`);
          if (st.do === "render" && st.args !== undefined && (typeof st.args !== "object" || Array.isArray(st.args))) e2.push(`${at}: args는 객체`);
        });
      }
    }
    for (const [k, v] of Object.entries(FR)) {
      const t = Array.isArray(v) && v.every(x => typeof x === "string") ? v.join("\n") : typeof v === "string" ? v : null;
      if (t === null) e2.push(`prompts_v2.file_review.${k}는 글 또는 줄 배열`);
      else if (k === "review" && !t.includes("{{markdown}}")) e2.push("prompts_v2.file_review.review에 {{markdown}} 자리표시자가 없음(원고를 고치려면 필요)");
    }
  }
  if (P2.doc) for (const k of ["rules", "pptx", "other", "tail"]) if (P2.doc[k] && !(Array.isArray(P2.doc[k]) && P2.doc[k].every(x => typeof x === "string"))) e2.push(`prompts_v2.doc.${k}는 문장 배열`);
  if (cat.models !== undefined) {
    if (!Array.isArray(cat.models) || !cat.models.length) e2.push("models는 비어 있지 않은 배열");
    else cat.models.forEach((m, i) => {
      if (!m || !/^[a-z0-9.\-]{3,60}$/.test(String(m.id || ""))) e2.push(`models[${i}].id 형식(Claude API 모델 id)`);
      if (["quick", "default", "complex"].indexOf(m && m.tier) < 0) e2.push(`models[${i}].tier는 quick|default|complex`);
      if (!m || !String(m.label || "").trim()) e2.push(`models[${i}].label 없음`);
    });
  }
  if (cat.doc_style) {
    const ds = cat.doc_style, HEXC = /^([0-9A-Fa-f]{6}|auto)$/;
    Object.entries(ds.colors || {}).forEach(([k, v]) => { if (!HEXC.test(String(v))) e2.push(`doc_style.colors.${k} 형식(6자리 색)`); });
    ((ds.chart || {}).colors || []).forEach((v, i) => { if (!/^[0-9A-Fa-f]{6}$/.test(String(v))) e2.push(`doc_style.chart.colors[${i}] 형식`); });
    const walk = (o, path) => Object.entries(o || {}).forEach(([k, v]) => { if (typeof v === "number" && (!isFinite(v) || v < 0 || v > 100000)) e2.push(`doc_style.${path}${k} 범위`); else if (v && typeof v === "object" && !Array.isArray(v)) walk(v, path + k + "."); });
    walk(ds, "");
  }
  for (const a of cat.agents_v2) {
    (a.consult || []).forEach(id => { if (!v2ids.has(id)) e2.push(`${a.id}: consult 대상 없음 ${id}`); });
    (a.pro || []).forEach(p => { if (p.via && !v2ids.has(p.via)) e2.push(`${a.id}: pro.via 대상 없음 ${p.via}`); });
    const links = String(a.rules || "").match(/agent:([a-z0-9_-]+)/g) || [];
    links.forEach(l => { if (!v2ids.has(l.slice(6))) e2.push(`${a.id}: 규칙 속 agent: 링크 대상 없음 ${l}`); });
  }
  const day = /^\d{4}-\d{2}-\d{2}$/;
  (cat.notices || []).forEach((n, i) => {
    if (!n.title) e2.push(`notices[${i}]: title 없음`);
    if (n.from && !day.test(n.from)) e2.push(`notices[${i}]: from은 YYYY-MM-DD`);
    if (n.to && !day.test(n.to)) e2.push(`notices[${i}]: to는 YYYY-MM-DD`);
    if (n.from && n.to && n.from > n.to) e2.push(`notices[${i}]: 기간이 거꾸로(${n.from} > ${n.to})`);
    if (n.level && !["안내", "주의", "장애"].includes(n.level)) e2.push(`notices[${i}]: level은 안내|주의|장애`);
    if (n.page_min !== undefined && !/^\d+(\.\d+)*$/.test(String(n.page_min))) e2.push(`notices[${i}]: page_min은 숫자 버전(예: "4")`);
    if (n.page_max !== undefined && !/^\d+(\.\d+)*$/.test(String(n.page_max))) e2.push(`notices[${i}]: page_max는 숫자 버전(예: "23")`);
    (n.agents || []).forEach(id => { if (!v2ids.has(id)) e2.push(`notices[${i}]: 없는 에이전트 ${id}`); });
  });
  if (cat.legacy_until && !day.test(cat.legacy_until)) e2.push("legacy_until은 YYYY-MM-DD");
  // 화면 모양 규칙(ui_v2.css, 페이지 8판부터): CSS 글 또는 줄 배열, 60,000자 이내. 바깥 자원을 부르는 구문과 역슬래시는 금지
  // (페이지 applyServerCss와 같은 기준 — 페이지는 이런 구문이 있으면 통째로 적용하지 않는다)
  const ucss = cat.ui_v2 && cat.ui_v2.css;
  if (ucss !== undefined) {
    const ok = typeof ucss === "string" || (Array.isArray(ucss) && ucss.every(x => typeof x === "string"));
    if (!ok) e2.push("ui_v2.css는 CSS 글 또는 줄 배열");
    else {
      const t = Array.isArray(ucss) ? ucss.join("\n") : ucss;
      if (t.length > 60000) e2.push("ui_v2.css는 60,000자 이내");
      if (/url\s*\(|image-set\s*\(|image\s*\(|src\s*\(|@import|@font-face|expression\s*\(|javascript:|behavior\s*:|-moz-binding|\\/i.test(t.replace(/\/\*[\s\S]*?\*\//g, "")))
        e2.push("ui_v2.css에 허용하지 않는 구문(url( · image-set( · @import · @font-face · 역슬래시 등) — 페이지가 통째로 적용하지 않음");
      const open = (t.match(/\{/g) || []).length, close = (t.match(/\}/g) || []).length;
      if (open !== close) e2.push(`ui_v2.css 중괄호 짝이 맞지 않음({ ${open}개, } ${close}개)`);
    }
  }
  // 서버 단추(ui_v2.buttons, 페이지 9판부터): 기본 단추의 이름·숨기기·위치, 새 단추(정해진 동작 중 하나). 페이지 applyButtons와 같은 기준
  const ub = cat.ui_v2 && cat.ui_v2.buttons;
  if (ub !== undefined) {
    const BUILTIN = { hist_top: "top", notice: "top", jobs: "top", setup: "top", back: "pane", agent_hist: "pane", agent_info: "pane", new_chat: "pane" };
    const ACTIONS = ["history_all", "history", "notices", "jobs", "setup", "home", "agent", "new_chat", "agent_info", "group", "link"];
    const gids2 = new Set((cat.groups_v2 || []).map(g => g.id));
    if (!Array.isArray(ub)) e2.push("ui_v2.buttons는 배열");
    else {
      if (ub.length > 40) e2.push("ui_v2.buttons는 40개 이내");
      const slotOf = {}, seen = new Set();
      ub.forEach(b => { if (b && b.id) slotOf[b.id] = BUILTIN[b.id] || b.slot; });
      ub.forEach((b, i) => {
        const w = `ui_v2.buttons[${i}]${b && b.id ? "(" + b.id + ")" : ""}`;
        if (!b || typeof b !== "object" || !SAFE_ID.test(String(b.id || ""))) { e2.push(`${w}: id는 영문 소문자·숫자·-·_`); return; }
        if (seen.has(b.id)) e2.push(`${w}: id 중복`); seen.add(b.id);
        if (b.label !== undefined && !(typeof b.label === "string" && b.label.trim() && b.label.length <= 24)) e2.push(`${w}: label은 24자 이내 글`);
        if (b.hidden !== undefined && typeof b.hidden !== "boolean") e2.push(`${w}: hidden은 true|false`);
        if (!BUILTIN[b.id]) {
          if (!["top", "pane", "home"].includes(b.slot)) e2.push(`${w}: 새 단추의 slot은 top|pane|home`);
          if (!ACTIONS.includes(b.action)) e2.push(`${w}: action은 ${ACTIONS.join("|")} 중 하나`);
          if (!b.label) e2.push(`${w}: 새 단추에는 label 필요`);
          if (b.action === "agent" && !v2ids.has(b.agent)) e2.push(`${w}: agent 대상 없음 ${b.agent}`);
          if (b.action === "group" && !gids2.has(b.group)) e2.push(`${w}: group 대상 없음 ${b.group}`);
          if (b.action === "link" && !/^https:\/\/[^\s"'<>]+$/.test(String(b.url || ""))) e2.push(`${w}: url은 https 주소`);
          if (b.new !== undefined && typeof b.new !== "boolean") e2.push(`${w}: new는 true/false`);
          if (b.q !== undefined && !(typeof b.q === "string" && b.q.length <= 2000)) e2.push(`${w}: q는 2000자 이내 글`);
          (b.agents || []).forEach(id => { if (!v2ids.has(id)) e2.push(`${w}: agents에 없는 에이전트 ${id}`); });
          if (b.agents && b.slot !== "pane") e2.push(`${w}: agents(에이전트별 표시)는 slot pane에서만`);
        } else if (b.slot || b.action) e2.push(`${w}: 기본 단추는 slot·action을 바꿀 수 없음(label·hidden·before·after만)`);
        const ref = b.before || b.after;
        if (b.before && b.after) e2.push(`${w}: before와 after는 하나만`);
        if (ref) {
          if (!slotOf[ref] && !BUILTIN[ref]) e2.push(`${w}: 위치 기준 단추 없음 ${ref}`);
          else if ((slotOf[ref] || BUILTIN[ref]) !== slotOf[b.id]) e2.push(`${w}: 위치 기준 ${ref}가 다른 자리(slot)에 있음`);
        }
      });
    }
  }
  // 문서 번역(doctrans)과 논문(paper)의 번역 절차는 같아야 한다(사용자 결정 2026-12-09 — 번역 에이전트를 고치면 논문 에이전트도 같이).
  // doctrans 3~8절 ↔ paper 11-2~11-7: 절 제목·절 번호 참조·파일 넣기 첫 줄·답변 첫 줄의 서지 문구만 다르고 나머지는 글자까지 같아야 한다.
  {
    const dt = cat.agents_v2.find(a => a.id === "doctrans"), pp = cat.agents_v2.find(a => a.id === "paper");
    if (dt && pp) {
      const sec = (r, h) => { const i = r.indexOf(h); if (i < 0) return null; const j = r.indexOf("\n###", i + h.length); return r.slice(i + h.length, j < 0 ? r.length : j).replace(/^[^\n]*\n/, "").trim(); };
      const pairs = [["### 3.", "#### 11-2."], ["### 4.", "#### 11-3."], ["### 5.", "#### 11-4."], ["### 6.", "#### 11-5."], ["### 7.", "#### 11-6."], ["### 8.", "#### 11-7."]];
      const norm = t => t.split("\n").filter(l => !/^\[!?bg\]1\. 파일 넣기/.test(l))
        .map(l => l.replace(/^- 맨 앞에 서지 한 줄\(제목·저널·연도·DOI 링크\)과 번역한 원문\([^)]*\)을 적는다\. 이어서 만든 파일\(이름·형식\),/, "- 만든 파일(이름·형식),")
          .replace(/11-6대로/g, "7절대로").replace(/11-3대로/g, "4절대로").replace(/11-5 표/g, "6절 표")).join("\n");
      for (const [h1, h2] of pairs) {
        const a = sec(dt.rules || "", h1), b = sec(pp.rules || "", h2);
        if (a === null || b === null) { e2.push(`번역 절차 동기화: doctrans '${h1}' 또는 paper '${h2}' 절이 없음`); continue; }
        if (norm(a) !== norm(b)) e2.push(`번역 절차 동기화: doctrans '${h1}'과 paper '${h2}'가 다릅니다 — 문서 번역 에이전트를 고치면 논문 에이전트 11절도 같이 고칩니다`);
      }
      const tu = JSON.stringify((dt.use || {}).translate || []), pu = JSON.stringify((pp.use || {}).translate || []);
      if (tu !== pu) e2.push(`번역 절차 동기화: doctrans와 paper의 use.translate 도구 목록이 다릅니다`);
    }
  }
  // 지침이 열려 있지 않은 도구를 쓰라고 하거나, 배정된 도구를 '없다'고 적었는지(guide-lint.js, 2026-12-22)
  e2.push(...require("./guide-lint").lint(cat, ROUTE));
  if (e2.length) { console.error(e2.join("\n")); process.exit(1); }
  console.log(`새 페이지 설정: 에이전트 ${cat.agents_v2.length}개, 출처 ${Object.keys(src).length}개, 공지 ${(cat.notices || []).length}건 검사 통과`);
}

// 파일 변환기 사본(lib/filebuilder/)이 계정 스킬 원본에서 복사한 그대로인지 — 사본을 직접 고치면 실패
{
  const r = require("child_process").spawnSync(process.execPath, [require("path").join(__dirname, "sync-filebuilder.js"), "--check"], { encoding: "utf8" });
  process.stdout.write(r.stdout || ""); process.stderr.write(r.stderr || "");
  if (r.status !== 0) process.exit(1);
}
