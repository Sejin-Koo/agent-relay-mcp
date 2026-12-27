// 원고(마크다운) → 파일. 계정 스킬 sys-file-builder의 핵심 모듈(원본).
// 업무 에이전트 중계 서버는 이 폴더의 사본(lib/filebuilder/)을 가져다 쓴다 — 고칠 때는 이 원본을 고치고 사본을 다시 복사한다.
//   buildXlsx(md, meta, style)        ```valuation-model JSON 블록이 있으면 수식 연결 가치평가 모델, 없으면 표 → 시트
//   buildHwpx(md, meta, figures, style)  한글(HWPX). figures = 원고의 그림 블록 순서대로 {data(base64 PNG), w, h} 또는 null
//   buildDocx(md, meta, figures, style)  Word. 도식(```diagram)은 고칠 수 있는 도형으로 바꾸고 그림은 대체본으로 남긴다
//   buildPptx(md, meta, figures, style)  PowerPoint. 도식은 도형·글상자·연결선, 차트는 그림
//   buildPdf(md, meta, figures, style)   PDF(글자가 살아 있는 PDF, 본고딕). 표지·목차는 본문 10쪽 이상(경계 9쪽)
//   그림 PNG가 없는 그림 블록은 차트는 자료 표로, 도식은 관계 문장으로 바꿔 넣는다
// style = 문서 서식 설정(없으면 기본값). meta = { subtitle, header, fallbackTitle, brand, agent, date, dept, images, estimate:{pages}, cover:true|false }
// 한글: 본문 추정 10쪽 이상(경계 9쪽)이면 표지·목차, 바닥글 쪽 번호. estimate.pages가 오면 추정 대신 그 값, cover로 강제할 수 있다
const { marked } = require("marked");
const JSZip = require("jszip");
const { figuresFromMarkdown, isChart, normalize } = require("./chart-spec");
const { buildChartWorkbook, injectCharts } = require("./xlsx-bar");
const Butterfly = require("./butterfly");
const DocExport = require("./docexport");
const FormDoc = require("./formdoc");
const { buildGenericWorkbook } = require("./xlsx-generic");
const { buildValuationWorkbook } = require("./xlsx-valuation");

// ---------- 참고 자료·추가로 볼 항목(2026-12-27 사용자 결정) ----------
// 채팅 답변은 본문에서 뺀 내용을 접힌 칸(<details><summary>제목</summary> … </details>)에 담는다. 파일에서는 접지 않고 제목을 소제목(###)으로 펼친다
// (그대로 두면 HTML 조각이 버려져 칸 제목이 사라진다). 코드 블록 안의 글자는 고치지 않는다
function unfold(md) {
  const out = []; let fence = null;
  String(md == null ? "" : md).replace(/\r\n/g, "\n").split("\n").forEach(ln => {
    const f = ln.match(/^\s*(`{3,}|~{3,})(.*)$/);
    if (f && !fence) fence = f[1];
    else if (f && f[1][0] === fence[0] && f[1].length >= fence.length && !f[2].trim()) { fence = null; out.push(ln); return; }
    if (fence || !/<\/?(details|summary)\b/i.test(ln)) { out.push(ln); return; }
    const t = ln.replace(/<summary[^>]*>([\s\S]*?)<\/summary>/gi, (m, x) => { const h = x.replace(/<[^>]+>/g, "").trim(); return h ? `\n\n### ${h}\n\n` : ""; })
      .replace(/<\/?(details|summary)\b[^>]*>/gi, "\n");
    t.split("\n").forEach(x => out.push(x));
  });
  // 접힌 칸 안에 같은 제목을 한 번 더 쓴 경우 하나만 남긴다
  return out.join("\n").replace(/(^|\n)### ([^\n]+)\n\s*\n(?:#{3,6} |\*\*)\2(?:\*\*)?[ \t]*(?=\n|$)/g, "$1### $2");
}
// 본문 뒤에 붙는 절. 그 첫 절은 새 쪽에서 시작한다(Word·한글·PDF — PowerPoint는 절마다 새 슬라이드라 그대로)
const BACK_RE = /^(참고\s*자료|추가로\s*볼\s*항목)$/;
function markBack(model) {
  const i = model.sections.findIndex(s => BACK_RE.test(String(s.heading || "").trim()));
  if (i > 0) model.sections[i].newPage = true;
  return model;
}

const VAL_RE = /```valuation-model\s*\n([\s\S]*?)```/;
const useStyle = (st) => { DocExport.setStyle(st && typeof st === "object" ? st : null); return DocExport.getStyle(); };
const eok = (v) => (typeof v === "number" && isFinite(v)) ? Math.round(v / 100).toLocaleString("en-US") : "n/a";

// 모델이 계산한 핵심 값(억원) 한 줄 — 답변 숫자와 비교하는 데 쓴다
function summaryLine(x) {
  return `Excel 모델 계산값(억원) ${x.name}: ` + [
    isFinite(x.dcf.mid) ? `DCF ${eok(x.dcf.lo)}~${eok(x.dcf.hi)}(중앙 ${eok(x.dcf.mid)})` : "",
    isFinite(x.comp.mid) ? `상대가치 종합 ${eok(x.comp.mid)}` : "",
    `적정가치 ${eok(x.fair.lo)}~${eok(x.fair.hi)}(중앙 ${eok(x.fair.mid)})`,
    x.market ? `시가총액 ${eok(x.market.mid)}` + (x.base_price ? `(기준주가 ${Math.round(x.base_price).toLocaleString("en-US")}원)` : "") : "",
    x.refs ? `참고가격 — 최근 거래가격 ${eok(x.refs.tx.mid)}, 보충적 평가액 ${eok(x.refs.supp.mid)}, 장부 순자산 ${eok(x.refs.book.mid)}(비교 기준: ${x.refs.sel})` : ""
  ].filter(Boolean).join(", ");
}

async function buildXlsx(md, meta, style) {
  meta = meta || {};
  md = unfold(md);
  const warnings = [];
  const st = useStyle(style);
  const m = String(md).match(VAL_RE);
  if (m) {
    let spec = null;
    try { spec = JSON.parse(m[1]); } catch (e) { warnings.push("가치평가 모델 블록의 JSON을 읽지 못해 표만 시트로 만들었습니다: " + e.message); }
    if (spec) {
      try {
        // 원고에 '표지 작성자: 없음'이 있으면 표지 시트에도 작성 주체(브랜드·에이전트·부서)를 쓰지 않는다
        const noAuth = !!meta.no_author || /^[*_\s]*표지\s*작성자\s*[:：]\s*(없음|표시\s*안\s*함|표시하지\s*않음)/m.test(String(md));
        const r = await buildValuationWorkbook(spec, { font: st.font, confidential: st.elements && st.elements.confidential, brand: noAuth ? "" : meta.brand, agent: noAuth ? "" : meta.agent, date: meta.date, dept: noAuth ? "" : meta.dept, noAuthor: noAuth });
        r.summary.forEach(x => warnings.push(summaryLine(x)));
        return { buffer: r.buffer, title: r.title, kind: "valuation", summary: r.summary, warnings };
      } catch (e) {
        if (e.code !== "bad_model") throw e;
        warnings.push(e.message + " — 표만 시트로 만들었습니다.");
      }
    }
  }
  const model = DocExport.mdToModel(String(md).replace(VAL_RE, ""), s => marked.lexer(s), {
    subtitle: meta.subtitle || "", header: meta.header || "", fallbackTitle: meta.fallbackTitle || "에이전트 답변", noAuthor: !!meta.no_author
  });
  // ```chart 블록은 그림자료 시트(표·수식·의미 범례·숫자 라벨이 든 Excel 차트)로 만들고, 나머지 표는 그 뒤에 시트로 붙인다
  let charts = [];
  // 막대·꺾은선·영역·원·도넛·혼합·양쪽 가로 막대(butterfly.js) — 그 밖의 scatter·ECharts 설정 차트는 자료 표 시트로 들어간다
  try { charts = figuresFromMarkdown(String(md).replace(VAL_RE, "")).map((f, i) => Object.assign(f, { ci: i })).filter(f => f.kind === "chart").map((f, j) => ({ spec: f.spec, no: f.no, j })).filter(f => isChart(f.spec) || Butterfly.detect(f.spec)); }
  catch (e) { warnings.push(e.message + " — 차트 시트 없이 표만 시트로 만들었습니다"); }
  // 그림자료 엑셀(meta.figures_only): 보고서(Word·한글·PDF)와 짝으로 주는 원본 — 그림 시트만(표 시트 없음). 계정 scripts/chart.js xlsx와 같은 시트
  if (meta.figures_only) {
    if (!charts.length) throw new Error("그림자료로 만들 그래프(막대·꺾은선·영역·원·도넛·혼합)가 원고에 없습니다");
    const palette = style && style.chart && Array.isArray(style.chart.colors) ? st.chart.colors : null;
    const r = await buildChartWorkbook(charts, { font: st.font, palette });
    r.skipped.forEach(x => warnings.push(`그림 ${x.no}: 차트 시트로 만들지 못했습니다 — ${x.reason}`));
    if (!r.sheets.length) throw new Error("그림자료 시트를 하나도 만들지 못했습니다");
    return { buffer: r.buffer, title: model.title + "_그림자료", kind: "figures", charts: r.sheets.length, warnings };
  }
  if (charts.length) {
    // 서식 설정을 받은 경우(중계 서버) 그 차트 색을 기본 색으로 — 페이지가 그린 그림과 색이 같아진다. 명령줄은 보고서 시각화 규칙 색
    const palette = style && style.chart && Array.isArray(style.chart.colors) ? st.chart.colors : null;
    const cw = await buildChartWorkbook(charts, { font: st.font, returnWb: true, palette });
    cw.skipped.forEach(x => warnings.push(`그림 ${x.no}: 차트 시트로 만들지 못해 자료 표로 넣었습니다 — ${x.reason}`));
    if (cw.sheets.length) {
      const wb = await buildGenericWorkbook(model, DocExport, st, meta, { wb: cw.wb, returnWb: true, skipCharts: new Set(cw.sheets.map(x => charts[x.k].j)), usedNames: cw.sheets.map(x => x.sheet) });
      // 시트 순서: 그림 시트(차트 시트·그림 자료 표 시트)를 그림 번호 순으로 앞에, 나머지 표 시트는 원래 순서로 뒤에
      const fno = ws => { const m = ws.name.match(/^그림(\d+)(\s|$)/); return m ? Number(m[1]) : null; };
      const sorted = wb.worksheets.slice().sort((a, b) => {
        const fa = fno(a), fb = fno(b);
        if (fa != null && fb != null) return fa - fb;
        if (fa != null) return -1;
        if (fb != null) return 1;
        return a.orderNo - b.orderNo;
      });
      sorted.forEach((ws, k) => { ws.orderNo = k; });
      const buffer = await injectCharts(Buffer.from(await wb.xlsx.writeBuffer()), cw.charts);
      return { buffer, title: model.title, kind: "tables", charts: cw.sheets.length, warnings };
    }
  }
  const buffer = await buildGenericWorkbook(model, DocExport, st, meta);
  return { buffer, title: model.title, kind: "tables", warnings };
}

async function buildHwpx(md, meta, figures, style) {
  meta = meta || {};
  if (FormDoc.kindOf(md)) throw formOnlyWord(md);

  useStyle(style);
  md = unfold(md);
  const model = DocExport.mdToModel(String(md), s => marked.lexer(s), { subtitle: meta.subtitle || "", header: meta.header || "", fallbackTitle: meta.fallbackTitle || "에이전트 답변", noAuthor: !!meta.no_author, images: !!meta.images, date: meta.date || "" });
  markBack(model);
  const figs = (Array.isArray(figures) ? figures : []).map(f => (f && typeof f.data === "string" && f.data.length > 100) ? { data: f.data.replace(/^data:image\/png;base64,/, ""), w: Number(f.w) || 16, h: Number(f.h) || 9 } : null);
  const buffer = await DocExport.buildHwpx(model, JSZip, require("./hwpx-tpl.json"), { figures: figs, nodebuffer: true, creator: meta.brand || meta.agent || "업무 에이전트", date: meta.date || "", dept: meta.dept || "", estimate: meta.estimate || null, cover: meta.cover });
  const nFig = model.sections.reduce((n, s) => n + s.blocks.filter(b => b.type === "figure").length, 0);
  const placed = figs.filter(Boolean).length;
  return { buffer, title: model.title, kind: "document", model, warnings: nFig > placed ? [`그림 ${nFig}개 중 ${placed}개만 그림으로 넣고 나머지는 그림 자료를 표로 넣었습니다`] : [] };
}

// 양식 문서는 지금 Word로만 만든다 — 다른 형식으로 요청하면 이유를 알린다(보고서 서식으로 잘못 만들지 않게)
function formOnlyWord(md) {
  const k = FormDoc.kindOf(md);
  const e = new Error(`양식 문서(문서 종류: ${k.label})는 Word(docx)로만 만듭니다. Word로 다시 요청하세요 — PDF가 필요하면 Word 파일을 PDF로 저장합니다.`);
  e.code = "form_word_only";
  return e;
}

// ---------- Word·PowerPoint·PDF ----------
const DEFAULT_DEPT = "업무 에이전트 작성 자료";
// 흰 점 하나짜리 PNG — 그림 없이 도형으로 넣는 도식의 Word 대체 그림 자리
const BLANK_PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8/x8AAwMCAO+ip1sAAAAASUVORK5CYII=";
function docModel(md, meta, figures, opt) {
  opt = opt || {};
  DocExport.setLabels({ dept: meta.dept || DEFAULT_DEPT, creator: meta.brand || meta.agent || "업무 에이전트" });
  const model = markBack(DocExport.mdToModel(unfold(md), s => marked.lexer(s), { subtitle: meta.subtitle || "", header: meta.header || "", fallbackTitle: meta.fallbackTitle || "에이전트 답변", noAuthor: !!meta.no_author, images: !!meta.images, date: meta.date || "" }));
  const figs = Array.isArray(figures) ? figures : [];
  let i = 0, placed = 0, total = 0;
  const nativeWarn = [];
  const Diagram = require("./diagram");
  model.sections.forEach(sec => {
    sec.blocks = sec.blocks.flatMap(b => {
      if (b.type !== "figure") return [b];
      total++;
      b.no = total; // 그림 번호 = 원고의 그림 블록 순서(그림 대신 표로 넣은 것도 센다 — Excel 그림자료 시트·한글과 같은 번호)
      const f = figs[i++];
      // PowerPoint: 이 변환기가 그리는 차트(막대·꺾은선·영역·원·도넛·혼합)는 그림 대신 고칠 수 있는 차트로(그림이 없어도)
      // 양쪽 가로 막대(ECharts option 또는 type "butterfly")도 고칠 수 있는 차트로(2026-11-21) — chart-spec.js는 페이지 사본과 같게 두려고 따로 판정
      if (opt.nativeCharts && b.kind === "chart") {
        const bf = Butterfly.detect(b.spec);
        if (bf) { b.chart = bf; placed++; return [b]; }
      }
      if (opt.nativeCharts && b.kind === "chart" && isChart(b.spec)) {
        try { b.chart = normalize(b.spec, { palette: opt.palette }); placed++; return [b]; }
        catch (e) { nativeWarn.push(`그림 ${b.no}: PowerPoint 차트로 넣지 못해 그림·표로 넣었습니다 — ${e.message}`); }
      }
      if (f && typeof f.data === "string" && f.data.length > 100) {
        const data = f.data.replace(/^data:image\/png;base64,/, "");
        b.img = { bytes: Buffer.from(data, "base64"), dataUrl: "data:image/png;base64," + data, w: Number(f.w) || 16, h: Number(f.h) || 9 };
        if (b.kind === "diagram") { try { b.img.lay = Diagram.layout(b.spec); } catch (e) { /* 배치하지 못하면 그림만 넣는다 */ } }
        placed++;
        return [b];
      }
      if (b.kind === "image" && b.src) return [b];
      // 도식 그림이 없어도(페이지가 그림 크기 한도로 못 보낸 경우 등) Word·PowerPoint는 서버가 배치해 고칠 수 있는 도형으로 넣는다
      // (Word는 빈 대체 그림 자리에 도형 묶음을 넣는다 — 2026-11-13 Word 그림 7 빠짐 사고). PDF·한글은 아래 관계 문장
      if (b.kind === "diagram" && opt.diagramShapes) {
        try {
          const lay = Diagram.layout(b.spec);
          b.img = { bytes: Buffer.from(BLANK_PNG, "base64"), dataUrl: "data:image/png;base64," + BLANK_PNG, w: lay.W, h: lay.H, lay, blank: true };
          lay._force = true; placed++;
          return [b];
        } catch (e) { /* 배치하지 못하면 관계 문장 */ }
      }
      // 그림이 없으면: 차트는 자료 표, 도식은 관계 문장
      const out = [];
      out.push({ type: "p", role: "caption", text: `[그림 ${b.no}] ` + (b.title || "") });
      if (b.kind === "diagram") {
        let lines = [];
        try { lines = Diagram.describe(b.spec); } catch (e) { lines = []; }
        if (lines.length) out.push({ type: "bullets", items: lines.map(t => ({ text: t, level: 0 })) });
      } else {
        const t = DocExport.figureTable(b.spec);
        if (t) out.push({ type: "table", headers: t.headers, rows: t.rows });
      }
      if (b.source) out.push({ type: "p", role: "src", text: "자료: " + b.source });
      return out;
    });
  });
  // 파일 경로 그림(명령줄 ![캡션](파일.png)) — 원고 파일 기준 경로를 읽는다
  if (meta.images && meta.base) {
    const fs = require("fs"), path = require("path");
    model.sections.forEach(sec => sec.blocks.forEach(b => {
      if (b.type === "figure" && b.kind === "image" && b.src && !b.img) {
        try {
          const buf = fs.readFileSync(path.resolve(meta.base, b.src));
          const w = buf.readUInt32BE(16), h = buf.readUInt32BE(20);
          b.img = { bytes: buf, dataUrl: "data:image/png;base64," + buf.toString("base64"), w, h }; placed++;
        } catch (e) { /* 읽지 못한 그림은 빠진다 */ }
      }
    }));
  }
  const warnings = (total > placed ? [`그림 ${total}개 중 ${placed}개만 그림으로 넣고 나머지는 그림 자료를 표·문장으로 넣었습니다`] : []).concat(nativeWarn);
  // 제목만 있고 본문이 없는 절은 원고의 결함이다 — 파일은 만들되 알려서 에이전트가 원고를 고치게 한다
  const empty = model.sections.filter(s => s.heading && !s.blocks.length).map(s => s.heading);
  if (empty.length) warnings.push(`본문이 없는 절이 있습니다: ${empty.join(", ")} — 원고에서 그 절을 채우거나 지우세요`);
  return { model, warnings };
}

async function buildDocx(md, meta, figures, style) {
  meta = meta || {};
  useStyle(style);
  const d = require("docx");
  // 양식 문서(제목 다음 줄 '문서 종류: …')는 보고서 서식 대신 조문형 양식으로 만든다(lib/formdoc.js)
  if (FormDoc.kindOf(md)) {
    const f = FormDoc.build(md, d, { font: DocExport.getStyle().font });
    const fbuf = await uniqueDocPr(await d.Packer.toBuffer(f.document));
    return { buffer: fbuf, title: f.title, kind: "form", formKind: f.kind, warnings: f.warnings };
  }
  const { model, warnings } = docModel(md, meta, figures, { diagramShapes: true });
  // 표지·목차 여부: 페이지가 잰 값(meta.estimate.cover·headPages)이 있으면 그 값, 없으면 meta.cover, 그것도 없으면 쪽수 추정
  const est = meta.estimate && typeof meta.estimate === "object" ? meta.estimate : null;
  let cover;
  if (meta.cover === true || meta.cover === false) cover = meta.cover;
  else if (est) cover = !!est.cover;
  else cover = estimateWordPages(model) >= DocExport.coverMin();
  const opt = cover ? { cover: true, pages: (est && Array.isArray(est.headPages)) ? est.headPages : [] } : {};
  let buf = await d.Packer.toBuffer(DocExport.buildDocx(model, d, opt));
  const diagRep = [];
  if (cover || (model._diag && model._diag.length)) buf = await DocExport.finalizeDocx(buf, JSZip, cover ? DocExport.headList(model).length : 0, "nodebuffer", model._diag, diagRep);
  // 도형으로 넣으면 글자가 넘쳐 그림이 더 나은 도식은 그림으로 남는다 — 고칠 수 있는 도형은 PPT 파일에 있다고 알린다
  buf = await uniqueDocPr(buf);
  const kept = diagRep.filter(r => !r.shapes).length;
  if (kept) warnings.push(`도식 ${diagRep.length}개 중 ${kept}개는 도형으로 넣으면 글자가 도형 밖으로 넘쳐 그림으로 넣었습니다. 고칠 수 있는 도형은 같은 답변을 PPT 파일로 받으면 들어 있습니다`);
  return { buffer: buf, title: model.title, kind: "document", warnings, diagrams: diagRep };
}
// Word 파일 마무리 점검(Office 스키마 검증기 기준으로 고친다):
// ① 그림·도형 묶음의 wp:docPr id가 겹치지 않게(docx 라이브러리는 그림마다 id 1) ② 목차용 책갈피 id가 겹치지 않게(모두 1로 나옴)
// ③ word/fontTable.xml이 문서 관계에 빠져 있으면 추가. 셋 다 Word가 '읽을 수 없는 내용'으로 복구를 묻는 원인이 될 수 있다
// ④ 기본 문단의 wordWrap=0을 넣지 않고, 들어 있으면 걷어 낸다(Word가 한글·영어 낱말 중간에서 줄을 바꾼다)
async function uniqueDocPr(buf) {
  const zip = await JSZip.loadAsync(buf, { createFolders: false });
  const f = zip.file("word/document.xml");
  let xml = await f.async("string"), changed = false;
  const ids = (xml.match(/<wp:docPr id="\d+"/g) || []);
  if (new Set(ids).size !== ids.length) { let k = 0; xml = xml.replace(/<wp:docPr id="\d+"/g, () => `<wp:docPr id="${1000 + (++k)}"`); changed = true; }
  const bs = (xml.match(/<w:bookmarkStart [^>]*w:id="(\d+)"/g) || []).map(t => t.match(/w:id="(\d+)"/)[1]);
  if (new Set(bs).size !== bs.length) {
    let n = 0; const stack = [];
    xml = xml.replace(/<w:bookmark(Start|End)\b([^>]*?)w:id="\d+"/g, (m, kind, mid) => {
      if (kind === "Start") { const id = 100 + (++n); stack.push(id); return `<w:bookmarkStart${mid}w:id="${id}"`; }
      const id = stack.length ? stack.pop() : 100 + (++n); return `<w:bookmarkEnd${mid}w:id="${id}"`;
    });
    changed = true;
  }
  if (changed) zip.file("word/document.xml", xml);
  // ④ wordWrap=0을 걷어 낸다. 이 값은 Word에서 '낱말 중간 줄바꿈 허용'이라 한글·영어 모두 낱말 가운데서 줄이 바뀐다
  //    (2026-12-02 데스크톱 Word·웹 Office 실측 — 같은 문장을 wordWrap=0/없음으로 나란히: 0이면 "원어/를"·"gluca/gon",
  //    없으면 낱말 단위). 2026-11-13에 "비/교" 끊김 대책으로 넣었으나 LibreOffice는 이 값을 무시해 효과를 확인하지 못했다.
  //    Word 기본값(요소 없음)이 낱말 단위다. 기본 언어 ko-KR은 넣지 않는다(LibreOffice에서 "5.6%"를 끊는 부작용)
  const stF = zip.file("word/styles.xml");
  if (stF) {
    let st = await stF.async("string"), st0 = st;
    st = st.replace(/<w:wordWrap w:val="(0|false|off)"\s*\/>/g, "");
    st = st.replace(/<w:pPrDefault><w:pPr><\/w:pPr><\/w:pPrDefault>/, "<w:pPrDefault/>");
    if (st !== st0) { zip.file("word/styles.xml", st); changed = true; }
  }
  const relF = zip.file("word/_rels/document.xml.rels");
  if (zip.file("word/fontTable.xml") && relF) {
    let rels = await relF.async("string");
    if (!/relationships\/fontTable"/.test(rels)) {
      rels = rels.replace("</Relationships>", '<Relationship Id="rIdFontTable" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/></Relationships>');
      zip.file("word/_rels/document.xml.rels", rels); changed = true;
    }
  }
  // ⑤ 폴더 항목(word/ 등)을 빼고 저장한다 — 클라우드 공동 편집에서 열리지 않은 실측이 있다(docx 스킬 점검 항목)
  const dirs = Object.keys(zip.files).filter((k) => zip.files[k].dir);
  if (dirs.length) { dirs.forEach((k) => { delete zip.files[k]; }); changed = true; }
  return changed ? zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }) : buf;
}
// 쪽수 대강 추정(페이지가 잰 값이 없을 때만) — 한글 추정과 같은 방식(글자 수·표 행·그림)
function estimateWordPages(model) {
  let lines = 0;
  model.sections.forEach(s => {
    lines += 3;
    s.blocks.forEach(b => {
      if (b.type === "table") lines += 2 + b.rows.length * 1.6;
      else if (b.type === "figure") lines += 18;
      else if (b.type === "bullets") b.items.forEach(it => { lines += Math.ceil(DocExport.plain(it.text).length / 52) + 0.3; });
      else if (b.text) lines += Math.ceil(DocExport.plain(b.text).length / 55) + 0.4;
    });
  });
  return Math.ceil(lines / 38);
}

// pptxgenjs 3.12는 한 문단에 글 조각이 여럿이면(일부만 굵게) 조각마다 <a:pPr>를 다시 써서, 문단 중간에 pPr이 끼는
// XML을 만든다(a:p 안의 순서는 pPr → 글 조각이어야 함). 글 조각(</a:r>) 바로 뒤의 pPr은 지운다.
async function fixPptxParas(buf, more) {
  const JSZip = require("jszip");
  const zip = await JSZip.loadAsync(buf);
  if (more) await more(zip);
  const names = Object.keys(zip.files).filter(n => /^ppt\/slides\/slide\d+\.xml$/.test(n));
  for (const n of names) {
    const x = await zip.file(n).async("string");
    // 한글 줄바꿈은 띄어쓰기 단위로: 글 조각 언어를 한국어(lang="ko-KR", altLang="en-US")로 표시하고 eaLnBrk="0".
    // pptxgenjs 기본 언어 en-US로 두면 PowerPoint가 "항목검색(" 다음 줄에 "잘림 없음)"처럼 괄호 뒤에서 끊었다.
    // 사용자 PowerPoint 실측(2026-11-13, 같은 문장 5가지): eaLnBrk="0"만으로는 그대로, 언어 ko-KR로 바꾸면 "출원인" 뒤에서 바뀜.
    // 본문 글 높이(txtLines)와 표 칸 높이(pptLines)도 띄어쓰기 단위로 재므로 계산과 실제 배치가 맞는다
    const y = x.replace(/(<\/a:r>)<a:pPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:pPr>)/g, "$1")
      .replace(/(<a:(?:rPr|endParaRPr)\b(?![^>]*\baltLang=)[^>]*?)\blang="en-US"/g, '$1lang="ko-KR" altLang="en-US"')
      .replace(/<a:pPr\b(?![^>]*\beaLnBrk=)/g, '<a:pPr eaLnBrk="0"')
      .replace(/<a:p>(?!<a:pPr\b)/g, '<a:p><a:pPr eaLnBrk="0"/>');
    if (y !== x) zip.file(n, y);
  }
  // 폴더 항목(ppt/ 등)도 뺀다 — 폴더 항목이 든 Office 파일은 클라우드 저장소에서 열기·공동 편집이 실패한 사례가 있다(Office 검증 도구 안내)
  // (JSZip의 remove(폴더)는 안의 파일까지 지우므로 파일만 새 zip에 같은 순서로 옮긴다)
  const out = new JSZip();
  for (const n of Object.keys(zip.files)) if (!zip.files[n].dir) out.file(n, await zip.files[n].async("uint8array"), { createFolders: false });
  return out.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}

async function buildPptx(md, meta, figures, style) {
  meta = meta || {};
  if (FormDoc.kindOf(md)) throw formOnlyWord(md);

  useStyle(style);
  const P = require("pptxgenjs");
  const st = DocExport.getStyle();
  const palette = style && style.chart && Array.isArray(style.chart.colors) ? st.chart.colors : null;
  const { model, warnings } = docModel(md, meta, figures, { nativeCharts: true, palette, diagramShapes: true });
  const NC = require("./pptx-native-chart"), added = [];
  const pres = DocExport.buildPptx(model, P, {
    reset: () => { added.length = 0; },
    chart: (slide, p, spec, box, font) => { NC.addChart(slide, p, spec, box, font); added.push(spec); },
  });
  const buf = await fixPptxParas(Buffer.from(await pres.write({ outputType: "nodebuffer" })), async (zip) => { warnings.push(...await NC.finalize(zip, added)); });
  return { buffer: buf, title: model.title, kind: "document", warnings };
}

async function buildPdf(md, meta, figures, style) {
  meta = meta || {};
  if (FormDoc.kindOf(md)) throw formOnlyWord(md);

  useStyle(style);
  const { model, warnings } = docModel(md, meta, figures);
  const r = await require("./pdf").buildPdf(model, DocExport, { date: meta.date || "", cover: meta.cover });
  warnings.push(`PDF 글꼴: ${r.font}`);
  return { buffer: r.buffer, title: model.title, kind: "document", warnings, pages: r.pages };
}

// 마크다운(.md): 원고를 그대로 두되 그림 블록은 자료 표, 도식은 관계 글로 바꾼다(DocExport.toMarkdown)
async function buildMd(md, meta) {
  meta = meta || {};
  const text = DocExport.toMarkdown(/<\/?details\b/i.test(String(md)) ? unfold(md) : md);
  const m = text.match(/^\s*#\s+([^\n]+)/);
  const title = m ? DocExport.plain(m[1]).trim() : (meta.fallbackTitle || "에이전트 답변");
  return { buffer: Buffer.from(text, "utf8"), title, kind: "document", warnings: [] };
}

module.exports = { buildXlsx, buildHwpx, buildDocx, buildPptx, buildPdf, buildMd, summaryLine, VAL_RE, DocExport, fixPptxParas, unfold };
