// 원본: 계정 스킬 sys-file-builder — 업무 에이전트 중계 서버의 lib/filebuilder/는 이 파일의 사본이다(사본을 직접 고치지 않는다).
// 페이지(업무 에이전트 원본)의 문서 변환 모듈을 그대로 옮긴 것 — 마크다운 → 문서 모델(mdToModel), 표 열 판단(colInfo), 문서 서식(setStyle).
// 페이지와 같은 해석을 쓰기 위해 고치지 않고 둔다. 페이지 쪽을 고치면 여기도 같이 옮긴다.
// 2026-10-26: 서버에서 Word·PowerPoint·PDF를 만들게 되면서 여기서 먼저 고친 것(페이지는 대체 경로로만 쓰여 아직 옛 동작):
//   대외비 표시(제목 다음 '대외비' 줄), 장 첫 줄 핵심 메시지 상자(굵은 한 문장), 소제목 번호(1-1.),
//   표지 부제·작성일·기준일(제목 다음 '부제: …'·'기준일: …' 줄), 가치평가 모델 블록(```valuation-model)은 문서에서 뺌(Excel 전용)
var Diagram = (typeof Diagram !== "undefined") ? Diagram : (typeof require === "function" ? require("./diagram") : undefined);
var DocExport = (function () {
  "use strict";
  var FONT = "맑은 고딕";
  var NAVY = "1F3864", BLUE = "2E5395", GRAY = "595959", LGRAY = "808080";

  /* ---------- 문서 서식 값: 중계 서버 설정(doc_style)으로 바꿀 수 있다. 값이 없거나 형식이 틀리면 아래 기본값 ---------- */
  var DEFAULT_STYLE = {
    font: "맑은 고딕",
    colors: { title: "1F3864", h1: "1F3864", h2: "2E5395", th_bg: "2E5395", th_fg: "FFFFFF", sub: "595959", muted: "808080",
      caption: "1F3864", border: "auto", box_bg: "F2F4F8", box_line: "2E5395" },
    word: { margin: { top: 1134, bottom: 1134, left: 1440, right: 1440 },
      size: { title: 36, subtitle: 20, h1: 26, h2: 23, body: 21, th: 20, td: 19, caption: 20, src: 17, header: 16, footer: 18, cover_title: 40, cover_sub: 24 },
      line: 276, after: 120, h1_space: [320, 160], h2_space: [200, 100],
      cell: { top: 80, bottom: 80, left: 100, right: 100, line: 276, after: 0 },
      bullet: { l0: "-", l1: "▪", hang_narrow: 170, hang_wide: 266, step: 340 } },
    hwpx: { size: { title: 2000, h1: 1300, h2: 1100, body: 1000, small: 900, th: 900, td: 900 } },
    pptx: { title: 24, body: 16, table: 12, line_spacing: 1.2, table_rows: 16, bullet: { l0: "•", l1: "-", l2: "·" }, cards: true, callout: true },
    pdf: { body: 13.5, table: 12 },
    elements: { caption: true, source_line: true, summary_box: true, confidential: "", cover_min_pages: 9 },
    chart: { colors: ["2E5395", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47", "1F3864", "C00000"], font: "Noto Sans KR", width: 900, height: 480 }
  };
  var STYLE = JSON.parse(JSON.stringify(DEFAULT_STYLE));
  var HEX = /^[0-9A-Fa-f]{6}$/;
  function mergeStyle(dst, src, path) {
    Object.keys(src || {}).forEach(function (k) {
      if (!(k in dst)) return;
      var dv = dst[k], sv = src[k], key = path + k;
      if (Array.isArray(dv)) {
        if (Array.isArray(sv) && sv.length && sv.every(function (x) { return typeof x === typeof dv[0]; })) {
          if (key === "chart.colors" && !sv.every(function (x) { return HEX.test(x); })) return;
          dst[k] = sv.slice(0, 20);
        }
      } else if (dv && typeof dv === "object") {
        if (sv && typeof sv === "object" && !Array.isArray(sv)) mergeStyle(dv, sv, key + ".");
      } else if (typeof dv === "number") {
        if (typeof sv === "number" && isFinite(sv) && sv >= 0 && sv <= 100000) dst[k] = sv;
      } else if (typeof dv === "boolean") {
        if (typeof sv === "boolean") dst[k] = sv;
      } else if (typeof dv === "string") {
        if (typeof sv !== "string") return;
        if (path === "colors." && !(HEX.test(sv) || sv === "auto")) return;
        dst[k] = sv.slice(0, 80);
      }
    });
  }
  function setStyle(cfg) {
    STYLE = JSON.parse(JSON.stringify(DEFAULT_STYLE));
    if (cfg && typeof cfg === "object") mergeStyle(STYLE, cfg, "");
    FONT = STYLE.font; NAVY = STYLE.colors.h1; BLUE = STYLE.colors.h2; GRAY = STYLE.colors.sub; LGRAY = STYLE.colors.muted;
    COVER_MIN_PAGES = STYLE.elements.cover_min_pages;
  }
  function getStyle() { return STYLE; }
  // 그림(차트) 데이터를 표로 바꾼다 — 그림을 넣을 수 없는 형식(한글·Excel)에서 쓴다
  function figureTable(spec) {
    if (!spec || !Array.isArray(spec.series) || !spec.series.length) return null;
    var x = Array.isArray(spec.x) ? spec.x : null;
    if (spec.type === "pie" || (!x && spec.series[0] && Array.isArray(spec.series[0].data) && spec.series[0].data[0] && typeof spec.series[0].data[0] === "object")) {
      var d0 = spec.series[0].data || [];
      var n0 = spec.series[0].name || "값";
      return { headers: ["항목", n0 + (spec.unit && !/\([^()]+\)\s*$/.test(n0) ? "(" + spec.unit + ")" : "")],
        rows: d0.map(function (p, i) {
          var obj = p && typeof p === "object", v = obj ? p.value : p, nm = obj ? p.name : (x ? x[i] : "");
          return [String(nm == null ? "" : nm), typeof v === "number" ? v.toLocaleString("ko-KR", { maximumFractionDigits: 4 }) : String(v == null ? "" : v)]; }) };
    }
    if (!x) return null;
    // 표 머리 단위: 이름에 이미 괄호 단위가 있으면 붙이지 않고, 보조축 계열(axis 1)에는 기본 단위(unit)를 붙이지 않는다
    // ('매출(억원)(억원)', '영업이익률(%)(억원)'으로 나오던 것 — 2026-11-28 Office 변환 확인)
    var head = function (sr, i) {
      var nm = sr.name || ("계열" + (i + 1));
      if (/\([^()]+\)\s*$/.test(nm)) return nm;
      if (Number(sr.axis) === 1 || sr.yAxisIndex === 1) return spec.axis2_title && String(spec.axis2_title).length <= 6 ? nm + "(" + spec.axis2_title + ")" : nm;
      return spec.unit ? nm + "(" + spec.unit + ")" : nm;
    };
    var headers = [spec.x_name || "구분"].concat(spec.series.map(head));
    var f = function (v) { return v == null ? "" : typeof v === "number" ? v.toLocaleString("ko-KR", { maximumFractionDigits: 4 }) : String(v); };
    var rows = x.map(function (xv, i) { return [String(xv)].concat(spec.series.map(function (sr) { return f((sr.data || [])[i]); })); });
    return { headers: headers, rows: rows };
  }

  function decode(s) {
    return s.replace(/&nbsp;/g, " ").replace(/&lt;/g, "<").replace(/&gt;/g, ">")
      .replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&amp;/g, "&");
  }
  // 굵게(**)만 살리고 나머지 인라인 마크다운은 글자만 남김
  // 인라인 수식($…$, $$…$$)은 글자 그대로 — 별표(p^*)·밑줄(i_0)·역슬래시(\{)를 강조·이스케이프로 읽어 지우던 것(2026-12-17 set6 답변 'p^ i_0^').
  // 여는 $ 뒤·닫는 $ 앞이 빈칸이면 수식이 아님(금액 "$5 and $10"), 닫는 $ 바로 뒤 숫자도 아님. 잠시 다른 글자(U+E100~)로 바꿔 두었다가 마지막에 되돌린다
  // \(…\)·\[…\]도 수식 — 안에 \명령·^·_·= 중 하나가 있을 때만(\(주\) 같은 괄호 이스케이프는 수식 아님, 2026-12-18 set5 답변)
  var MATH_RE = /\$\$[^$]+?\$\$|\$(?=[^\s$])[^$\n]*?[^\s$\\]\$(?!\d)|\$[^\s$\\]\$(?!\d)|\\\((?:(?!\\\)).)*?[\\^_=](?:(?!\\\)).)*?\\\)|\\\[(?:(?!\\\]).)*?[\\^_=](?:(?!\\\]).)*?\\\]/g;
  // 코드(`…`) 안 글자는 그대로 — 별표·밑줄·역슬래시를 강조·이스케이프로 읽지 않는다(2026-12-18)
  var CODE_RE = /`([^`]+)`/g;
  function parseInline(s) {
    var maths = [];
    function keep(m) { maths.push(m); return String.fromCharCode(0xE100 + maths.length - 1); }
    s = String(s == null ? "" : s).replace(CODE_RE, function (m, c) { return keep(c); }).replace(MATH_RE, keep);
    s = decode(s)
      .replace(/!\[[^\]]*\]\([^)]*\)/g, "")
      .replace(/\[([^\]]+)\]\(agent:[^)\s]*\)/g, "$1")
      .replace(/\[([^\]]+)\]\((https?:[^)\s]+)\)/g, function (_, t, u) { return t === u ? u : t + " (" + u + ")"; })
      .replace(/`([^`]+)`/g, "$1")
      .replace(/<br\s*\/?>/gi, " ")
      .replace(/<[^>]+>/g, "");
    // 마크다운 이스케이프(\* \_ \# \| …)는 글자로 — 그대로 두면 역슬래시가 맑은 고딕에서 ₩로 보인다(2026-12-14 '₩* 차세대개발팀'). 굵게 표시와 섞이지 않게 잠시 다른 글자로 바꿔 둔다
    s = s.replace(/\\([\\`*_{}\[\]()#+\-.!|~<>])/g, function (_, c) { return String.fromCharCode(0xE000 + c.charCodeAt(0)); });
    var runs = [], re = /\*\*([^*]+)\*\*|__([^_]+)__/g, last = 0, m;
    while ((m = re.exec(s))) {
      if (m.index > last) runs.push({ text: s.slice(last, m.index), bold: false });
      runs.push({ text: m[1] || m[2], bold: true });
      last = re.lastIndex;
    }
    if (last < s.length) runs.push({ text: s.slice(last), bold: false });
    runs.forEach(function (r) {
      r.text = r.text.replace(/(^|[^*\w])\*([^*\n]+)\*/g, "$1$2").replace(/~~([^~]+)~~/g, "$1");
      r.text = r.text.replace(/[\uE000-\uE07F]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xE000); });
      // 수식 안에 코드 자리표시가 든 경우까지 두 번 되돌린다
      for (var pass = 0; pass < 2 && maths.length; pass++) r.text = r.text.replace(/[\uE100-\uF8FF]/g, function (c) { var k = c.charCodeAt(0) - 0xE100; return k < maths.length ? maths[k] : c; });
    });
    return runs.filter(function (r) { return r.text.length; });
  }
  function plain(s) { return parseInline(s).map(function (r) { return r.text; }).join(""); }

  // 문서 모델 다듬기(서버 생성 경로에서 추가):
  //  - 제목 바로 다음(첫 절 앞)의 '대외비' 한 줄 → model.confidential(표지·머리글에 표시), 본문에서는 뺌
  //  - 장 첫 블록이 굵은 한 문장(**…**)이면 핵심 메시지(role "lead") — Word·PDF는 음영 상자로 그린다
  //  - 소제목(h3)에 장 번호를 붙인 번호(b.num = "1-1")
  var CONF_RE = /^[*_\s]*(대외비|Confidential|CONFIDENTIAL)(\s*\((Confidential|대외비)\))?[*_\s]*$/;
  var SUB_RE = /^[*_\s]*부제\s*[:：]\s*(.+?)[*_\s]*$/;
  // '표지 작성자: 없음' — 표지·머리글에 작성 주체(부서·에이전트 이름)와 질의 문장을 쓰지 않는다(M&A 검토보고서처럼
  // 표지에 인수 주체·검토자를 드러내지 않는 문서. 사용자 결정 2026-10-27 — 본문에는 써도 된다)
  var NOAUTH_RE = /^[*_\s]*표지\s*작성자\s*[:：]\s*(없음|표시\s*안\s*함|표시하지\s*않음)[*_\s.]*$/;
  var DATE_RE = /^[*_\s]*((?:작성|기준|평가\s*기준|자료\s*기준|조회\s*기준)일)\s*[:：]?\s*(\d{4}[-.]\s?\d{1,2}[-.]\s?\d{1,2}\.?)[*_\s]*$/;
  function markModel(model) {
    // 제목 다음(첫 절 앞) 머리 줄: '대외비', '부제: …', '작성일: …'·'기준일: …'(평가·자료·조회 기준일) — 표지와 제목 아래에 쓰고 본문에서는 뺀다
    model.dates = model.dates || [];
    var first = model.sections[0];
    while (first && !first.heading && first.blocks.length && first.blocks[0].type === "p" && !first.blocks[0].role) {
      var lines = String(first.blocks[0].text).split(/\n+/).map(function (x) { return x.trim(); }).filter(Boolean);
      var ok = lines.length && lines.every(function (l) { return CONF_RE.test(l) || SUB_RE.test(l) || DATE_RE.test(l) || NOAUTH_RE.test(l); });
      if (!ok) break;
      lines.forEach(function (l) {
        var m;
        if (CONF_RE.test(l)) model.confidential = "대외비";
        else if (NOAUTH_RE.test(l)) { model.noAuthor = true; model.header = ""; model.question = ""; }
        else if ((m = l.match(SUB_RE))) { model.subtitle = plain(m[1]); model._subMd = true; }
        else if ((m = l.match(DATE_RE))) model.dates.push({ label: m[1].replace(/\s+/g, " "), value: m[2].replace(/\s+/g, "") });
      });
      first.blocks.shift();
      if (!first.blocks.length) { model.sections.shift(); first = model.sections[0]; }
    }
    // 표지 작성자: 없음 — 원고의 '부제:'가 아니면(페이지가 넣은 에이전트 이름 부제) 표지에 쓰지 않는다
    if (model.noAuthor && !model._subMd) model.subtitle = "";
    // 표지 작성자: 없음 — 본문의 "(○○ 에이전트 검토)" 같은 작성 주체 표시도 뺀다(받은 보고서를 바로 공유할 수 있게, 2026-11-13 사용자 결정)
    if (model.noAuthor) {
      var TAG = /\s*\((?=[^()]*에이전트)[^()]{2,80}\)\s*$/;
      model.sections.forEach(function (s) {
        s.blocks = s.blocks.filter(function (b) {
          if (b.type !== "p" || b.role) return true;
          var ls = String(b.text).split(/\n/).map(function (l) { return /^[*_\s]*\((?=[^()]*에이전트)[^()]{2,80}\)[*_\s]*$/.test(l) ? "" : l.replace(TAG, ""); });
          b.text = ls.join("\n").replace(/\n{2,}/g, "\n").trim();
          return !!b.text;
        });
        s.blocks.forEach(function (b) { if (b.type === "bullets") b.items.forEach(function (it) { it.text = String(it.text).replace(TAG, ""); }); });
      });
    }
    var hn = 0;
    model.sections.forEach(function (s) {
      if (s.heading) hn++;
      var k = 0;
      s.blocks.forEach(function (b, i) {
        if (b.type === "h3" && s.heading) b.num = hn + "-" + (++k);
        // 굵은 한 줄 이름표(**인접 축 점검** — 문장이 아닌 짧은 이름): Word·PDF·한글은 "[인접 축 점검]"으로 써서 계위를 보인다(2026-11-13 사용자 요청)
        if (b.type === "p" && !b.role) { var lb = labelOf(b.text); if (lb) b.label = lb; }
        if (i === 0 && b.type === "p" && !b.role && !b.label) {
          var t = String(b.text).trim();
          if (/^\*\*[^*\n]+\*\*[.。]?$/.test(t) && t.length <= 220) { b.role = "lead"; b.text = t.replace(/^\*\*|\*\*[.。]?$/g, ""); }
        }
      });
    });
    return model;
  }
  function h3Text(b) { return b.num ? b.num + ". " + b.text : b.text; }
  // 굵은 한 줄이 이름표(문장이 아닌 24자 이하 이름)면 이름, 아니면 null
  function labelOf(text) {
    var m = String(text).trim().match(/^\*\*([^*\n]{1,30}?)\s*([:：])?\*\*\s*[:：]?$/);
    if (!m) return null;
    var x = m[1].trim();
    if (!x || x.length > 24 || /[.。!?]$|(다|요|음|임|함|됨)$/.test(x)) return null;
    return x;
  }
  // 표지·제목 아래 날짜 줄: 작성일(원고에 없으면 만든 날) + 기준일들. 작성일과 같은 기준일은 뺀다
  // 제목을 본 제목과 둘째 줄(부제 크기)로 나눈다(2026-11-16 사용자 요청) — 끝의 괄호 "(…)"는 괄호째, " — 부제"·": 부제"는 구분 기호를 떼고 둘째 줄로.
  // 본 제목이 너무 짧아지면(4자 미만) 나누지 않는다. 표지·첫 쪽 제목(Word·한글·PDF)과 PPT 표지 제목에 쓴다
  function titleParts(t) {
    var s = String(t || "").trim(), m;
    if ((m = s.match(/^(.*\S)\s*([(（][^()（）]*[)）])$/)) && m[1].length >= 4) return [m[1], m[2]];
    // 제목 가운데의 괄호(기준 시점 등)도 둘째 줄로 — "…등록대수(2026년 10월 말 기준)와 1년 전 대비 증가율"이 괄호 뒤에서 끊겨
    // 둘째 줄이 조사 '와'로 시작했다(2026-11-24 사용자 지적). 괄호를 빼고 앞뒤를 잇되 조사·'및'은 붙여 쓴다. 한 줄에 들어갈 만큼 짧은 제목은 그대로
    if (s.length >= 22 && (m = s.match(/^(.*\S)\s*([(（][^()（）]{3,}[)）])\s*(\S.*)$/)) && m[1].length >= 4) {
      var tail = m[3], glue = /^(와|과|의|에|에서|을|를|은|는|이|가|로|으로|및|·|,)/.test(tail) && !/^및/.test(tail) ? "" : " ";
      return [m[1] + glue + tail, m[2]];
    }
    if ((m = s.match(/^(.*?\S)\s+[—–―]\s+(\S.*)$/)) && m[1].length >= 4) return [m[1], m[2].replace(/\s*[—–―]\s*$/, "")];
    if ((m = s.match(/^(.*?[^\s\d])\s*[:：]\s+(\S.*)$/)) && m[1].length >= 4) return [m[1], m[2]];
    return [s, ""];
  }
  function dateLines(model) {
    var ds = (model && model.dates) || [], out = [];
    var dot = function (v) { var m = String(v || "").match(/^(\d{4})[-.]\s?(\d{1,2})[-.]\s?(\d{1,2})/); return m ? m[1] + "." + ("0" + m[2]).slice(-2) + "." + ("0" + m[3]).slice(-2) : String(v || ""); };
    var made = ds.filter(function (x) { return x.label === "작성일"; })[0];
    var mk = dot(made ? made.value : (model && model.date) || "");
    if (mk) out.push("작성일 " + mk);
    ds.forEach(function (x) { if (x.label !== "작성일" && dot(x.value) !== mk) out.push(x.label + " " + dot(x.value)); });
    return out;
  }
  function confOf(model) { return (model && model.confidential) || (STYLE.elements && STYLE.elements.confidential) || ""; }
  // 코드 블록 → 문단 글. latex·tex·math는 $$…$$(수식으로 보존), 그 밖은 `…`(글자 그대로). keepLines면 줄바꿈 유지(맨 바깥 코드 블록)
  function codeText(t, keepLines) {
    var v = String(t.text || "").replace(/^\s+|\s+$/g, "");
    if (!v) return "";
    if (/^(latex|tex|math|katex)$/i.test(t.lang || "") && v.indexOf("$") < 0) return "$$" + v.replace(/\s*\n\s*/g, " ") + "$$";
    if (v.indexOf("`") >= 0) return keepLines ? v : v.replace(/\s*\n\s*/g, " ");
    return keepLines ? v.split("\n").map(function (l) { return l.trim() ? "`" + l + "`" : l; }).join("\n") : "`" + v.replace(/\s*\n\s*/g, " ") + "`";
  }
  function mdToModel(md, lexer, meta) {
    meta = meta || {};
    var model = { title: "", subtitle: meta.subtitle || "", question: meta.question || "",
      header: meta.header || "", sections: [], source: [], date: meta.date || "" };
    var cur = null;
    function sec(h) { cur = { heading: h, blocks: [] }; model.sections.push(cur); }
    function add(b) { if (!cur) sec(""); cur.blocks.push(b); }
    var toks = lexer(String(md || ""));
    toks.forEach(function (t) {
      if (t.type === "heading") {
        var tx = plain(t.text);
        // 답변 제목에 붙은 번호("1. 요약", "Ⅱ. 재무")는 떼어 낸다 — 파일이 절 번호를 자동으로 붙이므로 "1. 1. 요약"이 되는 것을 막는다
        if (t.depth <= 2) tx = tx.replace(/^\s*(\d{1,2}|[IVX]{1,4}|[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ])\s*[.)．]\s*/, "").trim() || tx;
        if (t.depth === 1 && !model.title) model.title = tx;
        else if (t.depth <= 2) sec(tx);
        // 소제목 앞 번호("3-1.", "3-1. 3-1.")도 떼어 낸다 — 파일이 장 번호를 붙인 "3-1."을 자동으로 달므로 "3-1. 3-1."이 된다(2026-11-12 실측)
        else add({ type: "h3", text: tx.replace(/^(\s*(\d{1,2}\s*-\s*\d{1,2}\s*[.)．]?|\d{1,2}\.\d{1,2}\s*[.)．])\s+)+/, "").trim() || tx });
      } else if (t.type === "paragraph" || t.type === "text") {
        var raw = String(t.text || "").trim();
        if (!raw) return;
        // 이미지 한 개뿐인 문단(![캡션](파일.png "자료: …"))은 그림 블록으로 — 파일 만들기 명령(scripts/build-file.js)에서만 켠다
        if (meta.images && t.tokens && t.tokens.length === 1 && t.tokens[0].type === "image") {
          var im = t.tokens[0];
          add({ type: "figure", kind: "image", spec: null, src: String(im.href || ""), title: plain(im.text || ""), source: String(im.title || "").replace(/^\s*자료\s*[:：]\s*/, "") });
          return;
        }
        if (/^[*_\s]*출처\s*[*_]*\s*[:：]/.test(raw)) {
          var srcTx = plain(raw).replace(/^\s*출처\s*[:：]\s*/, "");
          // '출처' 절 안에 쓴 '출처:' 줄은 그 절의 본문이다 — 따로 모으면 아래에서 버려져 절이 빈다(2026-10-31 실측)
          if (cur && /출처/.test(cur.heading || "")) { if (srcTx) add({ type: "p", text: srcTx }); return; }
          model.source.push(srcTx);
          return;
        }
        // 표 제목("[표 1] 회사 식별정보")과 표 아래 자료 줄("자료: …")은 계정 Word 서식처럼 따로 꾸민다
        if (/^[*_\s]*\[(표|그림)\s*\d+\]/.test(raw)) add({ type: "p", role: "caption", text: raw.replace(/^[*_\s]+|[*_\s]+$/g, "") });
        else if (/^[*_\s]*자료\s*[:：]/.test(raw)) add({ type: "p", role: "src", text: raw.replace(/^[*_\s]+/, "") });
        else add({ type: "p", text: raw });
      } else if (t.type === "list") {
        var items = [];
        (function walk(list, lvl) {
          var n = Number(list.start) || 1;
          list.items.forEach(function (it) {
            // 항목 안의 글·이어진 줄·둘째 문단·코드 블록을 모두 한 항목 글로 잇는다(하위 목록만 따로).
            // 전에는 첫 글의 첫 줄만 써서 아랫줄의 $$…$$·```latex 수식과 이어 쓴 문단이 경고 없이 빠졌다(2026-12-18 set5 업무 에이전트 답변 Word 수식 5개 빈칸)
            var parts = [];
            (it.tokens || []).forEach(function (x) {
              if (x.type === "text" || x.type === "paragraph" || x.type === "blockquote") { var v = String(x.text || "").trim(); if (v) parts.push(v.replace(/\s*\n\s*/g, " ")); }
              else if (x.type === "code" && !/^(chart|diagram|valuation-model)$/i.test(x.lang || "")) { var cb = codeText(x); if (cb) parts.push(cb); }
            });
            var tx = parts.length ? parts.join(" ") : String(it.text || "").split("\n")[0];
            items.push({ text: tx, level: lvl, ordered: !!list.ordered, n: n++ });
            (it.tokens || []).forEach(function (x) { if (x.type === "list") walk(x, lvl + 1); });
          });
        })(t, 0);
        add({ type: "bullets", items: items });
      } else if (t.type === "table") {
        var headers = t.header.map(function (c) { return plain(c.text); });
        var rows = t.rows.map(function (r) {
          var row = r.map(function (c) { return plain(c.text); });
          while (row.length < headers.length) row.push("");
          return row.slice(0, headers.length);
        });
        // 칸 안 굵게(**…**)는 Word·PDF 표에 살린다(2026-12-14 — 원고의 '불일치' 굵게가 빠져 본문의 '굵게 표시한 건들'이 가리킬 곳이 없었음). 폭·정렬 계산은 rows(글자만)로
        var rowsMd = t.rows.map(function (r) {
          var row = r.map(function (c) { return String(c.text == null ? "" : c.text); });
          while (row.length < headers.length) row.push("");
          return row.slice(0, headers.length);
        });
        add({ type: "table", headers: headers, rows: rows, rowsMd: rowsMd });
      } else if (t.type === "blockquote") {
        var q = String(t.text || "").trim();
        if (q) add({ type: "note", text: q });
      } else if (t.type === "code" && /^(chart|diagram)$/i.test(t.lang || "")) {
        // 그림 블록: JSON 설정만 받는다(코드는 실행하지 않음). 형식이 틀리면 건너뛴다
        var spec = null;
        try { spec = JSON.parse(t.text); } catch (e) { spec = null; }
        if (spec && typeof spec === "object") add({ type: "figure", kind: t.lang.toLowerCase(), spec: spec, title: String(spec.title || ""), source: String(spec.source || "").replace(/^\s*자료\s*[:：]\s*/, "") });
      } else if (t.type === "code" && /^valuation-model$/i.test(t.lang || "")) {
        // 가치평가 Excel 모델 입력값 — Excel 파일에서만 쓰고 문서에는 넣지 않는다
      } else if (t.type === "code") {
        var ct = codeText(t, true);
        if (ct) add({ type: "p", text: ct });
      }
    });
    if (!model.title) model.title = meta.fallbackTitle || "에이전트 답변";
    model.sections = model.sections.filter(function (s) { return s.heading || s.blocks.length; });
    // meta.noAuthor(빌드 옵션 no_author): 원고의 '표지 작성자: 없음'과 같다 — 표지·머리글·바닥글·파일 속성에 작성 주체·에이전트 이름을 쓰지 않음
    if (meta.noAuthor) { model.noAuthor = true; model.header = ""; model.question = ""; }
    markModel(model);
    // 본문에 '출처' 절이 있으면 끝의 '출처:' 줄은 같은 내용의 반복이므로 따로 붙이지 않는다
    var srcSecs = model.sections.filter(function (s) { return /출처/.test(s.heading || ""); });
    if (srcSecs.length) {
      // 출처 절이 비어 있으면 본문 곳곳의 '출처:' 줄을 거기에 담는다(버리면 제목만 남은 절이 된다)
      var lastSrc = srcSecs[srcSecs.length - 1];
      if (!lastSrc.blocks.length && model.source.length) {
        lastSrc.blocks.push({ type: "bullets", items: model.source.filter(Boolean).map(function (x) { return { text: x, level: 0, ordered: false, n: 1 }; }) });
      }
      model.source = [];
    }
    return model;
  }

  // 표 열 성격 판단: 숫자 열(3자리 이상 섞이면 오른쪽, 아니면 가운데), 짧은 값 열 가운데, 첫 열·긴 글 왼쪽
  var NUM_RE = /^[\s(+\-−△▲▼]*\d[\d,]*(\.\d+)?\s*(%p|%|원|억원|조원|백만원|천원|만원|달러|명|건|개|곳|일|개월|년|배|℃|mm|cm|회|세대|주|점|호|위)?\)?\s*$/;
  function colInfo(headers, rows) {
    var info = [];
    for (var i = 0; i < headers.length; i++) {
      var cells = rows.map(function (r) { return String(r[i] == null ? "" : r[i]).trim(); }).filter(Boolean);
      var align = "left";
      if (cells.length && cells.every(function (c) { return NUM_RE.test(c); })) {
        var big = cells.some(function (c) { var m = c.replace(/,/g, "").match(/\d+/); return m && m[0].length >= 3; });
        align = big ? "right" : "center";
      } else if (cells.length && cells.every(function (c) { return c.replace(/\s/g, "").length <= 4; })) {
        align = "center"; // 짧은 값만 있는 열("구분" — 국내·기회·성장 동인)은 첫 열이어도 가운데(2026-11-13 사용자 요청)
      } else if (i > 0 && cells.length && cells.every(function (c) { return c.length <= 12; })) {
        align = "center";
      }
      var maxLen = Math.max(String(headers[i] || "").length,
        cells.reduce(function (m, c) { return Math.max(m, c.length); }, 0));
      info.push({ align: align, weight: Math.min(Math.max(maxLen, 3), 36) });
    }
    var sum = info.reduce(function (s, x) { return s + x.weight; }, 0) || 1;
    info.forEach(function (x) { x.ratio = x.weight / sum; });
    return info;
  }
  function splitWidths(total, info, minEach) {
    if (info.length * minEach >= total) return info.map(function () { return Math.floor(total / info.length); });
    var free = total - info.length * minEach;
    var w = info.map(function (x) { return minEach + Math.floor(free * x.ratio); });
    var diff = total - w.reduce(function (a, b) { return a + b; }, 0);
    var big = 0; w.forEach(function (v, i) { if (v > w[big]) big = i; });
    w[big] += diff;
    return w;
  }

  /* ---------- 공통: 표지·목차 ---------- */
  var DEPT = "업무 에이전트 작성 자료", CREATOR = "업무 에이전트";
  function setLabels(o) { if (o && o.dept) DEPT = String(o.dept); if (o && o.creator) CREATOR = String(o.creator); }
  function deptOf(model) { return model && model.noAuthor ? "" : DEPT; } // 표지 작성 주체(표지 작성자: 없음이면 빈 값)
  var COVER_MIN_PAGES = 9; // 본문 10쪽 이상이면 표지·목차. 경계값(9~11쪽)은 붙이는 쪽으로 판단
  // 목차 항목 = 절 제목(1단계, "n. 제목") + 소제목(2단계). Word 북마크 키는 toc_<순번>
  function headList(model) {
    var out = [], hn = 0;
    model.sections.forEach(function (s) {
      if (s.heading) { hn++; out.push({ text: hn + ". " + s.heading, level: 1 }); }
      s.blocks.forEach(function (b) { if (b.type === "h3") out.push({ text: h3Text(b), level: 2 }); });
    });
    out.forEach(function (h, i) { h.key = "toc_" + i; });
    return out;
  }
  function roman(n) {
    var r = "", t = [[10, "x"], [9, "ix"], [5, "v"], [4, "iv"], [1, "i"]];
    t.forEach(function (p) { while (n >= p[0]) { r += p[1]; n -= p[0]; } });
    return r;
  }

  /* ---------- Word ---------- */
  // opt.cover=true 이면 표지(쪽번호 없음) / 목차(로마숫자) / 본문(1부터, "- n/구역전체 -") 3구역으로 만든다.
  // opt.pages 는 목차 항목별 본문 쪽번호(실측 추정값). PAGEREF 필드의 미리 넣은 값이고, 문서 설정 updateFields로 Word가 열 때 다시 계산한다.
  function buildDocx(model, d, opt) {
    model._diag = [];
    opt = opt || {};
    var cover = !!opt.cover;
    var WS = STYLE.word, SZ = WS.size, C = STYLE.colors, EL = STYLE.elements;
    var AL = { left: d.AlignmentType.LEFT, center: d.AlignmentType.CENTER, right: d.AlignmentType.RIGHT };
    var W = 11906 - WS.margin.left - WS.margin.right;
    var heads = headList(model), hi = 0, figN = 0;
    function runs(text, o) {
      o = o || {};
      return parseInline(text).map(function (r) {
        return new d.TextRun({ text: r.text, bold: r.bold || !!o.bold, size: o.size || SZ.body, color: o.color, italics: !!o.italics, font: FONT });
      });
    }
    function headPara(level, text, newPage) {
      var key = "toc_" + (hi++);
      var run = new d.TextRun({ text: text, font: FONT });
      return new d.Paragraph({ heading: level === 1 ? d.HeadingLevel.HEADING_1 : d.HeadingLevel.HEADING_2, pageBreakBefore: !!newPage,
        children: cover ? [new d.Bookmark({ id: key, children: [run] })] : [run] });
    }
    var kids = [];
    if (!cover) {
      var TP = titleParts(model.title);
      kids.push(new d.Paragraph({ alignment: AL.center, spacing: { after: TP[1] ? 40 : 120 },
        children: [new d.TextRun({ text: TP[0], bold: true, size: SZ.title, color: C.title, font: FONT })] }));
      if (TP[1]) kids.push(new d.Paragraph({ alignment: AL.center, spacing: { after: 120 },
        children: [new d.TextRun({ text: TP[1], bold: true, size: SZ.cover_sub, color: C.title, font: FONT })] }));
      var DL = dateLines(model);
      if (model.subtitle) kids.push(new d.Paragraph({ alignment: AL.center, spacing: { after: DL.length ? 60 : 240 },
        children: [new d.TextRun({ text: model.subtitle, size: SZ.subtitle, color: C.sub, font: FONT })] }));
      if (DL.length) kids.push(new d.Paragraph({ alignment: AL.center, spacing: { after: 240 },
        children: [new d.TextRun({ text: DL.join("  ·  "), size: SZ.src, color: C.muted, font: FONT })] }));
      if (model.question) kids.push(new d.Paragraph({ spacing: { after: 240 },
        shading: { type: d.ShadingType.CLEAR, color: "auto", fill: C.box_bg },
        children: [new d.TextRun({ text: "질의  ", bold: true, size: SZ.td, color: C.h2, font: FONT }),
          new d.TextRun({ text: model.question, size: SZ.td, color: C.sub, font: FONT })] }));
    }
    var hn = 0;
    var border = { style: d.BorderStyle.SINGLE, size: 4, color: C.border };
    function blockParas(s, b, out, inBox) {
      var nextB = s.blocks[s.blocks.indexOf(b) + 1];
      if (b.type === "h3") {
        out.push(headPara(2, h3Text(b)));
      } else if (b.type === "p" && b.role === "lead") {
        // 장 첫 줄 핵심 메시지 — 왼쪽 굵은 선이 있는 음영 상자(상자 안이면 굵은 문단)
        if (inBox) { out.push(new d.Paragraph({ children: runs(b.text, { bold: true, color: C.title }) })); return; }
        var nb = { style: d.BorderStyle.NONE, size: 0, color: "FFFFFF" };
        out.push(new d.Table({ width: { size: W, type: d.WidthType.DXA }, columnWidths: [W], layout: d.TableLayoutType.FIXED,
          borders: { top: nb, bottom: nb, right: nb, insideHorizontal: nb, insideVertical: nb, left: { style: d.BorderStyle.SINGLE, size: 24, color: C.box_line } },
          rows: [new d.TableRow({ cantSplit: true, children: [new d.TableCell({ width: { size: W, type: d.WidthType.DXA },
            shading: { fill: C.box_bg, type: d.ShadingType.CLEAR, color: "auto" }, margins: { top: 100, bottom: 100, left: 200, right: 200 },
            children: [new d.Paragraph({ spacing: { after: 0 }, children: runs(b.text, { bold: true, color: C.title }) })] })] })] }));
        out.push(new d.Paragraph({ spacing: { after: 60 }, children: [] }));
      } else if (b.type === "p" && b.role === "caption") {
        if (EL.caption) out.push(new d.Paragraph({ keepNext: true, spacing: { before: 120, after: 80 }, children: runs(plain(b.text), { bold: true, color: C.caption, size: SZ.caption }) }));
      } else if (b.type === "p" && b.role === "src") {
        if (EL.source_line) out.push(new d.Paragraph({ spacing: { before: 60, after: 160 }, children: runs(b.text, { color: C.muted, size: SZ.src }) }));
      } else if (b.type === "p" && b.label) {
        out.push(new d.Paragraph({ keepNext: true, spacing: { before: 160, after: 80 }, children: runs("[" + b.label + "]", { bold: true, color: C.h2 }) }));
      } else if (b.type === "p") {
        // 표 바로 앞 문단(리드 문장)은 표와 같은 쪽에 두어 표만 다음 쪽으로 넘어가지 않게 한다
        var keep = !!(nextB && (nextB.type === "table" || nextB.type === "figure" || nextB.role === "caption"));
        String(b.text).split(/\n+/).forEach(function (line) { if (line.trim()) out.push(new d.Paragraph({ keepNext: keep, children: runs(line) })); });
      } else if (b.type === "note") {
        out.push(new d.Paragraph({ indent: { left: 284 },
          border: { left: { style: d.BorderStyle.SINGLE, size: 12, color: "BFBFBF", space: 8 } },
          children: runs(b.text, { color: C.sub, size: SZ.subtitle }) }));
      } else if (b.type === "bullets") {
        var BU = WS.bullet;
        b.items.forEach(function (it) {
          var lvl = it.level || 0;
          var sym = it.ordered ? it.n + "." : (lvl ? BU.l1 : BU.l0);
          var narrow = !it.ordered && /^[-–·▪•]$/.test(sym);
          var hang = narrow ? BU.hang_narrow : BU.hang_wide;
          out.push(new d.Paragraph({ indent: { left: hang + lvl * BU.step, hanging: hang }, spacing: { after: 60 },
            children: [new d.TextRun({ children: [sym, new d.Tab()], size: SZ.body, font: FONT })].concat(runs(it.text)) }));
        });
      } else if (b.type === "figure") {
        figN = b.no != null ? b.no : figN + 1; // b.no: 앞 그림을 표로 대신 넣었을 때도 원고 순서 번호(build.js)
        var cap = "[그림 " + figN + "] " + (b.title || "");
        if (b.img && b.img.bytes) {
          var maxW = inBox ? W - 400 : W;
          var wPx = Math.round(maxW / 1440 * 96), hPx = Math.round(wPx * b.img.h / b.img.w);
          // 세로로 긴 그림은 본문 높이의 55%를 넘지 않게 줄인다
          // 도식(정사각형에 가까운 순환·벤·2×2 등)은 40% — 한 쪽을 다 차지하던 것(2026-11-24 가이드 시험)
          // 글자가 작아지는 큰 도식은 60%까지(Diagram.docCap — pt로 넘긴다)
          var bodyHPx = (16838 - WS.margin.top - WS.margin.bottom) / 1440 * 96;
          var maxHPx = Math.round(bodyHPx * (b.img.lay ? (typeof Diagram !== "undefined" && Diagram && Diagram.docCap ? Diagram.docCap(b.img.lay, wPx * 0.75, bodyHPx * 0.75) : 0.40) : 0.55));
          if (hPx > maxHPx) { wPx = Math.round(wPx * maxHPx / hPx); hPx = maxHPx; }
          out.push(new d.Paragraph({ keepNext: true, spacing: { before: 120, after: 80 }, children: runs(cap, { bold: true, color: C.caption, size: SZ.caption }) }));
          var imo = { type: "png", data: b.img.bytes, transformation: { width: wPx, height: hPx } };
          // 도식은 이름표를 달아 두고, 파일을 만든 뒤 실제 도형 묶음으로 바꾼다(그림은 대체본으로 남음)
          if (b.img.lay) { model._diag = model._diag || []; imo.altText = { name: "DIAGRAM_" + model._diag.length, description: cap, title: cap }; model._diag.push(b.img.lay); }
          out.push(new d.Paragraph({ keepNext: !!b.source, alignment: AL.center, spacing: { before: 0, after: 60, line: 240, lineRule: "auto" }, children: [new d.ImageRun(imo)] }));
        } else {
          out.push(new d.Paragraph({ children: runs(cap + " (그림을 만들지 못해 생략함)", { color: C.muted, size: SZ.src }) }));
        }
        if (b.source && EL.source_line) out.push(new d.Paragraph({ spacing: { before: 60, after: 160 }, children: runs("자료: " + b.source, { color: C.muted, size: SZ.src }) }));
      } else if (b.type === "table") {
        var info = colInfo(b.headers, b.rows);
        var tw = inBox ? W - 400 : W;
        var widths = splitWidths(tw, info, 700);
        var CL = WS.cell;
        var cell = function (text, i, head) {
          var o = { width: { size: widths[i], type: d.WidthType.DXA },
            margins: { top: CL.top, bottom: CL.bottom, left: CL.left, right: CL.right },
            verticalAlign: d.VerticalAlign.CENTER,
            children: [new d.Paragraph({ alignment: head ? AL.center : AL[info[i].align], spacing: { after: CL.after, line: CL.line, lineRule: "auto" },
              children: head ? [new d.TextRun({ text: plain(text), bold: true, color: C.th_fg, size: SZ.th, font: FONT })] : runs(text, { size: SZ.td }) })] };
          if (head) o.shading = { fill: C.th_bg, type: d.ShadingType.CLEAR, color: "auto" };
          return new d.TableCell(o);
        };
        var rows = [new d.TableRow({ tableHeader: true, cantSplit: true, children: b.headers.map(function (h, i) { return cell(h, i, true); }) })]
          .concat(b.rows.map(function (r, ri) { var md = b.rowsMd && b.rowsMd[ri]; return new d.TableRow({ cantSplit: true, children: b.headers.map(function (_, i) { return cell((md ? md[i] : r[i]) || "", i, false); }) }); }));
        out.push(new d.Table({ width: { size: tw, type: d.WidthType.DXA }, columnWidths: widths,
          layout: d.TableLayoutType.FIXED,
          borders: { top: border, bottom: border, left: border, right: border, insideHorizontal: border, insideVertical: border },
          rows: rows }));
        if (!(nextB && nextB.role === "src" && EL.source_line)) out.push(new d.Paragraph({ spacing: { after: 120 }, children: [] }));
      }
    }
    model.sections.forEach(function (s, si) {
      if (s.heading) { hn++; kids.push(headPara(1, hn + ". " + s.heading, s.newPage)); }
      // 첫 절이 요약·결론이면 음영 상자 안에 넣는다(설정 elements.summary_box)
      var boxed = EL.summary_box && si === 0 && /요약|결론|summary/i.test(s.heading || "") && s.blocks.length && !s.blocks.some(function (b) { return b.type === "table" || b.type === "figure" || b.type === "h3"; });
      if (boxed) {
        var inner = [];
        s.blocks.forEach(function (b) { blockParas(s, b, inner, true); });
        var none = { style: d.BorderStyle.NONE, size: 0, color: "FFFFFF" };
        kids.push(new d.Table({ width: { size: W, type: d.WidthType.DXA }, columnWidths: [W], layout: d.TableLayoutType.FIXED,
          borders: { top: none, bottom: none, right: none, insideHorizontal: none, insideVertical: none,
            left: { style: d.BorderStyle.SINGLE, size: 24, color: C.box_line } },
          rows: [new d.TableRow({ cantSplit: false, children: [new d.TableCell({ width: { size: W, type: d.WidthType.DXA },
            shading: { fill: C.box_bg, type: d.ShadingType.CLEAR, color: "auto" },
            margins: { top: 140, bottom: 80, left: 200, right: 200 }, children: inner })] })] }));
        kids.push(new d.Paragraph({ spacing: { after: 120 }, children: [] }));
      } else {
        s.blocks.forEach(function (b) { blockParas(s, b, kids, false); });
      }
    });
    if (model.source.length) {
      kids.push(new d.Paragraph({ spacing: { before: 240, after: 60 }, children: [new d.TextRun({ text: "출처", bold: true, size: SZ.td, color: C.sub, font: FONT })] }));
      model.source.forEach(function (src) { kids.push(new d.Paragraph({ children: runs(src, { size: SZ.td, color: C.sub }) })); });
    }

    var pageProps = { size: { width: 11906, height: 16838 }, margin: { top: WS.margin.top, bottom: WS.margin.bottom, left: WS.margin.left, right: WS.margin.right } };
    var CONF = confOf(model);
    var headText = [model.header || "", CONF].filter(Boolean).join("  |  ");
    function mkHeader() {
      return new d.Header({ children: [new d.Paragraph({ alignment: AL.right,
        border: { bottom: { style: d.BorderStyle.SINGLE, size: 4, color: "BFBFBF", space: 1 } },
        children: [new d.TextRun({ text: headText, size: SZ.header, color: C.muted, font: FONT })] })] });
    }
    function mkFooter(parts) {
      return new d.Footer({ children: [new d.Paragraph({ alignment: AL.center,
        children: [new d.TextRun({ children: parts, size: SZ.footer, font: FONT })] })] });
    }
    var dotTab = [{ type: d.TabStopType.RIGHT, position: W, leader: d.LeaderType.DOT }];
    var paragraphStyles = [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: SZ.h1, bold: true, color: C.h1 }, paragraph: { spacing: { before: WS.h1_space[0], after: WS.h1_space[1] }, outlineLevel: 0, keepNext: true, keepLines: true } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: SZ.h2, bold: true, color: C.h2 }, paragraph: { spacing: { before: WS.h2_space[0], after: WS.h2_space[1] }, outlineLevel: 1, keepNext: true, keepLines: true } },
      { id: "TOC1", name: "toc 1", basedOn: "Normal", next: "Normal",
        run: { font: FONT, size: SZ.body, bold: true }, paragraph: { tabStops: dotTab, spacing: { before: 80, after: 60 } } },
      { id: "TOC2", name: "toc 2", basedOn: "Normal", next: "Normal",
        run: { font: FONT, size: SZ.subtitle }, paragraph: { tabStops: dotTab, indent: { left: 400 }, spacing: { after: 40 } } }
    ];
    var sections;
    if (!cover) {
      sections = [{ properties: { page: pageProps }, headers: { default: mkHeader() },
        footers: { default: mkFooter(["- ", d.PageNumber.CURRENT, "/", d.PageNumber.TOTAL_PAGES, " -"]) }, children: kids }];
    } else {
      var coverKids = [
        new d.Paragraph({ spacing: { before: 3600, after: 0 }, children: [] }),
        new d.Paragraph({ alignment: AL.center, spacing: { after: titleParts(model.title)[1] ? 80 : 300 },
          children: [new d.TextRun({ text: titleParts(model.title)[0], bold: true, size: SZ.cover_title, color: C.title, font: FONT })] })
      ];
      if (titleParts(model.title)[1]) coverKids.push(new d.Paragraph({ alignment: AL.center, spacing: { after: 300 },
        children: [new d.TextRun({ text: titleParts(model.title)[1], bold: true, size: SZ.cover_sub, color: C.title, font: FONT })] }));
      if (model.subtitle) coverKids.push(new d.Paragraph({ alignment: AL.center, spacing: { after: 200 },
        children: [new d.TextRun({ text: model.subtitle, size: SZ.cover_sub, color: C.sub, font: FONT })] }));
      if (model.question) coverKids.push(new d.Paragraph({ alignment: AL.center, spacing: { after: 200 },
        children: [new d.TextRun({ text: "질의: " + model.question, size: SZ.subtitle, color: C.sub, font: FONT })] }));
      dateLines(model).forEach(function (t, i) { coverKids.push(new d.Paragraph({ alignment: AL.center, spacing: { before: i ? 0 : 300, after: 60 },
        children: [new d.TextRun({ text: t, size: SZ.subtitle, color: C.sub, font: FONT })] })); });
      if (CONF) coverKids.push(new d.Paragraph({ alignment: AL.center, spacing: { before: 400 },
        children: [new d.TextRun({ text: CONF, bold: true, size: SZ.subtitle, color: "C00000", font: FONT })] }));
      if (deptOf(model)) coverKids.push(new d.Paragraph({ alignment: AL.center, spacing: { before: 4200 },
        children: [new d.TextRun({ text: deptOf(model), bold: true, size: SZ.cover_sub, color: C.title, font: FONT })] }));
      var pages = opt.pages || [];
      var tocKids = [new d.Paragraph({ alignment: AL.center, spacing: { after: 360 },
        children: [new d.TextRun({ text: "목 차", bold: true, size: 32, color: C.title, font: FONT })] })]
        .concat(heads.map(function (h, i) {
          return new d.Paragraph({ style: h.level === 1 ? "TOC1" : "TOC2", tabStops: dotTab,
            children: [new d.InternalHyperlink({ anchor: h.key, children: [
              new d.TextRun({ text: h.text, font: FONT }),
              new d.TextRun({ children: [new d.Tab()], font: FONT }),
              // 쪽번호는 책갈피를 가리키는 PAGEREF 필드(값은 추정치) — 데스크톱 Word가 열 때 필드를 갱신하면 실제 쪽으로 바뀐다(2026-12-14: 글자로 넣어 Office 화면에서 1~2쪽 어긋남)
              new d.SimpleField("PAGEREF " + h.key + " \\h", String(pages[i] || 1))] })] });
        }));
      sections = [
        { properties: { page: pageProps }, children: coverKids },
        { properties: { page: Object.assign({}, pageProps, { pageNumbers: { start: 1, formatType: d.NumberFormat.LOWER_ROMAN } }) },
          headers: { default: mkHeader() }, footers: { default: mkFooter(["- ", d.PageNumber.CURRENT, " -"]) }, children: tocKids },
        { properties: { page: Object.assign({}, pageProps, { pageNumbers: { start: 1, formatType: d.NumberFormat.DECIMAL } }) },
          headers: { default: mkHeader() },
          footers: { default: mkFooter(["- ", d.PageNumber.CURRENT, "/", d.PageNumber.TOTAL_PAGES_IN_SECTION, " -"]) }, children: kids }
      ];
    }
    // 표지 작성자: 없음이면 파일 속성(작성자·마지막 수정자)도 비운다
    var docOpt = { creator: model.noAuthor ? "" : CREATOR, lastModifiedBy: model.noAuthor ? "" : CREATOR, title: model.title,
      styles: { default: { document: { run: { font: FONT, size: SZ.body }, paragraph: { spacing: { line: WS.line, lineRule: "auto", after: WS.after } } } },
        paragraphStyles: paragraphStyles },
      sections: sections };
    if (cover) docOpt.features = { updateFields: true };
    return new d.Document(docOpt);
  }
  // 목차 문단들을 TOC 필드로 감싸 "필드 + 캐시된 결과" 형태로 만든다(Word F9 갱신·구글 독스 표시 모두 가능)
  function wrapTocField(xml, n) {
    var paras = [], re = /<w:p[ >][\s\S]*?<\/w:p>/g, m;
    while ((m = re.exec(xml))) if (m[0].indexOf('w:anchor="toc_') >= 0) paras.push({ start: m.index, end: m.index + m[0].length, text: m[0] });
    if (paras.length !== n) throw new Error("목차 문단 수가 제목 수와 맞지 않습니다(" + paras.length + "/" + n + ").");
    if (!n) return xml;
    var first = paras[0], last = paras[paras.length - 1];
    var BEGIN = '<w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r>' +
      '<w:r><w:instrText xml:space="preserve">TOC \\o "1-3" \\h \\z \\u</w:instrText></w:r>' +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r>';
    var END = '<w:r><w:fldChar w:fldCharType="end"/></w:r>';
    var lastClose = last.end - "</w:p>".length;
    xml = xml.slice(0, lastClose) + END + xml.slice(lastClose);
    var pPrEnd = first.text.indexOf("</w:pPr>");
    if (pPrEnd < 0) throw new Error("목차 문단 서식을 찾지 못했습니다.");
    var ins = first.start + pPrEnd + "</w:pPr>".length;
    return xml.slice(0, ins) + BEGIN + xml.slice(ins);
  }
  // report 배열을 주면 도식마다 도형으로 넣었는지(그림이 더 나아 그림으로 남겼는지)를 받는다(Diagram.patchDocxXml)
  async function finalizeDocx(data, JSZip, n, outType, diag, report) {
    var zip = await JSZip.loadAsync(data);
    var xml = await zip.file("word/document.xml").async("string");
    if (n) xml = wrapTocField(xml, n);
    if (diag && diag.length && typeof Diagram !== "undefined") xml = Diagram.patchDocxXml(xml, diag, STYLE, FONT, report);
    zip.file("word/document.xml", xml);
    return zip.generateAsync({ type: outType || "blob", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });
  }

  /* ---------- PowerPoint ---------- */
  // PPT 표 배치(2026-11-12): 글자 폭으로 열 너비와 행 높이를 재서, 표가 슬라이드 아래로 넘치지 않게 나눈다.
  // 그 전에는 9행마다 기계적으로 나누고 행 높이를 0.42in로 가정해, 칸 글이 여러 줄로 늘어난 표(임상시험 목록 등)가
  // 슬라이드 밖으로 밀려났고, 열 너비를 글자 수 비율로만 정해 짧은 열("단계"·"상태")의 머리글이 한 글자씩 세로로 끊겼다.
  var PPT_PAD_W = 0.16, PPT_PAD_H = 0.08; // 칸 좌우·상하 여백 합(in)
  function pptCharW(ch, pt) {
    var c = ch.charCodeAt(0), em;
    if ((c >= 0xAC00 && c <= 0xD7A3) || (c >= 0x1100 && c <= 0x11FF) || (c >= 0x3130 && c <= 0x318F) || (c >= 0x2E80 && c <= 0x9FFF) || (c >= 0xF900 && c <= 0xFAFF) || (c >= 0xFF00 && c <= 0xFF60)) em = 0.96;
    else if (ch === " ") em = 0.3;
    else if (/[A-Z@%&mwMW]/.test(ch)) em = 0.66;
    else if (/[il.,:;'|!()\[\]·]/.test(ch)) em = 0.32;
    else em = 0.56;
    return pt * em / 72;
  }
  // 본문 글 폭(맑은 고딕 글자 폭, em) — 슬라이드 본문 문단의 줄 수를 잴 때 쓴다(표 칸은 pptCharW). 글꼴 파일은 넣지 않고 폭 값만 둔다.
  // ASCII 32~126은 보통·굵게 각 3자리(1/100em), 그 밖의 자주 쓰는 기호는 표, 한글·한자·전각은 1em, 나머지 기호는 0.6em
  var MG_R = "035029040061055084082023030030042070022041022040055055055055055055055055055055022022070070070046098066058063072052050070072027036059048092077077057077061054053070063095060056058030076030070043027052060047060054032060058025025051025088058060060060035043034058049074046049046030024030070";
  var MG_B = "035032048061058088086028036036046072026041026044058058058058058058058058058058026026072072072045098070064064075054052072077031043065051096080078061078065057058073067101065061061036076036072043031054063049063055037063061027028056027092061062063063039046038061054080054054048036031036072";
  var MG_X = { "·": [0.219, 0.262], "–": [0.513, 0.513], "—": [1.026, 1.026], "→": [0.95, 1], "←": [0.95, 1], "↑": [0.95, 1], "↓": [0.95, 1], "×": [0.701, 0.719], "±": [0.701, 0.719], "≤": [0.701, 0.72], "≥": [0.701, 0.72], "…": [0.74, 0.882], "‘": [0.231, 0.279], "’": [0.231, 0.279], "“": [0.379, 0.472], "”": [0.379, 0.472], "•": [0.417, 0.417], "°": [0.387, 0.389], "μ": [0.59, 0.628], "−": [0.701, 0.719] };
  function twc(ch, bold) {
    var c = ch.charCodeAt(0);
    if (c >= 32 && c < 127) return Number((bold ? MG_B : MG_R).substr((c - 32) * 3, 3)) / 100;
    if (MG_X[ch]) return MG_X[ch][bold ? 1 : 0];
    return c < 0x1100 ? 0.6 : 1;
  }
  function pptTextW(s, pt) { var w = 0; s = String(s || ""); for (var i = 0; i < s.length; i++) w += pptCharW(s[i], pt); return w; }
  // 칸 너비 w(글이 들어가는 폭)에서 몇 줄이 되는지 — 띄어쓰기 단위로 줄을 바꾸고, 한 낱말이 폭보다 길면 글자 단위로 끊는다
  function pptLines(s, w, pt) {
    var n = 0;
    String(s || "").split("\n").forEach(function (para) {
      var lineW = 0, ln = 1, sp = pptCharW(" ", pt);
      para.split(/ +/).forEach(function (word) {
        var ww = pptTextW(word, pt);
        if (ww > w) { // 긴 낱말(주소·영문 약어 연속)은 글자 단위로
          for (var i = 0; i < word.length; i++) { var cw = pptCharW(word[i], pt); if (lineW + cw > w && lineW > 0) { ln++; lineW = 0; } lineW += cw; }
          lineW += sp; return;
        }
        if (lineW > 0 && lineW + ww > w) { ln++; lineW = 0; }
        lineW += ww + sp;
      });
      n += ln;
    });
    return Math.max(1, n);
  }
  // 표 칸 글: 링크 글 뒤에 붙은 "(https://…)"는 떼어 낸다 — 슬라이드 표에서는 주소가 칸을 몇 배로 늘린다(출처 줄·출처 절에 남음)
  function pptCell(s) {
    var t = String(s == null ? "" : s), u = t.replace(/\s*\((https?:\/\/[^\s)]+)\)/g, "").trim();
    return u || t;
  }
  function pptTable(headers, rows, CW, basePt) {
    var H = headers.map(pptCell), R = rows.map(function (r) { return headers.map(function (_, i) { return pptCell(r[i]); }); });
    var nc = H.length, pt = basePt, minPt = nc >= 9 ? 8 : 9, nat, minw;
    if (nc >= 7) pt = Math.min(pt, 10); else if (nc >= 5) pt = Math.min(pt, 11);
    for (; ; pt--) {
      nat = []; minw = [];
      for (var i = 0; i < nc; i++) {
        var col = [H[i]].concat(R.map(function (r) { return r[i]; }));
        var widest = 0, word = 0;
        col.forEach(function (s, k) {
          var f = k ? 1 : 1.06; // 머리글은 굵게
          String(s).split("\n").forEach(function (para) { widest = Math.max(widest, pptTextW(para, pt) * f); });
          String(s).split(/[\s\n]+/).forEach(function (wd) { word = Math.max(word, Math.min(pptTextW(wd, pt) * f, 1.5)); });
        });
        nat.push(Math.min(widest + PPT_PAD_W, CW * 0.5));
        // 짧은 열(값이 한 줄에 들어가는 열)은 줄을 바꾸지 않는 폭, 긴 열은 가장 긴 낱말이 들어가는 폭을 최소로
        minw.push(widest + PPT_PAD_W <= 1.3 ? widest + PPT_PAD_W : word + PPT_PAD_W);
      }
      var sMin = minw.reduce(function (a, b) { return a + b; }, 0);
      if (sMin <= CW || pt <= minPt) break;
    }
    if (sMin > CW) minw = minw.map(function (x) { return x * CW / sMin; });
    var extra = CW - minw.reduce(function (a, b) { return a + b; }, 0);
    var grow = nat.map(function (x, i) { return Math.max(0, x - minw[i]); }), sG = grow.reduce(function (a, b) { return a + b; }, 0);
    var w = minw.map(function (x, i) { return sG >= extra && sG > 0 ? x + grow[i] * extra / sG : Math.max(x, nat[i]); });
    if (sG < extra) { var rest = CW - w.reduce(function (a, b) { return a + b; }, 0), sN = w.reduce(function (a, b) { return a + b; }, 0); w = w.map(function (x) { return x + rest * x / sN; }); }
    w = w.map(function (x) { return +x.toFixed(3); });
    // 행 높이: 맑은 고딕 한 줄 = 1.33em(PowerPoint가 칸 글에 맞춰 행을 늘리는 높이). 전에는 1.2em으로 재서 칸 글이 여러 줄인 표가
    // PowerPoint에서 슬라이드 아래로 넘쳤다(LibreOffice 렌더링에서는 안 보임 — 2026-11-13 사용자 지적). 폭도 0.03in 여유를 둔다
    var lineH = pt * 1.33 / 72;
    var rowH = [H].concat(R).map(function (r, k) {
      var mx = 1;
      r.forEach(function (s, i) { mx = Math.max(mx, pptLines(s, w[i] - PPT_PAD_W - 0.03, pt * (k ? 1 : 1.06))); });
      return +Math.max(0.3, mx * lineH + PPT_PAD_H + 0.05).toFixed(3);
    });
    return { pt: pt, colW: w, rowH: rowH, headers: H, rows: R };
  }
  // 표를 높이로 나눈다: avail(첫 장)·availNext(다음 장)에 머리글 행 + 들어가는 행까지. 마지막 장이 1~2행만 남으면 앞 장에서 옮겨 맞춘다
  function pptPaginate(L, availFirst, availNext, cap) {
    var out = [], i = 0, n = L.rows.length;
    while (i < n || !out.length) {
      var avail = (out.length ? availNext : availFirst) - L.rowH[0], h = 0, ch = [];
      while (i < n && ch.length < cap && (!ch.length || h + L.rowH[i + 1] <= avail)) { h += L.rowH[i + 1]; ch.push(i); i++; }
      out.push(ch);
      if (!n) break;
    }
    if (out.length > 1) {
      var last = out[out.length - 1], prev = out[out.length - 2];
      while (last.length <= 2 && prev.length - 1 > last.length + 1) {
        var hl = L.rowH[0] + last.reduce(function (s, j) { return s + L.rowH[j + 1]; }, 0) + L.rowH[prev[prev.length - 1] + 1];
        if (hl > availNext) break;
        last.unshift(prev.pop());
      }
    }
    return out;
  }
  // 표지 슬라이드는 항상, 전체 10장 이상이면 표지 뒤에 목차 슬라이드를 넣는다(1차로 장수를 세고 2차로 만든다).
  // 목차에는 1차에서 잰 절별 시작 슬라이드 번호를 붙인다(목차 1장이 끼므로 +1).
  // hooks.chart(slide, pres, spec, box, font): 그래프를 그림 대신 PowerPoint 차트로 넣는 함수(build.js가 pptx-native-chart로 넘김).
  // hooks.reset(): 배치를 다시 할 때(목차 쪽번호용 1차 → 2차) 넣은 차트 목록을 비움
  var PPT_HOOKS = {};
  // 목차 배치: 두 단(절 9개 이상), 글자 14pt(절 13개 이상 12pt) — 한 장에 넘치면 11·10pt로 줄이고, 그래도 넘치면 장을 나눈다.
  // 전에는 절이 27개인 보고서에서 목차가 슬라이드 아래로 넘쳤다(2026-11-13 사용자 지적)
  var AG_TXT_OFF = 0.72; // 목차 번호 상자 폭 + 간격(in)
  function agendaPlan(model) {
    // 목차 항목(2026-11-24 개편): 번호 상자(남색 둥근 네모 "01") + 제목 글상자(줄이 넘으면 제목 첫 글자 자리에서 이어짐) + 시작 슬라이드 번호.
    // 전에는 "1. 제목" 한 칸 표라 넘친 줄이 번호 아래로 들어가 늘어진 글처럼 보였다(사용자 지적)
    var items = model.sections.filter(function (s) { return s.heading; }).map(function (s) { return s.heading; });
    var CWa = 13.333 - 1.2, avail = 5.25 - 0.1, two = items.length > 7, colW = two ? CWa / 2 - 0.2 : Math.min(CWa, 9.6);
    var rowHOf = function (t, pt) { return +Math.max(0.56, pptLines(t, colW - AG_TXT_OFF - 0.75 - 0.1, pt) * pt * 1.33 / 72 + 0.26).toFixed(3); };
    var pt = items.length > 12 ? 12 : 14, per = two ? 2 : 1;
    var fits = function (pt) { var hs = items.map(function (t) { return rowHOf(t, pt); }), half = Math.ceil(items.length / per); return Math.max(sum(hs.slice(0, half)), sum(hs.slice(half))) <= avail; };
    function sum(a) { return a.reduce(function (x, y) { return x + y; }, 0); }
    while (pt > 10 && !fits(pt)) pt--;
    var pages = [], cur = [], colH = [0, 0], col = 0;
    items.forEach(function (t, i) {
      var h = rowHOf(t, pt);
      if (colH[col] + h > avail) { if (col + 1 < per) col++; else { pages.push(cur); cur = []; colH = [0, 0]; col = 0; } }
      colH[col] += h; cur.push({ i: i, text: t, col: col, h: h });
    });
    if (cur.length || !pages.length) pages.push(cur);
    // 단·장을 고르게: 한 단에 ceil(전체 / 단 수)개씩(높이가 넘치면 다음 단으로). 마지막 장에 한두 개만 남지 않게
    var nCol = pages.length * per, target = Math.ceil(items.length / nCol), ok = true, G = [], gc = [], gh = 0;
    items.forEach(function (t, i) {
      var h = rowHOf(t, pt);
      if (gc.length && (gc.length >= target || gh + h > avail)) { G.push(gc); gc = []; gh = 0; }
      gc.push({ i: i, text: t, h: h }); gh += h;
    });
    if (gc.length) G.push(gc);
    if (G.length <= nCol) {
      pages = [];
      G.forEach(function (colItems, k) { var pg = Math.floor(k / per); (pages[pg] = pages[pg] || []); colItems.forEach(function (x) { x.col = k % per; pages[pg].push(x); }); });
    }
    return { pt: pt, colW: colW, two: two, pages: pages };
  }

  // 표지 그림: 제목·부제·첫 절 제목의 낱말로 주제를 고르고 오른쪽 남색 판 위에 반투명 흰 도형으로 그린다(2026-11-24)
  var COVER_THEMES = [
    ["mobility", /자동차|전기차|차량|모빌리티|자율주행|충전|교통|운송|물류|배터리/g],
    ["pharma", /의약|신약|임상|제약|바이오|논문|의료|병원|건강기능/g],
    ["build", /건설|시공|부동산|아파트|건축|분양|현장|주택|상권|입지/g],
    ["energy", /전력|에너지|태양광|발전|전기요금|탄소|수소/g],
    ["legal", /법령|법률|법안|기준법|상법|세법|민법|규정|계약|공시|규제|소송|판례|정관|사규|노무|근로|노동|세무/g],
    ["finance", /가치|재무|매출|실적|투자|인수|합병|M&A|금융|주가|밸류|손익|원가|예산|수익/g],
    ["it", /솔루션|시스템|도입|IT|AI|클라우드|소프트웨어|데이터|플랫폼|보안|디지털|입찰|제안/g]
  ];
  function coverTheme(model) {
    var txt = [model.title, model.subtitle].concat(model.sections.slice(0, 3).map(function (x) { return x.heading || ""; })).join(" ");
    // 주제 낱말이 가장 많이 나온 쪽(같으면 목록 앞쪽) — "신규 솔루션 도입 일정과 매출 흐름"은 IT(솔루션·도입) > 재무(매출)
    var best = "default", bn = 0;
    COVER_THEMES.forEach(function (th) { var n = (txt.match(th[1]) || []).length; if (n > bn) { bn = n; best = th[0]; } });
    return best;
  }
  function coverArt(p, t, model, navy) {
    var PX = 7.75, PW = 13.333 - PX, cx = PX + PW / 2, cy = 3.6, W = "FFFFFF", GOLD = "C8A96A";
    t.addShape(p.shapes.RECTANGLE, { x: PX, y: 0, w: PW, h: 7.5, fill: { color: navy }, line: { color: navy, width: 0 } });
    t.addShape(p.shapes.RECTANGLE, { x: PX - 0.12, y: 0, w: 0.12, h: 7.5, fill: { color: GOLD }, line: { color: GOLD, width: 0 } });
    // 바탕 원(깊이감)
    [[cx + 1.6, 1.0, 3.2, 90], [cx - 1.9, 6.4, 2.6, 92], [cx + 0.2, cy, 4.6, 94]].forEach(function (c) {
      t.addShape(p.shapes.OVAL, { x: c[0] - c[2] / 2, y: c[1] - c[2] / 2, w: c[2], h: c[2], fill: { color: W, transparency: c[3] }, line: { color: W, width: 0, transparency: 100 } });
    });
    var F = function (tr) { return { color: W, transparency: tr }; }, L0 = { color: W, width: 0, transparency: 100 };
    var box = function (shape, x, y, w, h, tr, extra) { t.addShape(shape, Object.assign({ x: x, y: y, w: w, h: h, fill: F(tr), line: L0 }, extra || {})); };
    var ln = function (x1, y1, x2, y2, tr, wd) {
      var o = { x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.abs(x2 - x1) || 0.001, h: Math.abs(y2 - y1) || 0.001, line: { color: W, width: wd || 1.5, transparency: tr } };
      if ((x2 - x1) * (y2 - y1) < 0) o.flipV = true;
      t.addShape(p.shapes.LINE, o);
    };
    var th = coverTheme(model);
    if (th === "mobility") {
      ln(PX + 0.3, 4.95, 13.2, 4.95, 30, 2.5);
      for (var k = 0; k < 6; k++) box(p.shapes.RECTANGLE, PX + 0.5 + k * 0.85, 5.35, 0.45, 0.06, 55);
      box(p.shapes.TRAPEZOID, cx - 0.95, 3.2, 1.9, 0.68, 25);
      box(p.shapes.ROUNDED_RECTANGLE, cx - 1.55, 3.82, 3.1, 0.8, 15, { rectRadius: 0.18 });
      [cx - 0.95, cx + 0.95].forEach(function (wx) { box(p.shapes.OVAL, wx - 0.34, 4.32, 0.68, 0.68, 0); t.addShape(p.shapes.OVAL, { x: wx - 0.17, y: 4.49, w: 0.34, h: 0.34, fill: { color: navy }, line: L0 }); });
      t.addShape(p.shapes.LIGHTNING_BOLT, { x: cx + 1.75, y: 2.15, w: 0.75, h: 1.0, fill: { color: GOLD }, line: L0 });
    } else if (th === "finance") {
      [0.9, 1.4, 1.2, 2.0, 2.7].forEach(function (h, i) { box(p.shapes.RECTANGLE, cx - 1.75 + i * 0.72, 5.0 - h, 0.5, h, 20 + i * 2); });
      ln(cx - 1.6, 3.9, cx - 0.2, 3.1, 20, 2.5); ln(cx - 0.2, 3.1, cx + 0.7, 3.4, 20, 2.5); ln(cx + 0.7, 3.4, cx + 1.7, 2.1, 20, 2.5);
      t.addShape(p.shapes.OVAL, { x: cx + 1.55, y: 1.95, w: 0.3, h: 0.3, fill: { color: GOLD }, line: L0 });
      ln(PX + 0.5, 5.05, 13.0, 5.05, 40, 1.5);
    } else if (th === "build") {
      [[0, 1.6, 0.8], [0.9, 2.7, 0.9], [1.95, 2.0, 0.75], [2.85, 3.2, 0.85], [3.85, 1.4, 0.7]].forEach(function (b, i) {
        var bx = cx - 2.25 + b[0], by = 5.0 - b[1];
        box(p.shapes.RECTANGLE, bx, by, b[2], b[1], 22 + i * 4);
        for (var r = 0; by + 0.25 + r * 0.38 < 4.8; r++) for (var c = 0; c < 2; c++) t.addShape(p.shapes.RECTANGLE, { x: bx + 0.14 + c * (b[2] / 2 - 0.02), y: by + 0.22 + r * 0.38, w: b[2] / 2 - 0.26, h: 0.18, fill: { color: navy, transparency: 30 }, line: L0 });
      });
      ln(PX + 0.3, 5.02, 13.2, 5.02, 30, 2);
      t.addShape(p.shapes.RECTANGLE, { x: cx + 1.2, y: 1.6, w: 0.08, h: 0.6, fill: { color: GOLD }, line: L0 });
    } else if (th === "pharma") {
      var hx = [[cx - 2.0, 2.2], [cx - 0.75, 2.95], [cx + 0.5, 2.2], [cx - 0.75, 4.45], [cx + 1.75, 2.95], [cx + 0.5, 3.7]], HW = 1.05, HH = 0.92;
      [[0, 1], [1, 2], [1, 3], [2, 4], [2, 5], [5, 3]].forEach(function (e) { ln(hx[e[0]][0] + HW / 2, hx[e[0]][1] + HH / 2, hx[e[1]][0] + HW / 2, hx[e[1]][1] + HH / 2, 25, 2.5); });
      hx.forEach(function (h, i) { t.addShape(p.shapes.HEXAGON, { x: h[0], y: h[1], w: HW, h: HH, fill: { color: i === 2 ? GOLD : W, transparency: i === 2 ? 0 : 12 + i * 6 }, line: L0 }); });
    } else if (th === "energy") {
      t.addShape(p.shapes.OVAL, { x: cx - 1.9, y: 1.7, w: 1.1, h: 1.1, fill: { color: GOLD }, line: L0 });
      t.addShape(p.shapes.LIGHTNING_BOLT, { x: cx - 0.6, y: 2.4, w: 1.6, h: 2.3, fill: F(15), line: L0 });
      for (var q = 0; q < 4; q++) box(p.shapes.RECTANGLE, cx - 2.0 + q * 1.0, 5.05, 0.8, 0.45, 35);
    } else if (th === "legal") {
      box(p.shapes.TRAPEZOID, cx - 1.6, 1.95, 3.2, 0.55, 20);
      for (var c2 = 0; c2 < 5; c2++) box(p.shapes.RECTANGLE, cx - 1.35 + c2 * 0.62, 2.65, 0.28, 1.9, 22);
      box(p.shapes.RECTANGLE, cx - 1.75, 4.6, 3.5, 0.22, 18); box(p.shapes.RECTANGLE, cx - 2.0, 4.85, 4.0, 0.22, 25);
      t.addShape(p.shapes.OVAL, { x: cx - 0.15, y: 2.05, w: 0.3, h: 0.3, fill: { color: GOLD }, line: L0 });
    } else if (th === "it") {
      var nd = [[cx - 1.8, 2.3], [cx - 0.3, 1.8], [cx + 1.4, 2.5], [cx - 1.2, 4.0], [cx + 0.4, 3.45], [cx + 1.7, 4.4], [cx - 0.1, 5.0]];
      [[0, 1], [1, 2], [0, 3], [1, 4], [2, 4], [3, 4], [4, 5], [3, 6], [4, 6], [5, 6]].forEach(function (e) { ln(nd[e[0]][0], nd[e[0]][1], nd[e[1]][0], nd[e[1]][1], 45, 1.5); });
      nd.forEach(function (n, i) { var r = i === 4 ? 0.7 : 0.42; t.addShape(p.shapes.OVAL, { x: n[0] - r / 2, y: n[1] - r / 2, w: r, h: r, fill: { color: i === 4 ? GOLD : W, transparency: i === 4 ? 0 : 15 }, line: L0 }); });
    } else {
      [3.4, 2.5, 1.6].forEach(function (d, i) { t.addShape(p.shapes.OVAL, { x: cx - d / 2, y: cy - d / 2, w: d, h: d, fill: { color: W, transparency: 100 }, line: { color: W, width: 2, transparency: 20 + i * 15 } }); });
      t.addShape(p.shapes.OVAL, { x: cx - 0.25, y: cy - 0.25, w: 0.5, h: 0.5, fill: { color: GOLD }, line: L0 });
    }
  }
  function buildPptx(model, P, hooks) {
    PPT_HOOKS = hooks || {};
    var probe = renderPptx(new P(), model, false);
    var nAg = agendaPlan(model).pages.length; // 목차 장 수(절이 많으면 둘 이상) — 본문 시작 번호에 더한다
    var r = renderPptx(new P(), model, probe.count >= 10 ? probe.starts.map(function (x) { return x + nAg; }) : null).pptx;
    // 파일 속성: 표지 작성자: 없음이면 작성자·회사를 비우고, 아니면 작성 주체 이름(라이브러리 기본값 PptxGenJS 대신)
    r.author = model.noAuthor ? "" : CREATOR; r.company = model.noAuthor ? "" : CREATOR;
    return r;
  }
  function renderPptx(p, model, agenda) {
    if (PPT_HOOKS.reset) PPT_HOOKS.reset();
    p.layout = "LAYOUT_WIDE";
    p.title = model.title;
    var count = 0;
    var PS = STYLE.pptx, NAVY_ = STYLE.colors.title, TH = STYLE.colors.th_bg, THF = STYLE.colors.th_fg;
    var FW = 13.333, X = 0.6, CW = FW - 1.2, BODY_Y = 1.55, BODY_H = 5.25, figN = 0;
    function base(title) {
      var s = p.addSlide(); count++;
      s.background = { color: "FFFFFF" };
      s.addText(title, { x: X, y: 0.35, w: CW, h: 0.9, fontFace: FONT, fontSize: PS.title, bold: true, color: NAVY_, valign: "middle", fit: "shrink" });
      s.addShape(p.shapes.RECTANGLE, { x: X, y: 1.28, w: CW, h: 0.03, fill: { color: "D9E2F3" }, line: { color: "D9E2F3" } });
      if (model.header) s.addText(model.header, { x: X, y: 7.0, w: 9, h: 0.3, fontFace: FONT, fontSize: 10, color: LGRAY });
      s.slideNumber = { x: FW - 1.1, y: 7.0, w: 0.6, h: 0.3, fontFace: FONT, fontSize: 10, color: LGRAY, align: "right" };
      return s;
    }
    // ---------- 표지(2026-11-24 개편) ----------
    // 왼쪽에 제목·부제·날짜, 오른쪽에 남색 판과 내용에 맞는 그림(모빌리티·재무·건설·의약·IT·법률·에너지·기본) — 흰 바탕에 제목만 있어
    // 허전하다는 사용자 지적. 그림은 PowerPoint 도형이라 고치거나 지울 수 있다. 끄기 doc_style.pptx.cover_art = false
    var t = p.addSlide(); count++;
    t.background = { color: "FFFFFF" };
    var ART = PS.cover_art !== false, LW = ART ? 6.75 : CW;
    if (ART) coverArt(p, t, model, NAVY_);
    t.addShape(p.shapes.RECTANGLE, { x: X, y: 2.25, w: 1.0, h: 0.07, fill: { color: BLUE }, line: { color: BLUE } });
    var TPp = titleParts(model.title);
    t.addText(TPp[1] ? [{ text: TPp[0], options: { breakLine: true } }, { text: TPp[1], options: { fontSize: 20, bold: false, color: BLUE, paraSpaceBefore: 8 } }] : model.title,
      { x: X, y: 2.45, w: LW, h: 1.95, fontFace: FONT, fontSize: 32, bold: true, color: NAVY, valign: "top", fit: "shrink", lineSpacingMultiple: 1.05 });
    if (model.subtitle) t.addText(model.subtitle, { x: X, y: 4.45, w: LW, h: 0.5, fontFace: FONT, fontSize: 16, color: GRAY });
    if (model.question) t.addText("질의: " + model.question, { x: X, y: 4.95, w: LW, h: 0.9, fontFace: FONT, fontSize: 13, color: LGRAY, valign: "top", fit: "shrink" });
    if (dateLines(model).length) t.addText(dateLines(model).join("  ·  "), { x: X, y: 5.85, w: LW, h: 0.4, fontFace: FONT, fontSize: 13, color: GRAY });
    if (confOf(model)) t.addText(confOf(model), { x: X, y: 6.25, w: LW, h: 0.4, fontFace: FONT, fontSize: 14, bold: true, color: "C00000" });
    if (deptOf(model)) t.addText(deptOf(model), { x: X, y: 6.65, w: LW, h: 0.4, fontFace: FONT, fontSize: 14, bold: true, color: NAVY });

    if (agenda) {
      // 목차: 번호 상자 + 절 제목 + 시작 슬라이드 번호(ref-pptx-style — 목차에 쪽번호). 절이 많으면 두 단, 넘치면 글자를 줄이거나 장을 나눔(agendaPlan)
      var AP = agendaPlan(model), agPt = AP.pt, colW = AP.colW;
      AP.pages.forEach(function (pg, pgi) {
        var ag = base(pgi ? "목차 (계속)" : "목차");
        [0, 1].forEach(function (ci) {
          var col = pg.filter(function (x) { return x.col === ci; });
          if (!col.length) return;
          var x0 = X + ci * (CW / 2 + 0.2), y = BODY_Y + 0.05;
          // 줄 사이를 넓혀 목차 장을 고르게 채운다(한 단 높이의 75%까지 — 항목이 적은 목차가 위에 몰리지 않게)
          var colH = col.reduce(function (a, it) { return a + it.h; }, 0), stretch = Math.min(0.3, Math.max(0, ((BODY_H - 0.2) * 0.75 - colH) / col.length));
          col.forEach(function (it) {
            var h = it.h + stretch, bs = 0.46, tw = colW - AG_TXT_OFF - 0.75;
            var one = pptLines(it.text, tw - 0.1, agPt) <= 1;
            ag.addText(("0" + (it.i + 1)).slice(-2), { shape: "roundRect", rectRadius: 0.08, x: x0, y: y + 0.06, w: bs, h: bs, fill: { color: NAVY_ }, line: { color: NAVY_, width: 0 },
              fontFace: FONT, fontSize: 13, bold: true, color: "FFFFFF", align: "center", valign: "middle", margin: 0 });
            // 한 줄이면 번호 상자 가운데에, 여러 줄이면 첫 줄을 번호 상자 위쪽에 맞추고 넘친 줄은 제목 첫 글자 자리에서 잇는다
            ag.addText(it.text, { x: x0 + AG_TXT_OFF, y: one ? y + 0.06 : y + 0.04, w: tw, h: one ? bs : h - 0.1, fontFace: FONT, fontSize: agPt, bold: true, color: "262626",
              valign: one ? "middle" : "top", align: "left", margin: [2, 2, 4, 2], lineSpacingMultiple: 1.05 });
            if (agenda[it.i]) ag.addText(String(agenda[it.i]), { x: x0 + colW - 0.7, y: y + 0.06, w: 0.7, h: bs, fontFace: FONT, fontSize: agPt, color: GRAY, align: "right", valign: "middle", margin: 0 });
            ag.addShape(p.shapes.LINE, { x: x0 + AG_TXT_OFF, y: y + h - 0.04, w: colW - AG_TXT_OFF, h: 0, line: { color: "D9E2F3", width: 0.75 } });
            y += h;
          });
        });
      });
    }

    // 본문 글 배치(2026-11-12 개편): 줄 수 추정(max_lines) 대신 맑은 고딕 글자 폭과 줄 높이로 문단 높이를 재서 슬라이드를 채운다.
    // 그 전에는 ① 소제목을 다음 내용과 묶지 않아 소제목만 슬라이드 맨 아래에 남고(예: "7-3." 다음 본문이 다음 장),
    // ② 넘친 꼬리 1~3줄이 혼자 "(계속)" 한 장이 되고, ③ 문단 간격이 모두 6pt라 항목이 붙어 보이고, 넘치면 글자를 줄이는
    // 자동 맞춤에 맡겨 장마다 글자 크기가 달랐다(실측: 80장 중 표·그림 없는 장 18장이 350자 미만).
    var LS = PS.line_spacing || 1.2, LINE_EM = 1.33; // 맑은 고딕 한 줄 높이(ascent+descent) = 1.33em
    var TXT_W = CW - 0.2, CAP = (BODY_H - 0.1) * 72 * 0.96; // 글상자 안쪽 여백(좌우 0.1in·위아래 0.05in) 빼고 4% 여유(pt)
    var TIGHT = { k: 0.5, ls: Math.max(1.05, LS - 0.12) }; // 꼬리를 앞 장에 넣을 때만 쓰는 좁은 간격(글자 크기는 그대로)
    function txtLines(runs, w, pt) {
      var W = w * 72 / pt, n = 1, x = 0, sp = twc(" ", false), word = [];
      function put() {
        if (!word.length) return;
        var ww = word.reduce(function (a, c) { return a + c; }, 0);
        if (x > 0 && x + ww > W) { n++; x = 0; }
        if (ww > W) word.forEach(function (cw) { if (x > 0 && x + cw > W) { n++; x = 0; } x += cw; });
        else x += ww;
        word = [];
      }
      runs.forEach(function (r) {
        for (var i = 0; i < r.text.length; i++) {
          var ch = r.text[i];
          if (ch === " ") { put(); x += sp; } else word.push(twc(ch, r.bold));
        }
      });
      put();
      return n;
    }
    function itemH(it, first, t) {
      var k = t ? t.k : 1, ls = t ? t.ls : LS;
      return (first ? 0 : it.before * k) + txtLines(it.runs, TXT_W - it.ind, it.pt) * it.pt * LINE_EM * ls + it.after * k;
    }
    // 표가 실제로 차지할 높이(표 아래에 글을 놓을 때만 씀): 칸 글을 맑은 고딕 폭·한 줄 1.33em으로 다시 잰다.
    // pptTable의 행 높이(줄 1.2em·한글 0.96em)는 나누기용 추정이라 칸 글이 여러 줄이면 실제 표가 더 길어진다(PowerPoint가 행을 늘림)
    function realTableH(L, chunk) {
      return [-1].concat(chunk).reduce(function (h, j) {
        var r = j < 0 ? L.headers : L.rows[j], mx = 1;
        r.forEach(function (s, i) {
          var n = String(s).split("\n").reduce(function (a, para) { return a + txtLines([{ text: para, bold: j < 0 }], L.colW[i] - PPT_PAD_W - 0.02, L.pt); }, 0);
          if (n > mx) mx = n;
        });
        return h + Math.max(j < 0 ? L.rowH[0] : L.rowH[j + 1], mx * L.pt * LINE_EM / 72 + PPT_PAD_H + 0.04);
      }, 0);
    }
    function pageH(items, t) { return items.reduce(function (h, it, i) { return h + itemH(it, i === 0, t); }, 0); }
    // 문단 하나 → 배치 단위. kind: h(소제목) sub(굵은 한 줄 소제목) lead(장 첫 핵심 메시지) p bullet note src attr(에이전트 검토 표시)
    function mkItem(kind, md, extra) {
      var st = {
        h: { pt: PS.body, bold: true, color: BLUE, before: 14, after: 5, keepNext: true },
        sub: { pt: PS.body, bold: true, color: NAVY_, before: 10, after: 4, keepNext: true },
        lead: { pt: PS.body, bold: true, color: NAVY_, before: 0, after: 12 },
        p: { pt: PS.body, before: 0, after: 9 },
        bullet: { pt: PS.body, before: 0, after: 5 },
        note: { pt: PS.body - 1, italic: true, color: GRAY, before: 2, after: 9 },
        fn: { pt: 12, color: GRAY, before: 1, after: 3 },
        src: { pt: 12, color: LGRAY, before: 0, after: 6 },
        attr: { pt: 12, color: LGRAY, before: 0, after: 9, keepPrev: true, align: "right" }
      }[kind];
      var it = { kind: kind, ind: 0 };
      for (var k in st) it[k] = st[k];
      for (var e in extra || {}) it[e] = extra[e];
      var rs = (kind === "h" || kind === "src" || kind === "attr") ? [{ text: plain(md), bold: !!it.bold }] : parseInline(md).map(function (r) { return { text: r.text, bold: !!(it.bold || r.bold) }; });
      it.runs = rs.length ? rs : [{ text: plain(md), bold: !!it.bold }];
      return it;
    }
    // 배치 단위 → pptxgenjs 글 조각(문단 속성은 첫 조각, 줄바꿈은 끝 조각). 굵게(**) 표시를 살린다
    function toRuns(items, pt, t) {
      var out = [];
      items.forEach(function (it, i) {
        var sz = pt != null ? Math.min(it.pt, pt) : it.pt, k = t ? t.k : 1;
        it.runs.forEach(function (r, j) {
          var o = { fontSize: sz, bold: r.bold, lineSpacingMultiple: t ? t.ls : LS };
          if (it.color) o.color = it.color;
          if (it.italic) o.italic = true;
          if (j === 0) {
            if (i > 0 && it.before) o.paraSpaceBefore = +(it.before * k).toFixed(1);
            if (it.after) o.paraSpaceAfter = +(it.after * k).toFixed(1);
            if (it.bullet) { o.bullet = it.bullet; if (it.level) o.indentLevel = it.level; }
            if (it.align) o.align = it.align;
          }
          if (j === it.runs.length - 1) o.breakLine = true;
          out.push({ text: r.text, options: o });
        });
      });
      return out;
    }
    // 묶음: 소제목(keepNext)은 다음 문단과, 검토 표시(keepPrev)는 앞 문단과 같은 장에 둔다
    function groups(items) {
      var gs = [], cur = [];
      items.forEach(function (it, i) {
        if (it.keepPrev && !cur.length && gs.length) { gs[gs.length - 1].push(it); return; }
        cur.push(it);
        if (!it.keepNext || i === items.length - 1) { gs.push(cur); cur = []; }
      });
      if (cur.length) gs.push(cur);
      return gs;
    }
    function paginate(items) {
      var pages = [], cur = [];
      groups(items).forEach(function (g) {
        if (cur.length && pageH(cur.concat(g)) > CAP) { pages.push(cur); cur = []; }
        cur = cur.concat(g);
      });
      if (cur.length) pages.push(cur);
      var tight = pages.map(function () { return null; });
      // 꼬리 처리: 마지막 장이 1/3도 안 차면 ① 앞 장과 합쳐 좁은 간격으로 들어가면 합치고 ② 아니면 두 장을 고르게 나눈다
      var n = pages.length;
      if (n >= 2 && pageH(pages[n - 1]) < CAP / 3) {
        var both = pages[n - 2].concat(pages[n - 1]);
        if (pageH(both, TIGHT) <= CAP) { pages.splice(n - 2, 2, both); tight.splice(n - 2, 2, TIGHT); }
        else {
          var gs = groups(both), best = null;
          for (var c = 1; c < gs.length; c++) {
            var a = [].concat.apply([], gs.slice(0, c)), b = [].concat.apply([], gs.slice(c)), ha = pageH(a), hb = pageH(b);
            if (ha > CAP || hb > CAP) continue;
            if (!best || Math.abs(ha - hb) < best.d) best = { a: a, b: b, d: Math.abs(ha - hb) };
          }
          if (best) pages.splice(n - 2, 2, best.a, best.b);
        }
      }
      return pages.map(function (p, i) { return { items: p, tight: tight[i] }; });
    }
    var starts = [];
    model.sections.forEach(function (s) {
      if (s.heading) starts.push(count + 1);
      var title = s.heading || model.title;
      var leadPt = PS.body - 2, LEAD_H = 1.45 * 72;
      var pend = [], cont = false, below = null, spot = null; // below: 마지막 표 장의 표 아래 빈자리 {sl, y(in)}, spot: 마지막 글 장의 글 끝 자리
      function textSlide(pg) {
        var sl = base(title + (cont ? " (계속)" : ""));
        sl.addText(toRuns(pg.items, null, pg.tight), { x: X, y: BODY_Y, w: CW, h: BODY_H, fontFace: FONT, fontSize: PS.body, color: "262626", valign: "top", fit: "shrink" });
        cont = true; below = null;
        spot = { sl: sl, y: BODY_Y + 0.05 + pageH(pg.items, pg.tight) / 72 + 0.12 }; // 글이 끝난 자리(시사점 상자를 이어 그릴 곳)
        return sl;
      }
      function shrunk(items) { return items.map(function (it) { var c = {}; for (var k in it) c[k] = it[k]; c.pt = Math.min(it.pt, leadPt); return c; }); }
      // 표 뒤에 이어지는 짧은 글(표 해설·"(○○ 에이전트 검토)")은 새 장을 쓰지 않고 표 아래 빈자리에 싣는다
      // 다 들어가지 않으면 앞쪽 묶음만 싣는다. 실은 문단 수를 돌려준다
      function putBelow(items) {
        if (!below || !items.length) return 0;
        var room = (BODY_Y + BODY_H - 0.4 - below.y) * 72 - 6; // 아래 0.4in는 자료 줄 자리
        var gs = groups(items), take = [];
        if (below.take) { // 그림 아래에 미리 자리를 잡아 둔 글: 잰 그대로 싣는다
          take = items.slice(0, below.take); below.take = 0;
          if (pageH(shrunk(take)) > room) take = [];
        } else {
          for (var g = 0; g < gs.length; g++) { if (pageH(shrunk(take.concat(gs[g]))) > room) break; take = take.concat(gs[g]); }
          // 목록 중간에서 끊거나, 남는 글이 한 장의 40%도 안 되면 나누지 않는다
          if (take.length < items.length && (items[take.length].kind === "bullet" || pageH(items.slice(take.length)) < CAP * 0.4)) return 0;
        }
        if (!take.length) return 0;
        var sm = shrunk(take), h = pageH(sm);
        below.sl.addText(toRuns(sm, leadPt), { x: X, y: below.y + 0.06, w: CW, h: (h + 8) / 72, fontFace: FONT, fontSize: leadPt, color: "262626", valign: "top", fit: "shrink" });
        below.y += 0.06 + (h + 8) / 72;
        return take.length;
      }
      function flush() { if (pend.length) { pend = pend.slice(putBelow(pend)); if (pend.length) paginate(pend).forEach(textSlide); } pend = []; }
      // 그림·표 앞에 둘 글(리드): 남은 글의 마지막 장이 짧으면(LEAD_H 이하) 통째로, 아니면 끝의 소제목(keepNext)만 떼어 그림·표와 같은 장에 싣는다
      function takeLead(maxH, bigH) {
        if (!pend.length) return null;
        // ① 앞 표 아래 빈자리: 소제목 앞까지의 글(앞 표의 해설)이 들어가면 거기에
        var j = pend.findIndex(function (it) { return it.kind === "h" || it.kind === "sub"; });
        var pre = j >= 0 ? pend.slice(0, j) : pend[pend.length - 1].kind === "p" ? pend.slice(0, -1) : pend; // 표·그림 바로 앞 문단은 다음 표·그림의 소개 글
        if (pre.length) pend = pend.slice(putBelow(pre));
        if (!pend.length) return null;
        // ② 그림·표 위 리드: 남은 글의 마지막 장이 짧으면 통째로, 아니면 그 장의 마지막 소제목부터 끝까지가 짧으면 그 부분만
        // bigH: 표가 리드 아래에 한 장으로 다 들어가는 높이(pt) — 그만큼은 리드로 같은 장에(핵심 메시지만 한 장에 남고 표가 다음 장으로 가던 문제, 2026-11-13)
        var pages = paginate(pend), last = pages[pages.length - 1].items, lead = null, lim = Math.max(Math.min(LEAD_H, maxH), bigH || 0);
        if (pageH(shrunk(last)) <= lim) { lead = shrunk(last); pages.pop(); }
        else {
          for (var q = last.length - 1; q > 0; q--) if (last[q].kind === "h" || last[q].kind === "sub") break;
          while (q > 0 && last[q - 1].keepNext) q--; // 소제목 + 굵은 한 줄 소제목처럼 이어진 머리는 함께(앞 소제목만 장 끝에 남지 않게)
          if (q === 0 && last.length > 1 && last[last.length - 1].kind === "p") q = last.length - 1; // 소제목이 없으면 바로 앞 문단만
          if (q > 0 && pageH(shrunk(last.slice(q))) <= lim) {
            lead = shrunk(last.slice(q));
            var rest = [].concat.apply([], pages.slice(0, -1).map(function (p) { return p.items; })).concat(last.slice(0, q));
            pages = paginate(rest);
            // 남는 장이 핵심 메시지·소제목뿐이거나 40%도 안 차면, 표·카드가 첫 장에 3행 이상 남는 한 그 글도 리드로 같은 장에
            // (핵심 메시지만 한 장을 쓰고 표가 다음 장으로 가던 문제 — 2026-11-13 사용자 지적 "비어 있는 페이지")
            var lp = pages[pages.length - 1].items, thin = lp.every(function (it) { return it.kind === "lead" || it.kind === "h" || it.kind === "sub"; }) || pageH(lp) < CAP * 0.4;
            if (thin && pageH(shrunk(lp.concat(last.slice(q)))) <= maxH) { lead = shrunk(lp.concat(last.slice(q))); pages.pop(); }
          }
        }
        pages.forEach(textSlide); pend = [];
        return lead ? { runs: toRuns(lead, leadPt), h: (pageH(lead) + 8) / 72 } : null;
      }
      // ---------- 카드·번호 상자·시사점 상자(2026-11-13) ----------
      // 목록 항목이 "**라벨**: 내용"·"라벨: 내용" 꼴이면 카드(남색 머리띠에 라벨, 아래 상자에 내용·하위 항목),
      // 라벨이 없는 2~5개 항목이면 번호 원 + 연한 상자. 장 높이를 넘으면 행 단위로 다음 장에 잇는다
      function cardPlan(b) {
        var tops = [];
        b.items.forEach(function (it) {
          if (!it.level || !tops.length) tops.push({ text: it.text, subs: [] });
          else tops[tops.length - 1].subs.push(it.text);
        });
        if (tops.length < 2 || tops.length > 8) return null;
        var lab = tops.map(function (t) {
          var raw = String(t.text).trim(), m = raw.match(/^\*\*([^*]{1,30}?)\*\*\s*[:：]?\s*([\s\S]+)$/) || raw.match(/^([^:：*\[\]()（）]{1,20}?)\s*[:：]\s+([\s\S]+)$/);
          if (m && /https?$/i.test(m[1])) m = null;
          if (!m) return { label: "", body: raw, subs: t.subs };
          var lb = plain(m[1]).trim().replace(/\s*[:：]$/, "");
          // 문장(…입니다. …함)이거나 긴 머리는 카드 머리로 쓰지 않는다 — 번호 상자에서 굵은 첫 문장으로(2026-11-13 사용자 지적: 카드 머리가 두세 줄 문장)
          var sentence = lb.length > 16 || /[.。!?]$|(다|요|음|임|함|됨)$/.test(lb);
          return { label: lb, body: m[2].trim(), subs: t.subs, sentence: sentence };
        });
        var nLab = lab.filter(function (x) { return x.label && !x.sentence; }).length, total = lab.reduce(function (a, x) { return a + plain(x.body).length + x.subs.reduce(function (q, y) { return q + plain(y).length; }, 0); }, 0);
        if (nLab >= Math.ceil(lab.length * 0.6) && total <= 1400) return { mode: "cards", items: lab };
        if (lab.length <= 8 && total / lab.length >= 20 && total <= 1600 && lab.every(function (x) { return plain(x.body).length + x.label.length <= 300 && x.subs.length <= 4; }))
          return { mode: "rows", items: lab.map(function (x) { return x.label ? { label: "", body: "**" + x.label + "**" + (x.sentence ? " " : ": ") + x.body, subs: x.subs } : x; }) };
        return null;
      }
      function bodyRuns(x, pt) {
        var out = [];
        var add = function (md, first) {
          var rs = parseInline(md);
          rs.forEach(function (r, j) {
            var o = { fontSize: pt, bold: !!r.bold, color: "262626", lineSpacingMultiple: 1.1 };
            if (j === 0 && !first) o.paraSpaceBefore = 3;
            if (j === rs.length - 1) o.breakLine = true;
            out.push({ text: r.text, options: o });
          });
        };
        if (x.body) add(x.body, true);
        x.subs.forEach(function (sb) { add("- " + sb, false); });
        return out;
      }
      function runsH(runs, w, pt) { // 글상자 높이(in): 문단마다 줄 수 × 1.33em × 1.1 + 문단 앞 간격
        var h = 0, para = [];
        runs.forEach(function (r) { para.push({ text: r.text, bold: r.options.bold }); if (r.options.breakLine) { h += txtLines(para, w, pt) * pt * LINE_EM * 1.1 + (h ? 3 : 0); para = []; } });
        if (para.length) h += txtLines(para, w, pt) * pt * LINE_EM * 1.1;
        return h / 72;
      }
      function drawCards(plan) {
        // 2026-11-24 개편(사용자 지적: 글상자를 맥락 없이 늘어놓음): ① 줄마다 칸 수를 따로 정해 빈칸 없이 폭을 채운다(5개 = 3+2, 7개 = 4+3)
        // ② 카드 머리에 순번("01")을 붙여 읽는 순서를 보인다 ③ 한 장에 다 들어가면 남는 높이를 카드에 나눠 장을 채운다
        var items = plan.items, n = items.length, cards = plan.mode === "cards", gap = 0.18;
        var sizes = !cards ? items.map(function () { return 1; }) : n <= 3 ? [n] : n === 4 ? [2, 2] : n === 5 ? [3, 2] : n === 6 ? [3, 3] : n === 7 ? [4, 3] : [4, 4];
        var rowsI = [], k0 = 0;
        sizes.forEach(function (c) { rowsI.push(items.slice(k0, k0 + c).map(function (x, j) { return { x: x, k: k0 + j }; })); k0 += c; });
        var cwOf = function (cols) { return (CW - gap * (cols - 1)) / cols; };
        var bottom = BODY_Y + BODY_H - 0.1, pt = 13, hpt = 14;
        var headOf = function (x, k) { return [{ text: ("0" + (k + 1)).slice(-2) + "  ", options: { color: "C8A96A", bold: true } }, { text: x.label || " ", options: { bold: true } }]; };
        function measureRow(row, pt) {
          var cw = cwOf(cards ? row.length : 1);
          var M = row.map(function (r) {
            var x = r.x, bw = cards ? cw - 0.25 : CW - 0.68 - 0.31; // 글상자 안 폭(좌우 여백 9·9pt / 12·10pt)
            var hh = cards ? txtLines([{ text: "00  " + x.label, bold: true }], cw - 0.24, hpt) * hpt * LINE_EM / 72 + 0.16 : 0;
            var bh = runsH(bodyRuns(x, pt), bw, pt) + 0.2;
            return { hh: hh, bh: Math.max(bh, cards ? 0.5 : 0.46) };
          });
          return { hh: Math.max.apply(null, M.map(function (m) { return m.hh; })), bh: Math.max.apply(null, M.map(function (m) { return m.bh; })), cw: cw };
        }
        var rowsH;
        for (pt = 13; pt >= 11; pt--) {
          rowsH = rowsI.map(function (row) { return measureRow(row, pt); });
          var tot = rowsH.reduce(function (a, q) { return a + q.hh + q.bh + gap; }, 0) - gap;
          if (tot <= bottom - BODY_Y - 0.3) break;
        }
        // 리드(앞 글) — 카드가 한 장에 다 들어가면 그만큼, 아니면 짧은 리드만
        var totH = rowsH.reduce(function (a, q) { return a + q.hh + q.bh + gap; }, 0) - gap;
        var tl = takeLead(Math.max(0, (bottom - BODY_Y - (rowsH[0].hh + rowsH[0].bh)) * 72), totH <= bottom - BODY_Y ? (bottom - BODY_Y - totH) * 72 - 10 : 0);
        // 한 장에 들어가면 남는 높이의 70%를 카드 본문에 고르게 나눈다(뒤에 시사점 상자가 올 자리 0.7in는 남김). 카드가 한 줄 높이만큼 늘어 장이 비어 보이지 않게
        var leadH = tl ? tl.h + 0.05 : 0, spare = bottom - BODY_Y - leadH - totH - 0.7;
        if (spare > 0.2) { var add = Math.min(spare * 0.7 / rowsH.length, 1.2); rowsH.forEach(function (q) { q.bh += add; }); }
        var sl = null, y = 0;
        function newSlide(first) {
          sl = base(title + (cont ? " (계속)" : "")); y = BODY_Y; cont = true;
          if (first && tl) { sl.addText(tl.runs, { x: X, y: y - 0.05, w: CW, h: tl.h, fontFace: FONT, fontSize: leadPt, color: "262626", valign: "top", fit: "shrink" }); y += tl.h + 0.05; }
        }
        newSlide(true);
        rowsI.forEach(function (row, r) {
          var rh = rowsH[r];
          if (y + rh.hh + rh.bh > bottom + 0.01 && y > BODY_Y + 0.01) newSlide(false);
          row.forEach(function (it, c) {
            var x = it.x, k = it.k, xx = X + c * (rh.cw + gap);
            if (cards) {
              sl.addText(headOf(x, k), { shape: "rect", x: xx, y: y, w: rh.cw, h: rh.hh, fill: { color: TH }, line: { color: TH, width: 0.75 },
                fontFace: FONT, fontSize: hpt, color: THF, valign: "middle", align: "left", margin: [9, 4, 9, 4] }); // margin: 점(pt) [왼, 위, 오른, 아래]
              sl.addText(bodyRuns(x, pt), { shape: "rect", x: xx, y: y + rh.hh, w: rh.cw, h: rh.bh, fill: { color: "F5F7FB" }, line: { color: "D9E2F3", width: 0.75 },
                fontFace: FONT, fontSize: pt, color: "262626", valign: "top", align: "left", margin: [9, 7, 9, 7] });
            } else {
              sl.addText(String(k + 1), { shape: "ellipse", x: X, y: y + (rh.bh - 0.42) / 2, w: 0.42, h: 0.42, fill: { color: TH }, line: { color: TH, width: 0.75 },
                fontFace: FONT, fontSize: 14, bold: true, color: THF, align: "center", valign: "middle", margin: 0 });
              sl.addShape("rect", { x: X + 0.62, y: y, w: 0.06, h: rh.bh, fill: { color: TH }, line: { color: TH, width: 0 } });
              sl.addText(bodyRuns(x, pt), { shape: "rect", x: X + 0.68, y: y, w: CW - 0.68, h: rh.bh, fill: { color: "F5F7FB" }, line: { color: "F5F7FB", width: 0 },
                fontFace: FONT, fontSize: pt, color: "262626", valign: "middle", align: "left", margin: [12, 6, 10, 6] });
            }
          });
          y += rh.hh + rh.bh + gap;
        });
        lastVis = null; pendCap = "";
        below = { sl: sl, y: y - gap + 0.12 }; spot = below;
      }
      function drawCallout(md) {
        flush();
        var at = below || spot;
        var m = md.match(/^\s*(?:\*\*)?(시사점|핵심 시사점|결론)(?:\*\*)?\s*[:：]\s*([\s\S]*)$/), head = m ? m[1] : "시사점", rest = m ? m[2] : md;
        var pt = 14, w = CW - 0.3 - 0.28;
        var runs = [{ text: head, options: { bold: true, color: NAVY_, fontSize: pt } }, { text: "  " }].concat(parseInline(rest).map(function (r) { return { text: r.text, options: { bold: !!r.bold, color: "262626", fontSize: pt } }; }));
        var h = txtLines(runs.map(function (r) { return { text: r.text, bold: !!(r.options && r.options.bold) }; }), w, pt) * pt * LINE_EM * 1.1 / 72 + 0.22;
        var bottom = BODY_Y + BODY_H - 0.05;
        if (!at || at.y + h > bottom) return false;
        at.sl.addShape("rect", { x: X, y: at.y, w: CW, h: h, fill: { color: "FBF6EC" }, line: { color: "FBF6EC", width: 0 } });
        at.sl.addShape("rect", { x: X, y: at.y, w: 0.08, h: h, fill: { color: "C8A96A" }, line: { color: "C8A96A", width: 0 } });
        at.sl.addText(runs, { x: X + 0.2, y: at.y, w: CW - 0.3, h: h, fontFace: FONT, fontSize: pt, valign: "middle", margin: [6, 4, 6, 4], lineSpacingMultiple: 1.1 });
        at.y += h + 0.12;
        if (below && below !== at) below = null;
        return true;
      }
      var pendCap = "", lastVis = null;
      var blocks = s.blocks;
      // 그림·표 바로 뒤의 짧은 주석 목록("※ 광주·전남은 …", "2일은 주말" 같은 1~6개 짧은 항목)은 번호 상자·카드로 만들지 않고
      // 그림·표 아래 작은 회색 글(12pt)로 붙인다 — 주석이 번호 상자 2~3개로 '(계속)' 장을 따로 차지하던 문제(2026-11-24 사용자 결정)
      blocks.forEach(function (b, bi) {
        if (b.type !== "bullets") return;
        var pb = bi - 1;
        while (pb >= 0 && blocks[pb].type === "p" && (blocks[pb].role === "caption" || blocks[pb].role === "src")) pb--;
        if (pb < 0 || (blocks[pb].type !== "table" && blocks[pb].type !== "figure")) return;
        var tops = b.items.filter(function (it) { return !it.level; });
        if (!tops.length || tops.length > 6) return;
        var lens = b.items.map(function (it) { return plain(it.text).length; }), tot = lens.reduce(function (a, c) { return a + c; }, 0);
        // "라벨: 내용" 꼴이 대부분이면 본문 요점(카드 감)이지 주석이 아니다 — 회사별 동향 목록이 작은 회색 글이 되던 것(2026-11-24 시험). ※·주 표시가 있으면 주석
        var mark = tops.some(function (it) { return /^\s*(※|주\)|주:|\*)/.test(plain(it.text)); });
        var lab = tops.filter(function (it) { return /^[^:：]{1,12}[:：]\s*\S/.test(plain(it.text)); }).length;
        if (!mark && tops.length >= 2 && lab / tops.length >= 0.6) return;
        if (lens.every(function (n) { return n <= 150; }) && tot <= 600) b._note = true;
      });
      // 그림 바로 앞의 짧은 목록(1단 3개 이하·합계 260자 이하 — "쓰임: …", "유의점: …")은 카드·번호 상자로 따로 한 장을 쓰지 않고
      // 보통 글머리표로 두어 그림 장 위쪽 리드로 싣는다(2026-11-24 가이드 시험: 종류마다 설명 장 + 그림 장으로 두 장씩 나뉨)
      blocks.forEach(function (b, bi) {
        if (b.type !== "bullets" || b._note) return;
        var nb = blocks[bi + 1];
        if (!nb || nb.type !== "figure") return;
        var tops = b.items.filter(function (it) { return !it.level; });
        var tot = b.items.reduce(function (a, it) { return a + plain(it.text).length; }, 0);
        if (tops.length <= 3 && tot <= 260) b._lead = true;
      });
      // 글 블록 → 배치 단위(그림 뒤 글을 미리 재는 데도 쓴다)
      function textItems(b) {
        var out = [];
        if (b.type === "bullets" && b._note) {
          b.items.forEach(function (it, ii) {
            var t = String(it.text).trim(), ref = /^※/.test(plain(t));
            var x = mkItem("fn", t, ref ? { ind: 0 } : { bullet: { indent: 14, characterCode: "00B7" }, level: it.level || 0, ind: 0.2 * ((it.level || 0) + 1) });
            if (ii === b.items.length - 1) x.after = 10;
            out.push(x);
          });
        } else if (b.type === "bullets") {
          // 계위별 기호(doc_style.pptx.bullet — 기본 1단 "•", 2단 "-", 3단 "·")와 간격: 1단 항목끼리는 앞을 넓게(9pt) 띄우고
          // 하위 항목은 위 항목에 붙여(앞 1pt·뒤 3pt) 1단 항목 단위로 묶여 보이게 한다(2026-11-12 사용자 요청)
          var BUL = PS.bullet || {};
          b.items.forEach(function (it, ii) {
            var lv = it.level || 0, ch = String((lv === 0 ? BUL.l0 : lv === 1 ? BUL.l1 : BUL.l2) || "•").charAt(0);
            var bu = it.ordered ? { type: "number" } : { indent: 18, characterCode: ("000" + ch.charCodeAt(0).toString(16).toUpperCase()).slice(-4) };
            var x = mkItem("bullet", it.text, { bullet: bu, level: lv, ind: 0.25 * (lv + 1) });
            x.before = ii === 0 ? 0 : lv === 0 ? 9 : 1;
            x.after = 3;
            if (ii === b.items.length - 1) x.after = 10; // 목록 끝은 다음 문단과 띄운다
            out.push(x);
          });
        } else if (b.type === "h3") {
          out.push(mkItem("h", h3Text(b)));
        } else if (b.type === "p" && b.role === "lead") {
          out.push(mkItem("lead", b.text));
        } else if (b.type === "note") {
          String(b.text).split(/\n+/).forEach(function (line) { if (line.trim()) out.push(mkItem("note", line)); });
        } else {
          String(b.text).split(/\n+/).forEach(function (line) {
            var t0 = line.trim(), tx = plain(t0);
            if (!tx.trim()) return;
            // 굵은 글만 있는 짧은 문단(**특허 조회의 한계**)은 소제목처럼 — 다음 문단과 같은 장에 둔다
            if (/^\*\*[^*\n]+\*\*[:：]?$/.test(t0) && tx.length <= 60) out.push(mkItem("sub", t0));
            // 통합 질문의 절 끝 "(○○ 에이전트 검토)" 같은 괄호 한 줄은 작은 회색 글로 앞 문단에 붙인다(혼자 한 장이 되지 않게)
            else if (/^\([^()]{2,80}\)$/.test(tx) && /검토|답변|조사|분석/.test(tx)) out.push(mkItem("attr", t0));
            else out.push(mkItem("p", t0));
          });
        }
        return out;
      }
      // 시사점 상자 글: "시사점: 내용" 한 줄(굵게 쓴 머리 포함) → 상자 글, 머리만 있고 다음 블록이 한 줄 문단이면 그 문단을 내용으로. 아니면 null
      function calloutText(b, bi) {
        var t = String(b.text).trim();
        if (t.split(/\n+/).filter(function (l) { return l.trim(); }).length !== 1) return null;
        t = t.replace(/^\*\*(시사점|핵심 시사점|결론)\s*([:：])\s*\*\*/, "$1$2").replace(/^\*\*(시사점|핵심 시사점|결론)\*\*\s*([:：])/, "$1$2");
        var m = t.match(/^(시사점|핵심 시사점|결론)\s*[:：]\s*([\s\S]*)$/);
        if (!m) return null;
        if (m[2].trim()) return { text: m[1] + ": " + m[2].trim() };
        var nb = blocks[bi + 1];
        if (nb && nb.type === "p" && !nb.role && !nb.label && String(nb.text).split(/\n+/).filter(function (l) { return l.trim(); }).length === 1)
          return { text: m[1] + ": " + String(nb.text).trim(), used: nb };
        return null;
      }
      blocks.forEach(function (b, bi) {
        if (b._done) return;
        if (b.type === "p" && b.role === "caption") { pendCap = plain(b.text); return; }
        if (b.type === "p" && b.role === "src") {
          if (lastVis) lastVis.addText(plain(b.text), { x: X, y: BODY_Y + BODY_H - 0.35, w: CW, h: 0.35, fontFace: FONT, fontSize: 11, color: LGRAY });
          else pend.push(mkItem("src", b.text));
          return;
        }
        if (b.type !== "table" && b.type !== "figure") lastVis = null;
        if (b.type === "figure") {
          // 그림 위 리드 높이: 기본 1.45in, 그래프가 읽히는 최소 높이(needH)가 남는 데까지는 더 싣는다 — 소제목 + 짧은 설명 두 줄이
          // 1.45in을 조금 넘어 설명만 한 장, 그림만 한 장으로 나뉘던 것(2026-11-24 가이드 시험)
          var cs0 = b.chart, need0 = !cs0 ? 2.5 : cs0.kind === "pie" ? 2.8 : (cs0.orient === "h" && cs0.kind === "bar") ? Math.min(3.2, 0.8 + 0.16 * (cs0.x || []).length) : 3.0;
          var fl = takeLead(1.45 * 72, Math.max(0, (BODY_H - 0.5 - 0.1 - need0) * 72));
          figN = b.no != null ? b.no : figN + 1; // b.no: 앞 그림을 표로 대신 넣었을 때도 원고 순서 번호(build.js)
          var fs = base(title + (cont ? " (계속)" : ""));
          var fy = BODY_Y;
          if (fl) { fs.addText(fl.runs, { x: X, y: fy - 0.05, w: CW, h: fl.h, fontFace: FONT, fontSize: leadPt, color: "262626", valign: "top", fit: "shrink" }); fy += fl.h; }
          var fh = BODY_Y + BODY_H - 0.5 - fy, capY = BODY_Y + BODY_H - 0.4, tailY = null;
          // 그림 뒤 짧은 글(그림 해설·"(○○ 에이전트 검토)")은 그림을 줄여 같은 장 아래에 싣는다 — 그림 해설 한두 줄만
          // 따로 "(계속)" 한 장이 되던 것(2026-11-13 사용자 지적). 다음 표·그림 앞까지의 글 중 표 아래와 같은 규칙으로
          // 실릴 부분(첫 소제목 앞까지, 다음 표·그림의 소개 문단은 빼고)만 재고, 그림 높이가 2.5in 이상 남을 때만
          var tail = [], nb = bi + 1;
          while (nb < blocks.length && blocks[nb].type !== "table" && blocks[nb].type !== "figure" && !(blocks[nb].type === "p" && (blocks[nb].role === "caption" || blocks[nb].role === "src"))) { tail = tail.concat(textItems(blocks[nb])); nb++; }
          var th = tail.findIndex(function (it) { return it.kind === "h" || it.kind === "sub"; });
          if (th >= 0) tail = tail.slice(0, th); // 소제목부터는 새 장(또는 다음 표·그림의 리드)
          else if (nb < blocks.length && tail.length && tail[tail.length - 1].kind === "p") tail.pop(); // 다음 표·그림의 소개 문단은 그쪽 리드로
          // 그래프가 읽히는 최소 높이(2026-11-24 — 그림 뒤 글을 싣느라 막대 그래프가 작게 눌려 답답하다는 지적): 가로 막대는 항목당 0.16in(3.2in까지),
          // 세로 막대·꺾은선은 3.0in. 이보다 낮아지면 그림 뒤 글은 다음 장으로 보낸다
          var cs = b.chart, needH = !cs ? 2.5 : cs.kind === "pie" ? 2.8 : (cs.orient === "h" && cs.kind === "bar") ? Math.min(3.2, 0.8 + 0.16 * (cs.x || []).length) : 3.0;
          if (tail.length) {
            var fh2 = (BODY_Y + BODY_H - 0.4 - fy - 0.42) - (pageH(shrunk(tail)) + 10) / 72;
            if (fh2 >= needH) { fh = fh2; tailY = tail.length; }
          }
          if (b.chart && PPT_HOOKS.chart) {
            // 그래프는 고칠 수 있는 PowerPoint 차트로(값은 차트의 내장 통합문서에 — '데이터 편집'으로 고침). 막대·꺾은선은 본문 폭 전체, 원·도넛만 비율로 좁힌다
            var cw = cs.kind === "pie" ? Math.min(CW, fh * 2.3) : CW;
            PPT_HOOKS.chart(fs, p, b.chart, { x: X + (CW - cw) / 2, y: fy, w: cw, h: fh }, FONT);
          } else if (b.img && b.img.lay && typeof Diagram !== "undefined") {
            // 도식은 실제 도형·글상자·연결선으로 넣어 PowerPoint에서 바로 고칠 수 있게 한다
            Diagram.toPptx(fs, b.img.lay, STYLE, { x: X, y: fy, w: CW, h: fh }, FONT);
          } else if (b.img && b.img.dataUrl) {
            var ih = fh, iw = ih * b.img.w / b.img.h;
            if (iw > CW) { iw = CW; ih = iw * b.img.h / b.img.w; }
            fs.addImage({ data: b.img.dataUrl, x: X + (CW - iw) / 2, y: fy, w: iw, h: ih });
            if (tailY) fh = ih;
          }
          if (tailY) capY = fy + fh + 0.02; // 그림 뒤 글을 실으면 그림 제목 줄을 그림 바로 아래로
          fs.addText("[그림 " + figN + "] " + (b.title || "") + (b.source ? "  · 자료: " + b.source : ""), { x: X, y: capY, w: CW, h: 0.4, fontFace: FONT, fontSize: 11, color: LGRAY, align: "center" });
          cont = true; lastVis = null; below = tailY ? { sl: fs, y: capY + 0.4, take: tailY } : null; pendCap = "";
        } else if (b.type === "table") {
          // 표는 글자 폭으로 열 너비·행 높이를 재고(pptTable), 슬라이드 아래(자료 줄 자리 0.4in 남김)를 넘지 않게 나눈다(pptPaginate).
          // 이어지는 장에도 머리글 행을 다시 넣는다. 리드 글은 표가 그 아래 최소 3행(또는 전부) 들어갈 때만 같은 장에
          var L = pptTable(b.headers, b.rows, CW, PS.table), info = colInfo(L.headers, L.rows);
          var bottom = BODY_Y + BODY_H - 0.4, capH = pendCap ? 0.42 : 0;
          var need = L.rowH[0] + L.rowH.slice(1, 4).reduce(function (a, c) { return a + c; }, 0);
          var whole = L.rowH.reduce(function (a, c) { return a + c; }, 0);
          var tl = takeLead(Math.max(0, (bottom - BODY_Y - capH - need) * 72), whole <= bottom - BODY_Y - capH ? (bottom - BODY_Y - capH - whole) * 72 - 10 : 0);
          var cap = Math.max(1, PS.table_rows); // 한 장의 행 수 상한(doc_style.pptx.table_rows) — 실제로는 대개 높이가 먼저 나눔
          var pages = pptPaginate(L, bottom - BODY_Y - capH - (tl ? tl.h : 0), bottom - BODY_Y - capH, cap);
          pages.forEach(function (chunk, pi) {
            var sl = base(title + (cont ? " (계속)" : ""));
            var ty = BODY_Y;
            if (tl && !pi) { sl.addText(tl.runs, { x: X, y: ty - 0.05, w: CW, h: tl.h, fontFace: FONT, fontSize: leadPt, color: "262626", valign: "top", fit: "shrink" }); ty += tl.h; }
            if (pendCap) { sl.addText(pendCap + (pi ? " (계속)" : ""), { x: X, y: ty - 0.05, w: CW, h: 0.4, fontFace: FONT, fontSize: 13, bold: true, color: NAVY_ }); ty += 0.42; }
            var mg = [0.04, 0.08, 0.04, 0.08];
            var rows = [L.headers.map(function (h) {
              return { text: h, options: { bold: true, color: THF, fill: { color: TH }, align: "center", valign: "middle", margin: mg } };
            })];
            chunk.forEach(function (j) {
              rows.push(L.headers.map(function (_, i) { return { text: L.rows[j][i], options: { align: info[i].align, valign: "middle", margin: mg } }; }));
            });
            var rh = [L.rowH[0]].concat(chunk.map(function (j) { return L.rowH[j + 1]; }));
            sl.addTable(rows, { x: X, y: ty, w: CW, colW: L.colW, rowH: rh,
              fontFace: FONT, fontSize: L.pt, color: "262626", border: { type: "solid", pt: 0.75, color: "BFBFBF" }, autoPage: false });
            cont = true; lastVis = sl; below = { sl: sl, y: ty + realTableH(L, chunk) + 0.2 }; // 렌더링 실측 대비 추정이 최대 0.11in 짧은 표가 있어 0.2in 띄움
          });
          pendCap = "";
        } else if (b.type === "bullets" && !b._note && !b._lead && PS.cards !== false && !/출처/.test(title) && cardPlan(b)) {
          // 글머리표 목록을 카드(라벨 머리 + 내용) 또는 번호 상자로 — 글을 늘어놓지 않고 도형·글상자로 구조화(2026-11-13 사용자 요청)
          drawCards(cardPlan(b));
        } else if (b.type === "p" && PS.callout !== false && calloutText(b, bi) !== null) {
          // "시사점: …" 한 줄은 강조 상자로(앞 글·표·그림 아래 빈자리에). 자리가 없으면 보통 문단.
          // "**시사점**:"만 있고 내용이 다음 문단이면 그 문단을 상자에 담는다(빈 상자 방지 — 2026-11-13)
          var ct = calloutText(b, bi);
          if (ct.used) ct.used._done = true;
          if (!drawCallout(ct.text)) textItems(ct.used ? { type: "p", text: ct.text } : b).forEach(function (x) { pend.push(x); });
        } else {
          textItems(b).forEach(function (x) { pend.push(x); });
        }
      });
      flush();
    });
    if (model.source.length) {
      var ss = base("출처 및 기준");
      ss.addText(model.source.map(function (x) { return { text: x, options: { breakLine: true, bullet: { indent: 18 } } }; }),
        { x: X, y: BODY_Y, w: CW, h: BODY_H, fontFace: FONT, fontSize: 14, color: GRAY, valign: "top", fit: "shrink" });
    }
    return { pptx: p, count: count, starts: starts };
  }

  /* ---------- 쪽 배치 엔진 (PDF 그리기 + Word 쪽수 추정에 공용, 브라우저 전용) ---------- */
  function esc(s) { return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;"); }
  function inlineHtml(s) {
    return parseInline(s).map(function (r) { return r.bold ? "<b>" + esc(r.text) + "</b>" : esc(r.text); }).join("");
  }
  var PW = 794, PH = 1123, PX = 72, PT = 70, PB = 70;
  function hostCss(H) {
    var C = STYLE.colors, P = STYLE.pdf, c = function (x) { return x === "auto" ? "#000" : "#" + x; };
    return H + ".pg{width:" + PW + "px;height:" + PH + "px;background:#fff;color:#1a1a1a;position:relative;box-sizing:border-box;padding:" + PT + "px " + PX + "px " + PB + "px;font-family:'Malgun Gothic','맑은 고딕','Noto Sans KR',sans-serif;font-size:" + P.body + "px;line-height:1.65;overflow:hidden;word-break:keep-all;overflow-wrap:anywhere}" +
      H + ".t{font-size:24px;font-weight:700;color:" + c(C.title) + ";text-align:center;margin:6px 0 6px}" +
      H + ".st{font-size:13px;color:" + c(C.sub) + ";text-align:center;margin-bottom:16px}" +
      H + ".h1{font-size:17px;font-weight:700;color:" + c(C.h1) + ";margin:18px 0 8px}" +
      H + ".h2{font-size:15px;font-weight:700;color:" + c(C.h2) + ";margin:12px 0 6px}" +
      H + "table{width:100%;border-collapse:collapse;table-layout:fixed;margin:4px 0 12px;font-size:" + P.table + "px;line-height:1.45}" +
      H + "th{background:" + c(C.th_bg) + ";color:" + c(C.th_fg) + ";font-weight:700;text-align:center;border:1px solid #9aa7bd;padding:5px 7px}" +
      H + ".cap{font-size:12.5px;font-weight:700;color:" + c(C.caption) + ";margin:10px 0 4px}" +
      H + ".srcl{font-size:11px;color:" + c(C.muted) + ";margin:-6px 0 12px}" +
      H + ".box{background:" + c(C.box_bg) + ";border-left:4px solid " + c(C.box_line) + ";padding:10px 14px;margin:0 0 12px}" +
      H + ".fig{margin:6px 0 10px;text-align:center}" + H + ".fig img{max-width:100%}";
  }
  function makeHost(doc) {
    var id = "pdf-host-" + Date.now() + "-" + Math.floor(Math.random() * 1e6);
    var host = doc.createElement("div");
    host.id = id;
    host.setAttribute("aria-hidden", "true");
    host.style.cssText = "position:fixed;left:0;top:0;width:" + PW + "px;opacity:0;pointer-events:none;z-index:-1;";
    var H = "#" + id + " ";
    var css = doc.createElement("style");
    css.textContent =
      H + ".pg{width:" + PW + "px;height:" + PH + "px;background:#fff;color:#1a1a1a;position:relative;box-sizing:border-box;padding:" + PT + "px " + PX + "px " + PB + "px;font-family:'Malgun Gothic','맑은 고딕','Noto Sans KR',sans-serif;font-size:13.5px;line-height:1.65;overflow:hidden;word-break:keep-all;overflow-wrap:anywhere}" +
      H + ".bd{height:" + (PH - PT - PB) + "px;overflow:hidden}" +
      H + ".hd{position:absolute;left:" + PX + "px;right:" + PX + "px;top:30px;text-align:right;font-size:10.5px;color:#808080;border-bottom:1px solid #bfbfbf;padding-bottom:4px}" +
      H + ".ft{position:absolute;left:0;right:0;bottom:30px;text-align:center;font-size:11px;color:#404040}" +
      H + ".t{font-size:24px;font-weight:700;color:#1F3864;text-align:center;margin:6px 0 6px}" +
      H + ".st{font-size:13px;color:#595959;text-align:center;margin-bottom:16px}" +
      H + ".q{font-size:12.5px;color:#595959;background:#F2F4F8;padding:8px 12px;margin-bottom:14px}" +
      H + ".q b{color:#2E5395;margin-right:8px}" +
      H + ".h1{font-size:17px;font-weight:700;color:#1F3864;margin:18px 0 8px}" +
      H + ".h2{font-size:15px;font-weight:700;color:#2E5395;margin:12px 0 6px}" +
      H + ".p{margin:0 0 8px}" +
      H + ".li{position:relative;padding-left:16px;margin:0 0 4px}" +
      H + ".li .s{position:absolute;left:0;top:0}" +
      H + ".note{border-left:3px solid #bfbfbf;padding-left:10px;color:#595959;margin:0 0 8px}" +
      H + "table{width:100%;border-collapse:collapse;table-layout:fixed;margin:4px 0 12px;font-size:12px;line-height:1.45}" +
      H + "th{background:#2E5395;color:#fff;font-weight:700;text-align:center;border:1px solid #9aa7bd;padding:5px 7px}" +
      H + "td{border:1px solid #bfbfbf;padding:5px 7px;vertical-align:middle}" +
      H + ".src{margin-top:16px;font-size:12px;color:#595959}" +
      H + ".cv{display:flex;flex-direction:column;align-items:center;text-align:center}" +
      H + ".cv .ct{margin-top:300px;font-size:30px;font-weight:700;color:#1F3864;line-height:1.35}" +
      H + ".cv .cs{margin-top:18px;font-size:16px;color:#595959}" +
      H + ".cv .cq{margin-top:12px;font-size:13px;color:#808080;max-width:560px}" +
      H + ".cv .cd{margin-top:auto;margin-bottom:60px;font-size:16px;font-weight:700;color:#1F3864}" +
      H + ".tt{font-size:22px;font-weight:700;color:#1F3864;text-align:center;letter-spacing:.3em;margin:10px 0 28px}" +
      H + ".te{display:flex;align-items:baseline;gap:8px;margin:0 0 9px;font-weight:700}" +
      H + ".te.l2{padding-left:22px;font-weight:400;font-size:12.5px;margin-bottom:6px}" +
      H + ".te .ld{flex:1;border-bottom:1px dotted #808080;transform:translateY(-4px);min-width:20px}" +
      H + ".te .pn{font-variant-numeric:tabular-nums}" + hostCss(H);
    host.appendChild(css);
    doc.body.appendChild(host);
    return { host: host, id: id };
  }
  // 본문을 A4 쪽으로 흘려 담는다. titleBlock=false 면 제목·부제·질의를 빼고(표지로 이동) 본문만.
  function layout(H, doc, model, titleBlock) {
    var pages = [], heads = [], bd = null;
    function newPage() {
      var pg = doc.createElement("div"); pg.className = "pg";
      var htx = [model.header || "", confOf(model)].filter(Boolean).join("  |  ");
      if (htx) { var hd = doc.createElement("div"); hd.className = "hd"; hd.textContent = htx; pg.appendChild(hd); }
      bd = doc.createElement("div"); bd.className = "bd"; pg.appendChild(bd);
      H.host.appendChild(pg); pages.push(pg);
    }
    function over() { return bd.scrollHeight > bd.clientHeight + 1; }
    function place(el) {
      bd.appendChild(el);
      if (over() && bd.children.length > 1) { bd.removeChild(el); newPage(); bd.appendChild(el); }
    }
    function el(cls, html) { var e = doc.createElement("div"); e.className = cls; e.innerHTML = html; return e; }
    function placeTable(b) {
      var info = colInfo(b.headers, b.rows);
      function mk() {
        var tb = doc.createElement("table");
        tb.innerHTML = "<colgroup>" + info.map(function (x) { return '<col style="width:' + (x.ratio * 100).toFixed(2) + '%">'; }).join("") + "</colgroup>" +
          "<thead><tr>" + b.headers.map(function (h) { return "<th>" + esc(h) + "</th>"; }).join("") + "</tr></thead><tbody></tbody>";
        return tb;
      }
      var tb = mk(); bd.appendChild(tb);
      if (over() && bd.children.length > 1) { bd.removeChild(tb); newPage(); tb = mk(); bd.appendChild(tb); }
      var body = tb.querySelector("tbody");
      b.rows.forEach(function (r) {
        var tr = doc.createElement("tr");
        tr.innerHTML = b.headers.map(function (_, i) { return '<td style="text-align:' + info[i].align + '">' + inlineHtml(r[i] || "") + "</td>"; }).join("");
        body.appendChild(tr);
        if (over() && body.children.length > 1) {
          body.removeChild(tr); newPage(); tb = mk(); bd.appendChild(tb); body = tb.querySelector("tbody"); body.appendChild(tr);
        }
      });
    }
    newPage();
    if (titleBlock) {
      place(el("t", esc(model.title)));
      if (model.subtitle) place(el("st", esc(model.subtitle)));
      if (dateLines(model).length) place(el("st", esc(dateLines(model).join("  ·  "))));
      if (model.question) place(el("q", "<b>질의</b>" + esc(model.question)));
    }
    var hn = 0, figN = 0;
    model.sections.forEach(function (s) {
      if (s.heading) {
        hn++; var tx = hn + ". " + s.heading;
        place(el("h1", esc(tx))); heads.push({ text: tx, level: 1, page: pages.length });
      }
      var si = model.sections.indexOf(s);
      if (STYLE.elements.summary_box && si === 0 && /요약|결론|summary/i.test(s.heading || "") && s.blocks.length &&
          !s.blocks.some(function (b) { return b.type === "table" || b.type === "figure" || b.type === "h3"; })) {
        var html = s.blocks.map(function (b) {
          if (b.type === "bullets") return b.items.map(function (it) { return '<div class="li" style="margin-left:' + ((it.level || 0) * 16) + 'px"><span class="s">' + (it.ordered ? it.n + "." : (it.level ? "▪" : "-")) + "</span>" + inlineHtml(it.text) + "</div>"; }).join("");
          return '<div class="p">' + inlineHtml(b.text || "") + "</div>";
        }).join("");
        place(el("box", html));
        return;
      }
      s.blocks.forEach(function (b) {
        if (b.type === "h3") { place(el("h2", esc(h3Text(b)))); heads.push({ text: h3Text(b), level: 2, page: pages.length }); }
        else if (b.type === "p" && b.role === "lead") place(el("box", "<b>" + inlineHtml(b.text) + "</b>"));
        else if (b.type === "p" && b.role === "caption") { if (STYLE.elements.caption) place(el("cap", inlineHtml(plain(b.text)))); }
        else if (b.type === "p" && b.role === "src") { if (STYLE.elements.source_line) place(el("srcl", inlineHtml(b.text))); }
        else if (b.type === "figure") {
          figN = b.no != null ? b.no : figN + 1; // b.no: 앞 그림을 표로 대신 넣었을 때도 원고 순서 번호(build.js)
          // 그림 제목·그림·자료 줄을 한 덩어리로 놓아 쪽이 갈려도 떨어지지 않게 한다
          place(el("figblk", '<div class="cap">' + esc("[그림 " + figN + "] " + (b.title || "")) + "</div>" +
            (b.img && b.img.dataUrl ? (function () {
              // 세로로 긴 그림(도식 등)은 본문 높이의 55%를 넘지 않게 줄인다(Word·서버 PDF와 같은 기준)
              var fw = PW - 2 * PX, fh = fw * b.img.h / b.img.w, mh = (PH - PT - PB) * 0.55;
              if (fh > mh) { fw = fw * mh / fh; fh = mh; }
              return '<div class="fig"><img src="' + b.img.dataUrl + '" style="width:' + Math.round(fw) + 'px;height:' + Math.round(fh) + 'px"></div>';
            })() : "") +
            (b.source && STYLE.elements.source_line ? '<div class="srcl">' + esc("자료: " + b.source) + "</div>" : "")));
        }
        else if (b.type === "p") String(b.text).split(/\n+/).forEach(function (line) { if (line.trim()) place(el("p", inlineHtml(line))); });
        else if (b.type === "note") place(el("note", inlineHtml(b.text)));
        else if (b.type === "bullets") b.items.forEach(function (it) {
          var e = el("li", '<span class="s">' + (it.ordered ? it.n + "." : (it.level ? "▪" : "-")) + "</span>" + inlineHtml(it.text));
          e.style.marginLeft = ((it.level || 0) * 16) + "px";
          if (it.ordered) e.style.paddingLeft = "22px";
          place(e);
        });
        else if (b.type === "table") placeTable(b);
      });
    });
    if (model.source.length) place(el("src", "<b>출처</b><br>" + model.source.map(inlineHtml).join("<br>")));
    return { pages: pages, heads: heads };
  }
  function footer(doc, pg, text) { var ft = doc.createElement("div"); ft.className = "ft"; ft.textContent = text; pg.appendChild(ft); }
  function coverPage(H, doc, model) {
    var pg = doc.createElement("div"); pg.className = "pg cv";
    pg.innerHTML = '<div class="ct">' + esc(model.title) + "</div>" +
      (model.subtitle ? '<div class="cs">' + esc(model.subtitle) + "</div>" : "") +
      (model.question ? '<div class="cq">질의: ' + esc(model.question) + "</div>" : "") +
      dateLines(model).map(function (t) { return '<div class="cs">' + esc(t) + "</div>"; }).join("") +
      (confOf(model) ? '<div class="cs" style="color:#C00000;font-weight:700">' + esc(confOf(model)) + "</div>" : "") +
      (deptOf(model) ? '<div class="cd">' + esc(deptOf(model)) + "</div>" : "");
    H.host.appendChild(pg);
    return pg;
  }
  function tocPages(H, doc, model, heads) {
    var pages = [], bd = null;
    function newPage() {
      var pg = doc.createElement("div"); pg.className = "pg";
      var htx = [model.header || "", confOf(model)].filter(Boolean).join("  |  ");
      if (htx) { var hd = doc.createElement("div"); hd.className = "hd"; hd.textContent = htx; pg.appendChild(hd); }
      bd = doc.createElement("div"); bd.className = "bd"; pg.appendChild(bd);
      H.host.appendChild(pg); pages.push(pg);
    }
    newPage();
    var tt = doc.createElement("div"); tt.className = "tt"; tt.textContent = "목 차"; bd.appendChild(tt);
    heads.forEach(function (h) {
      var e = doc.createElement("div"); e.className = "te" + (h.level === 2 ? " l2" : "");
      e.innerHTML = "<span>" + esc(h.text) + '</span><span class="ld"></span><span class="pn">' + h.page + "</span>";
      bd.appendChild(e);
      if (bd.scrollHeight > bd.clientHeight + 1 && bd.children.length > 1) { bd.removeChild(e); newPage(); bd.appendChild(e); }
    });
    return pages;
  }
  // Word 표지·목차 판단용: 본문 쪽수와 제목별 본문 쪽번호를 추정
  function estimate(model, doc) {
    var H = makeHost(doc);
    try {
      var full = layout(H, doc, model, true);
      var cover = full.pages.length >= COVER_MIN_PAGES;
      var heads = [];
      if (cover) {
        H.host.querySelectorAll(".pg").forEach(function (p) { p.remove(); });
        heads = layout(H, doc, model, false).heads;
      }
      return { pages: full.pages.length, cover: cover, headPages: heads.map(function (h) { return h.page; }) };
    } finally { H.host.remove(); }
  }
  async function buildPdf(model, h2c, JsPDF, doc) {
    var H = makeHost(doc);
    try {
      var main = layout(H, doc, model, true), ordered;
      if (main.pages.length < COVER_MIN_PAGES) {
        main.pages.forEach(function (pg, i) { footer(doc, pg, "- " + (i + 1) + "/" + main.pages.length + " -"); });
        ordered = main.pages;
      } else {
        main.pages.forEach(function (p) { p.remove(); });
        var body = layout(H, doc, model, false);
        var cv = coverPage(H, doc, model);
        var toc = tocPages(H, doc, model, body.heads);
        toc.forEach(function (pg, i) { footer(doc, pg, "- " + roman(i + 1) + " -"); });
        body.pages.forEach(function (pg, i) { footer(doc, pg, "- " + (i + 1) + "/" + body.pages.length + " -"); });
        ordered = [cv].concat(toc, body.pages);
      }
      try { if (doc.fonts && doc.fonts.ready) await doc.fonts.ready; } catch (e) {}
      var pdf = new JsPDF({ unit: "mm", format: "a4", orientation: "portrait" });
      for (var i = 0; i < ordered.length; i++) {
        var canvas = await h2c(ordered[i], { scale: 2, backgroundColor: "#ffffff", logging: false, useCORS: true,
          onclone: function (cd) { var h = cd.getElementById(H.id); if (h) h.style.opacity = "1"; } });
        if (i > 0) pdf.addPage();
        pdf.addImage(canvas.toDataURL("image/jpeg", 0.92), "JPEG", 0, 0, 210, 297);
      }
      pdf.setProperties({ title: model.title });
      return pdf.output("blob");
    } finally {
      H.host.remove();
    }
  }

  // 마크다운 파일(.md)용 원고: 그림 블록(```chart)은 자료 표로, 도식(```diagram)은 관계 글로 바꾼다.
  // 마크다운 뷰어는 그림 블록을 그리지 못하므로 JSON이 그대로 보이는 문제를 막는다(2026-11-04 사용자 결정 — 그림은 넣지 않고 자료 표만).
  // 그 밖의 원고(표·목록·주석으로 감춘 가치평가 모델 블록 등)는 고치지 않는다. 번호는 한글 파일과 같게 원고의 그림 순서대로 붙인다.
  function mdCell(s) { return String(s == null ? "" : s).replace(/\|/g, "\\|").replace(/\r?\n/g, " "); }
  function toMarkdown(md) {
    var lines = String(md == null ? "" : md).replace(/\r\n/g, "\n").split("\n"), out = [], figN = 0, i = 0, fence = null;
    while (i < lines.length) {
      var ln = lines[i], m = !fence && ln.match(/^(\s*)(`{3,}|~{3,})\s*(chart|diagram)\s*$/i);
      if (!m) {
        // 다른 코드 블록 안의 ```chart 글자는 그림 블록이 아니다
        var f = ln.match(/^\s*(`{3,}|~{3,})(.*)$/);
        // 코드 블록 밖의 에이전트 링크([이름](agent:id))와 주소가 빈 링크([이름]())는 이름만 남긴다 —
        // 화면 안에서만 쓰는 링크라 파일에서는 눌러도 갈 곳이 없다(Word·PDF의 parseInline과 같은 처리, 2026-11-04)
        if (!f && !fence) ln = ln.replace(/\[([^\]\n]+)\]\((?:agent:[^)\s]*|\s*)\)/g, "$1");
        if (f && !fence) fence = f[1];
        else if (f && fence && f[1].charAt(0) === fence.charAt(0) && f[1].length >= fence.length && !f[2].trim()) fence = null;
        out.push(ln); i++; continue;
      }
      var close = m[2], kind = m[3].toLowerCase(), body = [], j = i + 1;
      while (j < lines.length && !(new RegExp("^\\s*" + close.charAt(0) + "{" + close.length + ",}\\s*$")).test(lines[j])) { body.push(lines[j]); j++; }
      if (j >= lines.length) { out.push(ln); i++; continue; }  // 닫히지 않은 블록은 그대로 둔다
      i = j + 1;
      var spec = null;
      try { spec = JSON.parse(body.join("\n")); } catch (e) { spec = null; }
      if (!spec || typeof spec !== "object") { out.push(ln); body.forEach(function (x) { out.push(x); }); out.push(lines[j]); continue; }
      figN++;
      var title = String(spec.title || ""), src = String(spec.source || "").replace(/^\s*자료\s*[:：]\s*/, "");
      out.push("**[그림 " + figN + "] " + mdCell(title) + "**", "");
      var done = false;
      if (kind === "chart") {
        var ft = figureTable(spec);
        if (ft) {
          out.push("| " + ft.headers.map(mdCell).join(" | ") + " |", "|" + ft.headers.map(function (_, k) { return k ? "---:|" : "---|"; }).join(""));
          ft.rows.forEach(function (r) { out.push("| " + r.map(mdCell).join(" | ") + " |"); });
          done = true;
        }
      } else if (typeof Diagram !== "undefined" && Diagram && Diagram.describe) {
        var d = []; try { d = Diagram.describe(spec) || []; } catch (e) { d = []; }
        if (d.length) { d.forEach(function (x) { out.push("- " + x); }); done = true; }
      }
      out.push("");
      out.push((src ? "자료: " + src + " · " : "") + (done ? "그림은 Word·PDF·PowerPoint 파일에 들어 있습니다." : "이 그림은 표로 옮길 수 없어 Word·PDF·PowerPoint 파일에서 보세요."));
    }
    return out.join("\n").replace(/\n{3,}/g, "\n\n").trim() + "\n";
  }

  return { parseInline: parseInline, plain: plain, mdToModel: mdToModel, colInfo: colInfo, headList: headList, toMarkdown: toMarkdown,
    buildDocx: buildDocx, wrapTocField: wrapTocField, finalizeDocx: finalizeDocx,
    buildPptx: buildPptx, estimate: estimate, buildPdf: buildPdf, setLabels: setLabels, markModel: markModel, h3Text: h3Text, confOf: confOf, dateLines: dateLines, titleParts: titleParts, creator: function (model) { return model && model.noAuthor ? "" : CREATOR; },
    setStyle: setStyle, getStyle: getStyle, figureTable: figureTable,
    coverMin: function () { return COVER_MIN_PAGES; }, dept: function (model) { return deptOf(model); } };
})();
/* ===== 문서 변환 확장: 문서 모델 → Excel(xlsx) / 한글(hwpx) ===== */
(function (DX) {
  "use strict";
  var NUM_CELL = /^[\s(+\-−△▲▼]*\d[\d,]*(\.\d+)?\s*(%p|%|원|억원|조원|백만원|천원|만원|달러|명|건|개|곳|일|개월|년|배|℃|mm|cm|회|세대|주|점|호|위)?\)?\s*$/;
  function numParse(s) {
    var t = String(s == null ? "" : s).trim();
    if (!t || !NUM_CELL.test(t)) return null;
    var neg = /^[\s(]*[\-−△▼]/.test(t) || /^\(.*\)$/.test(t);
    var m = t.replace(/,/g, "").match(/\d+(\.\d+)?/);
    if (!m) return null;
    var u = (t.match(/(%p|%|원|억원|조원|백만원|천원|만원|달러|명|건|개|곳|일|개월|년|배|℃|mm|cm|회|세대|주|점|호|위)\)?\s*$/) || [])[1] || "";
    var v = parseFloat(m[0]);
    return { v: neg ? -v : v, unit: u, dec: (m[1] || "").length - (m[1] ? 1 : 0) };
  }
  function sheetName(raw, used) {
    var s = String(raw || "표").replace(/[\[\]:*?\/\\]/g, " ").replace(/\s+/g, " ").trim().slice(0, 28) || "표";
    var base = s, n = 2;
    while (used[s]) { s = base.slice(0, 26) + " " + n++; }
    used[s] = 1;
    return s;
  }
  function wch(s) {
    var w = 0; String(s == null ? "" : s).split("").forEach(function (c) { w += c.charCodeAt(0) > 0x2e80 ? 2 : 1; });
    return w;
  }
  // 답변 속 마크다운 표를 시트로. 숫자 열은 숫자 형식(단위가 하나로 같으면 머리글에 단위를 붙인다)
  function buildXlsx(model, XLSX) {
    var wb = XLSX.utils.book_new(), used = {};
    var tables = [], figNo = 0;
    model.sections.forEach(function (s) {
      var label = s.heading;
      s.blocks.forEach(function (b) {
        if (b.type === "h3") label = b.text;
        if (b.type === "table") tables.push({ name: label || s.heading || model.title, t: b });
        if (b.type === "figure") { figNo++; var ft = DX.figureTable(b.spec); if (ft) tables.push({ name: "그림" + figNo + " " + (b.title || label || "자료"), t: ft }); }
      });
    });
    var info = [["제목", model.title], ["작성", model.subtitle || ""]];
    if (model.question) info.push(["질의", model.question]);
    model.source.forEach(function (x) { info.push(["출처", x]); });
    if (tables.length) info.push(["시트 구성", tables.length + "개 표: " + tables.map(function (x, i) { return (i + 1) + ") " + (x.name || "표"); }).join(" / ")]);
    if (!tables.length) {
      // 표가 없으면 본문을 줄 단위로 한 시트에 담는다
      var rows = [["구분", "내용"]];
      model.sections.forEach(function (s) {
        s.blocks.forEach(function (b) {
          if (b.type === "p" || b.type === "note") rows.push([s.heading || "", DX.plain(b.text)]);
          else if (b.type === "h3") rows.push([s.heading || "", "■ " + b.text]);
          else if (b.type === "bullets") b.items.forEach(function (it) { rows.push([s.heading || "", (it.level ? "  - " : "• ") + DX.plain(it.text)]); });
        });
      });
      var ws0 = XLSX.utils.aoa_to_sheet(rows);
      ws0["!cols"] = [{ wch: 24 }, { wch: 100 }];
      XLSX.utils.book_append_sheet(wb, ws0, sheetName("내용", used));
    }
    tables.forEach(function (x) {
      var t = x.t, heads = t.headers.slice();
      var colNum = heads.map(function (h, i) {
        var cells = t.rows.map(function (r) { return String(r[i] == null ? "" : r[i]).trim(); }).filter(Boolean);
        if (!cells.length) return null;
        var ps = cells.map(numParse);
        if (ps.some(function (p) { return !p; })) return null;
        var units = {}; ps.forEach(function (p) { units[p.unit] = 1; });
        var uk = Object.keys(units);
        if (uk.length > 1) return null;
        var dec = ps.reduce(function (m, p) { return Math.max(m, p.dec); }, 0);
        return { unit: uk[0], dec: Math.min(dec, 4) };
      });
      heads = heads.map(function (h, i) { var c = colNum[i]; return c && c.unit && h.indexOf(c.unit) < 0 ? h + "(" + c.unit + ")" : h; });
      var aoa = [heads].concat(t.rows.map(function (r) {
        return heads.map(function (_, i) {
          var v = r[i] == null ? "" : r[i];
          if (colNum[i]) { var p = numParse(v); return p ? p.v : v; }
          return v;
        });
      }));
      var ws = XLSX.utils.aoa_to_sheet(aoa);
      colNum.forEach(function (c, i) {
        if (!c) return;
        var fmt = c.dec ? "#,##0." + new Array(c.dec + 1).join("0") : "#,##0";
        for (var r = 1; r < aoa.length; r++) {
          var ref = XLSX.utils.encode_cell({ r: r, c: i });
          if (ws[ref] && ws[ref].t === "n") ws[ref].z = fmt;
        }
      });
      ws["!cols"] = heads.map(function (h, i) {
        var m = wch(h);
        aoa.forEach(function (row) { m = Math.max(m, wch(row[i])); });
        return { wch: Math.min(Math.max(m + 2, 6), 60) };
      });
      ws["!autofilter"] = { ref: XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: aoa.length - 1, c: heads.length - 1 } }) };
      XLSX.utils.book_append_sheet(wb, ws, sheetName(x.name, used));
    });
    var wsi = XLSX.utils.aoa_to_sheet(info);
    wsi["!cols"] = [{ wch: 12 }, { wch: 100 }];
    XLSX.utils.book_append_sheet(wb, wsi, sheetName("정보", used));
    var out = XLSX.write(wb, { bookType: "xlsx", type: "array", compression: true });
    return new Blob([out], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  }

  /* ---------- 한글(HWPX) ---------- */
  // 글자 모양 번호(머리 파일 기준): 0 본문, 7 본문 굵게, 9 절 제목(남색), 10 소제목(파랑), 11 작은 회색, 12 문서 제목, 13 표 머리(흰 글자·파랑 바탕), 3 표 본문, 14 표 본문 굵게
  // 문단 모양 번호: 20 가운데, 21·22 목록 들여쓰기, 23 절 제목, 24 표 왼쪽, 25 표 오른쪽, 26 본문, 27 제목, 28 소제목
  var CP = { body: 0, bold: 7, h2: 9, h3: 10, small: 11, title: 12, th: 13, td: 3, tdb: 14 };
  var TEXT_W = 42520;
  function xesc(s) {
    return String(s == null ? "" : s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;")
      .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "");
  }
  // 머리 파일의 글자 모양(크기·색)과 표 머리 채움색을 서식 설정에 맞춘다
  function styleHeader(xml) {
    var st = DX.getStyle ? DX.getStyle() : null;
    if (!st) return xml;
    var C = st.colors, Z = st.hwpx.size, fix = function (c) { return c === "auto" ? "000000" : c; };
    var MAP = { 0: [Z.body], 7: [Z.body], 9: [Z.h1, C.h1], 10: [Z.h2, C.h2], 11: [Z.small, C.sub], 12: [Z.title, C.title], 13: [Z.th, C.th_fg], 3: [Z.td], 14: [Z.td] };
    xml = xml.replace(/<hh:charPr\b[^>]*>/g, function (tag) {
      var m = tag.match(/ id="(\d+)"/); if (!m || !MAP[m[1]]) return tag;
      var v = MAP[m[1]];
      if (v[0]) tag = tag.replace(/ height="\d+"/, ' height="' + Math.round(v[0]) + '"');
      if (v[1]) tag = tag.replace(/ textColor="#[0-9A-Fa-f]{6}"/, ' textColor="#' + fix(v[1]).toUpperCase() + '"');
      return tag;
    });
    return xml.replace(/(<hh:borderFill id="4"[\s\S]*?faceColor=")#[0-9A-Fa-f]{6}/, "$1#" + fix(C.th_bg).toUpperCase());
  }
  // 글머리표 문단의 내어쓰기 — Word 규칙(ref-word-doc-style)의 "기호 뒤 본문 시작 위치에 둘째 줄을 맞춘다"를 한글에 옮김.
  // 한글은 탭 대신 "기호 + 공백" 문자 폭만큼 내어 쓴다(맑은 고딕 10pt 기준 폭, HWPUNIT). 문단 모양 21 = 1단계, 22 = 2단계, 29 = 번호 목록
  var HANG = { l0: 912, l1: 1472, ord: 1272 }, STEP = 1700; // 2단계 들여쓰기 = Word 340twip
  function setIndent(xml, id, left, intent) {
    return xml.replace(new RegExp('(<hh:paraPr id="' + id + '"[\\s\\S]*?</hh:paraPr>)'), function (blk) {
      return blk.replace(/<hc:intent value="-?\d+"/g, '<hc:intent value="' + intent + '"').replace(/<hc:left value="-?\d+"/g, '<hc:left value="' + left + '"');
    });
  }
  function bulletHeader(xml) {
    var st = DX.getStyle ? DX.getStyle() : null, k = st && st.hwpx && st.hwpx.size ? st.hwpx.size.body / 1000 : 1;
    var h0 = Math.round(HANG.l0 * k), h1 = Math.round(HANG.l1 * k), ho = Math.round(HANG.ord * k);
    xml = setIndent(xml, 21, 0, -h0);
    xml = setIndent(xml, 22, STEP, -h1);
    // 번호 목록용 문단 모양 29(21을 복제)
    var m = xml.match(/<hh:paraPr id="21"[\s\S]*?<\/hh:paraPr>/);
    if (m && xml.indexOf('<hh:paraPr id="29"') < 0) {
      var ord = setIndent(m[0].replace('id="21"', 'id="29"'), 29, 0, -ho);
      xml = xml.replace("</hh:paraProperties>", ord + "</hh:paraProperties>")
        .replace(/<hh:paraProperties itemCnt="(\d+)"/, function (_, n) { return '<hh:paraProperties itemCnt="' + (Number(n) + 1) + '"'; });
    }
    return xml;
  }
  // 본문 쪽수 추정(한글 A4, 본문 높이 약 65,760 HWPUNIT·폭 42,520) — 표지·목차를 붙일지 정하는 데만 쓴다.
  // 페이지가 실측한 쪽수(meta.estimate.pages)가 오면 그 값을 쓴다.
  function estimateHwpx(model, figs) {
    var st = DX.getStyle ? DX.getStyle() : null, Z = st && st.hwpx ? st.hwpx.size : { body: 1000, td: 900, h1: 1300, h2: 1100, title: 2000 };
    var BODY_H = 65762, W = TEXT_W;
    function wdt(t, size) { var w = 0; String(t || "").split("").forEach(function (c) { w += (c.charCodeAt(0) > 0x2e80 ? 1 : c === " " ? 0.5 : 0.55) * size; }); return w; }
    function lines(t, size, width) { return Math.max(1, Math.ceil(wdt(t, size) / (width || W))); }
    var h = 0, fi = 0;
    var LH = function (size) { return size * 1.6; };
    h += LH(Z.title) + 600 + (model.subtitle ? LH(Z.small || 900) : 0) + (model.question ? lines(model.question, 900) * LH(900) : 0);
    model.sections.forEach(function (sec) {
      if (sec.heading) h += LH(Z.h1) + 1300;
      sec.blocks.forEach(function (b) {
        if (b.type === "h3") h += LH(Z.h2) + 600;
        else if (b.type === "p" || b.type === "note") String(b.text).split(/\n+/).forEach(function (l) { if (l.trim()) h += lines(DX.plain(l), Z.body) * LH(Z.body) + 300; });
        else if (b.type === "bullets") b.items.forEach(function (it) { h += lines(DX.plain(it.text), Z.body, W - 2000) * LH(Z.body) + 100; });
        else if (b.type === "table") {
          var n = b.headers.length, cw = W / Math.max(1, n) - 1020;
          [b.headers].concat(b.rows).forEach(function (row) { var mx = 1; row.forEach(function (c) { mx = Math.max(mx, lines(DX.plain(String(c == null ? "" : c)), Z.td, cw)); }); h += mx * LH(Z.td) + 282; });
          h += LH(Z.body);
        } else if (b.type === "figure") {
          var f = figs && figs[fi++];
          h += LH(Z.body) * 2 + (f && f.data ? Math.round(W * 0.98 * (Number(f.h) || 9) / (Number(f.w) || 16)) : 8000);
        }
      });
    });
    h += model.source.length * LH(900);
    return Math.max(1, Math.ceil(h / BODY_H));
  }
  function buildHwpx(model, JSZip, tpl, meta) {
    meta = meta || {};
    var pid = 1, out = [];
    // o.pageBreak: 새 쪽에서 시작, o.ctrl: 문단 끝에 넣을 조판 부호(쪽 번호 감추기·새 번호 등)
    function para(ppr, runs, o) {
      o = o || {};
      var r = runs.map(function (x) { return '<hp:run charPrIDRef="' + x.cp + '"><hp:t>' + xesc(x.text) + '</hp:t></hp:run>'; }).join("");
      if (o.ctrl) r += '<hp:run charPrIDRef="0"><hp:ctrl>' + o.ctrl + '</hp:ctrl></hp:run>';
      if (!r) r = '<hp:run charPrIDRef="0"/>';
      return '<hp:p id="' + (pid++) + '" paraPrIDRef="' + ppr + '" styleIDRef="0" pageBreak="' + (o.pageBreak ? 1 : 0) + '" columnBreak="0" merged="0">' + r + '</hp:p>';
    }
    function inline(text, cpN, cpB) {
      return DX.parseInline(text).map(function (r) { return { cp: r.bold ? cpB : cpN, text: r.text }; });
    }
    function table(b) {
      var info = DX.colInfo(b.headers, b.rows);
      var n = b.headers.length;
      var ws = (function () {
        var minEach = 2400;
        if (n * minEach >= TEXT_W) return b.headers.map(function () { return Math.floor(TEXT_W / n); });
        var free = TEXT_W - n * minEach, w = info.map(function (x) { return minEach + Math.floor(free * x.ratio); });
        var diff = TEXT_W - w.reduce(function (a, c) { return a + c; }, 0), big = 0;
        w.forEach(function (v, i) { if (v > w[big]) big = i; });
        w[big] += diff;
        return w;
      })();
      var rows = [b.headers].concat(b.rows);
      var s = '<hp:p id="' + (pid++) + '" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="0">' +
        '<hp:tbl id="' + (1000000 + pid) + '" zOrder="0" numberingType="TABLE" textWrap="TOP_AND_BOTTOM" textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" pageBreak="CELL" repeatHeader="1" rowCnt="' + rows.length + '" colCnt="' + n + '" cellSpacing="0" borderFillIDRef="3" noAdjust="0">' +
        '<hp:sz width="' + TEXT_W + '" widthRelTo="ABSOLUTE" height="' + (282 * rows.length) + '" heightRelTo="ABSOLUTE" protect="0"/>' +
        '<hp:pos treatAsChar="1" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="COLUMN" vertAlign="TOP" horzAlign="LEFT" vertOffset="0" horzOffset="0"/>' +
        '<hp:outMargin left="0" right="0" top="0" bottom="0"/><hp:inMargin left="510" right="510" top="141" bottom="141"/>';
      rows.forEach(function (row, ri) {
        s += "<hp:tr>";
        for (var ci = 0; ci < n; ci++) {
          var head = ri === 0;
          var al = head ? 20 : (info[ci].align === "right" ? 25 : info[ci].align === "center" ? 20 : 24);
          var txt = String(row[ci] == null ? "" : row[ci]);
          var runs = head ? [{ cp: CP.th, text: DX.plain(txt) }] : inline(txt, CP.td, CP.tdb);
          s += '<hp:tc name="" header="' + (head ? 1 : 0) + '" hasMargin="0" protect="0" editable="0" dirty="1" borderFillIDRef="' + (head ? 4 : 3) + '">' +
            '<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">' +
            para(al, runs) + '</hp:subList><hp:cellAddr colAddr="' + ci + '" rowAddr="' + ri + '"/><hp:cellSpan colSpan="1" rowSpan="1"/>' +
            '<hp:cellSz width="' + ws[ci] + '" height="282"/><hp:cellMargin left="510" right="510" top="141" bottom="141"/></hp:tc>';
        }
        s += "</hp:tr>";
      });
      s += "</hp:tbl></hp:run></hp:p>";
      return s;
    }
    // 그림(BinData) — python-hwpx가 만드는 한글 그림 개체 구조를 따름(글자처럼 취급, 본문 폭에 맞춤)
    var bins = [];
    function picPara(fig) {
      var n = bins.length + 1, id = "BIN" + ("000" + n).slice(-4);
      bins.push({ id: id, data: fig.data });
      var W = Math.round(TEXT_W * 0.98), H = Math.round(W * (Number(fig.h) || 9) / (Number(fig.w) || 16));
      var pic = '<hp:pic textWrap="TOP_AND_BOTTOM" textFlow="BOTH_SIDES" reverse="0" id="' + (500000000 + n) + '" zOrder="' + n + '" numberingType="PICTURE" lock="0" dropcapstyle="None" href="" groupLevel="0" instid="' + (500000000 + n) + '">' +
        '<hp:offset x="0" y="0"/><hp:orgSz width="' + W + '" height="' + H + '"/><hp:curSz width="' + W + '" height="' + H + '"/><hp:flip horizontal="0" vertical="0"/>' +
        '<hp:rotationInfo angle="0" centerX="' + Math.round(W / 2) + '" centerY="' + Math.round(H / 2) + '" rotateimage="1"/>' +
        '<hp:renderingInfo><hc:transMatrix e1="1" e2="0" e3="0" e4="0" e5="1" e6="0"/><hc:scaMatrix e1="1" e2="0" e3="0" e4="0" e5="1" e6="0"/><hc:rotMatrix e1="1" e2="0" e3="0" e4="0" e5="1" e6="0"/></hp:renderingInfo>' +
        '<hp:imgRect><hc:pt0 x="0" y="0"/><hc:pt1 x="' + W + '" y="0"/><hc:pt2 x="' + W + '" y="' + H + '"/><hc:pt3 x="0" y="' + H + '"/></hp:imgRect>' +
        '<hp:imgClip left="0" right="' + W + '" top="0" bottom="' + H + '"/><hp:inMargin left="0" right="0" top="0" bottom="0"/><hp:imgDim dimwidth="' + W + '" dimheight="' + H + '"/>' +
        '<hc:img binaryItemIDRef="' + id + '" bright="0" contrast="0" effect="REAL_PIC" alpha="0"/><hp:effects/>' +
        '<hp:sz width="' + W + '" height="' + H + '" widthRelTo="ABSOLUTE" heightRelTo="ABSOLUTE" protect="0"/>' +
        '<hp:pos treatAsChar="1" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="COLUMN" vertAlign="TOP" horzAlign="CENTER" vertOffset="0" horzOffset="0"/>' +
        '<hp:outMargin left="0" right="0" top="0" bottom="0"/><hp:shapeComment/></hp:pic>';
      return '<hp:p id="' + (pid++) + '" paraPrIDRef="20" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="0">' + pic + '</hp:run></hp:p>';
    }
    // 표지·목차: 본문이 10쪽 이상(경계값 9쪽부터)이면 붙인다 — ref-word-doc-style의 Word 규칙을 한글에 적용
    var est = meta.estimate && isFinite(Number(meta.estimate.pages)) ? Number(meta.estimate.pages) : estimateHwpx(model, meta.figures);
    var cover = meta.cover === true || (meta.cover !== false && est >= DX.coverMin());
    var HIDE = '<hp:pageHiding hideHeader="1" hideFooter="1" hideMasterPage="0" hideBorder="0" hideFill="0" hidePageNum="1"/>';
    if (cover) {
      var conf = DX.confOf ? DX.confOf(model) : "";
      out.push(para(20, [], { ctrl: HIDE }));
      for (var e = 0; e < 9; e++) out.push(para(20, []));
      var TPh = DX.titleParts ? DX.titleParts(model.title) : [model.title, ""];
      out.push(para(20, [{ cp: CP.title, text: TPh[0] }]));
      if (TPh[1]) out.push(para(20, [{ cp: CP.h2, text: TPh[1] }]));
      if (model.subtitle) out.push(para(20, [{ cp: CP.small, text: model.subtitle }]));
      if (model.question) out.push(para(20, [{ cp: CP.small, text: "질의: " + model.question }]));
      if (conf) { out.push(para(20, [])); out.push(para(20, [{ cp: CP.bold, text: conf }])); }
      for (var e2 = 0; e2 < 12; e2++) out.push(para(20, []));
      var dls = DX.dateLines ? DX.dateLines(Object.assign({ date: meta.date || "" }, model, { date: model.date || meta.date || "" })) : (meta.date ? [meta.date] : []);
      dls.forEach(function (t) { out.push(para(20, [{ cp: CP.body, text: t }])); });
      if (!model.noAuthor) out.push(para(20, [{ cp: CP.h3, text: meta.dept || DX.dept() }]));
      // 목차 — 절 제목(1단계)과 소제목(2단계). 항목이 많으면(30개 초과) 1단계만. 쪽번호는 넣지 않는다(한글 쪽 나눔을 미리 알 수 없음)
      var hl = DX.headList(model);
      if (hl.length > 30) hl = hl.filter(function (x) { return x.level === 1; });
      out.push(para(20, [{ cp: CP.title, text: "목 차" }], { pageBreak: true, ctrl: HIDE }));
      out.push(para(0, []));
      hl.forEach(function (x) { out.push(para(x.level === 1 ? 26 : 22, [{ cp: x.level === 1 ? CP.bold : CP.body, text: x.text }])); });
    } else {
      var TPh2 = DX.titleParts ? DX.titleParts(model.title) : [model.title, ""];
      out.push(para(TPh2[1] ? 20 : 27, [{ cp: CP.title, text: TPh2[0] }]));
      if (TPh2[1]) out.push(para(27, [{ cp: CP.h2, text: TPh2[1] }]));
      if (model.subtitle) out.push(para(20, [{ cp: CP.small, text: model.subtitle }]));
      if (model.question) out.push(para(26, [{ cp: CP.small, text: "질의: " + model.question }]));
    }
    var firstBody = cover;
    var hn = 0, figN = 0;
    model.sections.forEach(function (sec) {
      // 표지가 있으면 본문 첫 문단은 새 쪽에서 시작하고 쪽 번호를 1로 다시 매긴다
      if (sec.heading) { out.push(para(23, [{ cp: CP.h2, text: (++hn) + ". " + sec.heading }], firstBody ? { pageBreak: true, ctrl: '<hp:newNum num="1" numType="PAGE"/>' } : (sec.newPage ? { pageBreak: true } : null))); firstBody = false; }
      else if (firstBody) { out.push(para(26, [], { pageBreak: true, ctrl: '<hp:newNum num="1" numType="PAGE"/>' })); firstBody = false; }
      sec.blocks.forEach(function (b) {
        if (b.type === "h3") out.push(para(28, [{ cp: CP.h3, text: DX.h3Text(b) }]));
        else if (b.type === "p" && b.role === "lead") out.push(para(26, [{ cp: CP.bold, text: DX.plain(b.text) }]));
        else if (b.type === "p" && b.label) out.push(para(26, [{ cp: CP.bold, text: "[" + b.label + "]" }]));
        else if (b.type === "p" && b.role === "caption") out.push(para(26, [{ cp: CP.bold, text: DX.plain(b.text) }]));
        else if (b.type === "p" && b.role === "src") out.push(para(26, inline(b.text, CP.small, CP.small)));
        else if (b.type === "p") {
          String(b.text).split(/\n+/).forEach(function (line) { if (line.trim()) out.push(para(26, inline(line, CP.body, CP.bold))); });
        } else if (b.type === "note") {
          String(b.text).split(/\n+/).forEach(function (line) { if (line.trim()) out.push(para(21, inline(line, CP.small, CP.small))); });
        } else if (b.type === "bullets") {
          b.items.forEach(function (it) {
            var mark = it.ordered ? it.n + ". " : (it.level ? "▪ " : "- ");
            out.push(para(it.ordered && !it.level ? 29 : it.level ? 22 : 21, [{ cp: CP.body, text: mark }].concat(inline(it.text, CP.body, CP.bold))));
          });
        } else if (b.type === "table") {
          out.push(table(b));
          out.push(para(0, []));
        } else if (b.type === "figure") {
          figN = b.no != null ? b.no : figN + 1; // b.no: 앞 그림을 표로 대신 넣었을 때도 원고 순서 번호(build.js)
          out.push(para(26, [{ cp: CP.bold, text: "[그림 " + figN + "] " + (b.title || "") }]));
          // 그림 PNG가 있으면(페이지가 그린 그림 또는 파일) 한글 그림 개체로 넣는다
          var fig = meta.figures && meta.figures[figN - 1];
          if (fig && fig.data) {
            out.push(picPara(fig));
            out.push(para(26, [{ cp: CP.small, text: (b.source ? "자료: " + b.source : "") }]));
            return;
          }
          // 그림이 없으면 그림의 자료를 표로 넣는다
          var ft = b.spec ? DX.figureTable(b.spec) : null;
          if (ft) { out.push(table(ft)); out.push(para(0, [])); }
          else if (b.kind === "diagram" && typeof Diagram !== "undefined") Diagram.describe(b.spec).forEach(function (line) { out.push(para(21, [{ cp: CP.body, text: "- " + line }])); });
          out.push(para(26, [{ cp: CP.small, text: (b.source ? "자료: " + b.source + " · " : "") + "그림은 Word·PDF·PowerPoint 파일에 들어 있습니다." }]));
        }
      });
    });
    if (model.source.length) {
      out.push(para(26, []));
      model.source.forEach(function (x) { out.push(para(26, [{ cp: CP.small, text: "출처: " + x }])); });
    }
    // 바닥글 쪽 번호: 표지·목차가 없으면 "- 현재/전체 -", 있으면 "- 현재 -"(한글에는 구역 쪽수가 없어 전체 쪽수가 표지·목차까지 센다)
    var AN = function (t) { return '<hp:run charPrIDRef="' + CP.td + '"><hp:ctrl><hp:autoNum num="1" numType="' + t + '"><hp:autoNumFormat type="DIGIT" userChar="" prefixChar="" suffixChar="" supscript="0"/></hp:autoNum></hp:ctrl></hp:run>'; };
    var TX = function (t) { return '<hp:run charPrIDRef="' + CP.td + '"><hp:t>' + t + '</hp:t></hp:run>'; };
    var foot = '<hp:ctrl><hp:footer id="' + (900000001) + '" applyPageType="BOTH"><hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="BOTTOM" linkListIDRef="0" linkListNextIDRef="0" textWidth="' + TEXT_W + '" textHeight="4252" hasTextRef="0" hasNumRef="0">' +
      '<hp:p id="' + (pid++) + '" paraPrIDRef="20" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">' + TX("- ") + AN("PAGE") + (cover ? "" : TX("/") + AN("TOTAL_PAGE")) + TX(" -") + '</hp:p></hp:subList></hp:footer></hp:ctrl>';
    var head0 = tpl.secHead.replace(/(<hp:colPr [^>]*\/><\/hp:ctrl>)/, "$1" + foot);
    if (head0 === tpl.secHead) throw new Error("한글 서식 틀에서 단 설정 위치를 찾지 못했습니다");
    var sec = head0 + out.join("") + "</hs:sec>";
    var now = new Date(), iso = now.toISOString().replace(/\.\d+Z$/, "Z");
    var hpf = tpl.hpf.replace("</opf:manifest>", bins.map(function (b) { return '<opf:item id="' + b.id + '" href="BinData/' + b.id + '.png" media-type="image/png" isEmbeded="1"/>'; }).join("") + "</opf:manifest>")
      .replace("{{title}}", xesc(model.title)).replace(/\{\{creator\}\}/g, model.noAuthor ? "" : xesc(meta.creator || "업무 에이전트"))
      .replace(/\{\{iso\}\}/g, iso).replace("{{date}}", xesc(meta.date || iso));
    var prv = [model.title].concat(model.sections.map(function (s) { return s.heading; })).filter(Boolean).join("\r\n").slice(0, 1000);
    var zip = new JSZip(), NF = { createFolders: false };
    zip.file("mimetype", tpl.mimetype, { compression: "STORE", createFolders: false });
    zip.file("version.xml", tpl.version, NF);
    var header = bulletHeader(styleHeader(tpl.header));
    if (bins.length) header = header.replace("</hh:refList>", '<hh:binDataList itemCnt="' + bins.length + '">' + bins.map(function (b, i) { return '<hh:binItem id="' + i + '" Type="Embedding" BinData="' + b.id + '.png" Format="png"/>'; }).join("") + "</hh:binDataList></hh:refList>");
    zip.file("Contents/header.xml", header, NF);
    bins.forEach(function (b) { zip.file("BinData/" + b.id + ".png", b.data, { base64: true, createFolders: false }); });
    zip.file("Contents/section0.xml", sec, NF);
    zip.file("Contents/content.hpf", hpf, NF);
    zip.file("settings.xml", tpl.settings, NF);
    zip.file("META-INF/container.xml", tpl.container, NF);
    zip.file("META-INF/manifest.xml", tpl.manifest, NF);
    zip.file("META-INF/container.rdf", tpl.rdf, NF);
    zip.file("Preview/PrvText.txt", prv, NF);
    return zip.generateAsync({ type: meta.nodebuffer ? "nodebuffer" : "blob", mimeType: "application/hwp+zip", compression: "DEFLATE" });
  }
  DX.buildXlsx = buildXlsx;
  DX.buildHwpx = buildHwpx;
})(DocExport);
module.exports = DocExport;
