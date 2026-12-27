// 도구 인자를 담당 서버의 inputSchema 에 맞춰 고친다.
// 페이지의 모델은 묶음 도구의 args 를 자유 객체로 넘기므로 서버 스키마의 형식·범위를 모르고
// 숫자/문자열을 바꿔 쓰거나(year: 2025) 범위 밖 값(max_section_chars: 200)을 넣는다.
// 그러면 담당 서버가 -32602 입력 검증 오류를 돌려주고, 모델은 같은 호출을 되풀이한다.
// 뜻이 분명한 변환만 한다: 형 변환, 범위 끝으로 맞추기, 숫자 형식(날짜·코드)의 구분자 제거·앞자리 0,
// enum 대소문자, 스키마에 없는 인자(추가 인자를 받지 않는 도구) 빼기.

function typesOf(s) {
  if (!s || typeof s !== "object") return [];
  if (Array.isArray(s.type)) return s.type;
  return s.type ? [s.type] : [];
}

function matchesType(v, t) {
  switch (t) {
    case "string": return typeof v === "string";
    case "integer": return typeof v === "number" && Number.isInteger(v);
    case "number": return typeof v === "number" && Number.isFinite(v);
    case "boolean": return typeof v === "boolean";
    case "array": return Array.isArray(v);
    case "object": return v !== null && typeof v === "object" && !Array.isArray(v);
    case "null": return v === null;
    default: return true;
  }
}

function patternOk(s, v) {
  if (!s.pattern) return true;
  try { return new RegExp(s.pattern).test(v); } catch (e) { return true; }
}

function fixString(s, v) {
  // 원소 하나짜리 목록(["1068104924"])은 그 원소로 푼다. 원소가 여럿이면 뜻을 골라야 하므로 두지 않는다
  if (Array.isArray(v) && v.length === 1 && ["string", "number", "boolean"].includes(typeof v[0])) v = v[0];
  if (typeof v === "number" || typeof v === "boolean") v = String(v);
  if (typeof v !== "string") return v;
  if (Array.isArray(s.enum) && !s.enum.includes(v)) {
    const hit = s.enum.find(e => typeof e === "string" && e.toLowerCase() === v.trim().toLowerCase());
    if (hit !== undefined) return hit;
    // 앞부분이 같은 값이 하나뿐이면 그 값(treasury_stock → treasury_stock_periodic). 4자 미만은 두지 않는다
    const t = v.trim().toLowerCase();
    // 한글 등 비ASCII 값은 두 글자부터(코스닥 → 코스닥시장), 영문은 네 글자부터
    if (t.length >= 4 || (t.length >= 2 && /[^\x00-\x7f]/.test(t))) {
      const pre = s.enum.filter(e => typeof e === "string" && e.toLowerCase().startsWith(t));
      if (pre.length === 1) return pre[0];
      // 반대로 enum 값 하나가 단어 경계(_ - 공백)까지 값의 앞부분과 같으면 그 값
      // (원 자료의 긴 필드명: indications_and_usage → indications, dosage_and_administration → dosage)
      const head = s.enum.filter(e => typeof e === "string" && e.length >= 4 &&
        t.startsWith(e.toLowerCase()) && /[_\-\s]/.test(t.charAt(e.length)));
      if (head.length === 1) return head[0];
    }
    // 같은 낱말을 순서만 바꿔 쓴 값이 하나뿐이면 그 값(STOCK_KOSDAQ → KOSDAQ_STOCK, 2026-12-22 실측). 낱말 두 개 이상만
    const words = x => String(x).toLowerCase().split(/[_\-\s]+/).filter(Boolean).sort().join(" ");
    if (/[_\-\s]/.test(t.replace(/^[_\-\s]+|[_\-\s]+$/g, ""))) {
      const re = s.enum.filter(e => typeof e === "string" && words(e) === words(t));
      if (re.length === 1) return re[0];
      // 낱말 수와 순서가 같고, 한 낱말 이상은 그대로이며, 나머지는 한쪽이 다른 쪽의 줄임(3자 이상 앞부분)인 값이 하나뿐이면 그 값
      // (executive_holding → exec_holding, 2026-12-23 실측)
      const seq = x => String(x).toLowerCase().split(/[_\-\s]+/).filter(Boolean);
      const tw = seq(t);
      const ab = s.enum.filter(e => {
        if (typeof e !== "string") return false;
        const ew = seq(e);
        if (ew.length !== tw.length) return false;
        let same = 0;
        for (let i = 0; i < ew.length; i++) {
          const a = ew[i], b = tw[i];
          if (a === b) { same++; continue; }
          const [sh, lo] = a.length < b.length ? [a, b] : [b, a];
          if (sh.length < 3 || !lo.startsWith(sh)) return false;
        }
        return same >= 1 && same < ew.length;
      });
      if (ab.length === 1) return ab[0];
    }
  }
  if (!patternOk(s, v)) {
    let w = v.trim().replace(/[\s\-./,]/g, "");
    // ^\d{6}$ 같은 고정 자릿수 숫자 형식이면 앞자리 0 을 채운다(053800 → 53800 으로 온 경우)
    const m = s.pattern && s.pattern.match(/^\^(?:\\d|\[[^\]]*0-9[^\]]*\])\{(\d+)\}\$$/);
    if (m && /^\d+$/.test(w) && w.length < Number(m[1])) w = w.padStart(Number(m[1]), "0");
    if (patternOk(s, w)) return w;
  }
  return v;
}

function fixNumber(s, v, integer) {
  if (typeof v === "string") {
    const t = v.trim().replace(/,/g, "");
    if (t !== "" && Number.isFinite(Number(t))) v = Number(t);
  } else if (typeof v === "boolean") {
    v = v ? 1 : 0;
  }
  if (typeof v !== "number" || !Number.isFinite(v)) return v;
  if (integer && !Number.isInteger(v)) v = Math.round(v);
  if (typeof s.minimum === "number" && v < s.minimum) v = s.minimum;
  if (typeof s.maximum === "number" && v > s.maximum) v = s.maximum;
  if (typeof s.exclusiveMinimum === "number" && v <= s.exclusiveMinimum) v = integer ? s.exclusiveMinimum + 1 : v;
  if (typeof s.exclusiveMaximum === "number" && v >= s.exclusiveMaximum) v = integer ? s.exclusiveMaximum - 1 : v;
  return v;
}

function fixBoolean(v) {
  if (typeof v === "string") {
    const t = v.trim().toLowerCase();
    if (t === "true" || t === "1" || t === "yes") return true;
    if (t === "false" || t === "0" || t === "no") return false;
  }
  if (v === 1) return true;
  if (v === 0) return false;
  return v;
}

function fixArray(s, v) {
  if (!Array.isArray(v)) {
    if (typeof v === "string") {
      const t = v.trim();
      let parsed = null;
      if (t.startsWith("[")) { try { parsed = JSON.parse(t); } catch (e) { parsed = null; } }
      if (Array.isArray(parsed)) v = parsed;
      else if (t.includes(",")) v = t.split(",").map(x => x.trim()).filter(Boolean);
      else v = [v];
    } else if (v !== undefined && v !== null) {
      v = [v];
    } else {
      return v;
    }
  }
  return s.items ? v.map(x => coerceValue(s.items, x)) : v;
}

function coerceValue(s, v) {
  if (!s || typeof s !== "object" || v === undefined) return v;
  const alts = s.anyOf || s.oneOf;
  if (Array.isArray(alts) && alts.length) {
    if (alts.some(a => typesOf(a).length === 0)) return v; // 아무 형이나 받는 갈래가 있다
    const same = alts.find(a => typesOf(a).some(t => matchesType(v, t)));
    if (same) return coerceValue(same, v);
    for (const a of alts) {
      const w = coerceValue(a, v);
      if (typesOf(a).some(t => matchesType(w, t))) return w;
    }
    return v;
  }
  const types = typesOf(s);
  if (!types.length) return v;
  if (v === null && types.includes("null")) return v;
  // 이미 맞는 형이면 그 형의 범위·형식만 맞춘다
  const order = types.find(t => matchesType(v, t)) ? [types.find(t => matchesType(v, t))] : types;
  for (const t of order) {
    let w = v;
    if (t === "string") w = fixString(s, v);
    else if (t === "integer") w = fixNumber(s, v, true);
    else if (t === "number") w = fixNumber(s, v, false);
    else if (t === "boolean") w = fixBoolean(v);
    else if (t === "array") w = fixArray(s, v);
    if (matchesType(w, t)) return w;
  }
  return v;
}

// ---------- 인자 이름 짝짓기 ----------
// 모델이 스키마와 다른 이름으로 인자를 넣는 일이 잦다(date↔ymd, query↔question, type↔infoType 등).
// 스키마에 없는 이름이 왔고, 스키마의 인자 중 아직 비어 있는 것과 짝이 '하나만' 맞으면 이름을 바꾼다.
// 짝 판정 순서: ① 대소문자·_·- 무시하고 같음 ② 단수·복수 ③ 같은 뜻 이름 묶음 ④ 끝부분 일치(type → infoType).
// 후보가 둘 이상이면 비어 있는 필수 인자로 좁히고, 그래도 둘 이상이면 바꾸지 않는다(뜻을 골라야 하므로).
const SYNONYMS = [
  ["date", "ymd", "day", "yyyymmdd", "basedate", "valuationdate", "evaldate"],
  // keyword: 업종 검색(search_by_industry) 등 query 만 받는 도구에 keyword 로 넣는 일(2026-11-18 실측)
  ["query", "q", "question", "search", "searchterm", "term", "keyword"],
  ["standard", "std", "standardno", "stdno"],
  ["paragraphs", "paragraph", "paras", "para", "paragraphnos"],
  ["type", "infotype", "kind"],
  ["item", "reportitem"],
  ["company", "companies", "companyname", "corpname"],
  ["industry", "industrycode", "ksic", "ksiccode"],
  ["limit", "maxresults", "max", "size", "topn", "num", "rows", "numofrows"],
  ["bizno", "brno", "businessno", "bizregno"],
  // 기간 — start·end는 쪽 번호로 쓰는 도구가 있어 넣지 않는다
  ["from", "since", "fromdate", "startdate", "sdate", "begindate", "bgnde", "datefrom"],
  ["to", "until", "todate", "enddate", "edate", "endde", "dateto"]
];
const norm = k => String(k).toLowerCase().replace(/[_\-\s]/g, "");
function singular(n) { return n.endsWith("ies") ? n.slice(0, -3) + "y" : n.endsWith("s") ? n.slice(0, -1) : n; }
function nameMatches(from, to) {
  const a = norm(from), b = norm(to);
  if (!a || !b) return 0;
  if (a === b) return 1;
  if (singular(a) === singular(b)) return 2;
  if (SYNONYMS.some(g => g.includes(a) && g.includes(b))) return 3;
  if (a.length >= 4 && b.endsWith(a)) return 4;
  return 0;
}
// 도구별로 이름 짝짓기 전에 할 보정 — 같은 뜻 묶음만으로는 갈 곳이 둘이라 값 형식으로 골라야 하는 것
// 검색 종류를 category 로 받는 검색 도구에 type 으로 넣는 일(2026-11-18 실측 — search_naver type: "news").
// category 를 다른 뜻(주제 분류 등)으로 쓰는 도구가 있어 같은 뜻 묶음에 넣지 않고 이 도구들에만 둔다
function typeToCategory(a) {
  if (a.category !== undefined || typeof a.type !== "string") return null;
  const o = Object.assign({}, a, { category: a.type }); delete o.type;
  return { args: o, change: "type → category(이름)" };
}
const PRE_RULES = {
  search_naver: typeToCategory,
  search_kakao: typeToCategory,
  // 법령 연혁: 법령명을 query 로 받는다. law_name·lawName 으로 넣는 일(2026-11-18 실측 2건). law_id(숫자)는 법령명이 아니라 옮기지 않는다
  get_law_history(a) {
    if (a.query !== undefined) return null;
    const k = ["law_name", "lawName", "lawNm"].find(x => typeof a[x] === "string" && a[x].trim());
    if (!k) return null;
    const o = Object.assign({}, a, { query: a[k].trim() }); delete o[k];
    return { args: o, change: `${k} → query(이름)` };
  },
  // 회계위키 질의회신 전문: 검색·근거 결과의 id(qna:ifrs/SSI-35577)를 slug 자리에 id 로 넣는 일(2026-12-02 실측 — 필수 인자 누락).
  // 'qna:<domain>/<slug>' 형식이면 slug·domain 으로 나눈다(같은 문서를 가리키는 다른 표기일 뿐이라 뜻이 바뀌지 않음)
  get_qna(a) {
    const o = Object.assign({}, a), ch = [];
    const QID = /^qna:(ifrs|kgaap|audit|icfr|law)\/(.+)$/i;
    if (o.slug === undefined) {
      const k = ["id", "qna_id", "qnaId", "doc_id", "docId"].find(x => typeof o[x] === "string" && QID.test(o[x].trim()));
      if (k) { o.slug = o[k].trim(); delete o[k]; ch.push(`${k} → slug(이름)`); }
    }
    const m = typeof o.slug === "string" ? o.slug.trim().match(QID) : null;
    if (m) {
      o.slug = m[2];
      if (o.domain === undefined) o.domain = m[1].toLowerCase();
      ch.push(`slug: id 표기 → slug ${m[2]}·domain ${m[1].toLowerCase()}`);
    }
    return ch.length ? { args: o, change: ch.join("; ") } : null;
  },
  // 파일 조각 받기: 조각 번호를 index 대신 part·chunk 로 넣는 일(2026-12-12 실측 — part: 0 이 지워져 필수 인자 누락).
  // part 를 다른 뜻(사업의 내용 하위 절)으로 쓰는 도구가 있어 같은 뜻 묶음에 넣지 않고 이 도구에만 둔다
  file_chunk(a) {
    if (a.index !== undefined) return null;
    const k = ["part", "chunk", "chunk_index", "chunkIndex", "part_index", "n", "i", "seq"].find(x => a[x] !== undefined && /^\d+$/.test(String(a[x]).trim()));
    if (!k) return null;
    const o = Object.assign({}, a, { index: Number(String(a[k]).trim()) }); delete o[k];
    return { args: o, change: `${k} → index(이름)` };
  },
  // 정기보고서 항목: 증자·감자(자본금 변동) 항목 이름을 뜻으로 지어 쓰는 일(2026-12-25 실측 capital_change). 낱말이 달라
  // 줄임·순서 규칙으로는 못 맞춘다. 이 도구에서 자본금 변동을 가리키는 항목은 capital_incdec 하나뿐이라 이 도구에만 둔다
  dart_get_periodic_report_item(a) {
    const k = ["reportItem", "item", "report_item"].find(x => typeof a[x] === "string");
    if (!k || !/^capital[_\-\s]?(changes?|increases?|increase[_\-\s](and[_\-\s])?decrease|variation)$/i.test(a[k].trim())) return null;
    return { args: Object.assign({}, a, { [k]: "capital_incdec" }), change: `${k}: ${a[k]} → capital_incdec` };
  },
  // 회사 찾기: query·q·keyword·name 하나로 넣으면 6자리 숫자는 종목코드, 그 밖은 회사명(2026-11-18 실측 — query: "알서포트")
  dart_search_corp_code(a) {
    if (a.corp_name !== undefined || a.stock_code !== undefined) return null;
    const k = ["query", "q", "keyword", "name", "search"].find(x => typeof a[x] === "string" && a[x].trim());
    if (!k) return null;
    const v = a[k].trim(), to = /^\d{6}$/.test(v) ? "stock_code" : "corp_name";
    const o = Object.assign({}, a, { [to]: v }); delete o[k];
    return { args: o, change: `${k} → ${to}(이름)` };
  }
};

function mapNames(schema, args) {
  const props = schema.properties, required = Array.isArray(schema.required) ? schema.required : [];
  const out = Object.assign({}, args), changes = [];
  for (const k of Object.keys(args)) {
    if (props[k]) continue;
    const empty = Object.keys(props).filter(p => out[p] === undefined);
    let best = 0, cands = [];
    for (const p of empty) {
      const m = nameMatches(k, p);
      if (!m) continue;
      if (!best || m < best) { best = m; cands = [p]; } else if (m === best) cands.push(p);
    }
    if (cands.length > 1) cands = cands.filter(p => required.includes(p));
    if (cands.length !== 1) {
      // 이름으로 짝이 안 맞으면 값으로 본다: 비어 있는 '필수' 인자 중 허용 값 목록(enum)에 그 값이 그대로 있는 것이
      // 하나뿐이면 그 인자(mode: "single_all" → infoType, 2026-11-18 실측). 필수 인자로만 좁혀 엉뚱한 선택 인자로 옮기지 않는다
      const v = out[k];
      if (cands.length === 0 && typeof v === "string") {
        const byVal = empty.filter(p => required.includes(p) && Array.isArray(props[p].enum) && props[p].enum.includes(v));
        if (byVal.length === 1) {
          out[byVal[0]] = v; delete out[k];
          changes.push(`${k} → ${byVal[0]}(허용 값)`);
        }
      }
      continue;
    }
    out[cands[0]] = out[k];
    delete out[k];
    changes.push(`${k} → ${cands[0]}(이름)`);
  }
  return { args: out, changes };
}

// 도구별로 서버 내부 조건 때문에 스키마만으로는 알 수 없는 보정. 뜻이 분명한 것만 둔다.
const TOOL_RULES = {
  // (peer_statistics 객체 값 펼치기는 2026-11-10 valuation-mcp 서버로 옮김 — 계정 커넥터와 같은 코드)
  // count 모드는 keywords(목록)만 받는다. keyword 하나를 넣으면 목록으로 옮긴다(extract는 둘 다 받으므로 건드리지 않음)
  dart_get_document_text(a) {
    if (a.mode === "count" && a.keywords === undefined && typeof a.keyword === "string") {
      const o = Object.assign({}, a, { keywords: [a.keyword] }); delete o.keyword;
      return { args: o, change: "keyword → keywords(count 모드)" };
    }
    return null;
  },
  // KOSIS 원 API 인자 이름(startPrdDe·endPrdDe·itmId)을 이 도구 이름(start·end·items)으로. start·end는 쪽 번호로 쓰는
  // 도구가 있어 공통 같은 뜻 묶음에 넣지 않고 이 도구에만 둔다. 분류 코드 목록(objL1~8)은 설명대로 공백으로 잇는다
  kosis_get_data(a) {
    const o = Object.assign({}, a), ch = [];
    for (const [from, to] of [["startPrdDe", "start"], ["endPrdDe", "end"], ["itmId", "items"]]) {
      if (o[from] !== undefined && o[to] === undefined) { o[to] = o[from]; delete o[from]; ch.push(`${from} → ${to}(이름)`); }
    }
    for (let i = 1; i <= 8; i++) {
      const k = "objL" + i, v = o[k];
      if (Array.isArray(v) && v.length > 1 && v.every(x => typeof x === "string" || typeof x === "number")) {
        o[k] = v.map(x => String(x).trim()).join(" "); ch.push(`${k}: 목록 → 공백 구분`);
      }
    }
    return ch.length ? { args: o, change: ch.join("; ") } : null;
  }
};

// 최상위 인자만 본다(배열 원소는 items 스키마로). 바꾼 내역을 함께 돌려준다.
function coerceArgs(schema, args, toolName) {
  if (!schema || typeof schema !== "object" || !schema.properties || !args || typeof args !== "object" || Array.isArray(args)) {
    return { args, changes: [] };
  }
  const pre = toolName && PRE_RULES[toolName] ? PRE_RULES[toolName](args) : null;
  if (pre) args = pre.args;
  const mapped = mapNames(schema, args);
  args = mapped.args;
  const out = {}, changes = (pre ? [pre.change] : []).concat(mapped.changes);
  for (const [k, v] of Object.entries(args)) {
    const p = schema.properties[k];
    if (!p) {
      if (schema.additionalProperties === false) { changes.push(`${k}: 제거(스키마에 없음)`); continue; }
      out[k] = v;
      continue;
    }
    const w = coerceValue(p, v);
    if (JSON.stringify(w) !== JSON.stringify(v)) changes.push(`${k}: ${JSON.stringify(v).slice(0, 40)} → ${JSON.stringify(w).slice(0, 40)}`);
    out[k] = w;
  }
  const rule = toolName && TOOL_RULES[toolName];
  if (rule) {
    const r = rule(out);
    if (r) { changes.push(r.change); return { args: r.args, changes }; }
  }
  return { args: out, changes };
}

// 보정 뒤에도 비어 있는 필수 인자 — 담당 서버에 보내기 전에 이름을 알려 주는 데 쓴다
function missingRequired(schema, args, extra) {
  if (!schema || !Array.isArray(schema.required)) return [];
  return schema.required.filter(p => (args || {})[p] === undefined && !(extra && extra[p] !== undefined));
}

// 호출자에게 알려야 하는 보정만 고른다: 조건이 빠졌거나(모르는 인자) 값의 크기가 달라진 것(범위로 자름).
// 형 변환·이름 바꿈·표기 정리는 뜻이 같아 알리지 않는다. 전에는 서버 기록에만 남아, 지역·기간 조건이 빠진 결과를
// 모델이 조건대로 조회한 것으로 읽을 수 있었다(2026-12-28 점검)
function argNotes(schema, sent, used) {
  if (!schema || !schema.properties || !used || typeof used !== "object") return [];
  const props = schema.properties, notes = [];
  const names = Object.keys(props);
  const unknown = [...new Set(Object.keys(sent || {}).concat(Object.keys(used)))].filter(k => {
    if (props[k]) return false;
    if (k in used) return true;                       // 그대로 넘어갔지만 담당 서버가 모르는 이름
    const v = JSON.stringify(sent[k]);                // 다른 이름으로 옮겨졌으면(값이 새 자리에 있음) 뺀다
    return !Object.keys(used).some(p => (sent || {})[p] === undefined && looseSame(JSON.parse(v), used[p]));
  });
  if (unknown.length && !schema.additionalProperties) {
    notes.push(`이 도구가 받지 않는 인자 ${unknown.map(k => `${k}=${JSON.stringify((sent || {})[k] !== undefined ? sent[k] : used[k]).slice(0, 40)}`).join(", ")}은(는) 적용되지 않았습니다. 그 조건으로 걸러진 결과가 아닙니다. 받는 인자: ${names.join(", ")}`);
  }
  for (const k of names) {
    const a = Number((sent || {})[k]), b = used[k];
    if ((sent || {})[k] === undefined || typeof b !== "number" || !Number.isFinite(a) || (sent || {})[k] === "" || typeof sent[k] === "boolean" || a === b) continue;
    const s = props[k];
    notes.push(`${k}=${sent[k]}은(는) 이 도구의 범위${typeof s.minimum === "number" || typeof s.maximum === "number" ? `(${s.minimum ?? ""}~${s.maximum ?? ""})` : ""}에 맞춰 ${b}(으)로 조회했습니다.`);
  }
  return notes;
}
function looseSame(a, b) {
  const n = x => JSON.stringify(Array.isArray(x) && x.length === 1 ? x[0] : x).replace(/[^0-9a-z가-힣]/gi, "").toLowerCase();
  try { return n(a) !== "" && (n(a) === n(b) || n(b).includes(n(a)) || n(a).includes(n(b)) && n(b) !== ""); } catch (e) { return false; }
}

module.exports = { argNotes, coerceArgs, coerceValue, missingRequired, nameMatches };
