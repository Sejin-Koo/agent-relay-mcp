// 에이전트 지침이 실제 도구와 어긋나는지 보는 공용 함수 — check-catalog.js(PR 검사)와 tool-mentions.js(언급 찾기)가 함께 쓴다.
// 2026-12-22: 입찰 지침이 열려 있지 않은 한전 전자입찰 도구를 find_tools로 찾으라고 했고(처음부터),
//             원가·금융시장 지침은 배정된 도구를 '닫혀 있음'·'배정 도구에 없다'고 적고 있었다. 도구를 고칠 때 언급한 곳을 모두 찾지 않은 것이 원인.

// 지침이 도구 이름 대신 쓰는 말 → 그 일을 하는 도구. "find_tools로 ○○ 도구를 찾아"의 ○○와 "배정 도구에 없다" 목록의 낱말을 여기서 찾는다.
// 새 표현을 쓰면 여기 한 줄 더한다(없으면 check-catalog가 알려 준다).
const TOPICS = [
  [/전자입찰/, ["kepco_search_contracts"]],
  [/한전 전력 ?사용량|전력 ?사용량 (?:도구|자료)/, ["kepco_get_data"]],
  [/신용스프레드|회사채 (?:금리|수익률)/, ["ecos_get_market_rates"]],
  [/특허 상세 검색/, ["search_patents_advanced"]],
  [/산재보험요율/, ["get_accident_insurance_rate"]],
  [/사업의 내용/, ["dart_business_section"]],
  [/행정규칙/, ["search_admin_rule", "get_admin_rule"]],
  [/재무제표 도구/, ["dart_get_financial_statement"]],
  [/시세(?: |로|를|$)|시세 도구/, ["krx_get_stock_daily"]],
  [/공휴일/, ["holiday_get_days"]],
  [/별표 검색/, ["search_annex"]],
  [/건설업체 조회/, ["search_construction_firms"]],
  [/대표이사 전원/, ["dart_get_representatives"]],
  [/위원회 결정례/, ["search_committee_decision"]]
];
// 무엇을 찾을지 정하지 않은 일반 안내(없으면 '확인되지 않음'으로 쓰는 길이 이어짐)
const GENERIC = /(?:필요하면|없으면) find_tools로 찾아 use_tool로|필요하면 find_tools로 찾아|부르지 않는다/;
// 인자·필드 이름인데 도구와 앞머리가 같은 것
const NOT_TOOLS = new Set(["doc_id"]);

const flat = v => Array.isArray(v) ? v.map(flat).join("\n") : v && typeof v === "object" ? Object.values(v).map(flat).join("\n") : String(v == null ? "" : v);
function texts(cat) {
  const out = [];
  for (const a of cat.agents_v2 || []) for (const k of ["rules", "deep", "limits", "can"]) if (a[k]) out.push({ where: `${a.id}.${k}`, agent: a.id, name: a.name, text: flat(a[k]) });
  for (const [k, v] of Object.entries(cat.tool_notes || {})) out.push({ where: `tool_notes.${k}`, text: flat(v) });
  const P = cat.prompts_v2 || {};
  for (const k of ["report", "base", "runner", "figure", "doc"]) if (P[k]) out.push({ where: `prompts_v2.${k}`, text: flat(P[k]) });
  return out;
}
// 문장 나누기 — 목록 뒤에 떨어져 나온 "배정 도구에 없다."는 앞 문장(목록)에 붙인다
const sentences = t => String(t).split("\n").flatMap(l => {
  const o = [];
  for (const s of l.split(/(?<=[.다요])\s+(?=\S)/).map(x => x.trim()).filter(Boolean)) (/^배정(?:된)? 도구에 없/.test(s) && o.length) ? o[o.length - 1] += " " + s : o.push(s);
  return o;
});
const NAME = /(?<![A-Za-z0-9_.])[a-z][a-z0-9]*(?:_[a-z0-9]+)+(?![A-Za-z0-9_])/g;
const toolsOf = a => new Set(Object.values(a.use || {}).flat());

// 오류 문장 배열. ROUTE: 중계 서버가 여는 도구 → 묶음
function lint(cat, ROUTE) {
  const errs = [];
  const page = new Set(Object.keys((cat.prompts_v2 || {}).tool_docs || {}).map(k => k.split(".")[0]));
  const heads = new Set(Object.keys(ROUTE).map(t => t.split("_")[0] + "_"));
  const byId = new Map((cat.agents_v2 || []).map(a => [a.id, a]));
  for (const { where, agent, text } of texts(cat)) {
    // ① 도구처럼 생긴 이름(열린 도구와 앞머리가 같음)이 `이름(` 꼴로 적혔는데 열려 있지 않음
    for (const m of text.matchAll(NAME)) {
      const n = m[0];
      if (ROUTE[n] || page.has(n) || NOT_TOOLS.has(n) || !heads.has(n.split("_")[0] + "_")) continue;
      if (text[m.index + n.length] === "(") errs.push(`${where}: 열려 있지 않은 도구 이름 ${n} — backends.js에 열거나 지침을 고치세요`);
    }
    for (const s of sentences(text)) {
      const topic = TOPICS.filter(([re]) => re.test(s)).flatMap(([, t]) => t);
      // ② find_tools로 찾으라는 도구가 실제로 열려 있는지
      if (/find_tools(?:로|에서)/.test(s)) {
        const named = (s.match(NAME) || []).some(n => ROUTE[n]);
        const closed = topic.filter(t => !ROUTE[t]);
        if (closed.length) errs.push(`${where}: find_tools로 찾으라는 도구가 열려 있지 않음(${closed.join(", ")}) — "${s.slice(0, 90)}"`);
        else if (!topic.length && !named && !GENERIC.test(s) && !/자기 도구에 없으면|지정된 도구에 없는/.test(s)) errs.push(`${where}: find_tools로 무엇을 찾는지 확인할 수 없음 — scripts/guide-lint.js TOPICS에 대응 도구를 적으세요: "${s.slice(0, 90)}"`);
      }
      // ③ 배정된 도구로 되는 것을 '없다'·'닫혀 있다'고 적음
      if (agent && /배정 도구에 없|배정된 도구에 없|도구가 닫혀/.test(s)) {
        const mine = toolsOf(byId.get(agent)), have = topic.filter(t => mine.has(t));
        if (have.length) errs.push(`${where}: 배정된 도구(${have.join(", ")})로 되는 것을 없다고 적음 — "${s.slice(0, 90)}"`);
      }
    }
  }
  return [...new Set(errs)];
}

// 그 도구를 이름으로 적었거나(지침·도구 안내) TOPICS의 말로 가리킨 문장. 배정만 하고 언급하지 않은 에이전트는 assigned로 따로 준다.
function mentions(cat, tool) {
  const re = new RegExp(`(?<![A-Za-z0-9_.])${tool}(?![A-Za-z0-9_])`);
  const words = TOPICS.filter(([, t]) => t.includes(tool)).map(([w]) => w);
  const hits = [];
  for (const t of texts(cat)) for (const s of sentences(t.text)) if (re.test(s) || (/find_tools|도구에 없|닫혀/.test(s) && words.some(w => w.test(s))) || t.where === `tool_notes.${tool}`) hits.push({ where: t.where, agent: t.agent, name: t.name, text: s });
  const said = new Set(hits.map(h => h.agent).filter(Boolean));
  const assigned = (cat.agents_v2 || []).filter(a => toolsOf(a).has(tool) && !said.has(a.id)).map(a => a.id);
  return { tool, agents: [...said], assigned, hits };
}
module.exports = { TOPICS, texts, lint, mentions };
