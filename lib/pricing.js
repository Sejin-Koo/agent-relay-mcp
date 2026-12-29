// Claude API 기본 입력 단가 — 공식 가격표(마크다운판)를 매일 읽어 날짜별로 남긴다(2026-12-29 사용자 결정:
// 단가가 바뀌어도 사람이 알아채기 어려우므로 서버가 따라간다). 쪽 그림 추정 토큰을 '환산 금액'으로 바꾸는 데 쓴다.
// 그림은 Claude 구독 안에서 처리되므로 환산 금액은 실제 청구액이 아니다.
//   price:claude:hist  HASH  <YYYY-MM-DD 한국시간>=그날부터 적용할 단가표 JSON {모델 id: 달러/100만 토큰}. 단가표가 달라진 날만 쓴다. 자동 삭제 없음
//   price:claude:last  STRING JSON {at(마지막으로 읽는 데 성공한 시각), try_at(마지막 시도, ms), ok, reason, prices}
// 갱신: vercel.json crons(매일 한국시간 0시 10분)가 api/price-refresh.js를 부르고, 조회 때 하루 넘게 안 읽었으면 그 자리에서 읽는다.
// 읽지 못하면 마지막으로 확인한 단가를 그대로 쓰고 model_prices 보고에 이유를 남긴다(개선 필요 오류에는 올리지 않음 — 사용자 결정).
const usage = require("./usage");

const URL_MD = process.env.CLAUDE_PRICING_URL || "https://platform.claude.com/docs/en/about-claude/pricing.md";
const HIST = "price:claude:hist", LAST = "price:claude:last";
const FRESH_MS = 26 * 3600 * 1000, RETRY_MS = 3600 * 1000;
const kstNow = () => new Date(Date.now() + 9 * 3600 * 1000).toISOString().slice(0, 16).replace("T", " ");

// "Claude Opus 5.6" / "claude-opus-5-6" / "claude-opus-5-6-20261201" / "claude-opus-5-6[1m]" → "claude-opus-5-6"
function modelId(x) {
  const m = String(x || "").toLowerCase().match(/claude[\s-]+([a-z]+)[\s-]+(\d{1,2})(?!\d)(?:[.-](\d{1,2})(?!\d))?/);
  return m ? `claude-${m[1]}-${m[2]}${m[3] ? "-" + m[3] : ""}` : "";
}
function modelLabel(id) {
  const m = String(id || "").match(/^claude-([a-z]+)-(\d+)(?:-(\d+))?$/);
  return m ? `${m[1][0].toUpperCase()}${m[1].slice(1)} ${m[2]}${m[3] ? "." + m[3] : ""}` : String(id || "");
}
const ver = id => { const m = String(id).match(/-(\d+)(?:-(\d+))?$/); return m ? Number(m[1]) * 100 + Number(m[2] || 0) : 0; };
const family = id => String(id).split("-")[1] || "";

// 머리글에 'Base input'이 있는 첫 표만 읽는다. 같은 모델이 두 줄이면(프롬프트 길이별) 앞줄을 쓴다
function parse(md) {
  const lines = String(md || "").split(/\r?\n/), cells = l => l.trim().replace(/^\||\|$/g, "").split("|").map(c => c.trim());
  const h = lines.findIndex(l => l.trim().startsWith("|") && /base input/i.test(l));
  if (h < 0) throw new Error("가격표에서 'Base input' 표를 찾지 못함");
  const col = cells(lines[h]).findIndex(c => /base input/i.test(c)), out = {};
  for (let i = h + 2; i < lines.length && lines[i].trim().startsWith("|"); i++) {
    const c = cells(lines[i]), id = modelId(c[0]), p = (c[col] || "").match(/\$\s*([\d,]+(?:\.\d+)?)\s*(?:USD)?\s*\/\s*MTok/i);
    if (!id || !p || out[id]) continue;
    const v = Number(p[1].replace(/,/g, ""));
    if (v > 0 && v < 1000) out[id] = v;
  }
  if (!Object.keys(out).some(k => family(k) === "opus") || !Object.keys(out).some(k => family(k) === "sonnet")) throw new Error("가격표 형식이 달라져 Opus·Sonnet 단가를 읽지 못함");
  return out;
}

const J = (s, d) => { try { return s ? JSON.parse(s) : d; } catch (e) { return d; } };
const same = (a, b) => { const k = Object.keys(a || {}).sort(), q = Object.keys(b || {}).sort(); return k.length === q.length && k.every((x, i) => x === q[i] && a[x] === b[x]); };

async function read() {
  const [last, flat] = await usage.pipeline([["GET", LAST], ["HGETALL", HIST]], 5000);
  const hist = [];
  for (let k = 0; k + 1 < (flat || []).length; k += 2) hist.push({ day: String(flat[k]), prices: J(flat[k + 1], {}) });
  hist.sort((a, b) => (a.day < b.day ? -1 : 1));
  return { last: J(last, null), hist };
}

async function refresh() {
  const st = await read(), last = st.last || {};
  let next;
  try {
    const r = await fetch(URL_MD, { headers: { "User-Agent": "agent-relay-mcp", Accept: "text/markdown,text/plain" }, signal: AbortSignal.timeout(10000) });
    if (!r.ok) throw new Error(`HTTP ${r.status}`);
    const prices = parse(await r.text()), newest = st.hist[st.hist.length - 1], cmds = [];
    if (!newest || !same(newest.prices, prices)) cmds.push(["HSET", HIST, usage.kstDate(), JSON.stringify(prices)]);
    next = { at: kstNow(), try_at: Date.now(), ok: true, reason: "" };
    cmds.push(["SET", LAST, JSON.stringify(next)]);
    await usage.pipeline(cmds, 5000);
    console.log(`[price] ok models=${Object.keys(prices).length} changed=${cmds.length > 1}`);
  } catch (e) {
    next = { at: last.at || "", try_at: Date.now(), ok: false, reason: String(e.message || e).slice(0, 200) };
    console.log(`[price] 실패: ${next.reason}`);
    try { await usage.pipeline([["SET", LAST, JSON.stringify(next)]], 3000); } catch (x) { /* 다음 조회 때 다시 */ }
  }
  return next;
}

// 조회용: 하루 넘게 안 읽었으면(실패 뒤에는 1시간 뒤부터) 먼저 읽는다
async function book() {
  let st = await read();
  const l = st.last, age = l ? Date.now() - (l.try_at || 0) : Infinity;
  if (!l || age > (l.ok ? FRESH_MS : RETRY_MS)) { await refresh(); st = await read(); }
  return make(st);
}

function make(st) {
  const hist = st.hist, latest = hist.length ? hist[hist.length - 1].prices : {};
  const newestOf = f => Object.keys(latest).filter(k => family(k) === f).sort((a, b) => ver(b) - ver(a))[0] || "";
  // day에 적용되던 단가. 기록을 시작하기 전 날짜는 가장 오래된 기록, 가격표에 없는 모델은 같은 계열 최신 단가로 대신한다(exact=false)
  function at(id, day) {
    const upto = hist.filter(h => h.day <= day), after = hist.filter(h => h.day > day);
    for (const h of upto.slice().reverse().concat(after)) if (h.prices[id] != null) return { usd: h.prices[id], exact: true, id };
    const sub = newestOf(family(id)) || newestOf("opus");
    return sub && sub !== id ? Object.assign(at(sub, day), { exact: false }) : { usd: null, exact: false, id: "" };
  }
  // 지금 단가가 언제부터인지와 그 앞 단가(기록 시작 때부터 같으면 from은 빈 값)
  function change(id) {
    const s = hist.filter(h => h.prices[id] != null); let i = s.length - 1;
    while (i > 0 && s[i - 1].prices[id] === s[i].prices[id]) i--;
    return i > 0 ? { from: s[i].day, prev: s[i - 1].prices[id] } : { from: "", prev: null };
  }
  return { last: st.last || { ok: false, at: "", reason: "아직 읽은 적 없음" }, latest, newestOf, at, change };
}
module.exports = { modelId, modelLabel, parse, make, book, refresh, read };
