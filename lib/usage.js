// 사용자별 사용 기록 — Upstash Redis(REST)에 날짜·사용자·도구별 카운터를 쌓는다.
// 질문 내용·조회 결과는 저장하지 않는다. 호출 수·실패 수·소요시간 합계만 남긴다.
//
// 키 구조 (날짜는 한국시간 기준 YYYY-MM-DD)
//   u:<날짜>:callers          SET   그날 호출한 사용자 식별자
//   u:<날짜>:<사용자>          HASH  <도구>=호출수, <도구>#err=실패수, <도구>#ms=소요시간 합계(ms),
//                              @page:<페이지 버전>=relay_call 호출수(v1 = 페이지 버전 표시 없는 옛 페이지)
//                              @agent:<에이전트 id>=그 에이전트 화면에서 한 호출수(#err·#ms 포함, 에이전트 간 통신은 받는 쪽),
//                              @at:<에이전트 id>|<도구>=에이전트×도구 호출수
//                              @q:<에이전트 id>=그 에이전트에 보낸 질문 수(페이지 17판부터, 질문 내용은 남기지 않음),
//                              @qm:<에이전트 id>|<fg|bg>=그중 화면 실행·클라우드 실행 수,
//                              @qn:<이유 코드>|<에이전트 id>=작업 실행기를 쓸 수 없어 답하지 않고 해결 방법만 안내한 질문 수(2026-12-29부터 — @q·@qm에는 넣지 않음),
//                              @qs:<모델 id>|<fg|bg>=화면에서 고른 모델별 질문 수(페이지 24.1판부터 — relay_config part=q의 sm),
//                              @rm:<모델 id>=클라우드 실행기가 relay_call에 rm(자기 모델)을 붙여 부른 조회 호출수(2026-11-18부터 — 실행기가 스스로 밝힌 값),
//                              @via:<묻는 에이전트 id>|<맡은 에이전트 id>=다른 에이전트(주로 통합 질문)가 맡겨서 한 조회 호출수(#err 포함).
//                              맡은 에이전트의 @agent·@at에도 똑같이 들어가므로 합계에 더하면 중복이다
// 모든 키는 마지막 기록 시점부터 RETENTION_DAYS 뒤 자동 삭제된다.
//   f:<날짜>                  LIST  실패한 호출의 상세(시각·사용자·에이전트·도구·소요·오류 문구·인자 요약 JSON), 하루 최대 FAIL_KEEP건.
//                              원인을 나중에 확인하려는 것이라 실패한 호출만 남기며, 인자는 값마다 잘라서 요약만 둔다.
//   iss:all                   SET   실패 원인(서명) 목록
//   iss:<서명>                HASH  원인 하나: tool·backend·err(대표 문구)·count(누적 실패)·first_at·last_at·last_args·last_caller·last_agent,
//                              status(open|pending|needs_user|watching|resolved|ignored)·closed_at·closed_count(닫을 때의 count)·note·link.
//                              서명 = 담당 서버|도구|오류 문구(접수번호·시각처럼 4자리 이상 숫자를 #으로 바꾼 것, HTTP 상태코드는 남김)의 해시. 열린 원인은 지워지지 않고,
//                              닫힌 원인은 닫은 뒤 RETENTION_DAYS 동안 재발하지 않으면 자동 삭제된다(재발하면 다시 무기한).
//   o:<날짜>                  HASH  <사용자>|<페이지 버전>=그날 페이지가 설정을 받아 간 횟수(relay_config, part 없음·catalog만 —
//                              지침·도구 목록 조각 요청은 세지 않음. 페이지를 열 때와 질문 전에 받으므로 '연 횟수'의 근사).
//                              질문하지 않고 열어만 본 사본도 남기려는 것(2026-11-06). 도구 호출이 아니라 사용량 합계에는 넣지 않는다.
//   o:last                    HASH  <사용자>|<페이지 버전>=그 판을 마지막으로 받아 간 시각(한국시간 YYYY-MM-DD HH:MM).
//                              같은 날 두 판을 열었을 때 어느 쪽이 나중인지 가리려는 것(2026-11-09). 쓸 때마다 보관 기간을 다시 건다.
//   rm:last                   HASH  <사용자>|<모델 id>=그 모델 실행기로 마지막 조회한 시각(한국시간 YYYY-MM-DD HH:MM). 쓸 때마다 보관 기간을 다시 건다.
//   qs:last                   HASH  <사용자>|<모델 id>=화면에서 그 모델을 골라 질문한 마지막 시각(24.1판부터). 쓸 때마다 보관 기간을 다시 건다.
//   user:names                HASH  <사용자 식별자>=한글 표시 이름 (자동 삭제 없음 — 사람이 직접 지울 때까지 남는다.
//                              저장소가 공개라서 이름은 코드가 아니라 여기에 둔다)
//   mon:last                  STRING 자동 점검 마지막 실행(JSON: 시각·시험 수·실패 수 등). 자동 삭제 없음

const RETENTION_DAYS = Number(process.env.USAGE_RETENTION_DAYS || 90);
const TTL = RETENTION_DAYS * 86400;
const WRITE_TIMEOUT_MS = 1500;

function conf() {
  const url = process.env.KV_REST_API_URL || process.env.UPSTASH_REDIS_REST_URL;
  const token = process.env.KV_REST_API_TOKEN || process.env.UPSTASH_REDIS_REST_TOKEN;
  return url && token ? { url: url.replace(/\/$/, ""), token } : null;
}

function kstDate(d) {
  return new Date((d ? d.getTime() : Date.now()) + 9 * 3600 * 1000).toISOString().slice(0, 10);
}

async function pipeline(cmds, timeoutMs) {
  const c = conf();
  if (!c) throw new Error("사용 기록 저장소(KV_REST_API_URL·KV_REST_API_TOKEN)가 설정되지 않았습니다");
  const ctl = new AbortController();
  const timer = setTimeout(() => ctl.abort(), timeoutMs);
  try {
    const r = await fetch(`${c.url}/pipeline`, {
      method: "POST",
      headers: { Authorization: `Bearer ${c.token}`, "Content-Type": "application/json" },
      body: JSON.stringify(cmds),
      signal: ctl.signal
    });
    const j = await r.json();
    if (!r.ok) throw new Error(`저장소 응답 HTTP ${r.status}`);
    return j.map(x => {
      if (x && x.error) throw new Error(x.error);
      return x ? x.result : null;
    });
  } finally {
    clearTimeout(timer);
  }
}

// 도구 호출 1건 기록. 실패해도 호출 자체에는 영향을 주지 않는다.
async function recordCall(caller, tool, ms, ok, page, agent) {
  if (!conf()) return;
  const day = kstDate();
  const h = `u:${day}:${caller}`;
  const s = `u:${day}:callers`;
  const cmds = [
    ["SADD", s, caller],
    ["HINCRBY", h, tool, "1"],
    ["HINCRBY", h, `${tool}#ms`, String(Math.max(0, Math.round(ms)))],
    ["EXPIRE", s, String(TTL)],
    ["EXPIRE", h, String(TTL)]
  ];
  if (!ok) cmds.splice(3, 0, ["HINCRBY", h, `${tool}#err`, "1"]);
  if (page) cmds.splice(3, 0, ["HINCRBY", h, `@page:${String(page).replace(/[^A-Za-z0-9._-]/g, "").slice(0, 20)}`, "1"]);
  const ag = agent ? String(agent).replace(/[^A-Za-z0-9._-]/g, "").slice(0, 40) : "";
  if (ag) {
    cmds.splice(3, 0, ["HINCRBY", h, `@agent:${ag}`, "1"], ["HINCRBY", h, `@agent:${ag}#ms`, String(Math.max(0, Math.round(ms)))], ["HINCRBY", h, `@at:${ag}|${tool}`, "1"]);
    if (!ok) cmds.splice(3, 0, ["HINCRBY", h, `@agent:${ag}#err`, "1"]);
  }
  try {
    await pipeline(cmds, WRITE_TIMEOUT_MS);
  } catch (e) {
    console.log(`[usage] 기록 실패: ${e.message}`);
  }
}

// 질문 1건 기록(페이지가 질문을 보낼 때 relay_config part=q로 알림). 질문 내용은 받지도 남기지도 않는다.
function cleanId(x, n) { return String(x || "").replace(/[^A-Za-z0-9._-]/g, "").slice(0, n || 40); }
async function recordQuestion(caller, agent, mode, picked, why) {
  if (!conf()) return;
  if (mode === "no") { // 답하지 않은 질문: 이유 코드만 센다
    const a = cleanId(agent), w = cleanId(why, 30) || "unknown", d = kstDate(), hk = `u:${d}:${caller}`, sk = `u:${d}:callers`;
    if (!a) return;
    try { await pipeline([["SADD", sk, caller], ["HINCRBY", hk, `@qn:${w}|${a}`, "1"], ["EXPIRE", sk, String(TTL)], ["EXPIRE", hk, String(TTL)]], WRITE_TIMEOUT_MS); }
    catch (e) { console.log(`[usage] 질문 기록 실패: ${e.message}`); }
    return;
  }
  const ag = cleanId(agent), md = mode === "bg" ? "bg" : "fg", sm = cleanId(picked, 60);
  if (!ag) return;
  const day = kstDate(), h = `u:${day}:${caller}`, s = `u:${day}:callers`;
  const cmds = [["SADD", s, caller], ["HINCRBY", h, `@q:${ag}`, "1"], ["HINCRBY", h, `@qm:${ag}|${md}`, "1"], ["EXPIRE", s, String(TTL)], ["EXPIRE", h, String(TTL)]];
  // 화면에서 고른 모델(페이지 24.1판부터) — 실행기가 스스로 밝힌 모델(@rm)과 대조하려는 것
  if (sm) {
    const at = new Date(Date.now() + 9 * 3600 * 1000).toISOString().slice(0, 16).replace("T", " ");
    cmds.push(["HINCRBY", h, `@qs:${sm}|${md}`, "1"], ["HSET", "qs:last", `${cleanId(caller) || "unknown"}|${sm}`, at], ["EXPIRE", "qs:last", String(TTL)]);
  }
  try {
    await pipeline(cmds, WRITE_TIMEOUT_MS);
  } catch (e) {
    console.log(`[usage] 질문 기록 실패: ${e.message}`);
  }
}
// 다른 에이전트가 맡겨서 한 조회 1건(경유 표시). 맡은 에이전트 몫은 recordCall이 따로 센다
async function recordVia(caller, via, agent, ok) {
  if (!conf()) return;
  const v = cleanId(via), ag = cleanId(agent) || "(미구분)";
  if (!v) return;
  const day = kstDate(), h = `u:${day}:${caller}`, s = `u:${day}:callers`;
  const cmds = [["SADD", s, caller], ["HINCRBY", h, `@via:${v}|${ag}`, "1"], ["EXPIRE", s, String(TTL)], ["EXPIRE", h, String(TTL)]];
  if (!ok) cmds.splice(2, 0, ["HINCRBY", h, `@via:${v}|${ag}#err`, "1"]);
  try { await pipeline(cmds, WRITE_TIMEOUT_MS); } catch (e) { console.log(`[usage] 경유 기록 실패: ${e.message}`); }
}

// 클라우드 실행기 모델 1건(실행기가 relay_call에 rm을 붙여 알림). 어느 사용자가 어느 모델 실행기로 돌고 있는지 보려는 것(2026-11-18)
async function recordRunner(caller, model) {
  if (!conf()) return;
  const m = cleanId(model, 60), who = cleanId(caller) || "unknown";
  if (!m) return;
  const day = kstDate(), h = `u:${day}:${who}`, s = `u:${day}:callers`;
  const at = new Date(Date.now() + 9 * 3600 * 1000).toISOString().slice(0, 16).replace("T", " ");
  try {
    await pipeline([["SADD", s, who], ["HINCRBY", h, `@rm:${m}`, "1"], ["EXPIRE", s, String(TTL)], ["EXPIRE", h, String(TTL)], ["HSET", "rm:last", `${who}|${m}`, at], ["EXPIRE", "rm:last", String(TTL)]], WRITE_TIMEOUT_MS);
  } catch (e) {
    console.log(`[usage] 실행기 모델 기록 실패: ${e.message}`);
  }
}
async function readRunnerLast(key) {
  if (!conf()) return {};
  const r = await pipeline([["HGETALL", key || "rm:last"]], 10000);
  const flat = (r && r[0]) || [], out = {};
  for (let k = 0; k + 1 < flat.length; k += 2) out[String(flat[k])] = String(flat[k + 1]);
  return out;
}

// 페이지가 설정을 받아 간 기록(사용자×페이지 버전×날짜). 실패해도 설정 응답에는 영향을 주지 않는다.
async function recordOpen(caller, page) {
  if (!conf()) return;
  const k = `o:${kstDate()}`;
  const pg = String(page || "v1").replace(/[^A-Za-z0-9._-]/g, "").slice(0, 20) || "v1";
  const who = String(caller || "").replace(/[^A-Za-z0-9._-]/g, "").slice(0, 40) || "unknown";
  try {
    const at = new Date(Date.now() + 9 * 3600 * 1000).toISOString().slice(0, 16).replace("T", " ");
    await pipeline([["HINCRBY", k, `${who}|${pg}`, "1"], ["EXPIRE", k, String(TTL)], ["HSET", "o:last", `${who}|${pg}`, at], ["EXPIRE", "o:last", String(TTL)]], WRITE_TIMEOUT_MS);
  } catch (e) {
    console.log(`[usage] 열기 기록 실패: ${e.message}`);
  }
}

// 기간 내 열기 기록을 [{date, caller, page, n, at}] 행으로 돌려준다. at = 그 판을 마지막으로 받아 간 시각(2026-11-09 이후 기록분만).
async function readOpens(from, to) {
  const days = dayRange(from, to);
  if (!days.length) return [];
  const hs = await pipeline(days.map(d => ["HGETALL", `o:${d}`]).concat([["HGETALL", "o:last"]]), 10000);
  const lastFlat = hs[days.length] || [], last = {};
  for (let k = 0; k + 1 < lastFlat.length; k += 2) last[String(lastFlat[k])] = String(lastFlat[k + 1]);
  const rows = [];
  days.forEach((date, i) => {
    const flat = hs[i] || [];
    for (let k = 0; k + 1 < flat.length; k += 2) {
      const f = String(flat[k]), j = f.lastIndexOf("|");
      rows.push({ date, caller: f.slice(0, j), page: f.slice(j + 1), n: Number(flat[k + 1]) || 0, at: last[f] || "" });
    }
  });
  return rows;
}

// 실패한 호출 1건의 상세. 서버 로그(Vercel)는 1시간만 남아서 나중에 원인을 보려면 여기 남겨야 한다.
const FAIL_KEEP = 500;
async function recordFailure(f, opts) {
  if (!conf()) return;
  const k = `f:${kstDate()}`;
  const item = JSON.stringify(Object.assign({ at: new Date().toISOString() }, f));
  try {
    await pipeline([["LPUSH", k, item], ["LTRIM", k, "0", String(FAIL_KEEP - 1)], ["EXPIRE", k, String(TTL)]], WRITE_TIMEOUT_MS);
  } catch (e) {
    console.log(`[usage] 실패 상세 기록 실패: ${e.message}`);
  }
  // robots.txt로 수집을 막은 사이트는 정책대로 읽지 않는 정상 거부라 고칠 것이 없다 — 실패 상세에는 남기되 오류 원인 목록에는 올리지 않는다(2026-11-09 사용자 결정)
  if (isPolicyRefusal(f.err)) return;
  // 호출부가 목록에 올리지 않기로 한 실패(외부 원천 미준비 등 — api/mcp.js noteFail)
  if (opts && opts.noIssue) return;
  try {
    await bumpIssue(f);
  } catch (e) {
    console.log(`[usage] 실패 원인 기록 실패: ${e.message}`);
  }
}

// 정책상 정상 거부(robots.txt 차단). 주소마다 오류 문구가 달라 원인이 주소별로 따로 생기므로 문구 패턴으로 가른다
// [SOURCE_DOWN]: 원천 장애 자동 차단 중 안내(market-macro-mcp lib/health.js — 한전) — 장애 기간 내내 같은 안내라 오류 목록에 올리지 않는다(2026-12-01)
// 음성·동영상 주소 안내(web-reader-mcp — '받아쓰기 도구 media_transcribe로 넘기라'는 경로 안내, 2026-12-19)도 고칠 것이 없는 정상 응답이다
const POLICY_REFUSAL_RE = /robots\.txt로 (자동 )?수집을 막|robots\.txt로 막혀|\[SOURCE_DOWN\]|(음성|동영상) 파일\([^)]*\)이라 이 도구는 글로 바꾸지 않습니다/;
function isPolicyRefusal(err) { return POLICY_REFUSAL_RE.test(String(err || "")); }

// ---- 실패 원인(묶음) ----
const crypto = require("crypto");
function normErr(err) {
  return String(err || "").replace(/\d{4,}/g, "#").replace(/\s+/g, " ").trim().slice(0, 160);
}
function issueSig(backend, tool, err) {
  return crypto.createHash("sha1").update(`${backend}|${tool}|${normErr(err)}`).digest("hex").slice(0, 12);
}
async function bumpIssue(f) {
  const sig = issueSig(f.backend, f.tool, f.err);
  const k = `iss:${sig}`;
  const now = new Date().toISOString();
  await pipeline([
    ["SADD", "iss:all", sig],
    ["HSETNX", k, "first_at", now],
    ["HSETNX", k, "status", "open"],
    ["HSET", k, "tool", f.tool, "backend", f.backend, "err", normErr(f.err), "last_at", now, "last_args", f.args || "", "last_caller", f.caller || "", "last_agent", f.agent || ""],
    ["HINCRBY", k, "count", "1"],
    ["PERSIST", k] // 열려 있거나 재발한 원인은 지우지 않는다
  ], WRITE_TIMEOUT_MS);
  return sig;
}

// 원인 전체를 읽어 상태를 계산해 돌려준다. 재발 = 닫힌 뒤 실패가 더 생긴 것.
async function readIssues() {
  const sigs = (await pipeline([["SMEMBERS", "iss:all"]], 10000))[0] || [];
  if (!sigs.length) return [];
  const hs = await pipeline(sigs.map(s => ["HGETALL", `iss:${s}`]), 10000);
  const out = [], gone = [];
  sigs.forEach((sig, i) => {
    const flat = hs[i] || [];
    if (!flat.length) { gone.push(sig); return; }
    const m = {};
    for (let k = 0; k + 1 < flat.length; k += 2) m[flat[k]] = flat[k + 1];
    const count = Number(m.count) || 0, closedCount = Number(m.closed_count) || 0;
    const closed = m.status === "resolved" || m.status === "ignored";
    const since = closed ? count - closedCount : count;
    // pending(수정 대기)·needs_user(직접 조치 필요)·watching(관찰 중)은 열린 상태의 세부 구분 — 자동 수정 작업이 붙인다
    const state = !closed ? (OPEN_SUBSTATES.includes(m.status) ? m.status : "open") : since > 0 ? "reopened" : m.status;
    out.push(Object.assign(m, { sig, count, open_count: closed ? since : count, state }));
  });
  if (gone.length) { try { await pipeline([["SREM", "iss:all", ...gone]], 5000); } catch (e) { /* 다음에 정리 */ } }
  return out;
}

const SIG_RE = /^[0-9a-f]{12}$/;
const OPEN_SUBSTATES = ["pending", "needs_user", "watching"];
// 원인을 닫거나(resolved·ignored) 다시 연다(open). 닫으면 그 시점 누적 건수를 기억하고 보존기간 뒤 자동 삭제되게 한다.
async function setIssueStatus(sig, status, note, link) {
  if (!SIG_RE.test(String(sig || ""))) throw new Error("sig는 12자리 원인 서명이어야 합니다(group_by=issues 결과의 서명)");
  if (!["resolved", "ignored", "open", ...OPEN_SUBSTATES].includes(status)) throw new Error("status는 resolved·ignored·open·pending·needs_user·watching 중 하나여야 합니다");
  const k = `iss:${sig}`;
  const r = await pipeline([["HGET", k, "count"]], 5000);
  if (r[0] === null || r[0] === undefined) throw new Error(`없는 원인입니다: ${sig}`);
  const clean = (t, n) => String(t || "").replace(/[\u0000-\u001f\u007f]/g, " ").trim().slice(0, n);
  if (status === "open") {
    await pipeline([["HSET", k, "status", "open"], ["HDEL", k, "closed_at", "closed_count"], ["PERSIST", k]], 5000);
  } else if (OPEN_SUBSTATES.includes(status)) {
    // 열린 상태 그대로 두되 무엇을 기다리는지(메모·PR 링크)를 붙인다. 자동 삭제하지 않는다
    await pipeline([
      ["HSET", k, "status", status, "note", clean(note, 300), "link", clean(link, 300), "marked_at", new Date().toISOString()],
      ["HDEL", k, "closed_at", "closed_count"], ["PERSIST", k]
    ], 5000);
  } else {
    await pipeline([
      ["HSET", k, "status", status, "closed_at", new Date().toISOString(), "closed_count", String(r[0]), "note", clean(note, 300), "link", clean(link, 300)],
      ["EXPIRE", k, String(TTL)]
    ], 5000);
  }
  return { sig, status };
}

// 관찰 중(watching) 원인 정리 — 자동 점검이 매일 부른다(2026-11-16 사용자 결정: 판단이 필요 없는 일은 서버 쪽 정기 점검으로).
// 관찰로 표시한 뒤(marked_at) days일이 지났고 그 사이 실패가 없으면 '조치불필요'로 닫는다.
// 관찰 표시 뒤에 같은 원인으로 다시 실패했으면 '확인 필요'로 되돌려 다음 확인 때 보이게 한다.
async function expireWatching(days) {
  const d = Math.max(1, Number(days) || 7), now = Date.now();
  const closed = [], reopened = [];
  for (const it of await readIssues()) {
    if (it.state !== "watching" || !it.marked_at) continue;
    const marked = Date.parse(it.marked_at), last = Date.parse(it.last_at || "");
    if (!(marked > 0)) continue;
    if (last > marked) {
      await pipeline([["HSET", `iss:${it.sig}`, "status", "open", "note", `관찰 중 재발(${String(it.last_at).slice(0, 10)}) — 다시 확인 필요. 이전 메모: ${String(it.note || "").slice(0, 200)}`]], 5000);
      reopened.push(it.sig);
    } else if (now - marked >= d * 86400000) {
      await setIssueStatus(it.sig, "ignored", `관찰 ${d}일 동안 재발 없음 — 자동 종료. 이전 메모: ${String(it.note || "").slice(0, 220)}`, it.link || "");
      closed.push(it.sig);
    }
  }
  return { closed, reopened, days: d };
}

// 기간 내 실패 상세를 시각 오름차순으로 돌려준다.
async function readFailures(from, to) {
  const days = dayRange(from, to);
  if (!days.length) return [];
  const lists = await pipeline(days.map(d => ["LRANGE", `f:${d}`, "0", "-1"]), 10000);
  const out = [];
  days.forEach((d, i) => (lists[i] || []).forEach(x => { try { out.push(Object.assign({ date: d }, JSON.parse(x))); } catch (e) { /* 깨진 항목은 건너뛴다 */ } }));
  return out.sort((a, b) => (a.at < b.at ? -1 : a.at > b.at ? 1 : 0));
}

function dayRange(from, to) {
  const out = [];
  const start = new Date(`${from}T00:00:00Z`), end = new Date(`${to}T00:00:00Z`);
  for (let d = start; d <= end && out.length <= RETENTION_DAYS + 1; d = new Date(d.getTime() + 86400000)) {
    out.push(d.toISOString().slice(0, 10));
  }
  return out;
}

// 기간 내 기록을 [{date, caller, tool, calls, errors, ms}] 행으로 돌려준다.
async function readUsage(from, to) {
  const days = dayRange(from, to);
  if (!days.length) return [];
  const callers = await pipeline(days.map(d => ["SMEMBERS", `u:${d}:callers`]), 10000);
  const pairs = [];
  days.forEach((d, i) => (callers[i] || []).forEach(c => pairs.push([d, c])));
  if (!pairs.length) return [];
  const hashes = await pipeline(pairs.map(([d, c]) => ["HGETALL", `u:${d}:${c}`]), 10000);
  const rows = [];
  pairs.forEach(([date, caller], i) => {
    const flat = hashes[i] || [];
    const m = {};
    for (let k = 0; k + 1 < flat.length; k += 2) m[flat[k]] = Number(flat[k + 1]) || 0;
    Object.keys(m).filter(k => !k.includes("#")).forEach(tool => {
      rows.push({ date, caller, tool, calls: m[tool], errors: m[`${tool}#err`] || 0, ms: m[`${tool}#ms`] || 0 });
    });
  });
  return rows;
}

// ---- 웹 도구 서버(web-reader-mcp)의 경로별 사용 기록 읽기 — 같은 저장소의 wu: 키(그 서버 lib/usage.js recordPath가 씀)
// 행: {date, caller, channel(account|agent), item(tool.web_search·tavily.search 등), n, errors}
async function readWebPaths(from, to) {
  const days = dayRange(from, to);
  if (!days.length) return [];
  const callers = await pipeline(days.map(d => ["SMEMBERS", `wu:${d}:callers`]), 10000);
  const pairs = [];
  days.forEach((d, i) => (callers[i] || []).forEach(c => pairs.push([d, c])));
  if (!pairs.length) return [];
  const hashes = await pipeline(pairs.map(([d, c]) => ["HGETALL", `wu:${d}:${c}`]), 10000);
  const rows = [];
  pairs.forEach(([date, caller], i) => {
    const flat = hashes[i] || [], m = {};
    for (let k = 0; k + 1 < flat.length; k += 2) m[flat[k]] = Number(flat[k + 1]) || 0;
    Object.keys(m).filter(k => !k.includes("#")).forEach(f => {
      const j = f.indexOf("|");
      rows.push({ date, caller, channel: f.slice(0, j), item: f.slice(j + 1), n: m[f], errors: m[`${f}#err`] || 0 });
    });
  });
  return rows;
}


// ---- 그림(쪽 그림 등) 사용 기록 읽기 — wi: 키(lib/imgcount.js·web-reader·office-render·translate-layout이 씀, 2026-12-13)
// 행: {date, caller, channel(agent|account), agent, tool, n(장수), tok(추정 토큰), models{모델 id: 그 모델이 읽은 추정 토큰}}
// 모델은 클라우드 실행기가 밝힌 것(relay_call의 rm)만 안다 — 필드 "<agent 필드>#m:<모델 id>"(2026-12-29부터, 중계 서버만 씀).
// 계정 채팅·이 창 안 실행·그 전 기록에는 없다. '#'이 든 필드는 장수로 세지 않으므로 다른 서버의 기록과 섞여도 된다.
async function recordImageModel(day, caller, agent, tool, model, tok) {
  if (!conf() || !model || !(tok > 0)) return;
  const cl = (x, n) => String(x || "").replace(/[^A-Za-z0-9._@-]/g, "").slice(0, n || 64); // lib/imgcount.js clean과 같게
  const h = `wi:${day}:${cl(caller) || "(none)"}`;
  try { await pipeline([["HINCRBY", h, `agent|${cl(agent, 40)}|${cl(tool, 80)}#m:${cl(model, 60)}`, String(tok)], ["EXPIRE", h, String(TTL)]], WRITE_TIMEOUT_MS); }
  catch (e) { console.log(`[img] 모델 기록 실패: ${e.message}`); }
}
async function readImages(from, to) {
  const days = dayRange(from, to);
  if (!days.length) return [];
  const callers = await pipeline(days.map(d => ["SMEMBERS", `wi:${d}:callers`]), 10000);
  const pairs = [];
  days.forEach((d, i) => (callers[i] || []).forEach(c => pairs.push([d, c])));
  if (!pairs.length) return [];
  const hashes = await pipeline(pairs.map(([d, c]) => ["HGETALL", `wi:${d}:${c}`]), 10000);
  const rows = [];
  pairs.forEach(([date, caller], i) => {
    const flat = hashes[i] || [], m = {};
    for (let k = 0; k + 1 < flat.length; k += 2) m[flat[k]] = Number(flat[k + 1]) || 0;
    Object.keys(m).filter(k => !k.includes("#")).forEach(f => {
      const [channel, agent, tool] = f.split("|");
      const models = {}, pre = `${f}#m:`;
      Object.keys(m).forEach(k => { if (k.startsWith(pre)) models[k.slice(pre.length)] = m[k]; });
      rows.push({ date, caller, channel, agent: agent || "", tool: tool || "", n: m[f], tok: m[`${f}#tok`] || 0, models });
    });
  });
  return rows;
}

// ---- 사용자 표시 이름(식별자 → 한글 이름). 조회 실패는 이름 없이 진행한다.
const NAMES_KEY = "user:names";
const LABEL_RE = /^[A-Za-z0-9]{1,40}$/;

async function readNames() {
  try {
    const flat = (await pipeline([["HGETALL", NAMES_KEY]], 5000))[0] || [];
    const m = {};
    for (let k = 0; k + 1 < flat.length; k += 2) m[flat[k]] = String(flat[k + 1]);
    return m;
  } catch (e) {
    console.log(`[usage] 사용자 이름표 조회 실패: ${e.message}`);
    return {};
  }
}

function checkLabel(label) {
  if (!LABEL_RE.test(String(label || ""))) throw new Error("label은 게이트키 식별자(영문·숫자, 예: kangyunkyung)여야 합니다");
  return String(label);
}

async function setName(label, name) {
  const l = checkLabel(label);
  const n = String(name || "").trim();
  if (!n || n.length > 40 || /[\u0000-\u001f\u007f]/.test(n)) throw new Error("name은 1~40자의 한글 이름이어야 합니다");
  await pipeline([["HSET", NAMES_KEY, l, n]], 5000);
  return { label: l, name: n };
}

async function deleteName(label) {
  const l = checkLabel(label);
  const r = await pipeline([["HDEL", NAMES_KEY, l]], 5000);
  return { label: l, removed: Number(r[0]) || 0 };
}

// 자동 점검 마지막 실행(점검 저장소의 GitHub Actions가 매일 남김). 자동 삭제 없음 — 한 키만 덮어쓴다.
async function setMonitorBeat(o) {
  await pipeline([["SET", "mon:last", JSON.stringify(o)]], WRITE_TIMEOUT_MS * 2);
}
// 결과 확인 점검·결함 탐색의 유형별 성적(2026-12-19 사용자 결정 — '결함 0'이 아니라 유형별 실패가 줄어드는 게 보이게).
// source: probe(매일 자동 점검의 결과 확인) · explore(매일 결함 탐색 예약 작업). type: 유형 이름(예: 형식-RTF, 첨부만-있는-게시물).
// 날짜별 해시 tally:<YYYY-MM-DD> 필드 "<source>|<type>|ok|fail" — 100일 보관. 실패 건은 tally:fails 목록(최근 300건)에 남긴다.
async function recordTally(o) {
  if (!conf()) return;
  const day = kstDate();
  const src = String(o.source || "probe").replace(/[|]/g, "/").slice(0, 20);
  const typ = String(o.type || "기타").replace(/[|]/g, "/").slice(0, 60);
  const key = `tally:${day}`;
  const cmds = [["HINCRBY", key, `${src}|${typ}|${o.ok ? "ok" : "fail"}`, "1"], ["EXPIRE", key, String(100 * 86400)]];
  if (!o.ok) cmds.push(["LPUSH", "tally:fails", JSON.stringify({ at: new Date().toISOString(), source: src, type: typ, id: String(o.id || "").slice(0, 80), note: String(o.note || "").slice(0, 300) })], ["LTRIM", "tally:fails", "0", "299"]);
  await pipeline(cmds, WRITE_TIMEOUT_MS * 2);
}
// 최근 days일 유형별 합계와 마지막 실패일
async function readTally(days) {
  if (!conf()) return { rows: [], fails: [] };
  const n = Math.max(1, Math.min(90, Number(days) || 14));
  const dates = Array.from({ length: n }, (_, i) => kstDate(new Date(Date.now() - i * 86400000)));
  const res = await pipeline(dates.map(d => ["HGETALL", `tally:${d}`]).concat([["LRANGE", "tally:fails", "0", "49"]]), 8000);
  const agg = new Map();
  dates.forEach((d, i) => {
    const h = res[i] || [];
    const pairs = Array.isArray(h) ? h : Object.entries(h).flat();
    for (let k = 0; k + 1 < pairs.length; k += 2) {
      const [src, typ, kind] = String(pairs[k]).split("|");
      const key = `${src}|${typ}`;
      const a = agg.get(key) || { source: src, type: typ, ok: 0, fail: 0, days: new Set(), last_fail: "" };
      const v = Number(pairs[k + 1]) || 0;
      if (kind === "ok") a.ok += v; else { a.fail += v; if (!a.last_fail || d > a.last_fail) a.last_fail = d; }
      a.days.add(d); agg.set(key, a);
    }
  });
  const today = dates[0];
  const rows = [...agg.values()].map(a => {
    const free = a.last_fail ? Math.round((Date.parse(today) - Date.parse(a.last_fail)) / 86400000) : a.days.size;
    return { source: a.source, type: a.type, ok: a.ok, fail: a.fail, run_days: a.days.size, last_fail: a.last_fail, days_without_fail: free };
  }).sort((x, y) => y.fail - x.fail || x.type.localeCompare(y.type, "ko"));
  let fails = []; try { fails = (res[n] || []).map(x => JSON.parse(x)); } catch (e) { fails = []; }
  return { days: n, rows, fails };
}
// 원천 장애 자동 차단 상태(market-macro-mcp가 같은 저장소에 씀 — mm:health:<원천>)
async function readSourceHealth(src) {
  if (!conf()) return null;
  const v = (await pipeline([["GET", `mm:health:${src}`]], 5000))[0];
  try { return v ? JSON.parse(v) : null; } catch (e) { return null; }
}
async function readMonitorBeat() {
  if (!conf()) return null;
  const v = (await pipeline([["GET", "mon:last"]], 5000))[0];
  try { return v ? JSON.parse(v) : null; } catch (e) { return null; }
}

module.exports = { recordTally, readTally, readImages, recordImageModel, readSourceHealth, recordRunner, readRunnerLast, isPolicyRefusal, setMonitorBeat, readMonitorBeat, readWebPaths, recordQuestion, recordVia, recordOpen, readOpens, recordFailure, readFailures, readIssues, setIssueStatus, expireWatching, issueSig, normErr, readNames, setName, deleteName, recordCall, readUsage, kstDate, pipeline, RETENTION_DAYS, configured: () => !!conf() };
