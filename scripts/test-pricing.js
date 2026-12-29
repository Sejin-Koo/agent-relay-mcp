// 단가표 읽기와 그림 환산 시험(외부 접속 없음 — Redis·가격표를 흉내 냄): node scripts/test-pricing.js
const assert = require("assert");
process.env.KV_REST_API_URL = "http://redis.test"; process.env.KV_REST_API_TOKEN = "t";
process.env.MCP_GATE_KEYS = ""; process.env.RELAY_PAGE_KEYS = "";
const DB = {}; let MD = "", mdFail = false, mdCalls = 0;
const run = ([op, k, ...a]) => {
  if (op === "SADD") { (DB[k] = DB[k] || new Set()).add(a[0]); return 1; }
  if (op === "SMEMBERS") return [...(DB[k] || [])];
  if (op === "HINCRBY") { const h = DB[k] = DB[k] || {}; h[a[0]] = String(Number(h[a[0]] || 0) + Number(a[1])); return 1; }
  if (op === "HSET") { (DB[k] = DB[k] || {})[a[0]] = a[1]; return 1; }
  if (op === "HGETALL") return Object.entries(DB[k] || {}).flat();
  if (op === "SET") { DB[k] = a[0]; return "OK"; }
  if (op === "GET") return DB[k] == null ? null : DB[k];
  return 1;
};
global.fetch = async (url, o) => {
  if (String(url).startsWith("http://redis.test")) { const cmds = JSON.parse(o.body); const out = cmds.map(c => ({ result: run(c) })); return { ok: true, status: 200, json: async () => out, text: async () => JSON.stringify(out) }; }
  mdCalls++; if (mdFail) return { ok: false, status: 503, text: async () => "" };
  return { ok: true, status: 200, text: async () => MD };
};
const table = (o, s, extra) => `# Pricing\n\n| Model | Base input tokens | 5m cache writes | Output tokens |\n| :-- | :-- | :-- | :-- |\n| Claude Opus 5.6 | $${o} / MTok | $5 / MTok | $20 / MTok |\n| Claude Opus 5.5 | $4 / MTok | $5 / MTok | $20 / MTok |\n| Claude Opus 4 ([retired](https://x.test/a)) | $15 / MTok | $18.75 / MTok | $75 / MTok |\n| Claude Sonnet 5.6 | $${s} / MTok<sup>3</sup> | $2.50 / MTok | $10 / MTok |\n| Claude Haiku 5.5 (for prompts up to 100,000 tokens) | $0.10 / MTok | $0.125 / MTok | $0.50 / MTok |\n| Claude Haiku 5.5 (for prompts over 100,000 tokens) | $0.50 / MTok | $0.6 / MTok | $2.5 / MTok |\n${extra || ""}\n## Batch\n\n| Model | Batch input |\n| :-- | :-- |\n| Claude Opus 5.6 | $1 / MTok |\n`;
const pricing = require("../lib/pricing"), usage = require("../lib/usage");
(async () => {
  assert.equal(pricing.modelId("claude-opus-5-6[1m]"), "claude-opus-5-6");
  assert.equal(pricing.modelId("claude-opus-4-20250514"), "claude-opus-4");
  assert.equal(pricing.modelId("claude-haiku-4-5-20251001"), "claude-haiku-4-5");
  assert.equal(pricing.modelId("Claude Opus 6"), "claude-opus-6");
  assert.equal(pricing.modelId("gpt-5"), "");
  assert.deepEqual(pricing.parse(table(4, 2)), { "claude-opus-5-6": 4, "claude-opus-5-5": 4, "claude-opus-4": 15, "claude-sonnet-5-6": 2, "claude-haiku-5-5": 0.1 });
  assert.throws(() => pricing.parse("| Model | Price |\n|--|--|\n| Claude Opus 5.6 | $4 |"));
  // 날짜별 단가·없는 모델·변경일
  const b = pricing.make({ last: { ok: true }, hist: [{ day: "2026-12-29", prices: { "claude-opus-5-6": 4, "claude-sonnet-5-6": 2 } }, { day: "2027-01-10", seen: "2027-01-03", prices: { "claude-opus-5-6": 5, "claude-sonnet-5-6": 2, "claude-opus-6": 6 } }] });
  assert.equal(b.at("claude-opus-5-6", "2026-12-15").usd, 4); assert.equal(b.at("claude-opus-5-6", "2027-01-09").usd, 4); assert.equal(b.at("claude-opus-5-6", "2027-01-10").usd, 5);
  assert.equal(b.at("claude-opus-6", "2027-01-01").usd, 6);
  const x = b.at("claude-opus-7", "2027-01-11"); assert.deepEqual([x.usd, x.exact, x.id], [6, false, "claude-opus-6"]);
  assert.deepEqual(b.change("claude-opus-5-6"), { from: "2027-01-10", prev: 4, seen: "2027-01-03" }); assert.deepEqual(b.change("claude-sonnet-5-6"), { from: "", prev: null, seen: "" });
  // 읽기 → 바뀐 날만 기록 → 실패하면 마지막 단가 유지
  MD = table(4, 2); let k = await pricing.book(); assert.equal(mdCalls, 1); assert.equal(k.latest["claude-opus-5-6"], 4);
  await pricing.book(); assert.equal(mdCalls, 1, "10분 안에는 다시 읽지 않음");
  mdFail = true; const f = await pricing.refresh(); assert.equal(f.ok, false); k = await pricing.book(); assert.equal(k.latest["claude-opus-5-6"], 4); assert.equal(k.last.ok, false); assert.ok(k.last.at);
  mdFail = false; MD = "형식 바뀜"; assert.equal((await pricing.refresh()).ok, false); assert.equal(Object.keys(DB["price:claude:hist"]).length, 1);
  MD = table(4, 2); assert.equal((await pricing.refresh()).ok, true);
  // 10분이 지난 뒤 열면 다시 읽고, 바뀐 단가는 '이전 확인일'과 함께 남긴다
  { const L = JSON.parse(DB["price:claude:last"]); L.try_at -= 11 * 60 * 1000; L.at = "2026-12-20 09:00"; DB["price:claude:last"] = JSON.stringify(L);
    const H = DB["price:claude:hist"], d0 = Object.keys(H)[0]; H["2026-12-01"] = H[d0]; delete H[d0];
    MD = table(5, 2); const n = mdCalls, z = await pricing.book(); assert.equal(mdCalls, n + 1); assert.equal(z.latest["claude-opus-5-6"], 5); assert.ok(!("_seen" in z.latest));
    assert.deepEqual(z.change("claude-opus-5-6"), { from: usage.kstDate(), prev: 4, seen: "2026-12-20" }); assert.equal(z.at("claude-opus-5-6", "2026-12-25").usd, 4);
    MD = table(4, 2); await pricing.refresh(); }
  // 그림 기록 → 모델별 환산
  const img = require("../lib/imgcount"), day = usage.kstDate(), png = (w, h) => { const q = Buffer.alloc(32); q[0] = 0x89; q[1] = 0x50; q.writeUInt32BE(w, 16); q.writeUInt32BE(h, 20); return { type: "image", data: q.toString("base64") }; };
  const put = async (who, ag, model) => { const r = await img.record(usage.pipeline, day, who, "agent", ag, "fetch_page", [png(1414, 2000)], 100); await usage.recordImageModel(day, who, ag, "fetch_page", model, r.tok); return r.tok; };
  const t = await put("koo", "legal", "claude-sonnet-5-6"); assert.equal(t, 3672);
  await put("koo", "legal", ""); await put("koo", "(미구분)", "claude-opus-5-6");
  await img.record(usage.pipeline, day, "koo", "account", "web-reader", "fetch_page", [png(1414, 2000)], 100);
  await usage.recordRunner("koo", "claude-opus-5-5");
  const rows = await usage.readImages(day, day); assert.equal(rows.length, 3); assert.equal(rows.reduce((s, r) => s + r.n, 0), 4);
  if (process.argv[2] !== "unit") {
    const mcp = require("../api/mcp.js"), rep = mcp._usageReport; assert.ok(rep, "_usageReport 노출 필요");
    const im = (await rep({ group_by: "images", from: day, to: day })).structuredContent.rows, L = im.find(r => r["에이전트"] === "legal");
    assert.equal(L["그림 장수"], 2); assert.equal(L["모델 확인 토큰"], 3672); assert.equal(L["환산 금액(USD)"], Math.round((3672 * 2 + 3672 * 4) / 1e6 * 1e4) / 1e4); assert.equal(L["적용 모델"], "Sonnet 5.6 50%, Opus 5.5(추정) 50%");
    const acc = im.find(r => r["경로"] === "계정"); assert.equal(acc["적용 모델"], "Opus 5.5(추정)"); assert.equal(acc["환산 금액(USD)"], 0.0147);
    const dy = (await rep({ group_by: "day_images", from: day, to: day })).structuredContent.rows; assert.equal(dy.length, 2);
    assert.ok(Math.abs(dy.reduce((s, r) => s + r["환산 금액(USD)"], 0) - im.reduce((s, r) => s + r["환산 금액(USD)"], 0)) < 0.0003);
    const mp = await rep({ group_by: "model_prices" }); assert.equal(mp.structuredContent.rows[0]["기준 모델"], "예"); assert.equal(mp.structuredContent.rows.find(r => r["최신 Sonnet"])["단가(USD/100만 토큰)"], 2);
    console.log(mp.content[0].text); console.log(im.map(r => JSON.stringify(r)).join("\n"));
  }
  console.log("단가·환산 시험 통과");
})().catch(e => { console.error(e); process.exit(1); });
