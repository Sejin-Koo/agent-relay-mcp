// 도구를 고치거나 열고 닫을 때, 그 도구를 언급한 에이전트 지침·도구 안내 문장을 모두 보여 준다.
//   node scripts/tool-mentions.js <도구 이름>…        — 사람이 읽는 목록
//   node scripts/tool-mentions.js --json <도구 이름>…  — 자동 점검(agent-relay-monitor)용
const cat = require("../lib/agents.json");
const { mentions } = require("./guide-lint");
const argv = process.argv.slice(2), json = argv.includes("--json"), tools = argv.filter(a => !a.startsWith("--"));
if (!tools.length) { console.error("쓰는 법: node scripts/tool-mentions.js [--json] <도구 이름>…"); process.exit(2); }
const out = tools.map(t => mentions(cat, t));
if (json) console.log(JSON.stringify(out));
else for (const m of out) {
  console.log(`■ ${m.tool} — 언급한 에이전트 ${m.agents.length}개(${m.agents.join(", ") || "없음"}), 배정만 ${m.assigned.length}개(${m.assigned.join(", ") || "없음"})`);
  for (const h of m.hits) console.log(`  [${h.where}] ${h.text.slice(0, 260)}`);
}
