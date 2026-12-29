// 매일 한국시간 0시 10분(vercel.json crons, UTC 15:10) Claude API 가격표를 다시 읽는다(lib/pricing.js).
// CRON_SECRET이 있으면 Vercel이 보내는 Authorization만 받고, 없어도 한 시간 안에 읽었으면 건너뛴다.
const usage = require("../lib/usage");
const pricing = require("../lib/pricing");
module.exports = async (req, res) => {
  const send = (code, o) => { res.statusCode = code; res.setHeader("Content-Type", "application/json; charset=utf-8"); res.end(JSON.stringify(o)); };
  const secret = process.env.CRON_SECRET;
  if (secret && String(req.headers["authorization"] || "") !== `Bearer ${secret}`) return send(401, { ok: false, reason: "unauthorized" });
  if (!usage.configured()) return send(200, { ok: false, reason: "사용 기록 저장소가 설정되지 않았습니다" });
  try {
    const st = await pricing.read();
    if (st.last && Date.now() - (st.last.try_at || 0) < 3600 * 1000) return send(200, { ok: true, skipped: "최근 1시간 안에 이미 읽음" });
    const r = await pricing.refresh();
    return send(200, { ok: r.ok, at: r.at, reason: r.reason });
  } catch (e) { return send(200, { ok: false, reason: e.message }); }
};
