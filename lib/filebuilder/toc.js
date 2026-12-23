// 목차 쪽번호 맞추기 — 변환한 PDF의 쪽별 글에서 목차 항목(제목)이 실제로 있는 본문 쪽을 찾는다.
// 명령줄(build-file.js — LibreOffice 실측, --toc-from 변환한 PDF)과 업무 에이전트 중계 서버(Word → PDF 변환)가 함께 쓴다.
// Word 목차 쪽번호는 PAGEREF 필드라 데스크톱 Word는 열 때 갱신하지만, 변환기(마이크로소프트 웹·LibreOffice)는 넣어 둔 값을 그대로 찍는다.
// 그래서 한 번 변환해 실제 쪽을 재고, 그 값으로 Word를 다시 만들어 변환해야 PDF 목차가 맞는다.
const JSZip = require("jszip");
const norm = (t) => String(t == null ? "" : t).replace(/\s+/g, "");
const unxml = (t) => String(t).replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, "&");

// Word 파일의 목차 항목 [{text, page}] — 목차가 없으면 []
async function entries(docxBuf) {
  const z = await JSZip.loadAsync(docxBuf);
  const f = z.file("word/document.xml");
  if (!f) return [];
  const xml = await f.async("string"), out = [];
  if (!/fldCharType="begin"[^]*TOC \\o/.test(xml)) return out;
  xml.replace(/<w:hyperlink w:history="1" w:anchor="toc_\d+">([\s\S]*?)<\/w:hyperlink>/g, (m, b) => {
    const ts = (b.match(/<w:t[^>]*>([^<]*)<\/w:t>/g) || []).map(t => unxml(t.replace(/<[^>]+>/g, "")));
    out.push({ text: ts[0] || "", page: Number(ts[ts.length - 1]) || 0 });
    return "";
  });
  return out;
}

// 쪽별 글(순서대로)에서 항목마다 본문 쪽번호(목차 다음 쪽 = 1). 하나라도 못 찾으면 null
function headPages(ents, pageTexts) {
  const pages = pageTexts.map(norm);
  let last = -1;
  pages.forEach((p, i) => { if (p.slice(0, 40).indexOf("목차") >= 0) last = i; });
  if (last < 0 || !ents.length) return null;
  // 본문 시작 쪽: 본문 구역 바닥글이 '- 1/N -'인 첫 쪽(목차가 여러 쪽이면 둘째 쪽에는 '목차' 제목이 없어 바닥글로 가른다). 없으면 목차 다음 쪽
  let start = last + 1;
  for (let i = last + 1; i < pages.length; i++) if (/-1\/\d+-/.test(pages[i])) { start = i; break; }
  const body = start, res = [];
  for (const e of ents) {
    const t = norm(e.text); let pg = -1;
    for (let i = start; i < pages.length; i++) if (t && pages[i].indexOf(t) >= 0) { pg = i; break; }
    if (pg < 0) return null;
    res.push(pg - body + 1); start = pg;
  }
  return res;
}
module.exports = { entries, headPages, norm };
