// 인자 안내(빠진 조건·잘린 범위) — 실행: node scripts/test-arg-notes.js
const assert = require("node:assert/strict");
const { argNotes, coerceArgs } = require("../lib/coerce.js");
const run = (schema, a, tool) => { const c = coerceArgs(schema, a, tool); return argNotes(schema, a, c.args); };
const S = { properties: { query: { type: "string" }, limit: { type: "integer", minimum: 1, maximum: 20 }, ymd: { type: "string", pattern: "^\\d{8}$" }, infoType: { type: "string", enum: ["single_all", "x"] } }, required: ["query"], additionalProperties: false };
assert.deepEqual(run(S, { query: "a", limit: 5 }), []);
assert.deepEqual(run(S, { q: "a", limit: "5", date: "2026-12-28" }), []);           // 이름·형식 변환은 알리지 않음
assert.match(run(S, { query: "a", limit: 200 })[0], /limit=200.*20/);
assert.match(run(S, { query: "a", region: "서울" })[0], /region="서울".*걸러진 결과가 아닙니다/);
assert.match(run(Object.assign({}, S, { additionalProperties: undefined }), { query: "a", region: "서울" })[0], /region/);
assert.deepEqual(run(Object.assign({}, S, { additionalProperties: true }), { query: "a", region: "서울" }), []);
assert.deepEqual(run({ properties: { corp_name: { type: "string" }, stock_code: { type: "string" } }, additionalProperties: false }, { query: "알서포트" }, "dart_search_corp_code"), []);
assert.deepEqual(run({ properties: { slug: { type: "string" }, domain: { type: "string" } }, additionalProperties: false }, { id: "qna:ifrs/SSI-35577" }, "get_qna"), []);
assert.deepEqual(run({ properties: { keywords: { type: "array", items: { type: "string" } }, mode: { type: "string" }, keyword: { type: "string" } }, additionalProperties: false }, { mode: "count", keyword: "건설" }, "dart_get_document_text"), []);
console.log("인자 안내: 통과");
