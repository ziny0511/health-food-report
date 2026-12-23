// GitHub Pages 사이트 내용을 Claude 아티팩트용 단일 HTML 한 장으로 묶는다.
// 사용법: node scripts/build-artifact.mjs  →  artifact/dist/health-food-weekly.html
// 아티팩트는 페이지 간 이동·외부 fetch가 제한되므로 주차 목록, 각 주차 리포트 본문, 트렌드·심층 분석 데이터를 모두 페이지 안에 넣는다.

import { readFileSync, writeFileSync, readdirSync, mkdirSync, existsSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

const ROOT = join(dirname(fileURLToPath(import.meta.url)), "..");
const read = (p) => readFileSync(join(ROOT, p), "utf8");
// </script> 가 데이터 안에서 태그를 닫지 않도록 < 를 이스케이프
const embed = (v) => JSON.stringify(v).replace(/</g, "\\u003c");

// 주차 목록: index.html 의 <script type="application/json" id="weeks">
const weeksMatch = /<script type="application\/json" id="weeks">([\s\S]*?)<\/script>/.exec(read("index.html"));
if (!weeksMatch) throw new Error("index.html 에서 weeks 데이터를 찾지 못했습니다");
const weeks = JSON.parse(weeksMatch[1]);

// 각 주차 리포트: hero 부터 </main> 까지의 본문
const reports = {};
for (const w of weeks) {
  const html = read(w.file);
  const start = html.indexOf('<div class="wrap hero">');
  const end = html.indexOf("</main>");
  if (start < 0 || end < 0) throw new Error(`${w.file} 에서 본문 구간을 찾지 못했습니다`);
  reports[w.id] = html.slice(start, end + "</main>".length);
}

const dataDir = join(ROOT, "data");
const latestFile = (prefix) => {
  if (!existsSync(dataDir)) return null;
  const f = readdirSync(dataDir).filter((n) => n.startsWith(prefix) && n.endsWith(".json")).sort().pop();
  return f ? JSON.parse(readFileSync(join(dataDir, f), "utf8")) : null;
};
const trend = existsSync(join(dataDir, "trend-latest.json")) ? JSON.parse(read("data/trend-latest.json")) : null;
const deep = latestFile("deep-dive-");
// 홈쇼핑 편성: 엑셀에서 만든 데이터가 이 PC에 있을 때만 넣는다(원본 엑셀은 저장소에 올리지 않는다)
const shopping = existsSync(join(dataDir, "homeshopping", "page-data.json")) ? JSON.parse(read("data/homeshopping/page-data.json")) : null;

// 식약처 신고 제품: 이름을 번호로 바꿔 줄이고, 제품명이 같은 홈쇼핑 상품을 잇는다
const plain = (s) => s.replace(/\([^)]*\)|[^0-9A-Za-z가-힣]/g, "").toLowerCase();
const COMMON = /프로폴리스|젖산|액상|마시는|마그네슘|비타민|미네랄|멀티|올인원|루테인|지아잔틴|아스타잔틴|오메가3?|rtg|알티지|초임계|식물성|프로바이오틱스|유산균|리포좀|스피드샷|트리플샷|플러스|영양제|미니|프리미엄|다이어트|콘드로이친|콜라겐|밀크씨슬|보스웰리아|비오틴|스프레이|코엔자임|q10|맥스|뮤코다당|단백|포스파티딜세린|파워|그린|\d+iu|iu|[a-e]\d*|\d+|프로|골드|활력/gi;
function packFilings(f, shop) {
  const t = [], at = new Map(), ix = (s) => { if (!at.has(s)) { at.set(s, t.length); t.push(s); } return at.get(s); };
  const air = new Map(), names = (shop?.prod ?? []).map((p) => plain(p[0]));
  for (const a of shop?.air ?? []) air.set(a[4], [...(air.get(a[4]) ?? []), a[0]]);
  const rows = f.rows.map((r) => {
    const row = [r.d, r.n, ix(r.c), ix(r.s), r.g.map(ix), r.i.map(ix), r.v.map(ix), r.sp.map((z) => ix(`${z.no}|${z.nm}`)), r.x ?? 0], n = plain(r.n);
    if (!r.x && n.length >= 5 && n.replace(COMMON, "").length >= 2) { // 흔한 말로만 된 이름은 엉뚱한 상품과 이어지므로 뺀다
      const hit = names.map((x, k) => (x.includes(n) && air.has(k) ? k : -1)).filter((k) => k >= 0), days = hit.flatMap((k) => air.get(k)).sort();
      if (hit.length) row.push([shop.prod[hit[0]][1], days[0], days.length]);
    }
    return row;
  });
  return { at: f.fetchedAt, t, rows };
}
const filings = existsSync(join(dataDir, "mfds-filings.json")) ? packFilings(JSON.parse(read("data/mfds-filings.json")), shopping) : null;

const builtAt = new Date(Date.now() + 9 * 3600e3).toISOString().slice(0, 16).replace("T", " ") + " KST";
const out = read("artifact/template.html")
  .replace("__WEEKS__", () => embed(weeks))
  .replace("__REPORTS__", () => embed(reports))
  .replace("__TREND__", () => embed(trend))
  .replace("__DEEP__", () => embed(deep))
  .replace("__SHOPPING__", () => embed(shopping))
  .replace("__FILINGS__", () => embed(filings))
  .replace("__META__", () => embed({ builtAt }));

mkdirSync(join(ROOT, "artifact", "dist"), { recursive: true });
const dest = join(ROOT, "artifact", "dist", "health-food-weekly.html");
writeFileSync(dest, out);
console.log(`built ${dest} (${(out.length / 1024).toFixed(0)} KB, ${weeks.length} weeks, trend ${trend ? "yes" : "no"}, deep ${deep ? "yes" : "no"})`);

// 로그인·인터넷 없이 더블클릭으로 여는 단독 파일 (메일·사내 메신저 전달용).
// 아티팩트는 문서 골격을 자동으로 씌우지만 단독 파일은 직접 씌워야 표준 모드로 렌더링된다.
const standalone = `<!doctype html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<style>[hidden]{display:none!important}body{margin:0}img{max-width:100%}</style>
${out}
</html>
`;
const standaloneDest = join(ROOT, "artifact", "dist", `health-food-weekly-${weeks[0]?.id ?? "latest"}.html`);
writeFileSync(standaloneDest, standalone);
console.log(`built ${standaloneDest} (standalone)`);

// GitHub Pages 용 홈쇼핑 페이지. 검색엔진에는 나오지 않게 한다
if (shopping) {
  const page = readFileSync(join(ROOT, "artifact", "dist", `health-food-weekly-${Object.keys(reports).sort().pop()}.html`), "utf8");
  writeFileSync(join(ROOT, "homeshopping.html"), page.replace("<title>", '<meta name="robots" content="noindex,nofollow">\n<title>'));
  console.log("built homeshopping.html (GitHub Pages)");
}
