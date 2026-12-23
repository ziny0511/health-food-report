// 식약처 건강기능식품 품목제조신고(식품안전나라 C003)를 받아 data/mfds-filings.json 에 누적한다.
// 사용: node scripts/mfds-filings.mjs [시작일 YYYY-MM-DD]   (없으면 마지막 저장분보다 21일 앞부터 다시 받아 정정분까지 반영)
// 키: 저장소 밖 ../foodsafety.env 의 FOODSAFETY_API_KEY. 화면·파일에 출력하지 않는다.
import { readFileSync, writeFileSync, existsSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

const ROOT = join(dirname(fileURLToPath(import.meta.url)), "..");
const DUMP = process.env.MFDS_DUMP; // 분류를 고칠 때 원문을 보려고 저장하는 경로(평소에는 쓰지 않음)
const OUT = join(ROOT, "data", "mfds-filings.json");
const KEY = /FOODSAFETY_API_KEY\s*=\s*["']?([^\s"']+)/.exec(readFileSync(join(ROOT, "..", "foodsafety.env"), "utf8"))?.[1];
if (!KEY) throw new Error("foodsafety.env 에 키가 없습니다");

// 기능성 문구로 나누는 구분. 비타민·미네랄의 '…에 필요' 문구에 걸리지 않게 적는다
const TAGS = [
  ["관절·연골", /관절|연골/], ["장 건강", /유산균\s*증식|유익균|배변|장\s*건강|장내/], ["체지방", /체지방/],
  ["혈당", /혈당/], ["혈행·콜레스테롤", /혈행|중성\s*지[질방]|콜레스테롤|혈액\s*흐름/], ["혈압", /혈압/],
  ["눈", /눈\s*건강|건조한\s*눈|눈의\s*피로|황반/], ["간", /간\s*건강|알[코콜]+올성/],
  ["피부", /피부\s*(보습|건강에|탄력)|자외선/], ["면역", /면역력|면역\s*기능\s*(증진|개선)|면역\s*과민|과민\s*(면역|반응)|면역\s*조절/],
  ["수면·긴장", /수면|긴장/], ["인지·기억력", /인지|기억력/], ["여성·갱년기", /갱년기\s*여성|월경|질\s*건강/],
  ["남성·전립선", /전립선|갱년기\s*남성|정자/], ["근력·운동", /근력|운동|지구력|단백질\s*보충/], ["위", /위\s*(건강|점막|불편)/],
  ["호흡기·코", /기관지|코\s*상태/], ["구강", /구강|치아우식|잇몸|치[은주]/], ["피로", /피로\s*(개선|회복)/], ["뼈", /골밀도|뼈\s*건강/],
  ["다리 부기", /다리\s*부[기종]|부종/], ["요로", /요로/], ["모발", /모발/], ["어린이 성장", /키\s*성장/],
];
// [원료 이름, 원재료명 패턴, 신고된 기능성 문구 패턴, (있으면) 기준·규격의 함량 항목 패턴] 모두 맞을 때만 센다 (부원료로만 들어간 것은 빼려고)
const RAW = [
  ["프로바이오틱스", /lacto|bifido|strepto|entero|limosi|lacti|유산균|프로바이오틱스/i, /유산균\s*증식|프로바이오틱스\s*수/],
  ["홍삼", /홍삼/, /면역력|피로/], ["인삼", /인삼/, /면역력|피로/],
  ["오메가3(EPA·DHA)", /EPA|DHA|오메가/i, /중성\s*지[질방]|건조한\s*눈/],
  ["루테인·지아잔틴", /루테인|지아잔틴|마리골드/, /황반|눈/], ["아스타잔틴", /헤마토코쿠스|아스타잔틴/, /눈의\s*피로/], ["빌베리", /빌베리/, /눈/],
  ["MSM", /MSM|엠에스엠|메틸설포닐|디메틸설폰/i, /관절/], ["글루코사민·NAG", /글루코사민/, /관절/], ["콘드로이친(뮤코다당·단백)", /뮤코다당|콘드로이/, /관절/],
  ["보스웰리아", /보스웰리아/, /관절/], ["초록입홍합", /초록입\s*홍합/, /관절/], ["난각막", /난각막/, /관절/],
  ["가르시니아", /가르시니아/, /체지방/], ["녹차추출물", /녹차/, /체지방/], ["밀크씨슬", /밀크\s*씨슬|밀크시슬|실리마린/, /간\s*건강/],
  ["바나바잎", /바나바/, /혈당/], ["난소화성말토덱스트린", /난소화성/, /혈당|배변|중성/], ["차전자피", /차전자피/, /배변|콜레스테롤/], ["프락토올리고당", /프락토올리고당/, /유익균/],
  ["쏘팔메토", /쏘팔메토|소팔메토/, /전립선/], ["은행잎", /은행잎/, /기억력|혈행/, /플라보놀|은행잎|깅코|징코/i], ["포스파티딜세린", /포스파티딜세린/, /인지/], ["테아닌", /테아닌/, /긴장/],
  ["홍국", /홍국/, /콜레스테롤/], ["폴리코사놀", /폴리코사놀|왁스알코올/, /콜레스테롤/], ["코엔자임Q10", /코엔자임|유비퀴논|co\s*q\s*10/i, /항산화|혈압/, /코엔자임|유비퀴논|co\s*q\s*10/i], ["감마리놀렌산", /감마리놀렌|달맞이/, /월경|콜레스테롤|면역과민/],
  ["프로폴리스", /프로폴리스/, /구강|항산화/], ["히알루론산", /히알루론/, /보습/], ["콜라겐", /콜라겐/, /피부\s*(보습|건강에|탄력)|자외선/], ["엘라스틴", /엘라스틴/, /피부/],
  ["단백질", /단백/, /단백질\s*보충|근육,\s*결합조직/], ["알로에", /알로에/, /피부|면역력|배변|장\s*건강/], ["클로렐라·스피루리나", /클로렐라|스피루리나/, /피부건강|항산화|면역/],
  ["옥타코사놀", /옥타코사놀/, /지구력/], ["아쉬아간다", /아쉬[아와]간다/, /긴장/],
];
const VIT = [["비타민B군", /비타민\s*B\s*(1|2|6|12)\b|비타민\s*B\s*(1|2|6|12)[^0-9]|나이아신|판토텐산|엽산|비오틴/i], ["비타민C", /비타민\s*C/i], ["비타민D", /비타민\s*D/i], ["비타민E", /비타민\s*E/i], ["비타민A", /비타민\s*A|베타카로틴/i], ["비타민K", /비타민\s*K/i],
  ["마그네슘", /마그네슘/], ["아연", /아연/], ["칼슘", /칼슘/], ["철", /(^|[^가-힣])철(분)?\s*[:：]/m], ["셀렌", /셀레?[늄렌]/], ["망간", /망간/]];

function compact(x) {
  const raw = x.RAWMTRL_NM ?? "", fn = x.PRIMARY_FNCLTY ?? "", std = x.STDR_STND ?? "", both = raw + "\n" + fn;
  const sp = new Map(); // 개별인정형: 이름 뒤에 붙은 (제2025-55호) 번호로 찾는다
  for (const m of both.matchAll(/([^,\[\]\n:：]{2,60}?)\s*[(\[]?\s*제\s*(20\d\d)\s*[-–]\s*(\d+)\s*호/g)) {
    const no = `${m[2]}-${+m[3]}`, nm = m[1].replace(/\(?기능성\s*원료\s*인정서?.*$/, "").replace(/^[\s\-•·①-⑳\d.)(]+(?=[가-힣A-Za-z])/, "").replace(/[\s(]+$/, "").trim();
    if (!sp.has(no) || sp.get(no).length < nm.length) sp.set(no, nm);
  }
  const amounts = std.split(/\r?\n/).filter((l) => l.includes("표시량")).join("\n") || std;
  return {
    no: x.PRDLST_REPORT_NO, d: x.PRMS_DT.replace(/(\d{4})(\d\d)(\d\d)/, "$1-$2-$3"), n: x.PRDLST_NM.replace(/\s+/g, " ").trim(), c: x.BSSH_NM.replace(/\s+/g, " ").trim(), s: x.PRDT_SHAP_CD_NM,
    g: TAGS.filter(([, r]) => r.test(fn)).map(([t]) => t), i: RAW.filter(([n, r, f, a]) => r.test(raw) && f.test(n === "프로바이오틱스" ? fn + std : fn) && (!a || a.test(std))).map(([t]) => t), v: VIT.filter(([, r]) => r.test(amounts)).map(([t]) => t),
    sp: [...sp].map(([no, nm]) => ({ no, nm })), ...(/수출/.test(x.PRDLST_NM) ? { x: 1 } : {}),
  };
}

const old = existsSync(OUT) ? JSON.parse(readFileSync(OUT, "utf8")).rows : [];
const minus = (d, n) => new Date(Date.parse(d) - n * 864e5).toISOString().slice(0, 10);
const from = process.argv[2] ?? (old.length ? minus(old[0].d, 21) : "2025-12-29");
const got = new Map(), rawRows = [];
for (let a = 1; ; a += 1000) {
  let body;
  for (let t = 1; ; t++) {
    try {
      const r = await fetch(`http://openapi.foodsafetykorea.go.kr/api/${KEY}/C003/json/${a}/${a + 999}/PRMS_DT=${from.replace(/-/g, "")}`, { signal: AbortSignal.timeout(60000) });
      body = JSON.parse(await r.text()).C003;
      if (body.RESULT?.CODE === "INFO-500") throw new Error("INFO-500"); // 같은 키의 앞 요청이 아직 끝나지 않음(한 번에 하나만 받는다)
      break;
    } catch (e) { if (t === 4) throw new Error("식품안전나라 응답 실패: " + e.name + (e.message === "INFO-500" ? " INFO-500" : "")); await new Promise((r) => setTimeout(r, 3000 * t)); }
  }
  if (body.RESULT?.CODE !== "INFO-000") { if (body.RESULT?.CODE === "INFO-200") break; throw new Error("식품안전나라: " + body.RESULT?.CODE + " " + body.RESULT?.MSG); }
  for (const x of body.row) { got.set(x.PRDLST_REPORT_NO, compact(x)); if (DUMP) rawRows.push(x); }
  if (body.row.length < 1000) break;
}
if (DUMP) writeFileSync(DUMP, JSON.stringify(rawRows));
if (!got.size) throw new Error("받은 신고가 없어 파일을 그대로 둡니다");
const all = new Map(old.map((r) => [r.no, r])); let added = 0;
for (const [k, v] of got) { if (!all.has(k)) added++; all.set(k, v); }
const rows = [...all.values()].sort((a, b) => b.d.localeCompare(a.d) || a.no.localeCompare(b.no));
writeFileSync(OUT, JSON.stringify({ source: "식품의약품안전처 식품안전나라 건강기능식품 품목제조신고(원재료)", fetchedAt: new Date(Date.now() + 9 * 3600e3).toISOString().slice(0, 16).replace("T", " "), rows }).replace(/\{"no"/g, '\n{"no"'));
console.log(`신고 ${rows.length}건 저장 (새로 ${added}건, ${from}부터 ${got.size}건 받음, 최신 ${rows[0].d})`);
