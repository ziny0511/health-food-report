// 홈쇼핑 편성 매일 갱신 (윈도우 작업 스케줄러가 실행한다. Claude 없이 돈다)
//   수집 → 엑셀 반영 → 숫자 점검 → 식약처 신고 받기 → 페이지 만들기 → OneDrive 복사 → GitHub 올리기
// 사용법: node scripts/homeshopping-daily.mjs [--force]
//   오늘 이미 끝냈으면 바로 끝난다(--force: 다시 한다). 실패하면 다음 시간에 못 한 단계부터 다시 한다.
// 기록: data/homeshopping/daily.log   상태: data/homeshopping/daily-state.json
import { spawnSync } from "node:child_process";
import { appendFileSync, copyFileSync, existsSync, mkdirSync, openSync, closeSync, readdirSync, readFileSync, rmSync, statSync, writeFileSync } from "node:fs";
import { homedir } from "node:os";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

const ROOT = join(dirname(fileURLToPath(import.meta.url)), "..");
const DIR = join(ROOT, "data", "homeshopping");
const ONEDRIVE = process.env.HS_ONEDRIVE || join(homedir(), "OneDrive", "건기식 위클리");
const PY = process.env.HS_PYTHON || "python";
const MAX_TRY = 4; // 하루에 사이트를 읽는 횟수
const PAGE = join(DIR, "page-data.json"), XLSX = join(DIR, "homeshopping_health_food_raw.xlsx"), STATE = join(DIR, "daily-state.json");
const LOG = join(DIR, "daily.log"), LOCK = join(DIR, "daily.lock");
const DAY = 864e5, kst = (t = Date.now()) => new Date(t + 9 * 36e5).toISOString();
const today = kst().slice(0, 10), add = (d, n) => new Date(Date.parse(d) + n * DAY).toISOString().slice(0, 10);
const log = (m) => { const l = `${kst().slice(0, 16).replace("T", " ")} ${m}`; console.log(l); appendFileSync(LOG, l + "\n"); };
const json = (f) => JSON.parse(readFileSync(f, "utf8"));
class Stop extends Error {}

function run(name, cmd, args, minutes) {
  const r = spawnSync(cmd, args, { cwd: ROOT, encoding: "utf8", timeout: minutes * 6e4, windowsHide: true, maxBuffer: 1 << 26, env: { ...process.env, PYTHONDONTWRITEBYTECODE: "1", GIT_TERMINAL_PROMPT: "0", GCM_INTERACTIVE: "never" } });
  const out = ((r.stdout || "") + (r.stderr || "")).trim();
  if (r.error || r.status !== 0) throw new Stop(`${name} 실패: ${(r.error ? r.error.message + " " : "") + out.slice(-400)}`);
  return out;
}
const git = (...a) => run("git " + a[0], "git", a, 3);

// 엑셀 계산이 저장되지 않았거나 수집이 크게 빠지면 숫자가 갑자기 줄어든다
// 엑셀에서 '제외'한 상품이 늘었으면 줄어드는 것이 정상이라 느슨하게 본다
function check(now, old, excluded) {
  const cnt = (p) => ({ air: p.air.length, counted: p.air.filter((a) => a[6]).length, prod: p.prod.length, linked: p.link.filter((k) => k >= 0).length, known: p.prod.filter((x) => x[2] !== "미확인").length });
  const n = cnt(now), o = old && cnt(old), bad = [];
  if (o) for (const k of Object.keys(n)) if (n[k] < o[k] * (excluded ? 0.6 : 0.97)) bad.push(`${k} ${o[k]}→${n[k]}`);
  const ahead = new Set(now.air.filter((a) => a[0] > today).map((a) => a[0])).size;
  if (ahead < 3) bad.push(`예정 방송이 ${ahead}일치뿐`);
  if (now.ch.length < 15) bad.push(`채널 ${now.ch.length}곳뿐`);
  if (bad.length) throw new Stop("숫자가 이상해 올리지 않음: " + bad.join(", "));
  return n;
}

function push() {
  if (git("rev-parse", "--abbrev-ref", "HEAD") !== "main") throw new Stop("main 브랜치가 아니라 올리지 않음");
  git("fetch", "-q", "origin", "main");
  git("add", "homeshopping.html");
  if (spawnSync("git", ["diff", "--cached", "--quiet", "--", "homeshopping.html"], { cwd: ROOT, windowsHide: true }).status)
    git("commit", "-q", "-m", `Update home shopping schedule ${today}`, "--", "homeshopping.html");
  // 다른 작업이 아직 올리지 않은 커밋까지 딸려 올라가지 않게 한다
  const others = git("log", "--format=", "--name-only", "origin/main..HEAD").split("\n").filter((f) => f && f !== "homeshopping.html");
  if (others.length) throw new Stop("아직 올리지 않은 다른 변경이 있어 올리지 않음: " + [...new Set(others)].slice(0, 5).join(", "));
  if (git("rev-list", "--count", "HEAD..origin/main") !== "0") git("pull", "-q", "--rebase", "origin", "main");
  git("push", "-q", "origin", "main");
}

const st = existsSync(STATE) ? json(STATE) : {};
const save = () => writeFileSync(STATE, JSON.stringify(st, null, 1));
if (st.done === today && !process.argv.includes("--force")) process.exit(0);
if (process.argv.includes("--force")) { st.collected = ""; st.tries = 0; }
if (existsSync(LOCK) && Date.now() - statSync(LOCK).mtimeMs < 40 * 6e4) { console.log("이미 실행 중"); process.exit(0); }
writeFileSync(LOCK, String(process.pid));

try {
  if (st.day !== today) { st.day = today; st.tries = 0; }
  if (st.collected !== today) {
    if (st.tries >= MAX_TRY) process.exitCode = 1;
    else {
      st.tries++; save();
      const last = Object.values(json(join(DIR, "screen-days.json"))).map((v) => v.at).sort().pop(); // 오래 쉬었으면 마지막 수집일부터
      const from = [add(today, -7), kst(Date.parse(last)).slice(0, 10)].sort()[0];
      const out = run("편성 수집", process.execPath, ["scripts/homeshopping-screen.mjs", from, add(today, 7)], 25);
      const warn = out.split("개수가 다른 날:")[1];
      if (warn) log("참고: 덜 읽힌 날 " + warn.trim().replace(/\n/g, " / "));
      st.collected = today; save();
    }
  }
  if (st.collected === today) {
    try { closeSync(openSync(XLSX, "r+")); } catch { throw new Stop("엑셀 원본이 열려 있어 건너뜀. 닫아 두면 다음 시간에 다시 한다"); }
    const bdir = join(DIR, "backup"); mkdirSync(bdir, { recursive: true }); // 엑셀 원본을 날짜별로 7개 보관
    const b = join(bdir, `homeshopping_health_food_raw_${today}.xlsx`); if (!existsSync(b)) copyFileSync(XLSX, b);
    for (const f of readdirSync(bdir).filter((f) => /^homeshopping_health_food_raw_\d{4}-\d\d-\d\d\.xlsx$/.test(f)).sort().slice(0, -7)) rmSync(join(bdir, f));

    const old = existsSync(PAGE) ? readFileSync(PAGE, "utf8") : "";
    let n;
    try {
      const out = run("엑셀 반영", PY, ["-W", "ignore", "scripts/homeshopping_excel.py"], 8);
      if (out.includes("엑셀 계산을 저장하지 못했습니다")) throw new Stop("엑셀 계산을 저장하지 못함");
      const skip = +(/제외 (\d+)/.exec(out)?.[1] ?? 0);
      n = check(json(PAGE), old && JSON.parse(old), skip > (st.skip ?? 39));
      st.skip = skip;
    } catch (e) { if (old) writeFileSync(PAGE, old); throw e; } // 이상한 값이 다른 작업에 쓰이지 않게 되돌린다
    // 신고 자료는 못 받아도 지난 자료로 페이지를 만들고, 다음 날 21일 전부터 다시 받아 메운다
    try { log(run("식약처 신고 받기", process.execPath, ["scripts/mfds-filings.mjs"], 6)); } catch (e) { log("참고: " + e.message); }
    run("페이지 만들기", process.execPath, ["scripts/build-artifact.mjs"], 2);
    const dist = join(ROOT, "artifact", "dist"), f = readdirSync(dist).filter((x) => /^health-food-weekly-\d{4}-W\d\d\.html$/.test(x)).sort().pop();
    if (existsSync(ONEDRIVE)) copyFileSync(join(dist, f), join(ONEDRIVE, f)); else log("참고: OneDrive 폴더가 없어 복사하지 않음");
    push();
    st.done = today; save();
    log(`완료: 방송 ${n.air}건, 상품 ${n.prod}개, 성분 미확인 ${n.prod - n.known}개`);
  }
} catch (e) { log(e instanceof Stop ? e.message : "오류: " + e.stack); process.exitCode = 1; }
finally { rmSync(LOCK, { force: true }); }
