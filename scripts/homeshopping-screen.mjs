// 홈쇼핑트렌드 편성표 화면에서 18개 채널의 "식품 > 건강식품" 방송을 읽어 누적한다.
// 사용법: node scripts/homeshopping-screen.mjs [시작일] [종료일]
//   기본: 최근 7일 ~ 7일 뒤. 처음 한 번은 3개월 전부터 받는다.  예) node scripts/homeshopping-screen.mjs 2026-09-23
//  - 이 PC의 Edge/Chrome 을 숨김 모드로 띄워 화면에 표시된 내용만 읽는다.
//    서버 응답은 암호화되어 있으므로 해독하지 않는다. 로그인도 하지 않는다.
//  - 결과는 data/homeshopping/screen-days.json (.gitignore 대상, 공개 저장소에 올리지 않음).
//  - 다시 받은 날짜는 통째로 교체하므로 변경·취소된 예정 편성이 정리된다.
import { spawn } from "node:child_process";
import { readFileSync, writeFileSync, mkdirSync, mkdtempSync, existsSync, renameSync, rmSync } from "node:fs";
import { dirname, join } from "node:path";
import { tmpdir } from "node:os";
import { fileURLToPath } from "node:url";

const DIR = join(dirname(fileURLToPath(import.meta.url)), "..", "data", "homeshopping");
mkdirSync(DIR, { recursive: true });
const OUT = process.env.HS_OUT || join(DIR, "screen-days.json"); // HS_OUT: 시험하거나 나눠서 돌릴 때
const URL_ = "https://trend.hsmoa-ad.com/schedule";
const DAY = 864e5, GAP = 1500;
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const add = (d, n) => new Date(Date.parse(d) + n * DAY).toISOString().slice(0, 10);
const today = new Date(Date.now() + 9 * 36e5).toISOString().slice(0, 10);
// --links: 이미 모은 방송은 그대로 두고 상품 주소만 채운다
const LINKS = process.argv.includes("--links"); if (LINKS) process.argv.splice(process.argv.indexOf("--links"), 1);
const from = process.argv[2] || add(today, -7), to = process.argv[3] || add(today, 7);

const db = existsSync(OUT) ? JSON.parse(readFileSync(OUT, "utf8")) : {};
let bytes = 0; // 내려받은 양
const save = () => { writeFileSync(OUT + ".tmp", JSON.stringify(db)); renameSync(OUT + ".tmp", OUT); };

const exe = ["C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe", "C:/Program Files/Google/Chrome/Application/chrome.exe"].find(existsSync);
if (!exe) throw new Error("Edge 또는 Chrome 을 찾지 못했습니다");
const profile = mkdtempSync(join(tmpdir(), "hs-screen-"));
const proc = spawn(exe, ["--headless=new", "--remote-debugging-port=0", "--user-data-dir=" + profile, "--window-size=7000,6200", "--no-first-run", "--lang=ko-KR", "about:blank"], { stdio: "ignore" });

let ws, seq = 0, inflight = 0, blocked = 0;
const wait = new Map();
const cmd = (method, params = {}) => new Promise((ok, no) => { const id = ++seq; wait.set(id, { ok, no }); ws.send(JSON.stringify({ id, method, params })); });
async function js(expression) {
  const r = await cmd("Runtime.evaluate", { expression: `(async()=>{${expression}})()`, awaitPromise: true, returnByValue: true });
  if (r.exceptionDetails) throw new Error(r.exceptionDetails.exception?.description || r.exceptionDetails.text);
  return r.result.value;
}
async function key(k) {
  const vk = { Enter: 13, ArrowDown: 40 }[k];
  for (const type of ["keyDown", "keyUp"]) await cmd("Input.dispatchKeyEvent", { type, key: k, code: k, windowsVirtualKeyCode: vk, ...(k === "Enter" && type === "keyDown" ? { text: "\r" } : {}) });
}
async function until(fn, ms, what) {
  for (const t = Date.now(); Date.now() - t < ms; await sleep(250)) { const v = await fn(); if (v) return v; }
  throw new Error("시간 초과: " + what);
}
async function pick(label, want) {
  await until(() => js(`const b=document.querySelector('[aria-label="${label}"]');return !!b&&!b.disabled`), 20000, label);
  await js(`document.querySelector('[aria-label="${label}"]').focus()`);
  await key("Enter"); await sleep(700);
  for (let i = 0; i < 40; i++) {
    const cur = await js(`const o=document.querySelector('[role=option][data-highlighted]');return o?o.innerText.trim():''`);
    if (cur === want) { await key("Enter"); await sleep(1500); break; }
    await key("ArrowDown"); await sleep(80);
  }
  const got = await js(`return document.querySelector('[aria-label="${label}"]').innerText.trim()`);
  if (got !== want) throw new Error(`${label} 선택 실패: ${got}`);
}

const BOX = `const box=[...document.querySelectorAll('div')].find(e=>/overflow-x-scroll/.test(e.className)&&/overflow-y-scroll/.test(e.className));`;
const READ = BOX + `
const main=document.querySelector('main');
const m=/(\\d{4})년 (\\d+)월 (\\d+)일/.exec(main.innerText)||[];
const day=m[1]?m[1]+'-'+m[2].padStart(2,'0')+'-'+m[3].padStart(2,'0'):'';
const tail=(main.innerText.split('전체 방송 상품 수')[1]||'').trim().split(/\\s+/);
const nums=[];for(const t of tail){if(!/^[\\d,]+$/.test(t))break;nums.push(+t.replace(/,/g,''))}
if(!box)return{day,nums,cards:[],chs:[]};
box.style.height='1400px';box.style.maxHeight='none';
const chs=[...main.querySelectorAll('img')].filter(i=>/logo\\//.test(decodeURIComponent(i.src))).map(i=>i.alt).slice(-18);
const cards=[...box.querySelectorAll('[data-ga=schedule_card]')].map(k=>{
  const p=k.parentElement.parentElement.style,t=[...k.querySelectorAll('span,p')];
  const lk=(window.__lk=window.__lk||new Map()),lid=k.textContent+'|'+p.left+'|'+p.transform+'|'+day;
  if(!lk.has(lid)){let u='';const wo=window.open;window.open=a=>{u=String(a);return null};try{k.click()}finally{window.open=wo}
    const h=/hsmoa\\.com\\/product\\/([\\w.-]+)/.exec(u);if(h)lk.set(lid,h[1]);}
  const time=t.find(e=>/^오[전후] \\d\\d:\\d\\d~/.test(e.textContent)),nameP=k.querySelector('p'),bs=nameP&&nameP.querySelector('span');
  const br=bs?bs.textContent.trim():'';
  return{u:lk.get(lid),x:parseFloat(p.left),h:parseFloat(k.style.height),y:parseFloat((/translateY\\(([-\\d.]+)px/.exec(p.transform)||[])[1]),b:br,nm:nameP?nameP.textContent.slice(bs?bs.textContent.length:0).trim():'',t:time?time.textContent:'',p:time&&time.nextElementSibling?time.nextElementSibling.textContent.trim():''}});
return{day,nums,cards,chs};`;

function parse(r, d) {
  const items = [], seen = new Set();
  for (const c of r.cards) {
    const m = /^(오[전후]) (\d\d):(\d\d)~(\d\d):(\d\d)/.exec(c.t);
    const at = Math.round((c.y - 48) / 3.4); // 화면 위치(분). 전날·다음날 방송은 뺀다
    // 짧은 방송은 카드에 시간이 안 나오므로 위치와 높이로 계산한다(3.4px = 1분)
    const s = m ? (+m[2] % 12 + (m[1] === "오후" ? 12 : 0)) * 60 + +m[3] : ((at % 1440) + 1440) % 1440;
    if (Number.isNaN(s) || (!m && !(c.h > 0))) throw new Error("시간을 읽지 못함: " + JSON.stringify(c));
    if (at < -3 || (at < 3 && s > 720) || (at >= 1437 && s < 60)) continue;
    let e = m ? +m[4] % 12 * 60 + +m[5] : s + Math.round(c.h / 3.4); while (e <= s) e += 720;
    const ch = r.chs[Math.round((c.x - 8) / 360)];
    if (!ch) throw new Error("채널 위치를 알 수 없음: " + c.x);
    const f = (v) => String(Math.floor(v / 60) % 24).padStart(2, "0") + ":" + String(v % 60).padStart(2, "0");
    const it = { ch, s: f(s), e: f(e), b: /No brand names/i.test(c.b) ? "" : c.b, nm: c.nm, p: +c.p.replace(/[^\d]/g, "") || 0, ...(c.u ? { u: c.u } : {}) };
    const k = [ch, it.s, it.nm, it.b, it.p].join("|");
    if (!seen.has(k)) { seen.add(k); items.push(it); }
  }
  return items.sort((a, b) => a.s.localeCompare(b.s) || a.ch.localeCompare(b.ch));
}

try {
  const pf = join(profile, "DevToolsActivePort");
  await until(() => existsSync(pf) && readFileSync(pf, "utf8").includes("\n"), 20000, "브라우저 실행");
  const port = readFileSync(pf, "utf8").split("\n")[0].trim();
  const tab = (await (await fetch(`http://127.0.0.1:${port}/json`)).json()).find((t) => t.type === "page");
  ws = new WebSocket(tab.webSocketDebuggerUrl);
  await new Promise((ok, no) => { ws.onopen = ok; ws.onerror = no; });
  const live = new Set();
  ws.onmessage = (ev) => {
    const m = JSON.parse(ev.data);
    if (m.id) { const w = wait.get(m.id); wait.delete(m.id); m.error ? w.no(new Error(m.error.message)) : w.ok(m.result); return; }
    const p = m.params;
    if (m.method === "Network.requestWillBeSent" && /\/api\/trend\//.test(p.request.url)) live.add(p.requestId);
    if (m.method === "Network.responseReceived" && /\/api\/trend\//.test(p.response.url) && [403, 429].includes(p.response.status)) blocked = p.response.status;
    if (m.method === "Network.loadingFinished") bytes += p.encodedDataLength || 0;
    if (m.method === "Network.loadingFinished" || m.method === "Network.loadingFailed") live.delete(p.requestId);
    inflight = live.size;
  };
  await cmd("Network.enable"); await cmd("Page.enable");
  // 주소를 알아내려고 누른 것이 사이트의 클릭 통계에 섞이지 않게 한다
  await cmd("Network.setBlockedURLs", { urls: ["*google-analytics.com*", "*googletagmanager.com*"] });
  await cmd("Emulation.setDeviceMetricsOverride", { width: 7000, height: 6200, deviceScaleFactor: 1, mobile: false });
  await cmd("Page.navigate", { url: URL_ });
  await pick("1차 카테고리", "식품");
  await pick("2차 카테고리", "건강식품");

  let cur = (await js(READ)).day, bad = [];
  // 날짜 띠는 15일치만 보이므로 목표일이 띠 안에 들어올 때까지 이전 주/다음 주로 옮긴다
  const strip = () => js(`return [...document.querySelectorAll('[data-ga="schedule_date"]')].map(x=>x.innerText.trim())`);
  let head = add(cur, -7);
  const go = async (d) => {
    for (let i = 0; i < 40; i++) {
      const s = await strip();
      if (+s[0] !== +head.slice(8)) throw new Error(`날짜 띠가 예상과 다름: ${s[0]} / ${head}`);
      const pos = Math.round((Date.parse(d) - Date.parse(head)) / DAY);
      if (pos >= 0 && pos < s.length) {
        await js(`document.querySelectorAll('[data-ga="schedule_date"]')[${pos}].click()`);
        await until(async () => (await js(READ)).day === d, 15000, d);
        cur = d; return;
      }
      const back = pos < 0;
      await js(`document.querySelector('[data-ga=${back ? "schedule_week_prev" : "schedule_week_next"}]').click()`);
      await until(async () => (await strip())[0] !== s[0], 8000, "날짜 띠 이동");
      await sleep(500);
      const n = await strip(); // 옮겨진 만큼(며칠인지)을 첫 날짜로 역산한다
      let k = 1; while (k < 28 && +add(head, back ? -k : k).slice(8) !== +n[0]) k++;
      head = add(head, back ? -k : k);
    }
    throw new Error("날짜를 찾지 못함 " + d);
  };
  for (let d = from; d <= to; d = add(d, 1)) {
    if (LINKS && (!db[d] || db[d].items.every((i) => i.u))) continue;
    if (d !== cur) await go(d);
    let items, total;
    for (let again = 0; again < 3; again++) { // 덜 로드된 날은 옆 날짜에 갔다가 돌아와 다시 읽는다
      if (again) { await sleep(GAP); await go(add(d, d > add(today, -80) ? -1 : 1)); await sleep(GAP); await go(d); }
      // 아래로 내려야 다음 시간대가 로드되므로, 위에서 아래로 훑으며 보인 카드를 모은다
      let r; const got = new Map();
      for (let pass = 0; pass < 3; pass++) {
        for (let top = 0; top <= 4000; top += 800) {
          await js(`${BOX}if(box)box.scrollTop=${top}`);
          let last = "", same = 0;
          for (let i = 0; i < 80 && same < 3; i++) { // 요청이 끝나고 내용이 그대로면 다음으로
            await sleep(200); r = await js(READ);
            if (blocked) throw new Error("사이트가 접근을 제한함 " + blocked);
            for (const c of r.cards) got.set([c.x, c.y, c.nm, c.b, c.p].join("|"), c);
            const k = got.size + "/" + r.nums[0]; same = k === last && !inflight ? same + 1 : 0; last = k;
          }
        }
        r.cards = [...got.values()];
        if (parse(r, d).length >= r.nums[0]) break;
      }
      items = parse(r, d); total = r.nums[0] ?? -1;
      if (Math.abs(items.length - total) <= 1) break; // 자정에 걸친 방송 때문에 1건은 다를 수 있다
    }
    if (LINKS) {
      const id = (i) => [i.ch, i.s, i.nm, i.b].join("|"), m = new Map(items.filter((i) => i.u).map((i) => [id(i), i.u]));
      for (const i of db[d].items) if (!i.u && m.has(id(i))) i.u = m.get(id(i));
      save(); console.log(d, `방송 ${db[d].items.length}`, `주소 ${db[d].items.filter((i) => i.u).length}`);
      await sleep(GAP); continue;
    }
    if (items.length < total - 1 && db[d]?.items.length > items.length) {
      bad.push(`${d} 덜 읽혀서 기존 ${db[d].items.length}건을 유지 (표시 ${total} / 읽음 ${items.length})`);
      await sleep(GAP); continue;
    }
    if (Math.abs(items.length - total) > 1) bad.push(`${d} 화면 표시 ${total} / 읽음 ${items.length}`);
    db[d] = { total, at: new Date().toISOString(), items };
    if (+d.slice(8) % 5 === 0) { save(); }
    console.log(d, `표시 ${total}`, `읽음 ${items.length}`);
    await sleep(GAP);
  }
  save();
  const all = Object.values(db).flatMap((v) => v.items);
  console.log(`내려받은 양: ${(bytes / 1048576).toFixed(1)}MB`);
  console.log(`완료: ${Object.keys(db).length}일, 방송 ${all.length}건, 채널 ${new Set(all.map((i) => i.ch)).size}곳`);
  if (bad.length) console.log("개수가 다른 날:\n" + bad.join("\n"));
} catch (e) { save(); console.log("중단: " + e.message); process.exitCode = 1; }
finally { try { await cmd("Browser.close"); } catch {} proc.kill(); await sleep(800); try { rmSync(profile, { recursive: true, force: true }); } catch {} process.exit(); }
