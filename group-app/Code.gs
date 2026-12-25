/**
 * 모둠 평가 설계 실습 서버 (Google Apps Script)
 * - 스프레드시트의 [확장 프로그램 > Apps Script]에 붙여 넣고 웹 앱으로 배포 (실행: 나, 액세스: 모든 사용자)
 * - 모둠 하나가 문서 하나. 칸(key)마다 고친 차례(rev)를 적어 두고, 화면이 몇 초마다 달라진 칸만 받아 감
 * - 같은 칸을 동시에 고치면 늦게 온 쪽을 받지 않고 지금 내용을 돌려줌 → 화면이 두 글을 합쳐서 다시 보냄
 * - 빠르게 주고받는 내용은 캐시에, 15초마다 '모둠' 시트에 한 모둠당 한 줄로 저장
 * - 코드를 바꾼 뒤에는 [배포 > 배포 관리 > 연필 > 버전: 새 버전 > 배포] (주소는 그대로)
 * - 아래 표시는 이 스크립트가 붙어 있는 스프레드시트 하나만 다루게 권한을 줄임
 * @OnlyCurrentDoc
 */
const CODES = ["q1", "q2", "q3", "q4", "q5", "q6", "q7", "q8", "q9", "test"];   // 연수 코드 (연수마다 다른 코드를 쓰면 기록이 나뉨)
const GROUPS = 12;
const SHEET = "모둠";
const HEAD = ["저장 시각", "연수 코드", "모둠", "모둠원", "성취기준", "평가 요소", "유형·배점", "발문", "자료", "조건", "써 본 답안", "탐구 질문", "질문 초점", "떠오른 질문", "데이터1", "데이터2", "데이터3"];
const DATA_COL = 15, CHUNK = 45000, VAL_MAX = 8000, DOC_MAX = 70000, FLUSH_MS = 15000, TTL = 21600;

function doGet(){ return out_({ ok:true, msg:"모둠 평가 설계 실습 서버가 작동 중입니다." }); }
function doPost(e){
  let r;
  try {
    const p = JSON.parse(e.postData.contents);
    if (CODES.indexOf(p.code) < 0) throw new Error("연수 코드를 다시 확인해 주세요.");
    r = p.a === "sync" ? sync_(p) : p.a === "all" ? all_(p) : { ok:false, error:"알 수 없는 요청이에요." };
  } catch (err) { r = { ok:false, error:String(err && err.message || err) }; }
  return out_(r);
}
function out_(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ===== 주고받기 ===== */
function sync_(p){
  const g = Number(p.g), id = String(p.id || ""), name = String(p.name || "").trim().slice(0, 12), now = Date.now();
  if (!(g >= 1 && g <= GROUPS && g % 1 === 0)) throw new Error("모둠 번호를 다시 골라 주세요.");
  if (!/^[a-z0-9]{6,16}$/.test(id) || !name) throw new Error("이름을 써 주세요.");
  const ops = (Array.isArray(p.ops) ? p.ops : []).slice(0, 80).filter(o => o && /^[a-z][a-z0-9.]{0,40}$/i.test(o.k) && typeof o.v === "string" && o.v.length <= VAL_MAX);
  let doc = cached_(p.code, g), save = false, full = false;
  if (!doc || ops.length || doc.m[id] !== name || (doc.d && (p.bye || now - doc.fl > FLUSH_MS))) {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(12000)) throw new Error("잠시 붐벼요. 곧 다시 보내요.");
    try {
      doc = load_(p.code, g);
      if (doc.m[id] !== name) { doc.m[id] = name; doc.d = 1; }
      let size = JSON.stringify(doc.f).length;
      const rev = doc.v + 1; let hit = false;
      ops.forEach(o => {
        const cur = doc.f[o.k];
        if (cur && cur[0] === o.v) return;
        if (cur && cur[1] > Number(o.b || 0)) return;   // 그사이 다른 사람이 고침: 화면이 합쳐서 다시 보냄
        const grow = o.v.length - (cur ? cur[0].length : 0);
        if (grow > 0 && size + grow > DOC_MAX) { full = true; return; }
        size += grow; doc.f[o.k] = [o.v, rev]; hit = true;
      });
      if (hit) { doc.v = rev; doc.d = 1; }
      if (doc.d && (p.bye || now - doc.fl > FLUSH_MS)) { doc.fl = now; doc.d = 0; save = true; }
      put_(p.code, g, doc);
    } finally { lock.releaseLock(); }
    if (save) write_(p.code, g, doc);
  }
  const reset = Number(p.since || 0) > doc.v, since = reset ? 0 : Number(p.since || 0), ch = {};
  Object.keys(doc.f).forEach(k => { if (doc.f[k][1] > since) ch[k] = doc.f[k]; });
  return { ok:true, v:doc.v, reset:reset, full:full, ch:ch, who:who_(p, g, id, name, doc, now) };
}
/* 지금 들어와 있는 모둠원과 쓰고 있는 칸 (20초 동안 소식이 없으면 나간 것으로 봄) */
function who_(p, g, id, name, doc, now){
  const c = CacheService.getScriptCache(), pre = "p|" + p.code + "|" + g + "|";
  if (p.bye) c.remove(pre + id);
  else c.put(pre + id, JSON.stringify({ n:name, s:Number(p.step) || 0, f:String(p.focus || "").slice(0, 41), t:now }), 60);
  const all = c.getAll(Object.keys(doc.m).slice(-30).map(x => pre + x));
  return Object.keys(all).map(k => { const o = JSON.parse(all[k]); return { id:k.slice(pre.length), n:o.n, s:o.s, f:o.f, t:o.t }; }).filter(o => now - o.t < 20000 && o.id !== id);
}
/* 공유·발표: 모든 모둠의 내용 */
function all_(p){
  const out = []; let saved = null;
  for (let g = 1; g <= GROUPS; g++) {
    let d = cached_(p.code, g);
    if (!d) { saved = saved || saved_(p.code); d = saved[g]; }
    if (!d || !Object.keys(d.f).length) continue;
    const f = {}; Object.keys(d.f).forEach(k => f[k] = d.f[k][0]);
    out.push({ g:g, names:names_(d), f:f });
  }
  return { ok:true, groups:out };
}
const names_ = d => Object.keys(d.m).map(k => d.m[k]).filter((n, i, a) => a.indexOf(n) === i);

/* ===== 저장 ===== */
const key_ = (code, g) => "d|" + code + "|" + g;
const blank_ = () => ({ v:0, f:{}, m:{}, fl:0, d:0 });
function cached_(code, g){
  const t = CacheService.getScriptCache().get(key_(code, g));
  return t ? JSON.parse(Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(t), "application/x-gzip")).getDataAsString("UTF-8")) : null;
}
/* 캐시에 없으면 시트에서 읽음. 캐시에 넣는 일은 잠금 안에서만 (예전 내용으로 덮어쓰지 않게) */
function load_(code, g){ return cached_(code, g) || saved_(code)[g] || blank_(); }
function saved_(code){
  const sh = sheet_(), n = sh.getLastRow(), out = {}; if (n < 2) return out;
  sh.getRange(2, 1, n - 1, HEAD.length).getValues().forEach(r => {
    if (String(r[1]) !== code) return;
    const j = r.slice(DATA_COL - 1).map(x => String(x).replace(/^~/, "")).join(""); if (j) out[Number(r[2])] = JSON.parse(j);
  });
  return out;
}
function put_(code, g, doc){
  CacheService.getScriptCache().put(key_(code, g), Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(JSON.stringify(doc), "text/plain")).getBytes()), TTL);
}
function sheet_(){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight("bold");
    sh.setFrozenRows(1); sh.setFrozenColumns(3); sh.hideColumns(DATA_COL, 3);
  }
  return sh;
}
function row_(sh, code, g){
  const n = sh.getLastRow(); if (n < 2) return 0;
  const r = sh.getRange(2, 2, n - 1, 2).getValues();
  for (let i = 0; i < r.length; i++) if (String(r[i][0]) === code && Number(r[i][1]) === g) return i + 2;
  return 0;
}
function write_(code, g, doc){
  const f = k => (doc.f[k] || [""])[0], arr = k => { try { const a = JSON.parse(f(k) || "[]"); return Array.isArray(a) ? a : []; } catch (e) { return []; } };
  const list = p => arr(p + ".list").map(id => f(p + "." + id)).filter(t => t.trim()).map((t, i) => (i + 1) + ". " + t).join("\n");
  const safe = t => { t = String(t).slice(0, CHUNK); return /^[=+\-@]/.test(t) ? "'" + t : t; };
  const js = JSON.stringify(doc);
  const row = [new Date(), code, g].concat([
    names_(doc).join(", "), arr("std").map(x => "[" + x.code + "] " + x.text).join("\n"), list("el"), [f("type"), f("pts") && f("pts") + "점"].filter(String).join(" · "),
    f("q"), list("d"), list("c"), f("ans"), list("t"), [f("fokind"), f("fo"), f("fosrc")].filter(String).join("\n"), list("w")
  ].map(safe), [0, 1, 2].map(i => { const s = js.slice(i * CHUNK, (i + 1) * CHUNK); return s ? "~" + s : ""; }));
  const sh = sheet_(); let i = row_(sh, code, g);
  if (!i) {
    const lock = LockService.getScriptLock(); lock.waitLock(12000);
    try { i = row_(sh, code, g); if (!i) { sh.appendRow([new Date(), code, g]); SpreadsheetApp.flush(); i = row_(sh, code, g); } } finally { lock.releaseLock(); }
  }
  sh.getRange(i, 1, 1, row.length).setValues([row]);
}
