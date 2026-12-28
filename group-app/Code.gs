/**
 * 모둠 평가 설계 실습 서버 (Google Apps Script)
 * - 스프레드시트의 [확장 프로그램 > Apps Script]에 붙여 넣고 웹 앱으로 배포 (실행: 나, 액세스: 모든 사용자)
 * - 설계안 하나가 문서 하나: 모둠 설계안(문서 이름 = 모둠 번호)과 개인 설계안(문서 이름 = "p:이름(학교)")
 * - 칸(key)마다 고친 차례(rev)를 적어 두고, 화면이 몇 초마다 달라진 칸만 받아 감
 * - 같은 칸을 동시에 고치면 늦게 온 쪽을 받지 않고 지금 내용을 돌려줌 → 화면이 두 글을 합쳐서 다시 보냄
 * - 빠르게 주고받는 내용은 캐시에, 15초마다 '설계안' 시트에 한 문서당 한 줄로 저장. 자료 그림은 '그림' 시트에 저장
 * - 비밀번호는 각자 처음 들어올 때 정한 것을 해시로만 저장하고, 모둠 설계안과 개인 설계안에 같은 것을 씀.
 *   잊은 사람은 '비밀번호 초기화' 시트에 기수와 이름(학교)을 적어 주면, 그 사람이 다음에 쓰는 비밀번호가 새 비밀번호가 됨
 * - '개인으로 하기'는 '개인으로 하기 열기' 시트에서 그 기수 칸에 체크해야 열림 (처음에는 모두 잠김)
 * - 강사용 화면(주소 뒤에 ?teacher)은 '강사 비밀번호' 시트의 비밀번호로만 열림. 모든 모둠을 보기만 하고 고칠 수 없음.
 *   비밀번호는 처음에 아무 숫자로 만들어지고, 시트에서 고치면 20초 안에 바뀜 (공개된 이 코드에는 적지 않기)
 * - 코드를 바꾼 뒤에는 [배포 > 배포 관리 > 연필 > 버전: 새 버전 > 배포] (주소는 그대로)
 * - 아래 표시는 이 스크립트가 붙어 있는 스프레드시트 하나만 다루게 권한을 줄임
 * @OnlyCurrentDoc
 */
const COHORTS = 30, GROUPS = 20;   // 기수는 1~30(연습은 99), 모둠은 1~20
const SHEET = "설계안", IMG_SHEET = "그림", PIN_SHEET = "비밀번호 초기화", PIN_HEAD = ["기수", "이름(학교)"], SOLO_SHEET = "개인으로 하기 열기", SOLO_HEAD = ["기수", "체크하면 열려요"], KEY_SHEET = "강사 비밀번호", KEY_HEAD = ["강사용 비밀번호 (바꾸려면 아래 칸을 고치세요. 6자 이상)"];
const HEAD = ["저장 시각", "기수", "모둠 / 개인", "참여자", "학교급·학년·과목", "성취기준", "평가 요소", "유형·배점", "발문", "자료", "조건", "탐구 질문", "질문 초점", "연수 소감", "데이터1", "데이터2", "데이터3", "데이터4"];
const DATA_COL = 15, DATA_N = 4, CHUNK = 45000, VAL_MAX = 20000, DOC_MAX = 120000, FLUSH_MS = 15000, TTL = 21600, IMG_N = 8;
const NAME_RE = /^[가-힣]{2,6}\([^()|]{1,15}\)$/;

function doGet(){ return out_({ ok:true, msg:"모둠 평가 설계 실습 서버가 작동 중입니다." }); }
function doPost(e){
  let r;
  try {
    const p = JSON.parse(e.postData.contents), k = Number(p.k), g = Number(p.g);
    if (!(k % 1 === 0 && (k >= 1 && k <= COHORTS || k === 99))) throw new Error("기수를 다시 확인해 주세요.");
    if (p.key !== undefined) return out_(teach_(p, k));
    if (!(g % 1 === 0 && g >= 1 && g <= GROUPS)) throw new Error("모둠 번호를 다시 확인해 주세요. (1~" + GROUPS + ")");
    p.name = String(p.name || "").replace(/\s+/g, "").replace(/（/g, "(").replace(/）/g, ")");
    if (!NAME_RE.test(p.name)) throw new Error("이름을 '홍길동(수도여고)'처럼 이름(학교) 형태로 써 주세요.");
    if (!/^\d{4}$/.test(String(p.pin))) throw new Error("비밀번호는 숫자 4자리예요.");
    p.k = k; p.doc = p.mine ? "p:" + p.name : String(g); p.h = hash_(k + "|" + p.name + "|" + p.pin);
    const act = { sync:sync_, all:all_, img:img_, file:file_ }[p.a];
    if (!act) throw new Error("알 수 없는 요청이에요.");
    if (p.mine && !solo_(k)) throw new Error("개인으로 하기는 연수가 끝나면 열려요.");
    r = act(p);
  } catch (err) { r = { ok:false, error:String(err && err.message || err) }; }
  return out_(r);
}
function out_(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function hash_(t){ return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, t, Utilities.Charset.UTF_8)).slice(0, 16); }
const bad_ = (doc, p) => doc.m[p.name] && doc.m[p.name] !== p.h;
/* '비밀번호 초기화' 시트에 적힌 사람이면 그 기수의 모든 설계안에서 비밀번호를 지금 것으로 바꾸고 줄을 지움 */
function newPin_(p){
  const lock = LockService.getScriptLock(); lock.waitLock(12000); const done = [];
  try {
    const sh = sheet_(PIN_SHEET, PIN_HEAD), n = sh.getLastRow(), rows = n < 2 ? [] : sh.getRange(2, 1, n - 1, 2).getValues();
    const i = rows.findIndex(r => parseInt(r[0], 10) === p.k && String(r[1]).replace(/\s+/g, "") === p.name);
    if (i < 0) throw new Error("비밀번호가 처음에 정한 것과 달라요. 잊었다면 강사에게 말씀해 주세요.");
    const ids = Object.keys(saved_(p.k)).concat(p.doc, "p:" + p.name).filter((x, j, a) => a.indexOf(x) === j);
    ids.forEach(id => { const d = load_(p.k, id); if (d.m[p.name]) { d.m[p.name] = p.h; put_(p.k, id, d); done.push([id, d]); } });
    sh.deleteRow(i + 2);
  } finally { lock.releaseLock(); }
  done.forEach(x => write_(p.k, x[0], x[1]));
}
function member_(p){ const d = cached_(p.k, p.doc) || load_(p.k, p.doc); if (d.m[p.name] !== p.h) throw new Error("다시 들어와 주세요."); }

/* 이 기수에 '개인으로 하기'가 열려 있는지 (시트에서 체크한 뒤 20초 안에 반영) */
function solo_(k){
  const c = CacheService.getScriptCache(); let t = c.get("solo");
  if (!t) { const sh = sheet_(SOLO_SHEET, SOLO_HEAD), n = sh.getLastRow(); t = JSON.stringify(n < 2 ? [] : sh.getRange(2, 1, n - 1, 2).getValues().filter(r => r[1] === true).map(r => Number(r[0]))); c.put("solo", t, 20); }
  return JSON.parse(t).indexOf(k) >= 0;
}

/* ===== 주고받기 ===== */
function sync_(p){
  const id = String(p.id || ""), now = Date.now();
  if (!/^[a-z0-9]{6,16}$/.test(id)) throw new Error("다시 들어와 주세요.");
  const ops = (Array.isArray(p.ops) ? p.ops : []).slice(0, 300).filter(o => o && /^(custom|s[0-9]\/[^\s"]{1,60})$/.test(o.k) && typeof o.v === "string" && o.v.length <= VAL_MAX);
  let doc = cached_(p.k, p.doc), save = false, full = false;
  if (bad_(doc || load_(p.k, p.doc), p)) { newPin_(p); doc = null; }
  if (!doc || ops.length || !doc.m[p.name] || (doc.d && (p.bye || now - doc.fl > FLUSH_MS))) {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(12000)) throw new Error("잠시 붐벼요. 곧 다시 보내요.");
    try {
      doc = load_(p.k, p.doc);
      if (!doc.m[p.name]) { doc.m[p.name] = p.h; doc.d = 1; }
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
      put_(p.k, p.doc, doc);
    } finally { lock.releaseLock(); }
    if (save) write_(p.k, p.doc, doc);
  }
  const reset = Number(p.since || 0) > doc.v, since = reset ? 0 : Number(p.since || 0), ch = {};
  Object.keys(doc.f).forEach(k => { if (doc.f[k][1] > since) ch[k] = doc.f[k]; });
  return { ok:true, v:doc.v, reset:reset, full:full, ch:ch, solo:solo_(p.k), who:p.mine ? [] : who_(p, id, doc, now) };
}
/* 지금 들어와 있는 모둠원과 쓰고 있는 칸 (20초 동안 소식이 없으면 나간 것으로 봄) */
function who_(p, id, doc, now){
  const c = CacheService.getScriptCache(), pre = "p|" + p.k + "|" + p.doc + "|";
  if (p.bye) c.remove(pre + p.name);
  else c.put(pre + p.name, JSON.stringify({ s:Number(p.step) || 0, f:String(p.focus || "").slice(0, 70), t:now }), 60);
  const all = c.getAll(Object.keys(doc.m).slice(-30).map(x => pre + x));
  return Object.keys(all).map(k => { const o = JSON.parse(all[k]); return { n:k.slice(pre.length), s:o.s, f:o.f, t:o.t }; }).filter(o => now - o.t < 20000 && o.n !== p.name);
}
/* 소감 나누기: 같은 기수 모든 모둠의 확정한 내용과 소감 (개인 설계안은 보이지 않음) */
function all_(p){
  member_(p);
  return { ok:true, groups:groups_(p.k).filter(x => Object.keys(x.d.f).length).map(x => ({ g:x.g, names:Object.keys(x.d.m), f:final_(x.d) })) };
}
/* 이 기수에서 한 번이라도 들어온 모둠들 */
function groups_(k){
  const out = []; let saved = null;
  for (let g = 1; g <= GROUPS; g++) {
    let d = cached_(k, String(g));
    if (!d) { saved = saved || saved_(k); d = saved[g]; }
    if (d) out.push({ g:g, d:d });
  }
  return out;
}
/* 확정한 내용만 (AI 초안과 고치는 중의 표시는 뺌) */
function final_(d){ const f = {}; Object.keys(d.f).forEach(k => { if (!/^custom$|\/ai$|\/(judge|link|linkSrc|linkAI|add|at|order|pimg|dmap)(\/|$)/.test(k)) f[k] = d.f[k][0]; }); return f; }

/* ===== 강사용 화면: 보기와 비밀번호 초기화만. 설계안을 고치는 길은 없음 ===== */
function teach_(p, k){
  const c = CacheService.getScriptCache(), miss = Number(c.get("tmiss") || 0), want = tkey_();
  if (miss >= 60) throw new Error("비밀번호가 여러 번 틀려서 잠시 막혔어요. 10분 뒤에 다시 해 주세요.");
  if (want.length < 6 || String(p.key).trim() !== want) { c.put("tmiss", String(miss + 1), 600); Utilities.sleep(700); throw new Error("강사용 비밀번호가 맞지 않아요."); }
  p.k = k;
  const act = { list:tlist_, doc:tdoc_, pin:tpin_, file:pic_ }[p.a];
  if (!act) throw new Error("알 수 없는 요청이에요.");
  return act(p);
}
function tkey_(){
  const c = CacheService.getScriptCache(); let t = c.get("tkey");
  if (t === null) {
    const lock = LockService.getScriptLock(); lock.waitLock(12000);
    try { t = String(sheet_(KEY_SHEET, KEY_HEAD).getRange(2, 1).getValues()[0][0]).trim(); } finally { lock.releaseLock(); }
    c.put("tkey", t, 20);
  }
  return t;
}
/* 지금 들어와 있는 사람과 보고 있는 단계 (who_와 같은 기록을 읽기만 함) */
function live_(k, gs){
  const now = Date.now(), keys = [], out = {};
  gs.forEach(x => Object.keys(x.d.m).slice(-30).forEach(n => keys.push("p|" + k + "|" + x.g + "|" + n)));
  const all = keys.length ? CacheService.getScriptCache().getAll(keys) : {};
  Object.keys(all).forEach(key => { const o = JSON.parse(all[key]), a = key.split("|"); if (now - o.t < 20000) (out[a[2]] = out[a[2]] || []).push({ n:a.slice(3).join("|"), s:o.s, f:o.f }); });
  return out;
}
function tlist_(p){
  const gs = groups_(p.k), on = live_(p.k, gs), has = (d, x) => !!(d.f[x] && d.f[x][0]);
  return { ok:true, groups:gs.map(x => ({ g:x.g, names:Object.keys(x.d.m), who:on[x.g] || [], ai:["s1/ai", "s2/ai", "s4/ai"].map(a => has(x.d, a)), f:final_(x.d) })) };
}
function tdoc_(p){
  const g = Number(p.g), x = groups_(p.k).find(y => y.g === g); if (!x) throw new Error("이 모둠은 아직 들어온 사람이 없어요.");
  const f = {}; Object.keys(x.d.f).forEach(k => { f[k] = x.d.f[k][0]; });
  return { ok:true, g:g, names:Object.keys(x.d.m), who:live_(p.k, [x])[g] || [], f:f };
}
/* '비밀번호 초기화' 시트에 한 줄 적어 줌. 그 사람이 다음에 쓰는 비밀번호가 새 비밀번호가 됨 (newPin_) */
function tpin_(p){
  const name = String(p.name || ""); if (!groups_(p.k).some(x => x.d.m[name])) throw new Error("이 기수에서 찾을 수 없는 이름이에요.");
  const lock = LockService.getScriptLock(); lock.waitLock(12000);
  try {
    const sh = sheet_(PIN_SHEET, PIN_HEAD), n = sh.getLastRow(), rows = n < 2 ? [] : sh.getRange(2, 1, n - 1, 2).getValues();
    if (!rows.some(r => parseInt(r[0], 10) === p.k && String(r[1]).replace(/\s+/g, "") === name)) sh.appendRow([p.k, name]);
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  return { ok:true };
}

/* ===== 자료 그림 (화면에서 줄여 보냄) ===== */
function img_(p){
  member_(p);
  const t = String(p.file || "");
  if (!/^image\/(jpeg|png)$/.test(p.mime) || !t || t.length > CHUNK * IMG_N || !/^[A-Za-z0-9+\/=]+$/.test(t)) throw new Error("그림을 저장할 수 없어요.");
  const id = Utilities.getUuid().replace(/-/g, "").slice(0, 16);
  const row = [new Date(), p.k, p.doc, id, p.mime]; for (let i = 0; i < IMG_N; i++) { const s = t.slice(i * CHUNK, (i + 1) * CHUNK); row.push(s ? "~" + s : ""); }
  sheet_(IMG_SHEET, ["저장 시각", "기수", "모둠 / 개인", "번호", "형식", "내용"]).appendRow(row);
  return { ok:true, id:id };
}
function file_(p){ member_(p); return pic_(p); }
function pic_(p){
  const sh = sheet_(IMG_SHEET, ["저장 시각", "기수", "모둠 / 개인", "번호", "형식", "내용"]), n = sh.getLastRow();
  const ids = n < 2 ? [] : sh.getRange(2, 1, n - 1, 5).getValues(), i = ids.findIndex(r => String(r[3]) === String(p.fid) && Number(r[1]) === p.k);
  if (i < 0) throw new Error("그림을 찾지 못했어요.");
  return { ok:true, mime:ids[i][4], file:sh.getRange(i + 2, 6, 1, IMG_N).getValues()[0].map(x => String(x).replace(/^~/, "")).join("") };
}

/* ===== 저장 ===== */
const key_ = (k, doc) => "d|" + k + "|" + doc;
const blank_ = () => ({ v:0, f:{}, m:{}, fl:0, d:0 });
/* 캐시 한 칸은 100KB까지라 나눠 담음. 조각이 서로 다른 때의 것이면 압축이 풀리지 않으므로 없는 것으로 봄 */
function cached_(k, doc){
  const c = CacheService.getScriptCache(), key = key_(k, doc), a = c.get(key); if (!a) return null;
  try {
    const n = Number(a[0]), rest = n > 1 ? c.getAll([1, 2, 3].slice(0, n - 1).map(i => key + "|" + i)) : {};
    let t = a.slice(1); for (let i = 1; i < n; i++) t += rest[key + "|" + i];
    return JSON.parse(Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(t), "application/x-gzip")).getDataAsString("UTF-8"));
  } catch (e) { return null; }
}
/* 캐시에 없으면 시트에서 읽음. 캐시에 넣는 일은 잠금 안에서만 (예전 내용으로 덮어쓰지 않게) */
function load_(k, doc){ return cached_(k, doc) || saved_(k)[doc] || blank_(); }
function saved_(k){
  const sh = sheet_(SHEET, HEAD), n = sh.getLastRow(), out = {}; if (n < 2) return out;
  sh.getRange(2, 1, n - 1, HEAD.length).getValues().forEach(r => {
    if (Number(r[1]) !== k) return;
    const j = r.slice(DATA_COL - 1).map(x => String(x).replace(/^~/, "")).join(""); if (j) { const d = JSON.parse(j); out[d.id] = d; }
  });
  return out;
}
function put_(k, id, doc){
  doc.id = id;
  const key = key_(k, id), t = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(JSON.stringify(doc), "text/plain")).getBytes()), M = 90000, n = Math.max(1, Math.ceil(t.length / M)), o = {};
  for (let i = 0; i < n; i++) o[i ? key + "|" + i : key] = (i ? "" : n) + t.slice(i * M, (i + 1) * M);
  CacheService.getScriptCache().putAll(o, TTL);
}
function sheet_(name, head){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight("bold");
    sh.setFrozenRows(1);
    if (name === SHEET) sheet_(PIN_SHEET, PIN_HEAD);
    if (name === KEY_SHEET) sh.getRange(2, 1).setValues([[String(100000 + Math.floor(Math.random() * 900000))]]);
    if (name === SOLO_SHEET) { const ks = Array.from({ length:COHORTS }, (_, i) => [i + 1, false]).concat([[99, false]]); sh.getRange(2, 1, ks.length, 2).setValues(ks); sh.getRange(2, 2, ks.length, 1).insertCheckboxes(); }
    if (name === SHEET) { sh.setFrozenColumns(3); sh.hideColumns(DATA_COL, DATA_N); }
  }
  return sh;
}
const label_ = id => /^p:/.test(id) ? id.slice(2) + " 개인" : id + "모둠";
function row_(sh, k, id){
  const n = sh.getLastRow(); if (n < 2) return 0;
  const r = sh.getRange(2, 2, n - 1, 2).getValues();
  for (let i = 0; i < r.length; i++) if (Number(r[i][0]) === k && String(r[i][1]) === label_(id)) return i + 2;
  return 0;
}
function write_(k, id, doc){
  const lock = LockService.getUserLock(); lock.waitLock(20000);   // 시트에 쓰는 동안 다른 모둠의 주고받기를 막지 않게 따로 잠금. 두 사람이 한꺼번에 같은 모둠 줄을 새로 만들지 않게
  try { doc = cached_(k, id) || doc; put_row_(k, id, doc); } finally { lock.releaseLock(); }
}
function put_row_(k, id, doc){
  const f = x => { const t = (doc.f[x] || [""])[0]; return t[0] === "s" ? t.slice(1) : ""; }, arr = x => { try { const a = JSON.parse((doc.f[x] || ["j[]"])[0].slice(1)); return Array.isArray(a) ? a : []; } catch (e) { return []; } };
  const safe = t => { t = String(t).slice(0, CHUNK); return /^[=+\-@]/.test(t) ? "'" + t : t; };
  const js = JSON.stringify(doc);
  const row = [new Date(), k].concat([label_(id), Object.keys(doc.m).join(", "), [f("s0/level") || "고등학교", f("s0/grade"), f("s0/subject")].filter(String).join(" "),
    arr("s0/picks").map(c => (/^\d/.test(c) ? "[" + c + "] " : "") + f("s0/pt/" + c)).join("\n"), f("s1/final"), [f("s2/type") || "논술형", f("s2/points") && f("s2/points") + "점"].filter(String).join(" · "),
    f("s2/q"), f("s2/d"), f("s2/c"), f("s3/t"), [f("s3/kind"), f("s3/fo"), f("s3/src")].filter(String).join("\n"),
    arr("s3/w").map((x, i) => (i + 1) + ". " + x.text + " (" + x.by + ")").join("\n")].map(safe));
  for (let i = 0; i < DATA_N; i++) { const s = js.slice(i * CHUNK, (i + 1) * CHUNK); row.push(s ? "~" + s : ""); }
  const sh = sheet_(SHEET, HEAD), i = row_(sh, k, id);
  if (i) sh.getRange(i, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
  SpreadsheetApp.flush();
}
