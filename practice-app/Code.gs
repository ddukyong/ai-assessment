/**
 * 서·논술형 AI 설계 실습 서버 (Google Apps Script)
 * - 연수 참여자가 만든 설계안을 스프레드시트 '설계안' 시트에 한 사람당 한 줄로 저장
 * - 같은 연수 코드 + 이름 + 비밀번호(숫자 4자리)로 다른 기기에서 이어서 할 수 있음
 * - 수업 실천 기록은 '실천기록' 시트에 한 사람당 한 줄, 올린 파일은 구글 드라이브 '서논술형 실습 실천 기록' 폴더에 저장
 * - 스프레드시트의 [확장 프로그램 > Apps Script]에 이 파일 전체를 붙여 넣고 웹 앱으로 배포
 * - 수업 실천 공유 게시판은 '공유게시판' 시트에 한 사람당 카드 한 장
 * - 연수 소감은 '연수소감' 시트에 포스트잇 한 장당 한 줄 (한 사람이 여러 장, 자기 것만 삭제). '발표 의사' 칸은 강사 현황판에만 보임
 * - 강사용 진행 현황판: 스크립트 속성(프로젝트 설정 > 스크립트 속성)에 ADMIN_KEY를 넣으면 그 비밀번호로 들어감
 * - 현황판에서 이름을 누르면 그 선생님의 실습 과정을 보기 전용으로 열고(adminPerson), 실천 기록에 올린 파일도 강사 비밀번호로 봄(adminFile)
 * - 새 가입: 명단에 있는 이름은 바로, 없으면 강사 승인. 반별 새 가입 마감·반 추가는 현황판에서 (이미 있는 계정과 시트 데이터는 그대로)
 * - 현황판 역할: 주강사(ADMIN_KEY) / 공동 강사(승인·명단·연결) / 장학사(보기만). 공동 강사·장학사 비밀번호는 반마다, 주강사가 현황판에서 정하고 다시 볼 수 있음(KEYS_코드)
 * - 코드를 바꾼 뒤에는 [배포 > 배포 관리 > 연필 > 버전: 새 버전 > 배포] (주소는 그대로)
 */

/* ===== 연수 담당자가 바꾸는 곳 ===== */
const COURSE_CODES = ["ai2026"];   // 참여자에게 알려 줄 연수 코드 (여러 개 가능)
const SHEET_ID = "";               // 스프레드시트에 붙은 스크립트면 비워 둠
/* ================================== */

const SHEET_NAME = "설계안";
const HEAD = ["저장 시각", "연수 코드", "이름", "학교급·학년·과목", "진행 단계", "점검 완료", "평가 요소", "발문", "자료", "조건",
  "채점기준", "예시답안", "채점기준 수정", "AI 활용 안내문", "피드백(교사 확정)", "확인값", "데이터1", "데이터2", "데이터3", "데이터4"];
const KEY_COL = 15, DATA_COL = 16, CHUNK = 45000, CELL_MAX = 45000;
const REF_HEAD = ["제출일", "연수 코드", "이름", "인증 키", "소감", "공개 여부", "글 번호", "발표 의사"];
const PRACTICE_SHEET = "실천기록";
const PRACTICE_HEAD = ["저장 시각", "연수 코드", "이름", "학교급·학년·과목", "제출", "실천한 날짜·학급", "실천한 내용", "자기평가", "학생 결과물에 대한 자체 피드백", "다음에 바꿀 점", "올린 파일", "실천 갈래"];
const FOLDER_NAME = "서논술형 실습 실천 기록";
const FILE_MAX = 12 * 1024 * 1024;   // 파일 한 개 최대 12MB
const BOARD_SHEET = "공유게시판";
const BOARD_HEAD = ["올린 시각", "연수 코드", "이름", "학교급·학년·과목", "한 줄 요약", "잘 된 점", "고민", "붙인 안내문", "붙인 채점기준", "발표해도 좋아요", "좋아요(JSON)", "댓글(JSON)", "실천 갈래"];

function doGet(){ return out_({ ok:true, msg:"서·논술형 AI 설계 실습 서버가 작동 중입니다." }); }

function doPost(e){
  let r;
  try { r = handle_(JSON.parse(e.postData.contents)); }
  catch(err){ r = { ok:false, error:String(err && err.message || err) }; }
  return out_(r);
}

function handle_(p){
  if (ADMIN_ACTIONS.indexOf(p.action) >= 0) return admin_(p);
  const code = String(p.code || "").trim();
  const name = String(p.name || "").trim().slice(0, 20);
  const pin = String(p.pin || "").trim();
  if (!validCode_(code)) throw new Error("연수 코드를 다시 확인해 주세요.");
  if (!name) throw new Error("이름을 써 주세요.");
  if (!/^\d{4}$/.test(pin)) throw new Error("비밀번호는 숫자 4자리로 써 주세요.");

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = sheet_();
    const rows = sh.getDataRange().getValues();
    let idx = -1;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][1]) === code && String(rows[i][2]) === name) { idx = i; break; }
    }
    const key = hash_(code + "|" + name + "|" + pin);
    if (idx >= 0 && String(rows[idx][KEY_COL]) !== key)
      throw new Error("이미 있는 이름인데 비밀번호가 달라요. 내 이름이 맞다면 비밀번호를 확인하고, 다른 분과 이름이 같다면 이름 뒤에 학교를 붙여 주세요.");
    if (idx < 0) joinCheck_(code, name, key);   // 새 계정만 확인 (이미 있는 계정은 그대로 들어옴)

    if (p.action === "readReflection" || p.action === "submitReflection" || p.action === "deleteReflection") {
      // 연수소감: 포스트잇 한 장이 한 줄. 한 사람이 여러 장 붙일 수 있고, 자기 것만 뗄 수 있음
      const ss = book_();
      let sheet = ss.getSheetByName("연수소감");
      const records = sheet ? sheet.getDataRange().getValues() : [];
      const noteId = r => String(r[6] || "") || ("r" + new Date(r[0]).getTime() + "-" + String(r[2]));   // 글 번호가 없는 예전 줄은 제출 시각+이름
      const owner = records.find((r, i) => i > 0 && String(r[1]) === code && String(r[2]) === name);
      if (owner && owner[3] !== key) throw new Error("비밀번호를 확인해 주세요.");
      const publicNotes = rows => rows.map((r, i) => ({ r, i })).filter(o => o.i > 0 && String(o.r[1]) === code && o.r[5] === "공개")
        .map(o => { const mine = String(o.r[2]) === name && o.r[3] === key, n = { id:noteId(o.r), name:String(o.r[2]), text:JSON.parse(o.r[4]), t:new Date(o.r[0]).getTime(), mine:mine };
          if (mine && String(o.r[7]) === "예") n.present = true;   // 발표 의사는 내 글에만 알려 줌 (다른 선생님에게는 보내지 않음)
          return n; });
      if (p.action === "readReflection") return { ok:true, multi:true, notes:publicNotes(records) };
      if (p.action === "deleteReflection") {
        const target = String(p.id || "");
        const at = records.findIndex((r, i) => i > 0 && noteId(r) === target);
        if (at < 0) throw new Error("이미 떼어 낸 포스트잇이에요.");
        if (String(records[at][1]) !== code || String(records[at][2]) !== name || records[at][3] !== key) throw new Error("내가 붙인 포스트잇만 뗄 수 있어요.");
        sheet.deleteRow(at + 1);
        return { ok:true, multi:true, notes:publicNotes(sheet.getDataRange().getValues()) };
      }
      const text = String(p.reflection || "").trim();
      if (!text || text.length > 3000) throw new Error("소감은 1~3000자로 입력해 주세요.");
      const mineCount = records.filter((r, i) => i > 0 && String(r[1]) === code && String(r[2]) === name).length;
      if (mineCount >= 30) throw new Error("포스트잇은 한 사람당 30장까지 붙일 수 있어요.");
      if (idx < 0) {
        const account = Array(KEY_COL + 1).fill("");
        account[0] = new Date(); account[1] = code; account[2] = name; account[KEY_COL] = key;
        sh.appendRow(account);
      }
      if (!sheet) {
        sheet = ss.insertSheet("연수소감");
        sheet.appendRow(REF_HEAD);
      }
      headFix_(sheet, REF_HEAD);
      sheet.appendRow([new Date(), code, name, key, JSON.stringify(text), p.publish === true ? "공개" : "비공개", Utilities.getUuid().slice(0, 12), p.present === true ? "예" : ""]);
      return { ok:true, multi:true, notes:publicNotes(sheet.getDataRange().getValues()) };
    }
    if (p.action === "load") {
      if (idx < 0) return { ok:true, data:null };
      const json = rows[idx].slice(DATA_COL, DATA_COL + 4).join("");
      return { ok:true, data: json ? JSON.parse(json) : null };
    }
    if (p.action === "save") {
      const s = p.summary || {}, d = p.data || {};
      let keep = null;
      if (idx >= 0) { let old = null; try { const oj = rows[idx].slice(DATA_COL, DATA_COL + 4).join(""); old = oj ? JSON.parse(oj) : null; } catch (e) {}
        if (old) keep = keepPractice_(old, d); }
      if (keep) { const n7 = d.s7; if (n7.kind || n7.when || n7.what || n7.self || n7.fb || n7.next || n7.files.length) s.practice = n7; }
      const json = JSON.stringify(d);
      if (json.length > CHUNK * 4) throw new Error("붙여 넣은 AI 결과가 너무 길어요. AI 결과 칸의 내용을 줄인 뒤 다시 저장해 주세요.");
      const cut = t => String(t || "").slice(0, CELL_MAX);
      const row = [new Date(), code, name, cut(s.who), cut(s.step), cut(s.checks), cut(s.elems), cut(s.q), cut(s.d), cut(s.c),
        cut(s.rubric), cut(s.model), cut(s.fix), cut(s.notice), cut(s.feedback), key];
      for (let i = 0; i < 4; i++) row.push(json.slice(i * CHUNK, (i + 1) * CHUNK));
      if (idx >= 0) sh.getRange(idx + 1, 1, 1, row.length).setValues([row]);
      else sh.appendRow(row);
      if (s.practice) savePractice_(code, name, s.who, s.practice);
      return keep ? { ok:true, keep:{ s7:d.s7, posted:(d.s8 && d.s8.posted) || 0 } } : { ok:true };
    }
    if (p.action === "boardPost") {
      if (idx < 0) throw new Error("먼저 설계안을 한 번 저장해 주세요.");
      const c = p.card || {}, cut = (t, n) => String(t || "").slice(0, n || 2000);
      const sh2 = boardSheet_(), rs = sh2.getDataRange().getValues();
      let at = -1; for (let i = 1; i < rs.length; i++) if (String(rs[i][1]) === code && String(rs[i][2]) === name) { at = i; break; }
      const keep = at >= 0 ? [rs[at][10] || "[]", rs[at][11] || "[]"] : ["[]", "[]"];
      const row = [new Date(), code, name, cut(c.who, 100), cut(c.sum, 200), cut(c.good, 500), cut(c.worry, 500), cut(c.notice, 4000), cut(c.rubric, 4000), c.present ? "예" : "", keep[0], keep[1], KINDS_[c.kind] || ""];
      headFix_(sh2, BOARD_HEAD);
      if (at >= 0) sh2.getRange(at + 1, 1, 1, row.length).setValues([row]); else sh2.appendRow(row);
      return { ok:true };
    }
    if (p.action === "boardList") return { ok:true, cards:boardCards_(code, name) };
    if (p.action === "boardPhoto") {   // 게시판 카드에 붙은 사진만 (같은 반, 카드를 올린 선생님의 실천 기록 사진)
      const id = String(p.id || ""), ok = boardCards_(code, name).some(c => c.photos.indexOf(id) >= 0);
      if (!id || !ok) throw new Error("게시판에 올라간 사진만 볼 수 있어요.");
      return adminFile_(id, code);
    }
    if (p.action === "boardLike" || p.action === "boardComment" || p.action === "boardDelComment") {
      boardAct_(code, p.action.slice(5), p, name, false);
      return { ok:true, cards:boardCards_(code, name) };
    }
    if (p.action === "upload") {
      if (idx < 0) throw new Error("먼저 설계안을 한 번 저장한 뒤 파일을 올려 주세요.");
      const bytes = Utilities.base64Decode(String(p.file || ""));
      if (!bytes.length) throw new Error("파일이 비어 있어요.");
      if (bytes.length > FILE_MAX) throw new Error("파일이 너무 커요. 12MB 이하로 올려 주세요.");
      const fname = String(p.fname || "파일").replace(/[\\/:*?"<>|]/g, "_").slice(0, 80);
      const blob = Utilities.newBlob(bytes, String(p.mime || "application/octet-stream"), fname);
      const f = userFolder_(code, name).createFile(blob);
      return { ok:true, id:f.getId(), url:f.getUrl(), name:f.getName() };
    }
    if (p.action === "myFile") {   // 내 폴더에 올린 그림 보기 (자료 그림)
      let f; try { f = DriveApp.getFileById(String(p.id || "")); } catch (e) { throw new Error("파일을 찾을 수 없어요."); }
      const mine = userFolder_(code, name).getId(), ps = f.getParents();
      let ok = false; while (ps.hasNext()) if (ps.next().getId() === mine) ok = true;
      if (!ok) throw new Error("내가 올린 파일만 볼 수 있어요.");
      const b = f.getBlob(); return { ok:true, name:f.getName(), mime:b.getContentType(), file:Utilities.base64Encode(b.getBytes()) };
    }
    if (p.action === "deleteFile") {
      if (idx < 0) throw new Error("저장된 기록이 없어요.");
      let f; try { f = DriveApp.getFileById(String(p.id || "")); } catch (e) { throw new Error("파일을 찾을 수 없어요."); }
      if (!f) throw new Error("파일을 찾을 수 없어요.");
      const mine = userFolder_(code, name).getId(), parents = f.getParents();
      let ok = false; while (parents.hasNext()) if (parents.next().getId() === mine) ok = true;
      if (!ok) throw new Error("내가 올린 파일만 지울 수 있어요.");
      f.setTrashed(true);
      return { ok:true };
    }
    if (p.action === "noticeImgList") return { ok:true, items:noticeImgs_(code, name) };
    if (p.action === "noticeImgPost" || p.action === "noticeImgDel") {
      if (idx < 0) throw new Error("먼저 설계안을 한 번 저장해 주세요.");
      const sh3 = noticeSheet_(), rs = sh3.getDataRange().getValues();
      let at = -1; for (let i = 1; i < rs.length; i++) if (String(rs[i][1]) === code && String(rs[i][2]) === name) { at = i; break; }
      const old = at >= 0 ? String(rs[at][4] || "") : "";
      const trash = id => { if (!id) return; try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {} };
      if (p.action === "noticeImgDel") { if (at >= 0) sh3.deleteRow(at + 1); trash(old); return { ok:true, items:noticeImgs_(code, name) }; }
      const mime = String(p.mime || "");
      if (["image/png", "image/jpeg", "image/webp"].indexOf(mime) < 0) throw new Error("PNG, JPG, WEBP 이미지만 올릴 수 있어요.");
      const bytes = Utilities.base64Decode(String(p.file || ""));
      if (!bytes.length) throw new Error("이미지가 비어 있어요.");
      if (bytes.length > FILE_MAX) throw new Error("이미지가 너무 커요. 12MB 이하로 올려 주세요.");
      const ext = { "image/png":"png", "image/jpeg":"jpg", "image/webp":"webp" }[mime];
      const f = userFolder_(code, name).createFile(Utilities.newBlob(bytes, mime, "AI활용안내문_" + name + "." + ext));
      try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}   // 갤러리에서 미리보기가 보이도록
      const row = [new Date(), code, name, String(p.cap || "").slice(0, 40), f.getId()];
      if (at >= 0) sh3.getRange(at + 1, 1, 1, row.length).setValues([row]); else sh3.appendRow(row);
      if (old && old !== f.getId()) trash(old);
      return { ok:true, items:noticeImgs_(code, name) };
    }
    throw new Error("알 수 없는 요청이에요.");
  } finally { lock.releaseLock(); }
}

function sheet_(){
  const ss = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight("bold");
    sh.setFrozenRows(1);
    sh.setFrozenColumns(3);
    sh.hideColumns(KEY_COL + 1, 5);   // 확인값과 데이터 칸은 숨김
  }
  return sh;
}

function hash_(t){
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, t, Utilities.Charset.UTF_8));
}

function out_(o){
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ===== 수업 실천 기록 ===== */
function savePractice_(code, name, who, pr){
  const ss = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(PRACTICE_SHEET);
  if (!sh) { sh = ss.insertSheet(PRACTICE_SHEET); sh.getRange(1, 1, 1, PRACTICE_HEAD.length).setValues([PRACTICE_HEAD]).setFontWeight("bold"); sh.setFrozenRows(1); sh.setFrozenColumns(3); }
  const cut = t => String(t || "").slice(0, CELL_MAX);
  const files = (pr.files || []).map(f => `${f.name} ${f.url}`).join("\n");
  const row = [new Date(), code, name, cut(who), pr.done ? "제출함" : "작성 중", cut(pr.when), cut(pr.what), cut(pr.self), cut(pr.fb), cut(pr.next), cut(files), KINDS_[pr.kind] || ""];
  headFix_(sh, PRACTICE_HEAD);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) if (String(rows[i][1]) === code && String(rows[i][2]) === name) { sh.getRange(i + 1, 1, 1, row.length).setValues([row]); return; }
  sh.appendRow(row);
}

/* 실천 갈래: 평가 설계 / 채점 / 피드백. 예전 시트에 새 열 제목이 없으면 채운다 */
const KINDS_ = { design:"평가 설계", grade:"채점", feedback:"피드백", other:"기타" };
const KIND_OF_ = t => Object.keys(KINDS_).filter(k => KINDS_[k] === String(t || ""))[0] || "";
function headFix_(sh, head){ const n = head.length; if (sh.getLastColumn() < n || String(sh.getRange(1, n).getValue()) !== head[n - 1]) sh.getRange(1, n).setValue(head[n - 1]).setFontWeight("bold"); }

function userFolder_(code, name){
  const props = PropertiesService.getScriptProperties();
  let root = null;
  const rid = props.getProperty("PRACTICE_FOLDER_ID");
  if (rid) { try { root = DriveApp.getFolderById(rid); } catch (e) { root = null; } }
  if (!root) { root = DriveApp.createFolder(FOLDER_NAME); props.setProperty("PRACTICE_FOLDER_ID", root.getId()); }
  const sub = code + "_" + name, it = root.getFoldersByName(sub);
  return it.hasNext() ? it.next() : root.createFolder(sub);
}

/* 덮어쓰기 막기: 다른 기기·오래 열어 둔 창이 예전 내용으로 저장해도 서버에만 있는 실천 기록을 지움 없이 합침.
   - 파일: 서버 목록에 있는데 새 목록에 없으면, 드라이브 휴지통에 없는(= [지우기]로 지우지 않은) 파일은 다시 붙임
   - 실천 기록 글 칸: 새 내용이 비어 있고 서버에 글이 있으면 서버 글을 남김
   - 제출함, 게시판에 올렸음 표시: 한 번 켜지면 유지
   바뀐 것이 있으면 true (화면에 알려 줌) */
function keepPractice_(old, d){
  const o7 = old.s7 || {}, n7 = d.s7 = (d.s7 && typeof d.s7 === "object") ? d.s7 : {};
  if (!Array.isArray(n7.files)) n7.files = [];
  let changed = false;
  ["kind", "when", "what", "self", "fb", "next"].forEach(k => { if (!String(n7[k] || "").trim() && String(o7[k] || "").trim()) { n7[k] = o7[k]; changed = true; } });
  if (o7.done && !n7.done) { n7.done = true; changed = true; }
  const have = {}; n7.files.forEach(f => { if (f && f.id) have[f.id] = 1; });
  (Array.isArray(o7.files) ? o7.files : []).forEach(f => {
    if (!f || !f.id || have[f.id]) return;
    let alive = false; try { alive = !DriveApp.getFileById(f.id).isTrashed(); } catch (e) {}
    if (alive) { n7.files.push(f); have[f.id] = 1; changed = true; }
  });
  const op = old.s8 && old.s8.posted;
  if (op && !(d.s8 && d.s8.posted)) { d.s8 = (d.s8 && typeof d.s8 === "object") ? d.s8 : {}; d.s8.posted = op; changed = true; }
  return changed;
}

/* 되살리기 (한 번만, Apps Script 편집기에서 이 함수를 골라 ▷ 실행)
   선생님마다 드라이브 실천 기록 폴더에 남아 있는 파일 가운데 앱 목록에서 빠진 것을 다시 붙임.
   휴지통의 파일(= 직접 지운 파일), 안내문 이미지, 자료 그림, 목록에 이미 있는 것과 이름이 같은 파일은 넣지 않음 */
function restorePracticeFiles(){
  const rid = PropertiesService.getScriptProperties().getProperty("PRACTICE_FOLDER_ID");
  if (!rid) { Logger.log("실천 기록 폴더가 아직 없어요."); return; }
  const lock = LockService.getScriptLock(); lock.waitLock(30000);   // 선생님들 저장과 겹치지 않게
  try {
  const root = DriveApp.getFolderById(rid), sh = sheet_(), rows = sh.getDataRange().getValues();
  const nsh = book_().getSheetByName(NOTICE_SHEET), noticeIds = {};
  if (nsh) nsh.getDataRange().getValues().slice(1).forEach(r => noticeIds[String(r[4])] = 1);
  let total = 0;
  for (let i = 1; i < rows.length; i++) {
    const code = String(rows[i][1]), name = String(rows[i][2]), it = root.getFoldersByName(code + "_" + name);
    if (!it.hasNext()) continue;
    let d = null; try { const j = rows[i].slice(DATA_COL, DATA_COL + 4).join(""); d = j ? JSON.parse(j) : null; } catch (e) { Logger.log(name + ": 저장 내용을 읽지 못해 건너뜀"); continue; }
    if (!d) continue;
    d.s7 = (d.s7 && typeof d.s7 === "object") ? d.s7 : {}; if (!Array.isArray(d.s7.files)) d.s7.files = [];
    const ids = {}, names = {}; d.s7.files.forEach(f => { ids[f.id] = 1; names[f.name] = 1; });
    const found = [], fs = it.next().getFiles();
    while (fs.hasNext()) { const f = fs.next(), fn = f.getName();
      if (f.isTrashed() || ids[f.getId()] || noticeIds[f.getId()] || fn.indexOf("AI활용안내문_") === 0 || fn.indexOf("자료그림_") === 0) continue;
      found.push({ id:f.getId(), url:f.getUrl(), name:fn, t:f.getDateCreated().getTime() }); }
    found.sort((a, b) => b.t - a.t);   // 같은 이름이 여럿이면 가장 최근 것 하나만
    const add = found.filter(f => !names[f.name] && (names[f.name] = 1)).map(f => ({ id:f.id, url:f.url, name:f.name }));
    if (!add.length) continue;
    d.s7.files = d.s7.files.concat(add);
    const json = JSON.stringify(d);
    if (json.length > CHUNK * 4) { Logger.log(name + ": 저장 내용이 너무 길어 건너뜀"); continue; }
    sh.getRange(i + 1, DATA_COL + 1, 1, 4).setValues([[0, 1, 2, 3].map(k => json.slice(k * CHUNK, (k + 1) * CHUNK))]);
    savePractice_(code, name, String(rows[i][3]), d.s7);
    total += add.length; Logger.log(name + " (" + code + "): " + add.map(f => f.name).join(", ") + " 되살림");
  }
  Logger.log(total ? "모두 " + total + "개 되살렸어요." : "되살릴 파일이 없어요.");
  } finally { lock.releaseLock(); }
}

/* ===== 수업 실천 공유 게시판 ===== */
function book_(){ return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet(); }
function boardSheet_(){
  const ss = book_(); let sh = ss.getSheetByName(BOARD_SHEET);
  if (!sh) { sh = ss.insertSheet(BOARD_SHEET); sh.getRange(1, 1, 1, BOARD_HEAD.length).setValues([BOARD_HEAD]).setFontWeight("bold"); sh.setFrozenRows(1); }
  return sh;
}
/* 실천 기록에 올린 사진(이미지 파일) ID: 게시판 카드에 자동으로 보여 줌 */
const IMG_RE_ = /\.(jpe?g|png|webp|gif|bmp)$/i;
function practicePhotos_(code){
  const sh = book_().getSheetByName(PRACTICE_SHEET), out = {};
  if (!sh) return out;
  sh.getDataRange().getValues().slice(1).filter(r => String(r[1]) === code)
    .forEach(r => { out[String(r[2])] = filesOf_(r[10]).filter(f => f.id && IMG_RE_.test(f.name)).slice(0, 4).map(f => f.id); });
  return out;
}
function boardCards_(code, me, staff){
  const rs = boardSheet_().getDataRange().getValues().slice(1).filter(r => String(r[1]) === code), ph = practicePhotos_(code);
  return rs.map(r => { let likes = [], cm = []; try { likes = JSON.parse(r[10] || "[]"); } catch (e) {} try { cm = JSON.parse(r[11] || "[]"); } catch (e) {}
    const c = { name:String(r[2]), who:String(r[3]), sum:String(r[4]), good:String(r[5]), worry:String(r[6]), notice:String(r[7]), rubric:String(r[8]),
      t:new Date(r[0]).getTime(), likes:likes.length, liked:likes.indexOf(me) >= 0, comments:cm, mine:!staff && String(r[2]) === me, kind:KIND_OF_(r[12]), photos:ph[String(r[2])] || [] };
    if (staff) c.present = String(r[9]) === "예";   // 발표해도 좋아요: 현황판에만
    return c; });
}
/* 좋아요·댓글 (연수생과 현황판 공용). 현황판 사람은 정한 이름 앞에 ★를 붙여 좋아요를 따로 세고, 댓글에는 staff 표시 */
const CMT_TYPES_ = ["q", "me", "a"];
function boardAct_(code, act, p, who, staff){
  const lock = LockService.getScriptLock(); if (staff) lock.waitLock(15000);
  try {
    const sh2 = boardSheet_(), rs = sh2.getDataRange().getValues(), target = String(p.to || "");
    let at = -1; for (let i = 1; i < rs.length; i++) if (String(rs[i][1]) === code && String(rs[i][2]) === target) { at = i; break; }
    if (at < 0) throw new Error("카드를 찾을 수 없어요.");
    if (act === "Like") {
      const me = staff ? "★" + who : who; let likes = []; try { likes = JSON.parse(rs[at][10] || "[]"); } catch (e) {}
      likes = likes.indexOf(me) >= 0 ? likes.filter(x => x !== me) : likes.concat([me]);
      sh2.getRange(at + 1, 11).setValue(JSON.stringify(likes));
    } else {
      let cm = []; try { cm = JSON.parse(rs[at][11] || "[]"); } catch (e) {}
      if (act === "Comment") {
        const text = String(p.text || "").trim().slice(0, 500); if (!text) throw new Error("댓글을 써 주세요.");
        const c = { id:Utilities.getUuid().slice(0, 8), name:who, type:CMT_TYPES_.indexOf(p.type) >= 0 ? p.type : "q", text:text, t:new Date().getTime() };
        if (staff) c.staff = true; cm.push(c);
      } else cm = cm.filter(x => !(x.id === p.id && x.name === who && !!x.staff === !!staff));
      sh2.getRange(at + 1, 12).setValue(JSON.stringify(cm));
    }
  } finally { if (staff) lock.releaseLock(); }
}

/* ===== 안내문 이미지 함께 보기 (한 사람당 한 장) ===== */
const NOTICE_SHEET = "안내문이미지";
const NOTICE_HEAD = ["올린 시각", "연수 코드", "이름", "한 줄 소개", "파일 ID"];
function noticeSheet_(){
  const ss = book_(); let sh = ss.getSheetByName(NOTICE_SHEET);
  if (!sh) { sh = ss.insertSheet(NOTICE_SHEET); sh.getRange(1, 1, 1, NOTICE_HEAD.length).setValues([NOTICE_HEAD]).setFontWeight("bold"); sh.setFrozenRows(1); }
  return sh;
}
function noticeImgs_(code, me){
  return noticeSheet_().getDataRange().getValues().slice(1).filter(r => String(r[1]) === code && r[4])
    .sort((a, b) => new Date(b[0]) - new Date(a[0]))
    .map(r => ({ name:String(r[2]), cap:String(r[3] || ""), id:String(r[4]), t:new Date(r[0]).getTime(), mine:String(r[2]) === me }));
}

/* ===== 반(연수 코드)과 새 가입 =====
 * - 반은 COURSE_CODES(기본 반) + 현황판에서 추가한 반(스크립트 속성 CLASSES)
 * - 이미 계정이 있는 사람은 확인 없이 들어옴. 새 계정만:
 *   반의 새 가입이 마감이면 막고, 괄호 앞 이름이 그 반 명단(ROSTER_코드)에 있으면 바로 가입,
 *   없으면 승인 대기(PENDING_코드) → 강사가 승인하면(APPROVED_코드) 같은 이름·비밀번호로 가입
 */
const ADMIN_ACTIONS = ["admin", "setRoster", "adminPerson", "adminFile", "addClass", "classSet", "approve", "link", "setKeys", "adminBoard", "adminLike", "adminComment", "adminDelComment"];
const VIEW_CAN_ = ["admin", "adminPerson", "adminFile", "adminBoard", "adminLike", "adminComment", "adminDelComment"], STAFF_CAN_ = VIEW_CAN_.concat(["setRoster", "approve", "link"]);
const ROLE_CAN_ = { view:VIEW_CAN_, staff:STAFF_CAN_, main:ADMIN_ACTIONS };
function jget_(k, d){ try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(k) || "") || d; } catch (e) { return d; } }
function classes_(){ const l = jget_("CLASSES", []); return Array.isArray(l) ? l : []; }
function allCodes_(){ const out = COURSE_CODES.slice(); classes_().forEach(c => { if (out.indexOf(c.code) < 0) out.push(c.code); }); return out; }
function validCode_(code){ return !!code && allCodes_().indexOf(code) >= 0; }
function classOf_(code){ return classes_().filter(c => c.code === code)[0] || { code:code, title:"", open:true, until:"" }; }
const baseName_ = n => String(n || "").replace(/[(（\[].*$/, "").replace(/\s+/g, "");
const NAME_RE_ = /^[가-힣]{2,6} ?\(\s*[^()\s][^()]{0,19}\)$/;   // 새 계정 이름: 이름(학교). 이미 있는 계정은 확인하지 않음
function joinCheck_(code, name, key){
  const c = classOf_(code), today = Utilities.formatDate(new Date(), "Asia/Seoul", "yyyy-MM-dd");
  if (!NAME_RE_.test(name)) throw new Error("처음 들어올 때는 이름을 '이름(학교)' 형태로 써 주세요. 이름은 한글 2~6자예요. 예: 홍길동(수도여고)");
  if (c.open === false || (c.until && today > c.until)) throw new Error("이 반은 새로 들어오기가 마감되었어요. 전에 쓰던 이름·비밀번호가 맞는지 확인하거나 강사에게 문의해 주세요.");
  const roster = String(PropertiesService.getScriptProperties().getProperty("ROSTER_" + code) || "").split(/\n|,|\t/).map(baseName_).filter(Boolean);
  if (roster.indexOf(baseName_(name)) >= 0) return;
  const ap = jget_("APPROVED_" + code, {});
  if (ap[name] === key) return;
  const pend = jget_("PENDING_" + code, {});
  if (Object.keys(pend).length >= 200 && !pend[name]) throw new Error("승인 대기가 너무 많아요. 강사에게 문의해 주세요.");
  pend[name] = { key:key, t:new Date().getTime() };
  PropertiesService.getScriptProperties().setProperty("PENDING_" + code, JSON.stringify(pend));
  throw new Error("연수생 명단에 없는 이름이라 강사 승인을 기다리고 있어요. 승인되면 같은 이름·비밀번호로 다시 들어오세요. (이름은 명단과 같게, 학교는 괄호에 써 주세요. 예: 홍길동(○○고))");
}

/* ===== 강사용 진행 현황판 ===== */
function admin_(p){
  const real = PropertiesService.getScriptProperties().getProperty("ADMIN_KEY");
  if (!real) throw new Error("스크립트 속성에 ADMIN_KEY가 없어요. Apps Script의 프로젝트 설정 > 스크립트 속성에 ADMIN_KEY를 넣어 주세요.");
  const code = String(p.code || COURSE_CODES[0]).trim(), props = PropertiesService.getScriptProperties();
  /* 역할: 주강사(ADMIN_KEY, 모든 반) / 공동 강사·장학사(반마다 따로, 주강사가 현황판에서 정함) */
  const given = String(p.adminKey || ""), keys = jget_("KEYS_" + code, {});
  const role = given && given === real ? "main" : given && keys.staff === hash_(code + "|staff|" + given) ? "staff" : given && keys.view === hash_(code + "|view|" + given) ? "view" : "";
  if (!role) throw new Error("현황판 비밀번호가 맞지 않아요. 연수 코드(반 코드)도 맞는지 확인해 주세요.");
  if (ROLE_CAN_[role].indexOf(p.action) < 0) throw new Error(role === "view" ? "장학사 화면은 보기 전용이에요." : "이 일은 주강사만 할 수 있어요.");
  if (p.action === "adminFile") return adminFile_(String(p.id || ""), code);
  if (/^admin(Board|Like|Comment|DelComment)$/.test(p.action)) {   // 현황판 게시판: 모든 역할이 좋아요·댓글 (이름은 현황판에서 정함)
    const as = String(p.as || "").trim().slice(0, 20);
    if (p.action !== "adminBoard") { if (!as) throw new Error("댓글·좋아요에 쓸 이름을 먼저 정해 주세요."); boardAct_(code, p.action.slice(5), p, as, true); }
    return { ok:true, cards:boardCards_(code, "★" + as, true) };
  }
  if (p.action === "setKeys") {
    const r = String(p.role || ""), pw = String(p.pw || "").trim();
    if (r !== "staff" && r !== "view") throw new Error("알 수 없는 역할이에요.");
    if (pw && (pw.length < 4 || pw.length > 30)) throw new Error("비밀번호는 4~30자로 정해 주세요.");
    if (pw && pw === real) throw new Error("주강사 비밀번호와 다르게 정해 주세요.");
    if (pw) { keys[r] = hash_(code + "|" + r + "|" + pw); keys[r + "Pw"] = pw; } else { delete keys[r]; delete keys[r + "Pw"]; }   // 주강사가 나중에 다시 볼 수 있게 글자도 둠 (주강사에게만 보냄)
    props.setProperty("KEYS_" + code, JSON.stringify(keys));
  }
  if (p.action === "addClass") {
    const nc = String(p.newCode || "").trim(), title = String(p.title || "").trim().slice(0, 40);
    if (!/^[0-9A-Za-z가-힣_-]{2,30}$/.test(nc)) throw new Error("반 코드는 2~30자 한글·영문·숫자로 써 주세요. (띄어쓰기 없이)");
    if (validCode_(nc)) throw new Error("이미 있는 반 코드예요.");
    const list = classes_(); list.push({ code:nc, title:title, open:true, until:"" }); props.setProperty("CLASSES", JSON.stringify(list));
  }
  if (!validCode_(code) && p.action !== "addClass") throw new Error("없는 반 코드예요.");
  if (p.action === "classSet") {
    const list = classes_(), c = list.filter(x => x.code === code)[0];
    if (c) { c.open = p.open !== false; c.until = /^\d{4}-\d{2}-\d{2}$/.test(String(p.until || "")) ? String(p.until) : ""; if (p.title != null) c.title = String(p.title).slice(0, 40); }
    else list.push({ code:code, title:"", open:p.open !== false, until:/^\d{4}-\d{2}-\d{2}$/.test(String(p.until || "")) ? String(p.until) : "" });   // 기본 반(COURSE_CODES)도 설정은 여기에 저장
    props.setProperty("CLASSES", JSON.stringify(list));
  }
  if (p.action === "approve") {
    const pend = jget_("PENDING_" + code, {}), who = String(p.who || ""), ap = jget_("APPROVED_" + code, {});
    if (pend[who] && p.ok !== false) ap[who] = pend[who].key;   // 승인: 그 비밀번호로 들어올 때 가입됨
    delete pend[who];
    props.setProperty("PENDING_" + code, JSON.stringify(pend)); props.setProperty("APPROVED_" + code, JSON.stringify(ap));
  }
  if (p.action === "link") {   // 명단 짝짓기를 강사가 직접 정함 (시트는 건드리지 않음)
    const map = jget_("MAP_" + code, {}), app = String(p.app || ""), to = String(p.to || "");
    if (to) map[app] = to.slice(0, 40); else delete map[app];
    props.setProperty("MAP_" + code, JSON.stringify(map));
  }
  const ss = book_(), get = n => { const sh = ss.getSheetByName(n); return sh ? sh.getDataRange().getValues().slice(1).filter(r => String(r[1]) === code) : []; };
  if (p.action === "adminPerson") return adminPerson_(code, String(p.name || ""), get);
  if (p.action === "setRoster") { props.setProperty("ROSTER_" + code, String(p.roster || "").slice(0, 5000)); }
  const people = {};
  get(SHEET_NAME).forEach(r => { people[r[2]] = { name:String(r[2]), who:String(r[3]), step:String(r[4]), checks:String(r[5]), saved:new Date(r[0]).getTime(),
    elems:String(r[6] || ""), q:String(r[7] || "") }; });   // 모아 보기용: 확정 평가 요소·발문
  get("연수소감").forEach(r => {
    const person = people[r[2]] || (people[r[2]] = { name:String(r[2]) });
    const text = JSON.parse(r[4]);
    person.reflection = person.reflection ? person.reflection + "\n\n───\n\n" + text : text;
    person.notes = (person.notes || 0) + 1;
    (person.noteList || (person.noteList = [])).push({ text:text, t:new Date(r[0]).getTime() });
    if (String(r[7]) === "예") person.refPresent = true;   // 연수 소감에서 체크한 발표 의사 (강사만 봄)
  });
  get(PRACTICE_SHEET).forEach(r => { const o = people[r[2]] || (people[r[2]] = { name:String(r[2]), who:String(r[3]) });
    o.practice = String(r[4]); o.practiceAt = new Date(r[0]).getTime(); o.files = String(r[10] || "").split("\n").filter(Boolean).length; o.kind = KIND_OF_(r[11]);
    o.pr = { when:String(r[5] || ""), what:String(r[6] || ""), self:String(r[7] || ""), fb:String(r[8] || ""), next:String(r[9] || ""), files:filesOf_(r[10]) }; });
  get(BOARD_SHEET).forEach(r => { const o = people[r[2]] || (people[r[2]] = { name:String(r[2]), who:String(r[3]) }); let likes = []; try { likes = JSON.parse(r[10] || "[]"); } catch (e) {}
    o.board = true; o.present = String(r[9]) === "예"; o.likes = likes.length; o.sum = String(r[4]); if (!o.kind) o.kind = KIND_OF_(r[12]); });
  const pend = jget_("PENDING_" + code, {});
  const mine = role === "main" ? allCodes_() : [code];
  return { ok:true, code:code, role:role, keys:role === "main" ? { staff:!!keys.staff, view:!!keys.view, staffPw:keys.staffPw || "", viewPw:keys.viewPw || "" } : null, people:Object.keys(people).map(k => people[k]), roster:props.getProperty("ROSTER_" + code) || "",
    map:jget_("MAP_" + code, {}), pending:Object.keys(pend).map(n => ({ name:n, t:pend[n].t })), cls:classOf_(code),
    classes:mine.map(c => ({ code:c, title:(classOf_(c).title || "") })) };
}

/* 실천기록 '올린 파일' 칸("파일이름 주소" 한 줄씩)을 이름·ID로 */
function filesOf_(cell){
  return String(cell || "").split("\n").filter(Boolean).map(line => {
    const at = line.lastIndexOf(" "), url = at > 0 ? line.slice(at + 1) : line, m = url.match(/\/d\/([\w-]+)/);
    return { name:at > 0 ? line.slice(0, at) : line, id:m ? m[1] : "" };
  });
}

/* 한 선생님의 실습 과정 전체 (강사 현황판에서 보기 전용으로 열기) */
function adminPerson_(code, name, get){
  const row = get(SHEET_NAME).filter(r => String(r[2]) === name)[0];
  const json = row ? row.slice(DATA_COL, DATA_COL + 4).join("") : "";
  const notes = get("연수소감").filter(r => String(r[2]) === name).map(r => ({ id:String(r[6] || ""), name:name, text:JSON.parse(r[4]), t:new Date(r[0]).getTime(), present:String(r[7]) === "예" }));
  const card = boardCards_(code, "").filter(c => c.name === name)[0] || null;
  const img = noticeImgs_(code, "").filter(x => x.name === name)[0] || null;
  return { ok:true, name:name, who:row ? String(row[3]) : "", data:json ? JSON.parse(json) : null, notes:notes, card:card, notice:img };
}

/* 실천 기록에 올린 파일 내용 (실천 기록 폴더 안의 파일만) */
function adminFile_(id, code){
  const rid = PropertiesService.getScriptProperties().getProperty("PRACTICE_FOLDER_ID");
  let f; try { f = DriveApp.getFileById(id); } catch (e) { throw new Error("파일을 찾을 수 없어요."); }
  let ok = false; const ps = f.getParents();
  while (ps.hasNext()) { const d = ps.next(); if (d.getName().indexOf(code + "_") !== 0) continue;   // 이 반 선생님 폴더의 파일만
    const g = d.getParents(); while (g.hasNext()) if (g.next().getId() === rid) ok = true; }
  if (!rid || !ok) throw new Error("실천 기록 파일만 볼 수 있어요.");
  const b = f.getBlob();
  return { ok:true, name:f.getName(), mime:b.getContentType(), file:Utilities.base64Encode(b.getBytes()) };
}
