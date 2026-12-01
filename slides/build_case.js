// AI 시대의 서·논술형 평가 — 연수 슬라이드 (일반 내용 버전)
const pptxgen = require("pptxgenjs");
const { applyTheme } = require("/root/.claude/skills/synced/3a682cee-e22e-4645-a187-2d23bdfad056_67af8d6b-9f22-43a6-9cd5-4b0e2008c511/pptx/scripts/apply_theme.js");
const OUT = process.argv[2] || "deck.pptx";

const THEME = {
  name: "연두 서논술형", headFontFace: "맑은 고딕", bodyFontFace: "맑은 고딕",
  colors: { dk1:"1F2A17", lt1:"FFFFFF", dk2:"35611C", lt2:"F1F8E4", accent1:"9CCC3D", accent2:"5F9A28", accent3:"D7EBAF",
    accent4:"E8792B", accent5:"FBE3D0", accent6:"6B7566", hlink:"35611C", folHlink:"5F9A28" }
};
const H = THEME.colors;
const pres = new pptxgen();
pres.layout = "LAYOUT_16x9";
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.title = "AI 활용 서·논술형 평가";
pres.author = "김수경";
const C = pres.SchemeColor;
const FOOT = "AI 활용 서·논술형 평가";
const SRC = "교육부·17개 시·도교육청·한국교육과정평가원 서·논술형 평가 연수 자료를 재구성";

/* ---------- 레이아웃 ---------- */
pres.defineSlideMaster({ title:"COVER", background:{ color:H.lt1 }, objects:[
  { placeholder:{ options:{ name:"title", type:"title", align:"left", x:0.6, y:1.45, w:5.3, h:1.75, fontSize:44, bold:true, color:C.text1, valign:"top", margin:0 }, text:"" } },
  { placeholder:{ options:{ name:"body", type:"body", x:0.6, y:3.4, w:5.3, h:0.4, fontSize:16, color:C.accent6, valign:"top", margin:0 }, text:"" } } ]});
pres.defineSlideMaster({ title:"SECTION", background:{ color:H.dk2 }, objects:[
  { placeholder:{ options:{ name:"title", type:"title", align:"left", x:3.3, y:1.5, w:6.1, h:1.1, fontSize:34, bold:true, color:C.background1, valign:"top", margin:0 }, text:"" } },
  { placeholder:{ options:{ name:"body", type:"body", x:3.3, y:2.75, w:6.1, h:2.0, fontSize:16, color:C.accent3, valign:"top", margin:0, paraSpaceAfter:8 }, text:"" } } ]});
const frame = (title, bg) => pres.defineSlideMaster({ title, background:{ color:bg }, objects:[
  { placeholder:{ options:{ name:"title", type:"title", align:"left", x:0.5, y:0.35, w:9.0, h:0.7, fontSize:28, bold:true, color:C.text1, valign:"middle", margin:0 }, text:"" } },
  { text:{ text:FOOT, options:{ x:0.5, y:5.2, w:5, h:0.25, fontSize:10, color:C.accent6, margin:0 } } } ],
  slideNumber:{ x:9.0, y:5.2, w:0.5, h:0.25, fontSize:10, color:H.accent6, align:"right" } });
frame("CONTENT", H.lt1);
frame("PRACTICE", H.lt2);

/* ---------- 도우미 ---------- */
let sec = "";
const section = t => { sec = t; pres.addSection({ title:t }); };
const slide = (master, title, notes) => { const s = pres.addSlide({ masterName:master, sectionTitle:sec }); s.addText(title, { placeholder:"title" }); if (notes) s.addNotes(notes); return s; };
const T = (s, text, o) => s.addText(text, Object.assign({ isTextBox:true, margin:0, valign:"top", fontSize:14, color:C.text1 }, o));
const box = (s, x, y, w, h, fill, name) => s.addShape(pres.ShapeType.roundRect, { x, y, w, h, fill:{ color:fill }, line:{ color:fill, width:0 }, rectRadius:0.08, objectName:name || "카드" });
const num = (s, n, x, y, d = 0.42, fill = C.accent2, color = C.background1) => s.addText(String(n), { shape:pres.ShapeType.ellipse, x, y, w:d, h:d, fill:{ color:fill }, line:{ color:fill, width:0 }, color, bold:true, fontSize:d > 0.5 ? 20 : 14, align:"center", valign:"middle", margin:0, objectName:"번호" });
const card = (s, x, y, w, h, head, body, o = {}) => {
  box(s, x, y, w, h, o.fill || C.background2);
  T(s, head, { x:x + 0.2, y:y + 0.18, w:w - 0.4, h:0.35, fontSize:o.hs || 16, bold:true, color:o.hc || C.text2 });
  if (body) T(s, body, { x:x + 0.2, y:y + 0.62, w:w - 0.4, h:h - 0.75, fontSize:14, color:o.bc || C.text1, paraSpaceAfter:4 });
};
const bullets = (s, items, o) => T(s, items.map((t, i) => ({ text:t, options:{ bullet:true, breakLine:i < items.length - 1 } })), Object.assign({ paraSpaceAfter:8 }, o));
const arrow = (s, x, y) => s.addShape(pres.ShapeType.rightArrow, { x, y, w:0.26, h:0.26, fill:{ color:C.accent1 }, line:{ color:C.accent1, width:0 }, objectName:"화살표" });
const source = s => T(s, SRC, { x:0.5, y:4.9, w:9, h:0.22, fontSize:10, color:C.accent6 });
const callout = (s, text, y = 4.25, o = {}) => { box(s, 0.5, y, 9, 0.55, o.fill || C.text2, "강조"); T(s, text, { x:0.75, y, w:8.5, h:0.55, fontSize:16, bold:true, color:o.color || C.background1, valign:"middle" }); };
const table = (s, rows, colW, y, o = {}) => s.addTable(rows.map((r, ri) => r.map((c, ci) => ({ text:c, options:{
    bold:ri === 0 || ci === 0, color:ri === 0 ? H.lt1 : H.dk1, fill:{ color:ri === 0 ? H.dk2 : ci === 0 ? H.accent3 : ri % 2 ? H.lt1 : H.lt2 },
    align:ri === 0 ? "center" : "left", valign:"middle", fontSize:14, margin:[4, 8, 4, 8] } }))),
  { x:o.x || 0.5, y, w:colW.reduce((a, b) => a + b, 0), colW, border:{ type:"solid", color:H.accent3, pt:0.75 }, rowH:o.rowH, objectName:"표" });
const divider = (n, title, lines, notes) => { const s = pres.addSlide({ masterName:"SECTION", sectionTitle:sec });
  s.addText(String(n), { isTextBox:true, x:0.6, y:1.1, w:2.4, h:2.6, fontSize:150, bold:true, color:C.accent1, margin:0, valign:"middle", objectName:"번호" });
  s.addText(title, { placeholder:"title" });
  s.addText(lines.map((t, i) => ({ text:t, options:{ bullet:true, breakLine:i < lines.length - 1 } })), { placeholder:"body" });
  if (notes) s.addNotes(notes); };
const practice = (n, title, goal, steps, check, notes) => { const s = slide("PRACTICE", `실습 ${n}  ${title}`, notes);
  T(s, goal, { x:0.5, y:1.15, w:9, h:0.4, fontSize:16, color:C.text2, bold:true });
  steps.forEach(([h, b], i) => { const y = 1.75 + i * 0.62; num(s, i + 1, 0.5, y); T(s, h, { x:1.1, y, w:2.6, h:0.42, fontSize:16, bold:true, valign:"middle" }); T(s, b, { x:3.75, y, w:5.75, h:0.42, fontSize:14, valign:"middle" }); });
  box(s, 0.5, 4.3, 9, 0.6, C.background1, "점검 질문"); T(s, [{ text:"점검 질문  ", options:{ bold:true, color:C.accent4 } }, { text:check }], { x:0.75, y:4.3, w:8.5, h:0.6, fontSize:14, valign:"middle" }); };

/* ================= 수업 사례 ================= */
const CAP = (s, x, y, w, h, label) => { // 캡처를 넣을 자리
  s.addShape(pres.ShapeType.roundRect, { x, y, w, h, fill:{ color:C.background1 }, line:{ color:H.accent2, width:1.25, dashType:"dash" }, rectRadius:0.06, objectName:"캡처 자리" });
  T(s, [{ text:"캡처 넣을 자리\n", options:{ fontSize:11, bold:true, color:C.accent2 } }, { text:label, options:{ fontSize:13, color:C.accent6 } }], { x:x + 0.15, y, w:w - 0.3, h, align:"center", valign:"middle" }); };
const EXP = (s, n) => s.addText(`체험 ${n}`, { shape:pres.ShapeType.roundRect, rectRadius:0.15, x:8.3, y:0.42, w:1.2, h:0.42, fill:{ color:C.accent4 }, line:{ color:C.accent4, width:0 }, color:C.background1, bold:true, fontSize:15, align:"center", valign:"middle", margin:0, objectName:"체험 표시" });
const URL_TXT = "ddukyong.github.io/ethics/?c=practice26";

section("수업 사례");
{ const s = pres.addSlide({ masterName:"SECTION", sectionTitle:sec });
  T(s, "수업 사례", { x:0.6, y:1.0, w:2.6, h:0.4, fontSize:18, bold:true, color:C.accent1 });
  s.addText("질문 하나로 시작하는\n나의 탐구", { placeholder:"title" });
  s.addText(["통합사회2  ·  공간 불평등","Q-메이커스 웹앱으로 운영한 6차시 탐구 수업","최종 과제: 정책 제안서 (서·논술형)"].map((t, i, a) => ({ text:t, options:{ bullet:true, breakLine:i < a.length - 1 } })), { placeholder:"body" });
  s.addNotes("지금부터 실제로 운영한 수업을 보여 드리겠습니다. 설명만 듣기보다 학생 화면을 직접 해 보시면서 따라오시게 할 거예요. 중간에 세 번 휴대폰이나 노트북을 꺼내실 일이 있습니다."); }

{ const s = slide("CONTENT", "수업 개요", "성취기준 하나를 6차시 동안 질문 → 탐구 → 제안으로 풀어 간 수업입니다. 1~4차시는 모둠, 5~6차시는 개인이 새 사례로 같은 과정을 혼자 해 봅니다. 마지막 정책 제안서가 서·논술형 수행평가예요.");
  box(s, 0.5, 1.2, 9, 0.75, C.background2);
  T(s, [{ text:"[10통사2-02-03]  ", options:{ bold:true, color:C.accent2 } }, { text:"사회 및 공간 불평등 현상의 사례를 조사하고, 정의로운 사회를 만들기 위한 다양한 제도와 시민으로서의 실천 방안을 제안한다." }], { x:0.7, y:1.2, w:8.6, h:0.75, valign:"middle" });
  [["1~2차시","질문 생성하기","질문 쏟아내기, 묶기, 질문사다리로 다듬기"],["2~3차시","학습 설계하기","하위 질문과 조사 계획, 자료 조사"],["3~4차시","답 찾고 종합하기","답변 작성, 발표와 댓글, 배움 정리"],["5~6차시","혼자 다시 해 보기","새 사례 탐구 계획서, 조사 기록, 정책 제안서"]].forEach(([k, h, b], i) => { const x = 0.5 + i * 2.3;
    box(s, x, 2.2, 2.1, 2.1, i === 3 ? C.text2 : C.background2);
    T(s, k, { x:x + 0.18, y:2.35, w:1.75, h:0.3, fontSize:12, bold:true, color:i === 3 ? C.accent1 : C.accent2 });
    T(s, h, { x:x + 0.18, y:2.68, w:1.75, h:0.4, fontSize:16, bold:true, color:i === 3 ? C.background1 : C.text2 });
    T(s, b, { x:x + 0.18, y:3.15, w:1.75, h:1.05, color:i === 3 ? C.accent3 : C.text1 }); if (i < 3) arrow(s, x + 2.12, 3.1); });
  T(s, "모든 단계에서 성찰하기  ·  수업 전체가 하나의 웹앱(Q-메이커스) 안에서 이어짐", { x:0.5, y:4.5, w:9, h:0.3, color:C.accent6 }); }

{ const s = slide("PRACTICE", "학생이 되어 질문 쏟아내기", "[진행] 1) QR을 띄우고 접속을 안내합니다. 학번은 아무 숫자 4자리, 이름은 본명이나 별명, 모둠은 앉은 자리 기준으로 고르게 합니다.\n2) 교사 화면에서 '지금 이 활동으로 학생 모두 보내기'로 0-1 질문 쏟아내기 연습을 엽니다.\n3) 사진을 보고 떠오르는 질문을 3분 동안 최대한 많이 쓰게 합니다. 정답이 있는 질문, 왜·어떻게 질문 모두 괜찮다고 말해 주세요.\n4) 그동안 강사 화면에 현황판을 띄워 질문이 쌓이는 모습을 보여 줍니다.\n[멘트] 학생들도 이렇게 시작했습니다. 서·논술형 평가의 출발은 답이 아니라 질문이었어요.");
  EXP(s, 1);
  s.addImage({ path:__dirname + "/qr_practice.png", x:0.5, y:1.2, w:2.9, h:2.9, altText:"Q-메이커스 연습 수업 접속 QR 코드", objectName:"QR" });
  T(s, URL_TXT, { x:0.5, y:4.2, w:2.9, h:0.3, fontSize:11, color:C.accent6, align:"center" });
  T(s, "이렇게 들어와요", { x:3.9, y:1.2, w:5.6, h:0.35, fontSize:17, bold:true, color:C.text2 });
  [["QR을 찍거나 주소 입력","수업 코드 practice26이 자동으로 들어가요"],["학번과 이름 쓰기","학번은 아무 숫자 4자리, 이름은 별명도 괜찮아요"],["모둠 고르기","앉은 자리의 모둠 번호를 고르세요"]].forEach(([h, b], i) => { const y = 1.7 + i * 0.68;
    num(s, i + 1, 3.9, y); T(s, h, { x:4.5, y, w:5, h:0.3, fontSize:15, bold:true }); T(s, b, { x:4.5, y:y + 0.31, w:5, h:0.3, color:C.accent6 }); });
  box(s, 3.9, 3.85, 5.6, 0.75, C.background1);
  T(s, [{ text:"할 일 (3분)  ", options:{ bold:true, color:C.accent4 } }, { text:"사진을 보고 떠오르는 질문을 최대한 많이 써 보세요." }], { x:4.1, y:3.85, w:5.2, h:0.75, valign:"middle" }); }

{ const s = slide("CONTENT", "서·논술형 평가를 이렇게 구조화했어요", "[멘트] 6차시의 활동이 따로 노는 것이 아니라, 마지막 정책 제안서를 쓰기 위한 쓰기 과정이 되도록 짰습니다. 단계마다 남는 기록이 곧 평가 근거예요. 특히 제안서를 쓸 때 칸마다 앞에서 쓴 내 기록이 펼쳐져서, 학생이 처음부터 새로 쓰지 않고 과정 기록을 이어서 씁니다.");
  [["질문","질문사다리"],["계획","탐구 계획서"],["조사","조사 내용·출처\n·AI 활용 표시"],["해석","해석\n(AI 없이)"],["제안서","정책 제안서\n·자기 점검표"]].forEach(([h, e], i) => { const x = 0.5 + i * 1.84;
    box(s, x, 1.25, 1.58, 0.75, C.text2); T(s, h, { x, y:1.25, w:1.58, h:0.75, fontSize:17, bold:true, color:C.background1, align:"center", valign:"middle" });
    if (i < 4) arrow(s, x + 1.58, 1.5); box(s, x, 2.15, 1.58, 0.85, C.background2); T(s, e, { x, y:2.15, w:1.58, h:0.85, fontSize:13, align:"center", valign:"middle" }); });
  T(s, "남는 평가 근거", { x:0.5, y:3.05, w:3, h:0.25, fontSize:11, bold:true, color:C.accent2 });
  CAP(s, 0.5, 3.4, 2.9, 1.4, "질문사다리 화면"); CAP(s, 3.55, 3.4, 2.9, 1.4, "조사 기록 화면"); CAP(s, 6.6, 3.4, 2.9, 1.4, "제안서 쓰기 화면\n(앞에서 쓴 내 기록 펼침)"); }

{ const s = slide("CONTENT", "과제와 채점기준", "[멘트] 과제 조건 세 가지가 채점 요소 여섯 개로 그대로 이어집니다. 마지막 '정직한 자료 활용'은 AI를 막는 대신, 출처와 AI 활용을 밝히고 해석을 스스로 썼는지를 점수로 본 요소예요. 학생도 제출 전에 이 기준표로 스스로 점검합니다.");
  box(s, 0.5, 1.2, 3.9, 3.6, C.background2);
  T(s, "과제", { x:0.7, y:1.35, w:3.5, h:0.3, fontSize:15, bold:true, color:C.text2 });
  T(s, "『공간 불평등 완화를 위한 제도 및 시민 실천 제안서』 쓰기", { x:0.7, y:1.7, w:3.5, h:0.6, bold:true });
  bullets(s, ["새 사례를 수치·출처로 제시하고 공간 불평등인 이유 설명","구조적 원인을 고려한 제도 방안과 시민 실천 방안 제안","내 진로와 연결"], { x:0.7, y:2.4, w:3.5, h:2.3, paraSpaceAfter:6 });
  table(s, [["채점 요소","배점"],["문제 진단 (사례와 근거)","4"],["개념 적용 (공간 불평등 판단)","4"],["제도적 방안 (원인과의 연결)","4"],["시민 실천 방안","3"],["진로 연결과 성찰","2"],["정직한 자료 활용","3"] ], [3.9, 1.0], 1.2, { rowH:0.5, x:4.6 });
 }

{ const s = slide("PRACTICE", "학생이 되어 AI로 자료 찾기", "[진행] 1) 교사 화면에서 3-1 '하위 질문 자료 조사'로 학생 모두 보내기를 누릅니다.\n2) 자료 칸의 '조사 꿀팁'을 열고, 'AI에게 이렇게 묻기' 예시를 복사해 각자 쓰는 AI에 붙여 넣게 합니다.\n3) AI가 알려 준 기관이나 통계를 원래 출처에서 찾아 조사 내용과 출처 칸에 쓰고, AI 활용 표시 칸에 무엇을 물었는지 적게 합니다.\n[멘트] 학생에게 AI는 답이 아니라 길잡이였습니다. 어디서 찾을지는 묻되, 수치는 원래 출처에서 확인하고, 해석은 스스로 씁니다.");
  EXP(s, 2);
  [["조사 꿀팁 열기","자료 칸의 ‘조사 꿀팁 — AI와 함께 자료 조사하기’"],["AI에게 묻기","‘AI에게 이렇게 묻기’ 예시를 복사해 ○○만 바꾸기"],["원래 출처에서 확인","AI가 말한 수치는 기관·통계에서 찾아 쓰기"],["AI 활용 표시","무엇을 물었는지 한 줄로 적기"]].forEach(([h, b], i) => { const y = 1.25 + i * 0.85;
    num(s, i + 1, 0.5, y); T(s, h, { x:1.1, y, w:3.4, h:0.32, fontSize:15, bold:true }); T(s, b, { x:1.1, y:y + 0.34, w:3.4, h:0.45, color:C.accent6 }); });
  CAP(s, 4.8, 1.2, 4.7, 3.6, "조사 꿀팁 화면\n(AI에게 이렇게 묻기, AI 활용 표시 칸)"); }

{ const s = slide("CONTENT", "학생에게 AI를 이렇게 쓰게 했어요", "[멘트] 방금 해 보신 흐름이 학생에게 준 약속입니다. AI를 쓸 수 있는 곳과 스스로 할 곳을 나누고, 그 약속을 채점기준의 '정직한 자료 활용'으로 연결했습니다.");
  [["① 검색어 만들기","핵심 개념어와 비슷한 말, 연도"],["② 찾을 곳 묻기","어느 기관에 통계가 있는지"],["③ 출처에서 확인","확인 안 되면 쓰지 않기"],["④ 내 말로 해석","AI에게는 비약이 있는지만 점검"]].forEach(([h, b], i) => { const x = 0.5 + i * 2.3;
    box(s, x, 1.2, 2.1, 1.35, C.background2); T(s, h, { x:x + 0.15, y:1.32, w:1.8, h:0.35, fontSize:15, bold:true, color:C.text2 }); T(s, b, { x:x + 0.15, y:1.72, w:1.8, h:0.75 }); if (i < 3) arrow(s, x + 2.12, 1.75); });
  card(s, 0.5, 2.8, 4.35, 2.0, "AI를 쓰지 않는 칸", null, { fill:C.accent5, hc:C.accent4 });
  bullets(s, ["질문 만들기와 질문사다리","공간 불평등 정의 한 문장","해석 칸, 제안서 본문"], { x:0.7, y:3.4, w:3.95, h:1.35, paraSpaceAfter:4 });
  card(s, 5.15, 2.8, 4.35, 2.0, "채점기준과의 연결", null);
  T(s, "정직한 자료 활용 (3점)\n출처를 밝히고, AI를 쓴 곳을 표시하고, 해석과 논증을 스스로 썼는가", { x:5.35, y:3.4, w:3.95, h:1.35 }); }

{ const s = slide("PRACTICE", "집중 모드 켜 보기", "[진행] 1) 교사 화면에서 '집중 모드(이탈 시간 기록)'를 켭니다. 참여자 화면에 '집중 모드가 켜졌어요' 안내가 뜨고, 노트북은 전체 화면으로 시작하라는 안내가 나옵니다.\n2) 일부러 다른 탭이나 AI 앱으로 10초쯤 갔다가 돌아오게 합니다.\n3) 돌아오면 '○초 동안 화면을 벗어났어요. 이 시간은 선생님께 기록돼요'가 뜹니다.\n4) 강사는 '화면 이탈 기록'을 열어 누가 몇 시에 몇 초 벗어났는지 보여 줍니다. 끝나면 집중 모드를 끕니다.\n[멘트] 해석과 제안서 쓰기처럼 AI 없이 해야 하는 단계에서 켰습니다. 막기보다 '지금은 스스로 하는 시간'이라는 신호예요.");
  EXP(s, 3);
  [["강사가 집중 모드 켜기","참여자 화면에 ‘집중 모드’ 표시가 떠요"],["다른 앱에 다녀오기","다른 탭이나 AI 앱에 10초쯤 갔다가 돌아오기"],["돌아와서 확인하기","벗어난 시간이 안내되고 선생님께 기록돼요"]].forEach(([h, b], i) => { const y = 1.3 + i * 1.1;
    num(s, i + 1, 0.5, y); T(s, h, { x:1.1, y, w:3.4, h:0.35, fontSize:16, bold:true }); T(s, b, { x:1.1, y:y + 0.38, w:3.4, h:0.55, color:C.accent6 }); });
  CAP(s, 4.8, 1.2, 4.7, 3.6, "학생 화면의 집중 모드 안내와\n교사의 ‘화면 이탈 기록’ 표"); }

{ const s = slide("CONTENT", "집중 모드는 언제, 어떻게 썼나", "[멘트] 집중 모드는 AI 허용 범위를 수업 안에서 지키게 하는 장치였습니다. 자료 조사처럼 AI를 쓰는 단계에서는 끄고, 해석과 제안서 쓰기에서는 켰어요. 학생에게 미리 알렸고, 기록은 벌점이 아니라 대화를 시작하는 근거로 썼습니다. 다른 기기로 AI를 쓰는 것까지 막지는 못하니 교실 순회와 함께 써야 합니다.");
  table(s, [["단계","AI 사용","집중 모드"],["질문 만들기","사용 안 함","켬"],["자료 조사","사용 가능 (표시)","끔"],["정의·해석","사용 안 함","켬"],["제안서 쓰기","사용 안 함","켬"]], [1.45, 1.95, 1.1], 1.2, { rowH:0.6 });
  card(s, 5.3, 1.2, 4.2, 1.95, "어떻게 작동하나", null);
  bullets(s, ["노트북: 전체 화면을 나가면 가려짐","태블릿·휴대폰: 앱 전환, 화면 분할 감지","벗어난 시간이 교사 화면에 남음"], { x:5.5, y:1.75, w:3.8, h:1.3, fontSize:13, paraSpaceAfter:4 });
  card(s, 5.3, 3.3, 4.2, 1.5, "쓸 때 지킨 것", null, { fill:C.accent5, hc:C.accent4 });
  bullets(s, ["켜기 전에 학생에게 미리 알리기","기록은 처벌이 아니라 대화의 근거로","다른 기기 사용은 교실 순회로 함께 살피기"], { x:5.5, y:3.85, w:3.8, h:0.9, fontSize:13, paraSpaceAfter:3 }); }

{ const s = slide("PRACTICE", "피드백이 도착하는 순간", "[진행] 1) 참여자 몇 분이 방금 쓴 조사 내용을 강사 화면에서 엽니다.\n2) 그 자리에서 '선생님 의견'을 남깁니다. 예: '출처에 기준 연도를 더해 볼까요?'\n3) 참여자에게 화면을 새로 보게 하면 의견이 도착해 있습니다. 보고 고쳐서 다시 저장하게 합니다.\n[멘트] 수업에서는 이렇게 쓰는 도중에 피드백을 받고 바로 고쳤습니다. 피드백이 점수 통지가 아니라 고쳐 쓸 기회가 되는 순간이에요.");
  EXP(s, 4);
  [["강사가 의견 남기기","참여자가 쓴 조사 내용에 그 자리에서 한 줄 의견"],["참여자 화면에 도착","‘받은 의견 보고 고치기’에 표시"],["고쳐서 다시 저장","고친 기록이 그대로 남음"]].forEach(([h, b], i) => { const y = 1.3 + i * 1.1;
    num(s, i + 1, 0.5, y); T(s, h, { x:1.1, y, w:3.4, h:0.35, fontSize:16, bold:true }); T(s, b, { x:1.1, y:y + 0.38, w:3.4, h:0.55, color:C.accent6 }); });
  CAP(s, 4.8, 1.2, 4.7, 3.6, "교사 의견 남기기 화면과\n학생의 ‘받은 의견 보고 고치기’ 화면"); }

{ const s = slide("CONTENT", "피드백은 네 갈래로", "[멘트] 웹앱 덕분에 피드백 주체를 넷으로 나눌 수 있었습니다. 교사 피드백은 두 번, 쓰는 도중에 줬고, 동료 댓글과 자기 점검이 그 사이를 채웠습니다. 교사는 현황판과 배움 정리 모아 보기로 전체를 한눈에 봤어요.");
  table(s, [["누가","무엇에","언제"],["교사","하위 질문별 조사 내용에 의견 → 학생이 고침","3차시"],["동료","모둠 발표에 댓글","4차시"],["교사","탐구 계획서 구역별 피드백 → 다시 제출","5차시"],["학생 자신","제출 전 채점기준표로 자기 점검, 고친 점 기록","6차시"]], [1.3, 2.95, 0.9], 1.2, { rowH:0.62 });
  CAP(s, 6.0, 1.2, 3.5, 3.6, "교사 현황판 또는\n채점기준표 자기 점검 화면"); }

{ const s = slide("CONTENT", "교사는 AI를 이렇게 썼어요", "[작성 필요] 선생님이 실제로 하신 것만 남기고 나머지 칸은 지우세요. 쓰신 프롬프트가 있으면 캡처로 넣으면 가장 좋습니다.");
  [["웹앱 만들기","(작성 필요)"],["학생용 AI 질문 예시","(작성 필요)"],["과제와 채점기준 다듬기","(작성 필요)"],["피드백","(작성 필요)"]].forEach(([h, b], i) => { const x = 0.5 + (i % 2) * 2.3, y = 1.2 + Math.floor(i / 2) * 1.8;
    s.addShape(pres.ShapeType.roundRect, { x, y, w:2.1, h:1.6, fill:{ color:C.background2 }, line:{ color:H.accent2, width:1, dashType:"dash" }, rectRadius:0.08, objectName:"작성 필요" });
    T(s, h, { x:x + 0.15, y:y + 0.15, w:1.8, h:0.6, fontSize:15, bold:true, color:C.text2 }); T(s, b, { x:x + 0.15, y:y + 0.8, w:1.8, h:0.6, color:C.accent6 }); });
  CAP(s, 5.15, 1.2, 4.35, 3.4, "실제로 쓴 프롬프트나\nAI와 나눈 대화 화면"); }

{ const s = slide("CONTENT", "학생 결과물", "[작성 필요] 이름과 학번을 가린 결과물 2개. 한 편은 과정 기록이 제안서로 잘 이어진 예, 한 편은 피드백을 받고 고친 예를 고르면 앞의 이야기와 맞습니다.");
  CAP(s, 0.5, 1.2, 4.35, 3.0, "학생 결과물 ①\n(이름·학번 가리기)"); CAP(s, 5.15, 1.2, 4.35, 3.0, "학생 결과물 ②\n(이름·학번 가리기)");
  T(s, "결과물 ①에 대한 한 줄 설명 (작성 필요)", { x:0.5, y:4.35, w:4.35, h:0.4, color:C.accent6 }); T(s, "결과물 ②에 대한 한 줄 설명 (작성 필요)", { x:5.15, y:4.35, w:4.35, h:0.4, color:C.accent6 }); }

(async () => { await pres.writeFile({ fileName:OUT }); await applyTheme(OUT, THEME); console.log("written", OUT); })();
