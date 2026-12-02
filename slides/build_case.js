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
const { imageSize } = (() => { const sz = f => { const b = require("fs").readFileSync(f); if (b[0] === 0x89) return { w:b.readUInt32BE(16), h:b.readUInt32BE(20) };
  let i = 2; while (i < b.length) { const m = b[i + 1], L = b.readUInt16BE(i + 2); if (m >= 0xC0 && m <= 0xCF && ![0xC4, 0xC8, 0xCC].includes(m)) return { h:b.readUInt16BE(i + 5), w:b.readUInt16BE(i + 7) }; i += 2 + L; } }; return { imageSize:sz }; })();
const IMG = (s, file, x, y, w, h, alt, cap, o = {}) => { // 테두리 안에 비율 맞춰 넣기 (top 정렬 가능)
  const p = __dirname + "/img/" + file, d = imageSize(p), r = d.w / d.h;
  s.addShape(pres.ShapeType.roundRect, { x, y, w, h, fill:{ color:C.background2 }, line:{ color:H.accent3, width:0.75 }, rectRadius:0.06, objectName:"사진 틀" });
  let iw = w - 0.12, ih = iw / r; if (ih > h - 0.12) { if (o.top) { s.addImage({ path:p, x:x + 0.06, y:y + 0.06, w:iw, h:h - 0.12, sizing:{ type:"crop", w:iw, h:h - 0.12, x:0, y:0 }, altText:alt, objectName:alt }); ih = -1; } else { ih = h - 0.12; iw = ih * r; } }
  if (ih > 0) s.addImage({ path:p, x:x + (w - iw) / 2, y:y + (h - ih) / 2, w:iw, h:ih, altText:alt, objectName:alt });
  if (cap) T(s, cap, { x, y:y + h + 0.04, w, h:0.22, fontSize:10, color:C.accent6 }); };
const TAG = (s, text, color) => s.addText(text, { shape:pres.ShapeType.roundRect, rectRadius:0.15, x:8.3, y:0.42, w:1.2, h:0.42, fill:{ color }, line:{ color, width:0 }, color:C.background1, bold:true, fontSize:15, align:"center", valign:"middle", margin:0, objectName:"체험 표시" });
const Q = (s, text, cite, x, y, w, h) => { box(s, x, y, w, h, C.accent5, "인용"); T(s, [{ text, options:{ breakLine:!!cite } }].concat(cite ? [{ text:cite, options:{ fontSize:10, color:C.accent6 } }] : []), { x:x + 0.15, y:y + 0.08, w:w - 0.3, h:h - 0.16, valign:"middle", fontSize:13 }); };
const URL_TXT = "ddukyong.github.io/ethics/?c=practice26";
const SRC_NOTE = "학생 이름·학번은 바꾸고 얼굴은 흐리게 처리한 수업 기록";

section("수업 사례");
{ const s = pres.addSlide({ masterName:"SECTION", sectionTitle:sec });
  T(s, "수업 사례", { x:0.6, y:1.0, w:2.6, h:0.4, fontSize:18, bold:true, color:C.accent1 });
  s.addText("질문 하나로 시작하는\n나의 탐구", { placeholder:"title" });
  s.addText(["1~4차시: 모둠으로 질문 만들기부터 발표까지 탐구 과정 익히기","5·6차시: 혼자 새 사례로 탐구하고 정책 제안서 쓰기 (서·논술형)","Q-메이커스 웹앱 하나로 진행"].map((t, i, a) => ({ text:t, options:{ bullet:true, breakLine:i < a.length - 1 } })), { placeholder:"body" });
  s.addNotes("지금부터 실제로 운영한 수업을 보여 드리겠습니다. 설명만 듣기보다 학생 화면을 직접 해 보시면서 따라오시게 할 거예요. 중간에 두 번 휴대폰이나 노트북을 꺼내실 일이 있습니다."); }

{ const s = slide("CONTENT", "수업 개요", "1~4차시에는 모둠으로 탐구 과정을 한 바퀴 익혔습니다. 서·논술형 평가는 그다음 5·6차시예요. 한 달 동안 각자 진로 분야의 새 사례로 탐구 계획서를 쓰고 피드백을 받아 다시 내고, 조사 기록을 바탕으로 정책 제안서를 써서 채점기준표로 스스로 점검한 뒤 제출합니다.");
  T(s, "1~4차시 · 모둠으로 탐구 과정 익히기", { x:0.5, y:1.12, w:4.2, h:0.28, fontSize:12, bold:true, color:C.accent2 });
  [["여는 활동·1차시","질문 생성하기","사진·자료 보고 질문 쏟아내기"],["2차시","학습 설계하기","질문사다리, 하위 질문과 조사 계획"],["3·4차시","답 찾고 종합하기","자료 조사, 보완 의견, 발표"]].forEach(([k, h, b], i) => { const y = 1.45 + i * 0.86;
    box(s, 0.5, y, 4.1, 0.76, C.background2);
    T(s, k, { x:0.63, y, w:1.4, h:0.76, fontSize:11, bold:true, color:C.accent2, valign:"middle" });
    T(s, h, { x:2.1, y:y + 0.07, w:2.4, h:0.3, fontSize:14, bold:true, color:C.text2 });
    T(s, b, { x:2.1, y:y + 0.38, w:2.45, h:0.32, fontSize:11 }); });
  arrow(s, 4.72, 2.62);
  T(s, "5·6차시 개인 탐구 (한 달) = 서·논술형 평가", { x:5.05, y:1.12, w:4.45, h:0.28, fontSize:12, bold:true, color:C.accent4 });
  box(s, 5.05, 1.45, 4.45, 2.52, C.text2, "서논술형 평가 구역");
  [["5차시","탐구 계획",["진로 분야의 새 사례 찾고 탐구 질문 정하기","잘못 쓴 계획서를 고쳐 보며 배우기","탐구 계획서 제출 → 교사 구역별 피드백 → 다시 제출"]],
   ["6차시","조사와 정책 제안서",["조사 내용·출처·해석, AI 활용 표시","앞의 기록을 이어 정책 제안서 쓰기","채점기준표로 자기 점검 → 제출"]]].forEach(([k, h, items], i) => { const x = 5.2 + i * 2.17;
    T(s, k, { x, y:1.55, w:2.05, h:0.25, fontSize:11, bold:true, color:C.accent1 });
    T(s, h, { x, y:1.8, w:2.05, h:0.3, fontSize:14, bold:true, color:C.background1 });
    T(s, items.map((t, j) => ({ text:t, options:{ bullet:true, breakLine:j < items.length - 1 } })), { x, y:2.15, w:2.05, h:1.75, fontSize:11, color:C.accent3, paraSpaceAfter:4 }); });
  [["11. 20.","계획서"],["11. 27.","재제출"],["12. 18.","정책 제안서"],["12. 21.","결과 공유회"]].forEach(([d, t], i) => { const x = 5.05 + i * 1.14;
    s.addShape(pres.ShapeType.ellipse, { x:x + 0.02, y:4.12, w:0.16, h:0.16, fill:{ color:i === 2 ? C.accent4 : C.accent1 }, line:{ color:i === 2 ? C.accent4 : C.accent1, width:0 }, objectName:"일정 점" });
    T(s, [{ text:d, options:{ bold:true, color:i === 2 ? C.accent4 : C.text2, breakLine:true } }, { text:t }], { x:x + 0.24, y:4.07, w:0.95, h:0.45, fontSize:11 }); });
  T(s, "학생 14명, 5모둠 · Q-메이커스 웹앱 하나로 진행", { x:0.5, y:4.15, w:4.2, h:0.3, fontSize:11, color:C.accent6 });
  T(s, [{ text:"관련 성취기준  ", options:{ bold:true, color:C.accent2 } }, { text:"[10통사2-02-03] 사회 및 공간 불평등 현상의 사례를 조사하고, 정의로운 사회를 만들기 위한 다양한 제도와 시민으로서의 실천 방안을 제안한다." }], { x:0.5, y:4.58, w:9, h:0.45, fontSize:11 }); }

{ const s = slide("CONTENT", "서·논술형 평가를 이렇게 구조화했어요", "[멘트] 먼저 평가의 큰 그림입니다. 활동이 따로 노는 것이 아니라, 마지막 정책 제안서를 쓰기 위한 쓰기 과정이 되도록 짰습니다. 단계마다 남는 기록이 곧 평가 근거예요. 다음 두 장에서 실제 기록을 보여 드릴게요.");
  [["질문","질문사다리"],["계획","탐구 계획서"],["조사","조사·출처·AI 표시"],["해석","해석 (AI 없이)"],["제안서","제안서·자기 점검"]].forEach(([h, e], i) => { const x = 0.5 + i * 1.84;
    box(s, x, 1.15, 1.58, 0.5, C.text2); T(s, h, { x, y:1.15, w:1.58, h:0.5, fontSize:15, bold:true, color:C.background1, align:"center", valign:"middle" });
    if (i < 4) arrow(s, x + 1.58, 1.27); T(s, e, { x, y:1.7, w:1.58, h:0.3, fontSize:11, align:"center", color:C.accent6 }); });
  [["기록이 저절로 남아요","단계마다 쓴 질문사다리, 계획서, 조사 기록이 웹앱에 그대로 저장돼 평가 근거가 됩니다."],["앞의 기록을 이어 써요","칸마다 앞에서 쓴 내 기록이 펼쳐져, 처음부터 새로 쓰지 않고 과정 기록을 엮어 씁니다."],["점검해야 제출돼요","채점기준표로 요소마다 스스로 점검하고 고친 점을 적어야 제출 버튼이 열립니다."]].forEach(([h, b], i) => card(s, 0.5 + i * 3.1, 2.3, 2.8, 2.4, h, b)); }

{ const s = slide("CONTENT", "평가 근거 ① 질문사다리", "[멘트] 모둠이 질문 하나를 개념, 범위와 대상, 탐구형 순서로 한 칸씩 다듬은 기록입니다. 사실을 묻던 질문이 원인과 조건을 묻는 질문으로 바뀌는 과정이 그대로 남아요.");
  IMG(s, "c_lad1.jpg", 0.5, 1.1, 4.42, 3.6, "질문사다리 출발 질문과 1단계", ""); IMG(s, "c_lad2.jpg", 5.08, 1.1, 4.42, 3.6, "질문사다리 2단계와 3단계", "");
  T(s, "5모둠 질문사다리 (" + SRC_NOTE + ")", { x:0.5, y:4.78, w:9, h:0.22, fontSize:10, color:C.accent6 }); }

{ const s = slide("CONTENT", "평가 근거 ② 조사 기록과 AI 활용 표시", "[멘트] 하위 질문마다 조사 내용, 출처, 해석을 나눠 쓰고, AI를 썼다면 어디에 썼는지 맨 아래 'AI 활용 표시'에 남겼습니다. 조사 내용은 있는 그대로, 해석은 AI 없이 내 말로. 이 기록이 제안서의 '문제 진단(사례와 근거)'을 채점하는 근거가 됩니다.");
  IMG(s, "c_res.jpg", 0.5, 1.1, 9, 3.6, "학생의 하위 질문 조사 내용, 출처, 해석, AI 활용 표시", "");
  T(s, "3모둠 학생의 조사 기록 (" + SRC_NOTE + ")", { x:0.5, y:4.78, w:9, h:0.22, fontSize:10, color:C.accent6 }); }

{ const s = slide("CONTENT", "과제와 채점기준", "[멘트] 한 달 동안 혼자 탐구한 뒤 내는 정책 제안서가 서·논술형 평가입니다. 성취기준의 두 축인 '불평등 현상의 사례 조사'와 '제도와 시민 실천 방안 제안'이 채점 요소 네 개(15점)로 그대로 이어집니다. 수준 사이 점수 간격은 모두 1점으로 맞췄어요. 학생은 이 기준표로 스스로 점검해야 제출할 수 있어요.");
  box(s, 0.5, 1.2, 3.9, 3.6, C.background2);
  T(s, "과제", { x:0.7, y:1.35, w:3.5, h:0.3, fontSize:15, bold:true, color:C.text2 });
  T(s, "『공간 불평등 완화를 위한 제도 및 시민 실천 제안서』 쓰기", { x:0.7, y:1.7, w:3.5, h:0.6, bold:true });
  bullets(s, ["새 사례를 수치·출처로 제시하고 공간 불평등인 이유 설명","구조적 원인을 고려한 제도 방안과 시민 실천 방안 제안"], { x:0.7, y:2.4, w:3.5, h:1.6, paraSpaceAfter:6 });
  T(s, "11. 20. 계획서 → 11. 27. 재제출 → 12. 18. 제안서 → 12. 21. 공유회", { x:0.7, y:4.15, w:3.5, h:0.55, fontSize:11, color:C.accent6 });
  table(s, [["채점 요소","배점"],["문제 진단 (사례와 근거)","4"],["개념 적용 (공간 불평등 판단)","4"],["제도적 방안 (원인과의 연결)","4"],["시민 실천 방안","3"],["합계","15"]], [3.9, 1.0], 1.2, { rowH:0.6, x:4.6 });
  T(s, "4점 요소 4·3·2·1점, 3점 요소 3·2·1점 (간격 모두 1점)", { x:4.6, y:4.86, w:4.9, h:0.25, fontSize:10, color:C.accent6 }); }

{ const s = slide("CONTENT", "학생에게 AI를 이렇게 쓰게 했어요", "[멘트] 조사 단계에서 학생 화면에는 'AI 활용법' 꿀팁이 함께 떠 있었습니다. 꿀팁의 질문 예시를 복사해 쓰고, AI를 어디에 썼는지 스스로 적었어요. 이 학생의 성찰처럼, 학생들도 AI에 기대는 것을 스스로 돌아봤습니다. (원하면 교사 화면에서 3-1 조사 꿀팁을 열어 시연)");
  [["① 검색어 만들기","핵심어와 비슷한 말"],["② 찾을 곳 묻기","어느 기관의 통계인지"],["③ 출처에서 확인","확인 안 되면 쓰지 않기"],["④ 내 말로 해석","AI에겐 비약만 점검"]].forEach(([h, b], i) => { const x = 0.5 + i * 2.3;
    box(s, x, 1.15, 2.1, 0.9, C.background2); T(s, h, { x:x + 0.15, y:1.22, w:1.8, h:0.32, fontSize:14, bold:true, color:C.text2 }); T(s, b, { x:x + 0.15, y:1.55, w:1.8, h:0.4, fontSize:12 }); if (i < 3) arrow(s, x + 2.12, 1.47); });
  T(s, "학생들이 실제로 적은 AI 활용 표시", { x:0.5, y:2.3, w:4.6, h:0.3, fontSize:13, bold:true, color:C.accent2 });
  bullets(s, ["검색어 추천 받음","검색어와 출처 물어봤고 내 말로 해석해서 점검받음","어떤 자료를 써야 할지, 낱말 뜻, 출처가 명확한지 질문","논문을 찾아주고 내용을 요약해줌"], { x:0.5, y:2.7, w:4.6, h:2.0, fontSize:14, paraSpaceAfter:6 });
  Q(s, "AI를 아예 쓰지 않고 자료 조사를 해보려고 노력했지만 … AI 도움을 받은 점이 스스로 아쉽고 AI를 사용하지 않고도 자료 조사를 할 수 있도록 발전하고 싶다.", "4모둠 학생의 배움 정리 (원문 일부)", 5.4, 2.3, 4.1, 2.4); }

{ const s = slide("PRACTICE", "집중 모드 켜 보기", "[준비] Q-메이커스는 집중 모드가 처음부터 켜져 있어요. 그대로 둔 채 시작합니다.\n[진행] 0) QR로 참여자들이 들어오면 바로 집중 모드 안내가 뜹니다. 1) 교사 화면에서 '집중 모드(이탈 시간 기록)'를 켭니다. 노트북은 '전체 화면으로 시작하기' 안내가 뜹니다.\n2) 일부러 다른 탭이나 AI 앱으로 10초쯤 갔다가 돌아오게 합니다.\n3) 돌아오면 '○초 동안 화면을 벗어났어요. 이 시간은 선생님께 기록돼요'가 뜹니다.\n4) 강사는 '화면 이탈 기록'을 열어 누가 몇 시에 몇 초 벗어났는지 보여 줍니다. 5) 끝나면 집중 모드를 끕니다 (뒤의 체험 2에서 화면을 오가야 해요).\n[멘트] 해석과 제안서 쓰기처럼 AI 없이 해야 하는 단계에서 켰습니다. 막기보다 '지금은 스스로 하는 시간'이라는 신호예요.");
  TAG(s, "체험 1", C.accent4);
  s.addImage({ path:__dirname + "/qr_practice.png", x:0.5, y:1.15, w:1.9, h:1.9, altText:"Q-메이커스 연습 수업 접속 QR 코드", objectName:"QR" });
  T(s, URL_TXT, { x:0.3, y:3.08, w:2.3, h:0.4, fontSize:9, color:C.accent6, align:"center" });
  [["QR로 들어오기","학번은 아무 숫자 4자리, 이름은 별명도 괜찮아요"],["집중 모드 안내 확인","노트북은 전체 화면 안내가 떠요"],["다른 앱에 다녀오기","10초쯤 갔다가 돌아오면 벗어난 시간이 떠요"]].forEach(([h, b], i) => { const y = 1.15 + i * 0.95;
    num(s, i + 1, 2.7, y); T(s, h, { x:3.25, y, w:2.3, h:0.32, fontSize:14, bold:true }); T(s, b, { x:3.25, y:y + 0.34, w:2.3, h:0.55, fontSize:12, color:C.accent6 }); });
  IMG(s, "focus_gate.jpg", 5.7, 1.15, 3.8, 2.4, "집중 모드가 켜졌을 때 학생 노트북 화면", "집중 모드가 켜진 학생 노트북 화면 (연습 수업에서 찍음)"); }

{ const s = slide("CONTENT", "집중 모드는 언제, 어떻게 썼나", "[멘트] 집중 모드는 AI 허용 범위를 수업 안에서 지키게 하는 장치였습니다. 자료 조사처럼 AI를 쓰는 단계에서는 끄고, 해석과 제안서 쓰기에서는 켰어요. 학생에게 미리 알렸고, 기록은 벌점이 아니라 대화를 시작하는 근거로 썼습니다. 다른 기기로 AI를 쓰는 것까지 막지는 못하니 교실 순회와 함께 써야 합니다.");
  table(s, [["단계","AI 사용","집중 모드"],["질문 만들기","사용 안 함","켬"],["자료 조사","사용 가능 (표시)","끔"],["정의·해석","사용 안 함","켬"],["제안서 쓰기","사용 안 함","켬"]], [1.45, 1.95, 1.1], 1.2, { rowH:0.6 });
  card(s, 5.3, 1.2, 4.2, 1.95, "어떻게 작동하나", null);
  bullets(s, ["노트북: 전체 화면을 나가면 가려짐","태블릿·휴대폰: 앱 전환, 화면 분할 감지","벗어난 시간이 교사 화면에 남음"], { x:5.5, y:1.75, w:3.8, h:1.3, fontSize:13, paraSpaceAfter:4 });
  card(s, 5.3, 3.3, 4.2, 1.5, "쓸 때 지킨 것", null, { fill:C.accent5, hc:C.accent4 });
  bullets(s, ["켜기 전에 학생에게 미리 알리기","기록은 처벌이 아니라 대화의 근거로","다른 기기 사용은 교실 순회로 함께 살피기"], { x:5.5, y:3.85, w:3.8, h:0.9, fontSize:13, paraSpaceAfter:3 }); }

{ const s = slide("CONTENT", "보완 의견을 받고 고쳐 썼어요", "[멘트] 3차시에는 모둠원과 교사가 조사 칸에 검토 기준을 골라 보완 의견을 남겼습니다. 학생은 의견을 보고 고친 뒤 '반영함'에 체크하고, 무엇을 고쳤는지 적었어요. 피드백이 점수 통지가 아니라 고쳐 쓸 기회가 된 장면입니다. (원하면 교사 화면에서 의견 남기기를 시연)");
  IMG(s, "c_fb.jpg", 0.5, 1.1, 9, 3.3, "조사 칸에 달린 보완 의견과 반영 표시, 수정한 점", "");
  T(s, "1모둠 하위 질문에 달린 선생님과 모둠원의 보완 의견, 반영 표시와 수정한 점 (" + SRC_NOTE + ")", { x:0.5, y:4.45, w:9, h:0.22, fontSize:10, color:C.accent6 });
  T(s, "검토 기준: 질문과 답의 연결 · 자료의 적절성 · 설명의 충분성", { x:0.5, y:4.7, w:9, h:0.28, fontSize:12, bold:true, color:C.accent2 }); }

{ const s = slide("CONTENT", "피드백은 네 갈래로", "[멘트] 웹앱 덕분에 피드백 주체를 넷으로 나눌 수 있었습니다. 1~4차시에는 보완 의견과 발표 댓글로, 5·6차시 자기주도 탐구에서는 계획서 피드백과 자기 점검으로 이어집니다. 발표 뒤에만 40개의 댓글이 오갔어요.");
  table(s, [["누가","무엇에","언제"],["모둠원·교사","조사 내용에 보완 의견 → 학생이 고침","3차시"],["다른 모둠","발표에 댓글 (좋아요·보완·궁금·연결)","4차시"],["교사","탐구 계획서 구역별 피드백 → 다시 제출","11. 20.~27."],["학생 자신","제출 전 채점기준표로 자기 점검","~12. 18."]], [2.0, 5.3, 1.7], 1.2, { rowH:0.62 }); }

{ const s = slide("CONTENT", "다른 모둠이 남긴 댓글", "[멘트] 발표를 들은 학생들은 좋아요, 보완, 궁금한 점, 연결되는 점 가운데 하나를 골라 댓글을 남겼고, 발표 모둠 화면에 바로 전달됐습니다. 발표 뒤에만 40개가 오갔어요.");
  IMG(s, "c_cm.jpg", 0.5, 1.1, 9, 3.6, "한 모둠이 받은 다른 모둠의 댓글", "");
  T(s, "1모둠이 받은 댓글 일부 (" + SRC_NOTE + ")", { x:0.5, y:4.78, w:9, h:0.22, fontSize:10, color:C.accent6 }); }

{ const s = slide("CONTENT", "교사는 AI로 웹앱 수업을 설계했어요", "[멘트] 이 웹앱은 제가 Claude Code로 직접 만들었습니다. 성취기준과 채점기준표를 주고 몇 시간 만에 기본 틀을 만든 뒤, 수업에 필요한 기능(질문사다리, 보완 의견, 발표 댓글, 집중 모드)을 대화로 하나씩 더했어요. 학생 기록은 구글 시트에 저장되게 연결해서, 앞에서 본 기록이 그대로 서·논술형 평가의 근거가 됐습니다. 이제 이 웹앱을 학생 입장에서 직접 써 보겠습니다.");
  [["AI로 웹앱 만들기","성취기준과 채점기준표를 주고 Claude Code로 몇 시간 만에 기본 틀을 만들었어요."],["웹앱으로 수업 설계","질문사다리, 보완 의견, 발표 댓글, 집중 모드를 대화로 하나씩 더했어요."],["웹앱 기록과 평가 연계","학생 기록이 구글 시트에 저장돼 평가 근거가 되고, 채점기준표로 점검해야 제출돼요."]].forEach(([h, b], i) => { const x = 0.5 + i * 3.1;
    s.addShape(pres.ShapeType.roundRect, { x, y:1.2, w:2.8, h:2.2, fill:{ color:C.background2 }, line:{ color:H.accent2, width:1 }, rectRadius:0.08, objectName:"카드" });
    num(s, i + 1, x + 0.2, 1.4); T(s, h, { x:x + 0.2, y:1.95, w:2.4, h:0.4, fontSize:16, bold:true, color:C.text2 }); T(s, b, { x:x + 0.2, y:2.4, w:2.4, h:0.9, fontSize:13 }); if (i < 2) arrow(s, x + 2.82, 2.17); });
  box(s, 0.5, 3.65, 9, 1.05, C.background1);
  T(s, [{ text:"캡처 넣을 자리  ", options:{ bold:true, color:C.accent2 } }, { text:"Claude Code와 나눈 대화 화면", options:{ color:C.accent6 } }], { x:0.75, y:3.65, w:8.5, h:1.05, valign:"middle" }); }

{ const s = slide("PRACTICE", "학생이 되어 질문 쏟아내기", "[준비] 체험 1에서 이미 들어와 있으니, 집중 모드가 꺼져 있는지만 확인합니다. 늦게 온 분은 QR로 들어오게 합니다.\n[진행] 1) 웹앱으로 설계한 수업을 학생 입장에서 겪어 보는 시간입니다.\n2) 교사 화면에서 '지금 이 활동으로 학생 모두 보내기'로 0-1 질문 쏟아내기 연습을 엽니다.\n3) 사진을 보고 떠오르는 질문을 3분 동안 최대한 많이 쓰게 합니다.\n4) 그동안 강사 화면에 현황판을 띄워 질문이 쌓이는 모습을 보여 줍니다.\n[멘트] 이렇게 웹앱 하나로 수업이 흘러가고, 그 기록이 앞에서 본 평가 근거로 쌓입니다.");
  TAG(s, "체험 2", C.accent4);
  s.addImage({ path:__dirname + "/qr_practice.png", x:0.5, y:1.2, w:2.9, h:2.9, altText:"Q-메이커스 연습 수업 접속 QR 코드", objectName:"QR" });
  T(s, URL_TXT, { x:0.5, y:4.2, w:2.9, h:0.3, fontSize:11, color:C.accent6, align:"center" });
  T(s, "아직 안 들어왔다면", { x:3.9, y:1.2, w:5.6, h:0.35, fontSize:17, bold:true, color:C.text2 });
  [["QR을 찍거나 주소 입력","수업 코드 practice26이 자동으로 들어가요"],["학번과 이름 쓰기","학번은 아무 숫자 4자리, 이름은 별명도 괜찮아요"],["모둠 고르기","앉은 자리의 모둠 번호를 고르세요"]].forEach(([h, b], i) => { const y = 1.7 + i * 0.68;
    num(s, i + 1, 3.9, y); T(s, h, { x:4.5, y, w:5, h:0.3, fontSize:15, bold:true }); T(s, b, { x:4.5, y:y + 0.31, w:5, h:0.3, color:C.accent6 }); });
  box(s, 3.9, 3.85, 5.6, 0.75, C.background1);
  T(s, [{ text:"할 일 (3분)  ", options:{ bold:true, color:C.accent4 } }, { text:"사진을 보고 떠오르는 질문을 최대한 많이 써 보세요." }], { x:4.1, y:3.85, w:5.2, h:0.75, valign:"middle" }); }

{ const s = slide("CONTENT", "웹앱에서 질문이 쌓이는 모습", "[멘트] 1차시에는 자료를 읽으며 눈에 띄거나 의아한 부분에 표시하고 질문을 하나씩 올렸습니다. 질문마다 어느 자료를 보고 만들었는지 함께 남아요. 학급 전체가 156개, 5모둠만 31개를 올렸습니다.");
  IMG(s, "r03b_split.jpg", 0.5, 1.1, 9, 3.6, "왼쪽 자료를 읽으며 오른쪽에 질문을 올리는 학생 화면", "");
  T(s, "학생 화면: 왼쪽 자료를 읽으며 오른쪽에 질문 올리기. 학급 전체 156개 (" + SRC_NOTE + ")", { x:0.5, y:4.78, w:9, h:0.22, fontSize:10, color:C.accent6 }); }

(async () => { await pres.writeFile({ fileName:OUT }); await applyTheme(OUT, THEME); console.log("written", OUT); })();
