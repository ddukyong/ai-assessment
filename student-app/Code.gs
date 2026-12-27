/**
 * AI 가상 학생 서버 (Google Apps Script)
 * - 모둠이 만든 학생 활동지(그림 또는 글)를 받아, 가상 학생 세 명이 각자 쓴 답을 돌려줌
 * - 활동지와 답은 어디에도 저장하지 않음
 * - 웹 앱으로 배포 (실행: 나, 액세스: 모든 사용자). 코드를 바꾼 뒤에는 [배포 관리 > 연필 > 새 버전 > 배포]
 *
 * [프로젝트 설정 > 스크립트 속성]
 *   ANTHROPIC_API_KEY : Claude 키 (선생님만 앎, 화면에는 절대 나가지 않음)
 *   ACCESS_CODE       : 연수 참여자가 넣는 접속 코드
 *   DAILY_MAX (선택)  : 하루에 AI를 부를 수 있는 횟수. 기본 400 (점검 한 번에 4번 부름)
 *   MODEL (선택)      : Claude 모델. 기본 claude-opus-5-6
 */
const TEXT_MAX = 8000, IMG_MAX = 3, IMG_LEN = 2000000, ITEM_MAX = 12;

function doGet(){ return out_({ ok:true, msg:"AI 가상 학생 서버가 작동 중입니다." }); }
function doPost(e){
  let r;
  try {
    const p = JSON.parse(e.postData.contents), props = PropertiesService.getScriptProperties();
    const code = props.getProperty("ACCESS_CODE");
    if (!code) throw new Error("아직 접속 코드를 정하지 않았어요. 강사에게 말씀해 주세요.");
    if (String(p.code || "").trim().toLowerCase() !== code.trim().toLowerCase()) throw new Error("접속 코드를 다시 확인해 주세요.");
    const act = { read:read_, student:student_ }[p.a];
    if (!act) throw new Error("알 수 없는 요청이에요.");
    r = act(p, props);
  } catch (err) { r = { ok:false, error:String(err && err.message || err) }; }
  return out_(r);
}
function out_(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ===== 가상 학생 (index.html의 같은 부분과 똑같이 둘 것) ===== */
//<shared>
const STUDENTS = [
  { id:"A", name:"학생 A", trait:"질문을 어려워하는 학생", how:"질문을 만들어 본 경험이 적고, 틀릴까 봐 걱정한다. 무엇을 써야 하는지 분명하지 않으면 '잘 모르겠다'고 쓰거나, 자료의 말을 그대로 옮기거나, 한 단어로 답한다. 질문은 자료에서 바로 답을 찾을 수 있는 짧은 것이 많다. 예시나 문장 틀, 볼 곳이 주어지면 그만큼은 써낸다." },
  { id:"B", name:"학생 B", trait:"연계 질문으로 벗어나는 학생", how:"의욕이 있고 빨리, 많이 쓴다. 하나를 보면 다른 생각이 떠올라 '만약 이 상황이 계속되면?', '다른 나라나 다른 단체는?'처럼 옆으로 뻗어 나간다. 하위 질문을 만들라고 하면 탐구 질문에 답하는 데 필요한 질문이 아니라 탐구 질문에서 이어지는 새 질문을 쓰곤 한다. 자신은 잘 썼다고 여긴다. 탐구 질문과 견주어 보게 하는 안내나 점검 기준이 있으면 제자리로 돌아온다." },
  { id:"C", name:"학생 C", trait:"깊이 파고드는 학생", how:"자료를 꼼꼼히 견주고 까닭과 조건을 묻는다. 개념의 뜻과 자료의 기준, 출처가 분명하지 않으면 그 점을 짚는다. 지시문이 너무 쉽거나 칸이 좁으면 아쉬워하고, 한 문항에 오래 머물러 뒤쪽을 짧게 끝내기도 한다." }
];
const RULES = `- 그림에 '학습 목표', '어울리는 사고 전략', '선택 이유'처럼 교사가 쓰는 칸이 함께 있으면 학생이 받는 화면이 아니므로 없는 것으로 본다. 학생이 받는 활동지는 '구상 내용' 칸 안이다.
- 활동지에 실제로 적힌 지시문, 자료, 예시, 칸만 보고 답한다. 활동지에 없는 안내를 받은 것처럼 쓰지 않는다.
- 이 학생의 특징은 버릇일 뿐이다. 일부러 틀리거나 벗어나지 않는다. 지시문이 분명하고 도움이 충분하면 이 학생도 잘 해내고, 그렇지 않을 때 버릇이 드러난다.
- 답은 고등학교 1학년이 손으로 쓴 것처럼 쓴다. 지시문 하나에 1~3문장, 질문을 여러 개 만들라는 지시문이면 질문을 한 줄에 하나씩 쓴다.
- 자료에 없는 통계나 사실을 지어내지 않는다. 자료 내용을 알 수 없으면 알 수 없는 대로 반응한다.
- 비워 둘 만한 칸이면 answer를 빈 글로 둔다.
- inner에는 답을 쓸 때의 속마음을 이 학생의 말투로 한두 문장 쓴다. 지시문의 어느 말 때문에 그렇게 썼는지가 드러나게 한다.
- state에는 수업을 지켜보는 교사의 눈으로 본 결과를 쓴다. 지시문이 바라는 것을 해냈으면 "해냄", 무엇을 할지 몰라 제대로 쓰지 못했으면 "막힘", 썼지만 지시문이나 탐구 질문이 바라는 것과 다른 쪽이면 "벗어남".`;
const READ_RULES = `- 그림에 '학습 목표', '어울리는 사고 전략', '선택 이유'처럼 교사가 쓰는 칸이 함께 있으면 학생이 받는 화면이 아니므로 없는 것으로 본다. 학생이 받는 활동지는 '구상 내용' 칸 안이다.
- 학생이 무언가를 쓰거나 하게 하는 지시문만 활동지에 나온 차례대로 옮긴다. 제목, 학습 목표, 자료 설명은 지시문이 아니다.
- 지시문의 말은 고치거나 줄이지 말고 그대로 옮긴다. 앞에 붙은 번호는 뺀다.
- 번호가 없거나 줄글로 쓰여 있어도, 학생이 할 일이 드러난 말이면 지시문으로 옮긴다.
- 한 지시문 아래에 칸이 여러 개 있어도 지시문은 하나로 본다. 서로 다른 활동이면 나눈다.`;
//</shared>

/* ===== 활동지 읽기 → 학생별로 답 쓰기 ===== */
function read_(p, props){
  const r = ask_(props, "교사가 만든 고등학교 학생 활동지에서 지시문을 옮겨 적는다.\n" + READ_RULES, sheet_(p),
    "이 활동지의 지시문을 차례대로 옮겨 적어 주세요. 지시문이 없으면 items를 비워 주세요.",
    obj_({ items:{ type:"array", items:{ type:"string" } } }));
  const items = r.items.map(x => String(x).trim()).filter(String).slice(0, ITEM_MAX);
  if (!items.length) throw new Error("활동지에서 지시문을 찾지 못했어요. 활동지 전체가 보이는 그림인지 확인해 주세요.");
  return { ok:true, items:items };
}
function student_(p, props){
  const s = STUDENTS.filter(x => x.id === p.id)[0];
  const items = (Array.isArray(p.items) ? p.items : []).slice(0, ITEM_MAX).map(x => String(x).slice(0, 600));
  if (!s || !items.length) throw new Error("알 수 없는 요청이에요.");
  const r = ask_(props, "교사가 수업 전에 활동지를 점검하려고 한다. 너는 고등학교 1학년 통합사회 수업에서 이 활동지를 받은 가상 학생이다.\n\n[학생의 특징] " + s.trait + "\n" + s.how + "\n\n[규칙]\n" + RULES, sheet_(p),
    "이 활동지를 받은 학생으로서 아래 지시문마다 하나씩, 차례대로 답을 써 주세요.\n" + items.map((x, i) => (i + 1) + ". " + x).join("\n"),
    obj_({ answers:{ type:"array", items:obj_({ no:{ type:"integer" }, answer:{ type:"string" }, inner:{ type:"string" }, state:{ type:"string", enum:["해냄", "막힘", "벗어남"] } }) } }));
  return { ok:true, answers:r.answers };
}
function obj_(props){ return { type:"object", properties:props, required:Object.keys(props), additionalProperties:false }; }

/* 활동지: 그림은 그림대로, 글은 글대로 */
function sheet_(p){
  const imgs = (Array.isArray(p.images) ? p.images : []).slice(0, IMG_MAX), text = String(p.text || "").trim().slice(0, TEXT_MAX);
  if (!imgs.length && !text) throw new Error("활동지를 먼저 넣어 주세요.");
  const out = imgs.map(x => {
    const d = String(x || "");
    if (!d || d.length > IMG_LEN || !/^[A-Za-z0-9+\/=]+$/.test(d)) throw new Error("그림을 읽을 수 없어요. 다시 넣어 주세요.");
    return { type:"image", source:{ type:"base64", media_type:"image/jpeg", data:d } };
  });
  if (text) out.push({ type:"text", text:"<활동지>\n" + text + "\n</활동지>" });
  return out;
}

/* ===== Claude 부르기 ===== */
function ask_(props, system, sheet, request, schema){
  const key = props.getProperty("ANTHROPIC_API_KEY");
  if (!key) throw new Error("아직 AI가 연결되지 않았어요. 강사에게 말씀해 주세요.");
  count_(props);
  const body = {
    model: props.getProperty("MODEL") || "claude-opus-5-6",
    max_tokens: 16000,
    fallbacks: "default",
    output_config: { effort:"low", format:{ type:"json_schema", schema:schema } },
    system: system,
    messages: [{ role:"user", content:sheet.concat([{ type:"text", text:request }]) }]
  };
  for (let i = 0; i < 2; i++) {
    const res = UrlFetchApp.fetch("https://api.anthropic.com/v1/messages", { method:"post", contentType:"application/json", muteHttpExceptions:true,
      headers:{ "x-api-key":key, "anthropic-version":"2026-10-21", "anthropic-beta":"server-side-fallback-2026-07-01" }, payload:JSON.stringify(body) });
    const st = res.getResponseCode();
    if (st === 429 || st >= 500) { if (!i) { Utilities.sleep(3000); continue; } throw new Error("AI가 잠시 붐벼요. 조금 뒤에 다시 눌러 주세요."); }
    if (st !== 200) { console.error(st + " " + res.getContentText().slice(0, 1000)); throw new Error("AI 연결에 문제가 있어요. 강사에게 말씀해 주세요. (" + st + ")"); }
    const d = JSON.parse(res.getContentText());
    if (d.stop_reason === "schema_enforcement_failed" && !i) continue;
    if (d.stop_reason === "refusal") throw new Error("AI가 이 활동지에는 답하지 않았어요. 내용을 확인해 주세요.");
    if (d.stop_reason !== "end_turn") { console.error("stop: " + d.stop_reason); break; }
    return JSON.parse(d.content.filter(b => b.type === "text").map(b => b.text).join(""));
  }
  throw new Error("AI의 답을 읽지 못했어요. 다시 눌러 주세요.");
}
/* 접속 코드가 새어 나가도 요금이 끝없이 늘지 않게 하루 횟수를 막음 */
function count_(props){
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const day = Utilities.formatDate(new Date(), "Asia/Seoul", "yyyyMMdd"), a = String(props.getProperty("COUNT") || "").split("|"), n = a[0] === day ? Number(a[1]) : 0;
    if (n >= (Number(props.getProperty("DAILY_MAX")) || 400)) throw new Error("오늘 쓸 수 있는 횟수를 다 썼어요. 강사에게 말씀해 주세요.");
    props.setProperty("COUNT", day + "|" + (n + 1));
  } finally { lock.releaseLock(); }
}

/* 연결 시험: 편집기에서 직접 실행하면 실행 로그에 답이 나옴 */
function testAI(){
  const props = PropertiesService.getScriptProperties(), p = { text:"1. 자료를 보고 눈에 띄는 것을 쓰시오.\n2. 탐구 질문을 정하고 하위 질문을 3개 만드시오.\n자료: 어떤 군에는 밤에 수술할 수 있는 응급실이 없다." };
  p.items = read_(p, props).items; p.id = "B";
  console.log(JSON.stringify(student_(p, props), null, 2));
}
