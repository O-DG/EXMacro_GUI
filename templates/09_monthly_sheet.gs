// 월별 시트 만들기 - EXMacro로 만든 매크로

/** 시트를 열면 매크로 메뉴를 만든다. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu("월별 시트 만들기")
    .addItem("월별 시트 만들기", "월별_시트_만들기")
    .addToUi();
}

/**
 * '양식' 시트를 복사해 입력한 달의 새 시트를 만들고, 제목과 작성일을 채웁니다.
 */
function 월별_시트_만들기() {
  const wb = SpreadsheetApp.getActiveSpreadsheet();
  let ws = wb.getActiveSheet();
  let v_월 = "";

  const ans1 = exAsk_("월별 시트 만들기", "어느 달의 시트를 만들까요? (예: 2026-02)", "2026-02");
  if (ans1 === null) return;
  v_월 = ans1;
  exCopySheet_(wb, exSheet_(wb, "양식"), exText_(v_월));
  ws = exSheet_(wb, exText_(v_월));
  ws.activate();
  ws.getRange("A1").setValue("업무 보고서 (" + exText_(v_월) + ")");
  ws.getRange("B2").setValue(exToday_());
  ws.getRange("B2").setNumberFormat("yyyy-mm-dd");
  ws.getRange("A5:C20").clearContent();
  exMessage_("월별 시트 만들기", "'" + exText_(v_월) + "' 시트를 만들었습니다.");
}

// ---------- 도우미 함수 ----------

/** 이름으로 시트를 찾는다. 없으면 알기 쉬운 오류를 낸다. */
function exSheet_(wb, name) {
  const sh = exFindSheet_(wb, name);
  if (!sh) throw new Error(`'${name}' 시트를 찾을 수 없습니다.`);
  return sh;
}

function exFindSheet_(wb, name) {
  const key = String(name).toLowerCase();
  return wb.getSheets().find((s) => s.getName().toLowerCase() === key) || null;
}

function exCopySheet_(wb, src, name) {
  if (exFindSheet_(wb, name)) throw new Error(`'${name}' 시트가 이미 있습니다.`);
  src.copyTo(wb).setName(name).activate();
}

/** 값을 글자로 바꾼다. 날짜는 yyyy-mm-dd 형식. */
function exText_(v) {
  if (v instanceof Date) {
    const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
    const time = Utilities.formatDate(v, tz, "HH:mm:ss");
    return Utilities.formatDate(v, tz, time === "00:00:00" ? "yyyy-MM-dd" : "yyyy-MM-dd HH:mm");
  }
  if (v === true) return "TRUE";
  if (v === false) return "FALSE";
  return v === null || v === undefined ? "" : String(v);
}

function exToday_() {
  const d = new Date();
  d.setHours(0, 0, 0, 0);
  return d;
}

function exMessage_(title, text) {
  const ui = SpreadsheetApp.getUi();
  ui.alert(title, text, ui.ButtonSet.OK);
}

/** 값을 입력받는다. 비워 두면 기본값, 취소하면 null. */
function exAsk_(title, prompt, def) {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt(title, def === "" ? prompt : `${prompt}\n(비워 두면 ${def})`, ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return null;
  return res.getResponseText() === "" ? def : res.getResponseText();
}
