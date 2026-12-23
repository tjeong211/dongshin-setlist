/**
 * 찬양팀 셋리스트 시트 만들기
 * 구글 시트의 확장 프로그램 > Apps Script에 붙여넣고 'setup'을 한 번 실행합니다.
 * 이미 있는 탭은 건드리지 않으므로 다시 실행해도 내용이 지워지지 않습니다.
 */
const FOLDER_NAME = "찬양팀 악보 PDF";
const TIME_ZONE = "America/Los_Angeles";
const TABS = {
  "셋리스트": [["날짜", 110], ["인도자", 120], ["순서", 60], ["곡", 220], ["이번 주 키", 90], ["이번 주 송폼", 340], ["메모", 220]],
  "곡 라이브러리": [["곡명", 220], ["아티스트", 140], ["기본 키", 80], ["BPM", 70], ["박자", 70], ["송폼", 340], ["유튜브 링크", 260]],
  "주간 정보": [["날짜", 110], ["악보 PDF", 260], ["드럼", 110], ["피아노", 110], ["세컨", 110], ["일렉", 110], ["베이스", 110], ["보컬", 320]],
};
const GUIDE = [
  "1. '셋리스트' 탭 맨 아래에 이번 예배 날짜, 인도자, 순서를 적고 곡을 목록에서 고릅니다.",
  "2. 목록에 없는 새 곡은 '곡 라이브러리' 탭에 먼저 추가합니다. (곡명, 기본 키, BPM, 유튜브 링크)",
  "3. 키나 송폼이 평소와 다르면 '이번 주 키', '이번 주 송폼'에 적습니다. 사도신경 같은 순서는 곡을 비우고 메모에만 적습니다.",
  "4. '주간 정보' 탭에 같은 날짜로 멤버를 적습니다. 누구나 볼 수 있으니 별명을 쓰고 연락처는 적지 않습니다.",
  "5. 악보 PDF 이름에 날짜를 넣어(예: 122726.pdf) 아래 악보 폴더에 올립니다. 10분 안에 자동으로 연결됩니다.",
];
// 처음 한 번만 넣는 내용. 비워 두면 빈 시트가 만들어집니다.
const FIRST_WEEK = null;

function onOpen() {
  SpreadsheetApp.getUi().createMenu("찬양팀").addItem("악보 PDF 지금 연결", "linkScores").addToUi();
}

function setup() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(TIME_ZONE);
  const made = Object.keys(TABS).filter((name) => makeTab(ss, name));

  if (FIRST_WEEK && made.length === 3) {
    for (const name of ["곡 라이브러리", "셋리스트", "주간 정보"]) {
      const rows = FIRST_WEEK[name];
      ss.getSheetByName(name).getRange(2, 1, rows.length, rows[0].length).setValues(rows);
    }
  }

  // 곡은 라이브러리에서 고르는 드롭다운
  const songs = ss.getSheetByName("곡 라이브러리").getRange("A2:A");
  ss.getSheetByName("셋리스트").getRange("D2:D").setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInRange(songs, true).setAllowInvalid(false).setHelpText("새 곡은 '곡 라이브러리' 탭에 먼저 추가해 주세요.").build());

  const folder = scoreFolder();
  if (!ss.getSheetByName("사용법")) {
    const s = ss.insertSheet("사용법");
    s.getRange(1, 1, 8, 1).setValues([["인도자가 매주 할 일"], ...GUIDE.map((g) => [g]), [""], ["악보 폴더: " + folder.getUrl()]]).setWrap(true).setFontSize(12);
    s.getRange("A1").setFontWeight("bold").setFontSize(16);
    s.setColumnWidth(1, 760);
    lock(s.getDataRange(), "사용법");
  }

  // 처음부터 있던 빈 탭 지우기
  for (const s of ss.getSheets()) if (!TABS[s.getName()] && s.getName() !== "사용법" && s.getLastRow() === 0) ss.deleteSheet(s);

  // 10분마다 악보 폴더를 확인
  for (const t of ScriptApp.getProjectTriggers()) if (t.getHandlerFunction() === "linkScores") ScriptApp.deleteTrigger(t);
  ScriptApp.newTrigger("linkScores").timeBased().everyMinutes(10).create();
  linkScores();
  console.log("완료했습니다. 시트 탭으로 돌아가 확인해 주세요.");
}

function makeTab(ss, name) {
  if (ss.getSheetByName(name)) return false;
  const s = ss.insertSheet(name), cols = TABS[name], rows = s.getMaxRows();
  // 4/4가 날짜로 바뀌지 않도록 모두 글자로 두고, 날짜 칸만 날짜로 둡니다
  s.getRange(1, 1, rows, cols.length).setNumberFormat("@").setVerticalAlignment("top").setWrap(true);
  if (cols[0][0] === "날짜") {
    s.getRange(2, 1, rows - 1, 1).setNumberFormat("yyyy-mm-dd").setDataValidation(SpreadsheetApp.newDataValidation()
      .requireDate().setAllowInvalid(false).setHelpText("날짜로 적어 주세요. 예: 2026-12-27").build());
  }
  const head = s.getRange(1, 1, 1, cols.length);
  head.setValues([cols.map((c) => c[0])]).setFontWeight("bold").setBackground("#3f51c4").setFontColor("#ffffff");
  cols.forEach((c, i) => s.setColumnWidth(i + 1, c[1]));
  s.setFrozenRows(1);
  lock(head, name + " 제목 줄");
  return true;
}

// 시트 주인만 고칠 수 있게 보호합니다
function lock(range, label) {
  const p = range.protect().setDescription(label);
  p.removeEditors(p.getEditors());
  if (p.canDomainEdit()) p.setDomainEdit(false);
}

function scoreFolder() {
  const props = PropertiesService.getScriptProperties(), id = props.getProperty("folder");
  if (id) return DriveApp.getFolderById(id);
  const folder = DriveApp.createFolder(FOLDER_NAME);
  props.setProperty("folder", folder.getId());
  return folder;
}

// 파일 이름의 날짜(122726)와 같은 날짜 줄에 PDF 링크를 적습니다. 같은 날짜가 여러 개면 가장 최근 파일을 씁니다.
function linkScores() {
  const ss = SpreadsheetApp.getActive(), week = ss.getSheetByName("주간 정보"), set = ss.getSheetByName("셋리스트");
  const key = (d) => (d instanceof Date ? Utilities.formatDate(d, ss.getSpreadsheetTimeZone(), "MMddyy") : "");
  const newest = {}, files = scoreFolder().getFilesByType("application/pdf");
  while (files.hasNext()) {
    const f = files.next(), m = f.getName().match(/(?:^|\D)(\d{6})(?!\d)/);
    if (!m || f.isTrashed()) continue;
    if (!newest[m[1]] || f.getLastUpdated() > newest[m[1]].getLastUpdated()) newest[m[1]] = f;
  }
  const column = (s) => (s.getLastRow() < 2 ? [] : s.getRange(2, 1, s.getLastRow() - 1, 1).getValues().map((r) => r[0]));
  const dates = column(week), have = dates.map(key);
  // 셋리스트에는 있는데 주간 정보에 없는 날짜는 줄을 추가합니다
  for (const d of column(set)) if (newest[key(d)] && !have.includes(key(d))) { have.push(key(d)); week.getRange(have.length + 1, 1).setValue(d); }
  have.forEach((k, i) => {
    const cell = newest[k] && week.getRange(i + 2, 2), url = newest[k] && "https://drive.google.com/file/d/" + newest[k].getId() + "/view";
    if (cell && cell.getValue() !== url) cell.setValue(url);
  });
}
