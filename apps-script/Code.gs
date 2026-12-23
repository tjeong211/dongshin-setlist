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
  "1. 아래 폴더 안에 구글 문서를 만들고 제목을 예배 날짜로 적습니다. (예: 122726) 지난주 문서를 복사해서 고치면 편합니다.",
  "2. 곡마다 '제목(키)' 또는 '제목(키, BPM)'을 쓰고 바로 아래에 송폼을 적습니다. 곡 사이는 한 줄 띄웁니다. 사도신경 같은 순서는 한 줄로 적습니다.",
  "3. 문서에 '인도자: 이름'을 적고, 멤버는 '122726Member' 아래에 '드럼: 이름'처럼 적습니다. 누구나 볼 수 있으니 별명을 씁니다.",
  "4. 문서 아래 'Reference'에 '1. 곡 제목'과 그 아랫줄에 유튜브 링크를 적습니다.",
  "5. 악보 PDF도 이름에 날짜를 넣어(예: 122726.pdf) 같은 폴더에 올립니다. 10분쯤 안에 페이지에 나옵니다.",
];
// 처음 한 번만 넣는 내용. 비워 두면 빈 시트가 만들어집니다.
const FIRST_WEEK = null;

function onOpen() {
  SpreadsheetApp.getUi().createMenu("찬양팀").addItem("문서와 악보 지금 가져오기", "syncNow").addItem("실명을 별명으로 바꾸기", "editNicknames").addToUi();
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

  const folder = scoreFolder(), old = ss.getSheetByName("사용법");
  {
    const s = old || ss.insertSheet("사용법");
    s.getRange(1, 1, 8, 1).setValues([["인도자가 매주 할 일"], ...GUIDE.map((g) => [g]), [""], ["문서와 악보 폴더: " + folder.getUrl()]]).setWrap(true).setFontSize(12);
    s.getRange("A1").setFontWeight("bold").setFontSize(16);
    s.setColumnWidth(1, 760);
    if (!old) lock(s.getDataRange(), "사용법");
  }

  // 처음부터 있던 빈 탭 지우기
  for (const s of ss.getSheets()) if (!TABS[s.getName()] && s.getName() !== "사용법" && s.getLastRow() === 0) ss.deleteSheet(s);

  // 10분마다 폴더의 문서와 악보를 확인
  for (const t of ScriptApp.getProjectTriggers()) if (["linkScores", "sync"].includes(t.getHandlerFunction())) ScriptApp.deleteTrigger(t);
  ScriptApp.newTrigger("sync").timeBased().everyMinutes(10).create();
  sync();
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

function syncNow() {
  sync();
  SpreadsheetApp.getActive().toast("문서와 악보를 가져왔습니다.");
}

function sync() {
  linkScores(); // 문서에 문제가 있어도 악보는 연결되도록 먼저 합니다
  importDocs();
}

/* ---------- 별명 ---------- */

// 실명과 별명의 짝. 시트나 코드에 적으면 공개되므로 스크립트 속성에만 저장합니다.
const nicknames = () => JSON.parse(PropertiesService.getScriptProperties().getProperty("nicknames") || "[]");

function editNicknames() {
  const ui = SpreadsheetApp.getUi(), now = nicknames().map((x) => x.join("=")).join(", ");
  const answer = ui.prompt("실명을 별명으로 바꾸기", `문서의 이름을 페이지에 별명으로 보여 줍니다. '실명=별명'을 쉼표로 이어서 전체를 적어 주세요.\n\n지금 목록: ${now || "없음"}`, ui.ButtonSet.OK_CANCEL);
  if (answer.getSelectedButton() !== ui.Button.OK || !answer.getResponseText().trim()) return;
  saveNicknames(answer.getResponseText());
  syncNow();
}

function saveNicknames(text) {
  const list = text.split(/[,\n]/).map((x) => x.split("=").map(norm)).filter((x) => x.length === 2 && x[0] && x[1]);
  if (!list.length) throw new Error("'실명=별명' 모양으로 적어 주세요.");
  const props = PropertiesService.getScriptProperties();
  props.setProperty("nicknames", JSON.stringify(list));
  for (const k of props.getKeys()) if (/^doc\d{6}$/.test(k)) props.deleteProperty(k); // 모든 문서를 새 별명으로 다시 가져옵니다
}

// 곡 제목은 그대로 두고 송폼, 메모, 인도자, 멤버의 이름만 바꿉니다
function hideNames(plan) {
  const list = nicknames().sort((a, b) => b[0].length - a[0].length);
  if (!list.length) return plan;
  const map = new Map(list), all = new RegExp(list.map((x) => x[0].replace(/[.*+?^${}()|[\]\\]/g, "\\$&")).join("|"), "g");
  const swap = (v) => v && v.replace(all, (x) => map.get(x));
  plan.leader = swap(plan.leader);
  plan.members = plan.members.map(([part, names]) => [part, swap(names)]);
  for (const x of plan.items) { x.memo = swap(x.memo); x.part = swap(x.part); if (x.form) x.form = x.form.map(swap); }
  return plan;
}

/* ---------- 폴더 읽기 ---------- */

const norm = (v) => String(v == null ? "" : v).normalize("NFC").replace(/\s+/g, " ").trim();
const same = (v) => norm(v).toLowerCase();

// 폴더에서 이름에 날짜(122726)가 있는 파일. 같은 날짜가 여러 개면 가장 최근에 고친 것 하나
function newestByDate(type) {
  const newest = {}, files = scoreFolder().getFiles();
  while (files.hasNext()) {
    let f = files.next();
    const name = f.getName(), m = name.match(/(?:^|\D)(\d{6})(?!\d)/);
    if (!m || f.isTrashed()) continue;
    try {
      if (f.getMimeType() === "application/vnd.google-apps.shortcut") f = DriveApp.getFileById(f.getTargetId()); // 바로가기
      if (f.getMimeType() !== type || f.isTrashed()) continue;
    } catch (e) { console.warn(name + ": 열 수 없는 바로가기입니다"); continue; }
    if (!newest[m[1]] || f.getLastUpdated() > newest[m[1]].getLastUpdated()) newest[m[1]] = f;
  }
  return newest;
}

const dateKey = (d) => (d instanceof Date ? Utilities.formatDate(d, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), "MMddyy") : "");
const isoDate = (k) => `20${k.slice(4)}-${k.slice(0, 2)}-${k.slice(2, 4)}`;
const isDate = (k) => { const d = new Date(isoDate(k) + "T00:00:00Z"); return !isNaN(d) && d.toISOString().slice(0, 10) === isoDate(k); };

// 탭의 내용을 제목 줄 이름으로 다룹니다
function readTab(name) {
  const sheet = SpreadsheetApp.getActive().getSheetByName(name);
  const all = sheet.getRange(1, 1, Math.max(sheet.getLastRow(), 1), sheet.getLastColumn()).getValues();
  const head = all[0].map(norm);
  return { sheet, head, rows: all.slice(1), at: (h) => head.indexOf(h) };
}

// '주간 정보'에서 그 날짜의 줄 번호. 없으면 새 줄을 만듭니다
function weekRow(k) {
  const { sheet, rows } = readTab("주간 정보"), i = rows.findIndex((r) => dateKey(r[0]) === k);
  if (i >= 0) return i + 2;
  sheet.getRange(rows.length + 2, 1).setValue(isoDate(k));
  return rows.length + 2;
}

/* ---------- 악보 PDF ---------- */

// 파일 이름의 날짜와 같은 날짜 줄에 PDF 링크를 적습니다. 셋리스트에 있는 날짜만 연결합니다.
function linkScores() {
  const pdfs = newestByDate("application/pdf"), week = readTab("주간 정보");
  const known = new Set([...week.rows, ...readTab("셋리스트").rows].map((r) => dateKey(r[0])));
  for (const k of Object.keys(pdfs)) {
    if (!known.has(k)) continue;
    const cell = week.sheet.getRange(weekRow(k), week.at("악보 PDF") + 1), url = "https://drive.google.com/file/d/" + pdfs[k].getId() + "/view";
    if (cell.getValue() !== url) cell.setValue(url);
  }
}

/* ---------- 구글 문서 ---------- */

// 새로 생기거나 고친 문서, 또는 시트에서 줄을 지운 날짜만 가져옵니다.
// 그래서 문서를 다시 고치기 전까지는 시트에서 고친 내용이 남습니다.
function importDocs() {
  const props = PropertiesService.getScriptProperties(), docs = newestByDate("application/vnd.google-apps.document"), problems = [];
  const inSheet = new Set(readTab("셋리스트").rows.map((r) => dateKey(r[0])));
  let done = 0;
  for (const k of Object.keys(docs).filter(isDate).sort((a, b) => isoDate(a).localeCompare(isoDate(b)))) {
    const stamp = docs[k].getId() + " " + docs[k].getLastUpdated().getTime();
    if (inSheet.has(k) && props.getProperty("doc" + k) === stamp) continue;
    try {
      const plan = parseSetlist(DocumentApp.openById(docs[k].getId()).getBody().getText());
      if (!plan.items.some((x) => x.title)) throw new Error("'제목(키)' 모양의 곡을 찾지 못했습니다.");
      savePlan(k, hideNames(plan));
      props.setProperty("doc" + k, stamp);
      done++;
    } catch (e) { problems.push(`${k} 문서: ${e.message}`); }
  }
  if (done) linkScores(); // 문서로 새로 생긴 날짜의 악보
  if (problems.length) throw new Error(problems.join("\n")); // 시트 주인에게 Google이 이메일로 알려 줍니다
}

// 문서 글을 곡, 인도자, 멤버, 유튜브로 나눕니다
function parseSetlist(text) {
  const RULE = /^[—–―ー─━_\-=]{4,}$/, KEY = "[A-G][#♯b♭]?m?";
  const TITLE = new RegExp(`^(.+?)\\s*\\(\\s*(${KEY}(?:\\s*[-~→>/]\\s*${KEY})?)\\s*(?:key|키)?\\s*(?:,\\s*(\\d{2,3})\\s*(?:bpm)?)?\\s*\\)$`, "i");
  const PART = /^(intro|outro|interlude|instrument(al)?|verse|v|pre-?chorus|pch|chorus|ch|c|bridge|b|a|d|tag|ending|prayer|전주|간주|후주|후렴|\d절)\s*\d*(?![\p{L}\p{N}'])/iu;
  let lines = String(text).normalize("NFC").split(/\r\n|[\n\r\v]/).map(norm);
  const plan = { leader: "", members: [], items: [] };

  // 멤버: "122726Member" 아래의 "드럼: 이름"
  const m = lines.findIndex((l) => /\d{6}\s*(member|멤버)/i.test(l) || /^\P{L}*(members?|멤버)\P{L}*$/iu.test(l));
  if (m >= 0) {
    let end = m + 1;
    while (end < lines.length && !lines[end]) end++;
    for (let x; (x = (lines[end] || "").match(/^([^::]{1,12}?)\s*[::]\s*(.*)$/)); end++) plan.members.push([x[1], x[2]]);
    lines = [...lines.slice(0, m), "", ...lines.slice(end)];
  }
  lines = lines.filter((l) => { const x = l.match(/^인도자?\s*[::]\s*(.*)$/); if (x) plan.leader = plan.leader || x[1]; return !x; });

  // 곡: 첫 구분선이나 Reference 앞까지, 빈 줄로 나뉜 묶음
  const stop = lines.findIndex((l) => RULE.test(l) || /^reference\b/i.test(l));
  const blocks = [[]];
  for (const l of stop < 0 ? lines : lines.slice(0, stop)) l ? blocks[blocks.length - 1].push(l) : blocks.push([]);
  let song = null, first = true;
  for (let block of blocks.filter((b) => b.length)) {
    if (first && /^\D{0,4}\d{6}\D{0,4}$/.test(block[0])) block = block.slice(1); // 맨 위 날짜
    first = false;
    if (!block.length) continue;
    const after = block[0].match(/^(설교\s*후\s*찬양)\s*[::]\s*(.*)$/), name = after ? after[2] : block[0], t = name.match(TITLE);
    const bare = name.replace(/\s*\(\s*\)$/, "");
    if (after && !bare) { plan.items.push({ part: after[1] }); song = null; continue; }
    // 송폼 중간에 빈 줄이 있을 때. "B (D)"처럼 곡 제목과 헷갈리는 것도 송폼으로 봅니다
    if (song && (t ? /^(v|ch|pch|c|b|a|d|tag|intro|outro)\s*\d*(\s*x\s*\d+)?$/i.test(t[1]) : PART.test(name))) { addForm(song, block); continue; }
    if (!t && !after && block.length === 1) { plan.items.push({ part: bare }); song = null; continue; }
    song = { title: t ? t[1] : bare, key: t ? t[2] : "", bpm: (t && t[3]) || "", form: [], memo: after ? after[1] : "", url: "" };
    plan.items.push(song);
    for (const l of block.slice(1)) {
      const more = !PART.test(l) && l.match(TITLE); // 빈 줄 없이 바로 이어진 다음 곡
      if (!more) { addForm(song, [l]); continue; }
      song = { title: more[1], key: more[2], bpm: more[3] || "", form: [], memo: after ? after[1] : "", url: "" };
      plan.items.push(song);
    }
  }

  // 유튜브: "1. 곡 제목(...)" 다음에 나오는 링크. 제목으로 찾고, 없으면 번호로 찾습니다
  const songs = plan.items.filter((x) => x.title), ref = lines.findIndex((l) => /^reference\b/i.test(l));
  let who = null;
  for (const l of ref < 0 ? [] : lines.slice(ref + 1)) {
    const url = l.match(/https:\/\/\S+/), label = l.replace(/https:\/\/\S+/, "").trim();
    if (label && !RULE.test(label)) {
      const n = label.match(/^(\d+)\s*[.)]\s*/), title = same(label.replace(/^\d+\s*[.)]\s*/, "").replace(/^설교\s*후\s*찬양\s*[::]\s*/, ""));
      who = songs.find((x) => title === same(x.title) || title.startsWith(same(x.title) + "(") || title.startsWith(same(x.title) + " (")) || (n && songs[n[1] - 1]) || null;
    }
    if (url && who && !who.url) who.url = cleanYoutube(url[0]);
  }
  return plan;
}

function addForm(song, lines) {
  for (const l of lines) {
    const memo = l.match(/^(?:\*|메모\s*[::])\s*(.+)$/);
    if (memo) song.memo = [song.memo, memo[1]].filter(Boolean).join(", ");
    else song.form.push(l);
  }
}

function cleanYoutube(url) {
  const id = url.match(/(?:youtu\.be\/|[?&]v=|\/shorts\/|\/live\/)([\w-]{11})/);
  return id ? "https://youtu.be/" + id[1] : url;
}

function savePlan(k, plan) {
  // 1. 곡 라이브러리: 새 곡은 추가합니다. 이미 있는 곡은 빈칸만 채우되, 다가오는 예배면 BPM과 유튜브를 새 값으로 바꿉니다
  const lib = readTab("곡 라이브러리"), col = (h) => lib.at(h);
  const upcoming = isoDate(k) >= Utilities.formatDate(new Date(), TIME_ZONE, "yyyy-MM-dd");
  let next = lib.rows.length + 2;
  for (const x of plan.items) {
    if (!x.title) continue;
    const i = lib.rows.findIndex((r) => same(r[col("곡명")]) === same(x.title));
    if (i < 0) {
      const row = lib.head.map((h) => ({ "곡명": x.title, "기본 키": x.key, "BPM": x.bpm, "유튜브 링크": x.url }[h] || ""));
      lib.sheet.getRange(next++, 1, 1, row.length).setValues([row]);
      lib.rows.push(row);
      continue;
    }
    x.title = norm(lib.rows[i][col("곡명")]); // 대소문자가 달라도 라이브러리의 이름으로 맞춥니다
    for (const [h, v] of [["BPM", x.bpm], ["유튜브 링크", x.url]]) {
      const now = norm(lib.rows[i][col(h)]);
      if (v && v !== now && (!now || upcoming)) lib.sheet.getRange(i + 2, col(h) + 1).setValue(v);
    }
  }
  SpreadsheetApp.flush(); // 드롭다운이 새 곡을 알게 합니다

  // 2. 셋리스트: 그 날짜의 줄만 바꿉니다. 날짜가 빈 줄은 윗줄과 같은 날짜로 봅니다
  const set = readTab("셋리스트"), at = set.at, keep = [], old = [];
  let day = "", place = -1;
  for (const r of set.rows) {
    day = r[at("날짜")] === "" ? day : dateKey(r[at("날짜")]);
    if (day !== k) { keep.push(r); continue; }
    if (place < 0) place = keep.length;
    old.push(r);
  }
  const leader = plan.leader || norm((old.find((r) => norm(r[at("인도자")])) || [])[at("인도자")]);
  const fresh = plan.items.map((x, i) => {
    const before = x.title && old.find((r) => same(r[at("곡")]) === same(x.title));
    const v = { "날짜": isoDate(k), "인도자": leader, "순서": String(i + 1), "곡": x.title || "", "이번 주 키": x.key || "",
      "이번 주 송폼": (x.form || []).join("\n") || (before ? before[at("이번 주 송폼")] : ""), "메모": x.part || x.memo || (before ? before[at("메모")] : "") };
    return set.head.map((h) => v[h] || "");
  });
  if (place < 0) place = keep.length;
  const out = [...keep.slice(0, place), ...fresh, ...keep.slice(place)], extra = set.rows.length - out.length;
  const room = out.length + 1 - set.sheet.getMaxRows();
  if (room > 0) set.sheet.insertRowsAfter(set.sheet.getMaxRows(), room);
  set.sheet.getRange(2, 1, out.length, set.head.length).setValues(out);
  if (extra > 0) set.sheet.getRange(out.length + 2, 1, extra, set.head.length).clearContent();

  // 3. 주간 정보: 문서에 멤버가 있을 때만 바꿉니다. 처음 보는 파트는 칸을 새로 만듭니다
  const row = weekRow(k);
  if (!plan.members.length) return;
  const week = readTab("주간 정보");
  for (const [part, names] of plan.members) {
    let c = week.head.findIndex((h) => same(h) === same(part));
    if (c < 0) { c = week.head.push(part) - 1; week.sheet.getRange(1, c + 1).setValue(part).setFontWeight("bold"); }
    if (part !== "날짜" && part !== "악보 PDF") week.sheet.getRange(row, c + 1).setValue(names);
  }
}
