/**
 * 찬양팀 셋리스트 시트 만들기
 * 구글 시트의 확장 프로그램 > Apps Script에 붙여넣고 'setup'을 한 번 실행합니다.
 * 이미 있는 탭은 건드리지 않으므로 다시 실행해도 내용이 지워지지 않습니다.
 */
const FOLDER_NAME = "찬양팀 악보 PDF";
const TIME_ZONE = "America/Los_Angeles";
const TABS = {
  "셋리스트": [["날짜", 110], ["인도자", 120], ["순서", 60], ["곡", 220], ["이번 주 키", 90], ["이번 주 송폼", 340], ["메모", 220]],
  "곡 라이브러리": [["곡명", 220], ["아티스트", 140], ["기본 키", 80], ["BPM", 70], ["박자", 70], ["송폼", 340], ["유튜브 링크", 260], ["악보 PDF", 260]],
  "주간 정보": [["날짜", 110], ["악보 PDF", 260], ["드럼", 110], ["피아노", 110], ["세컨", 110], ["일렉", 110], ["베이스", 110], ["보컬", 320]],
  "연습 일정": [["날짜", 110], ["시간", 160], ["장소", 260]],
  "공지": [["내용", 520], ["언제까지", 130]],
};
// 수련회 탭. 첫 수련회 문서를 가져올 때 만들어집니다
const RETREAT_TABS = {
  "수련회 콘티": [["날짜", 110], ["수련회", 200], ["예배", 120], ["순서", 60], ["곡", 220], ["키", 80], ["송폼", 340], ["메모", 220], ["유튜브", 260], ["악보 PDF", 260]],
  "수련회 예배": [["날짜", 110], ["수련회", 200], ["예배", 120], ["시간", 110], ["인도자", 110], ["악보 PDF", 260], ["찬양 플리", 260], ["드럼", 110], ["피아노", 110], ["세컨", 110], ["일렉", 110], ["베이스", 110], ["보컬", 320]],
  "수련회 연습": [["날짜", 110], ["수련회", 200], ["시간", 220], ["내용", 400]],
};
const VERSION = "17"; // 스크립트 번호. 실행 로그 첫 줄에 나옵니다
const BEGAN = Date.now(); // 한 번에 6분까지만 실행되므로, 오래 걸리는 일은 다음 번으로 넘깁니다
const PAGE_URL = "https://tjeong211.github.io/dongshin-setlist/"; // 알림을 누르면 열리는 주소
const VIDEO_CHANNEL = "UCx1dpXxe_tQwFRy8ueDP5KA"; // 매주 "[주일 찬양] 12/20/2026" 영상이 올라오는 유튜브 채널(@dongshinyam)
const PUSH_APP = "6c91d7a3-5117-44af-97ce-f4f517a5d685"; // OneSignal App ID. config.js의 pushAppId와 같은 글자. 비워 두면 알림을 보내지 않습니다
const NOT_MEMBER = ["날짜", "악보 PDF", "찬양 플리", "모니터 영상", "바뀐 곡"]; // '주간 정보'에서 멤버가 아닌 칸
const GUIDE = [
  "1. 아래 폴더의 '예시 문서'를 복사(파일 → 사본 만들기)해서 같은 폴더에 두고, 제목을 예배 날짜로 바꿉니다. (예: 122726) 지난주 문서를 복사해도 됩니다.",
  "2. 곡마다 '제목(키)' 또는 '제목(키, BPM)'을 쓰고 바로 아래에 송폼을 적습니다. 곡 사이는 한 줄 띄웁니다. 사도신경 같은 순서는 한 줄로 적습니다.",
  "3. 문서에 '인도자: 이름'을 적고, 멤버는 '122726Member' 아래에 '드럼: 이름'처럼 적습니다. 이름은 성까지 적습니다. (예: 홍길동)",
  "4. 문서 아래 'Reference'에 '1. 곡 제목'과 그 아랫줄에 유튜브 링크를 적습니다.",
  "5. 악보 PDF도 이름에 날짜를 넣어(예: 122726.pdf) 같은 폴더에 올립니다. 10분쯤 안에 페이지에 나옵니다.",
];
// 처음 한 번만 넣는 내용. 비워 두면 빈 시트가 만들어집니다.
const FIRST_WEEK = null;

function onOpen() {
  SpreadsheetApp.getUi().createMenu("찬양팀").addItem("문서와 악보 지금 가져오기", "syncNow").addItem("BPM 수정 비밀번호 정하기", "setPassword").addItem("인도자 비밀번호 정하기", "setLeader")
    .addSeparator().addItem("알림 열쇠 넣기", "setPushKey").addItem("시험 알림 보내기", "testPush").addToUi();
}

function setup() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(TIME_ZONE);
  const made = Object.keys(TABS).filter((name) => makeTab(ss, name));

  if (FIRST_WEEK && made.length === Object.keys(TABS).length) {
    for (const name of ["곡 라이브러리", "셋리스트", "주간 정보"]) {
      const rows = FIRST_WEEK[name];
      ss.getSheetByName(name).getRange(2, 1, rows.length, rows[0].length).setValues(rows);
    }
  }

  // 곡은 라이브러리에서 고르는 드롭다운
  const songs = ss.getSheetByName("곡 라이브러리").getRange("A2:A");
  ss.getSheetByName("셋리스트").getRange("D2:D").setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInRange(songs, true).setAllowInvalid(false).setHelpText("새 곡은 '곡 라이브러리' 탭에 먼저 추가해 주세요.").build());

  const old = ss.getSheetByName("사용법");
  {
    const s = old || ss.insertSheet("사용법");
    s.getRange(1, 1, 8, 1).setValues([["인도자가 매주 할 일"], ...GUIDE.map((g) => [g]), [""], ["문서와 악보 폴더: " + planFolder().getUrl()]]).setWrap(true).setFontSize(12);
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
  const s = ss.insertSheet(name), cols = TABS[name] || RETREAT_TABS[name], rows = s.getMaxRows();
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

// 전체 폴더. 이 안에 '찬양 콘티', '찬양 라이브러리', 그리고 이 시트가 있습니다
function scoreFolder() {
  const props = PropertiesService.getScriptProperties(), id = props.getProperty("folder");
  if (id) return DriveApp.getFolderById(id);
  const folder = DriveApp.createFolder(FOLDER_NAME);
  props.setProperty("folder", folder.getId());
  return folder;
}

const planFolder = () => innerFolder("planFolder", "찬양 콘티"); // 매주 문서와 악보 PDF를 올리는 곳
const songFolder = () => innerFolder("songFolder", "찬양 라이브러리"); // 곡마다 나눈 악보가 저장되는 곳

const retreatFolder = () => innerFolder("retreatFolder", "수련회 콘티"); // 수련회 문서와 악보 PDF를 올리는 곳

// 전체 폴더 안의 폴더. 처음이면 같은 이름을 찾고, 없으면 만듭니다. 전체 폴더 안이라 볼 수 있는 사람도 같습니다
function innerFolder(prop, name) {
  const props = PropertiesService.getScriptProperties(), id = props.getProperty(prop);
  if (id) return DriveApp.getFolderById(id);
  const found = scoreFolder().getFoldersByName(name), folder = found.hasNext() ? found.next() : scoreFolder().createFolder(name);
  props.setProperty(prop, folder.getId());
  return folder;
}

// 폴더 정리: 이 시트를 전체 폴더 안에 넣고, 전체 폴더에 바로 올린 문서와 악보를 '찬양 콘티'로 옮깁니다. 파일 주소는 바뀌지 않습니다
function tidyFolders() {
  const props = PropertiesService.getScriptProperties(), top = scoreFolder(), plans = planFolder(), files = top.getFiles(), move = [], problems = [];
  if (props.getProperty("tidy") !== "1") {
    if (songFolder().getName() === "곡별 악보") songFolder().setName("찬양 라이브러리");
    const ss = SpreadsheetApp.getActive(), sheet = DriveApp.getFileById(ss.getId()), at = sheet.getParents();
    if (!at.hasNext() || at.next().getId() !== top.getId()) sheet.moveTo(top);
    const help = ss.getSheetByName("사용법");
    if (help) help.getRange(1, 1, Math.max(help.getLastRow(), 1), 1).getValues().forEach((r, i) => { if (/^문서와 악보 폴더:/.test(r[0])) help.getRange(i + 1, 1).setValue("문서와 악보 폴더: " + plans.getUrl()); });
    props.setProperty("tidy", "1");
  }
  while (files.hasNext()) {
    const f = files.next();
    if (/(?:^|\D)\d{6}(?!\d)|^예시 문서/.test(f.getName()) && f.getId() !== SpreadsheetApp.getActive().getId()) move.push(f);
  }
  for (const f of move) try { f.moveTo(plans); } catch (e) { problems.push(f.getName()); }
  if (problems.length) console.warn("옮기지 못한 파일: " + problems.join(", ")); // 옮기지 못해도 그 자리에서 읽습니다
}

function syncNow() {
  sync();
  SpreadsheetApp.getActive().toast("문서와 악보를 가져왔습니다.");
}

function sync() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return; // 다른 실행이 아직 끝나지 않았습니다
  const problems = [];
  console.log(`스크립트 ${VERSION}번으로 시작합니다.`);
  for (const step of [tidyFolders, linkScores, importDocs, importRetreats, sendNews, sendChanges, sendNotices, linkVideos, ...(otherChannel() ? [] : [updatePlaylist]), splitScores, splitRetreats, splitLibrary]) { // 하나에 문제가 있어도 나머지는 합니다
    try { step(); SpreadsheetApp.flush(); } catch (e) { problems.push(e.message); }
  }
  lock.releaseLock();
  if (problems.length) throw new Error(problems.join("\n")); // 시트 주인에게 Google이 이메일로 알려 줍니다
}

/* ---------- 이름 ---------- */

// 송폼에 이름만 적어도("길동") 멤버 칸에 있는 성까지 붙은 이름("홍길동")으로 바꿉니다.
// 이름이 같은 사람이 둘이면 누구인지 알 수 없으므로 그대로 둡니다.
function fullNames(plan) {
  const week = readTab("주간 정보"), found = {};
  const cells = [...plan.members.map((m) => m[1]), ...week.rows.flatMap((r) => r.filter((v, c) => !NOT_MEMBER.includes(week.head[c])))];
  for (const full of cells.join(",").split(/[,/&]/).map(norm).filter((x) => /^[가-힣]{3}$/.test(x))) (found[full.slice(1)] = found[full.slice(1)] || new Set()).add(full);
  const swap = (v) => v && v.replace(/(^|[^가-힣])([가-힣]{2})(?![가-힣])/g, (all, before, name) => (Object.hasOwn(found, name) && found[name].size === 1 ? before + [...found[name]][0] : all));
  for (const x of plan.items) { x.memo = swap(x.memo); if (x.form) x.form = x.form.map(swap); }
  return plan;
}

/* ---------- 폴더 읽기 ---------- */

const norm = (v) => String(v == null ? "" : v).normalize("NFC").replace(/\s+/g, " ").trim();
const same = (v) => norm(v).toLowerCase();

// 폴더에서 이름에 날짜(122726)가 있는 파일. 같은 날짜가 여러 개면 가장 최근에 고친 것 하나
function newestByDate(type) {
  const newest = {}, all = [];
  for (const files of [planFolder().getFiles(), scoreFolder().getFiles()]) while (files.hasNext()) all.push(files.next());
  for (let f of all) {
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

/* ---------- 곡별 악보 ---------- */

// 그 주 악보 PDF를 곡마다 나눠 '찬양 라이브러리' 폴더에 넣고, 곡 라이브러리에 링크를 적습니다.
// Apps Script의 '서비스'에 Drive API를 추가해야 작동하고, 없으면 건너뜁니다.
// 악보나 그 주의 곡이 바뀐 날짜만 합니다. 오래 걸리면 나머지는 다음 차례에 하고, 세 번 실패하면 악보를 다시 올릴 때까지 멈춥니다.
function splitScores() {
  if (typeof Drive === "undefined") return;
  const props = PropertiesService.getScriptProperties(), pdfs = newestByDate("application/pdf"), set = readTab("셋리스트"), weeks = {}, problems = [];
  let day = "";
  for (const r of set.rows) {
    day = r[set.at("날짜")] === "" ? day : dateKey(r[set.at("날짜")]);
    const title = norm(r[set.at("곡")]);
    if (day && title && !(weeks[day] = weeks[day] || []).some((x) => x.title === title)) weeks[day].push({ title, key: norm(r[set.at("이번 주 키")]) });
  }
  for (const k of Object.keys(pdfs).filter((x) => weeks[x]).sort((a, b) => isoDate(b).localeCompare(isoDate(a)))) problems.push(...splitOnce("split" + k, k, pdfs[k], weeks[k], linkSong));
  if (problems.length) throw new Error(problems.join("\n"));
}

// '찬양 라이브러리' 폴더에 직접 넣은 악보를 곡에 연결합니다.
// 파일 이름이 곡명이면 그 파일을 그대로 쓰고, 여러 곡 묶음이면 곡 라이브러리에 있는 곡만 나눕니다. 기본 키가 다른 악보는 연결하지 않습니다.
// 이름에 날짜가 있으면 더 최근 악보는 바꾸지 않고, 날짜가 없으면 빈 칸만 채웁니다
function splitLibrary() {
  if (typeof Drive === "undefined") return;
  const lib = readTab("곡 라이브러리"), songs = lib.rows.map((r) => ({ title: norm(r[lib.at("곡명")]), key: norm(r[lib.at("기본 키")]) })).filter((x) => x.title);
  const files = songFolder().getFiles(), used = scoreIds(), problems = [];
  while (files.hasNext()) {
    const f = files.next(), name = norm(f.getName()).replace(/(\.pdf)+$/i, "");
    if (/ \d{6}\.pdf$/.test(f.getName()) || f.isTrashed() || f.getMimeType() !== "application/pdf" || used.has(f.getId())) continue; // 나눠 만든 파일이나 이미 연결한 파일
    const one = songs.find((x) => flat(x.title) === flat(name) || flat(x.title) === flat(name.replace(/\([^)]*\)\s*$/, "")));
    if (one) { linkSong(one.title, "123199", f); continue; } // 직접 넣은 한 곡 악보가 자동으로 나눈 것보다 먼저입니다
    const day = (name.match(/(?:^|\D)(\d{6})(?!\d)/) || [])[1], k = day && isDate(day) ? day : "010100";
    problems.push(...splitOnce("splitLibrary" + f.getId(), k, f, songs, linkSong, true));
  }
  if (problems.length) throw new Error(problems.join("\n"));
}

// 파일이나 곡이 바뀌었을 때만 나눕니다. 세 번 실패하면 6시간에 한 번만 다시 해 봅니다
function splitOnce(prop, k, file, songs, link, library) {
  const say = (text) => console.log(`${file.getName()}: ${text}`); // 실행 로그에서 어디까지 했는지 볼 수 있게 합니다
  if (Date.now() - BEGAN > 150000) { say("시간이 모자라 다음 번에 합니다."); return []; }
  const titles = songs.map((x) => x.title);
  const props = PropertiesService.getScriptProperties(), stamp = [library ? "v3" : "v2", file.getId(), file.getLastUpdated().getTime(), ...(library ? [mark(titles.join("\n"))] : titles)].join(" ");
  const [old, tries, at, why, by] = (props.getProperty(prop) || "").split("\n"), turn = old === stamp && (tries === "ok" || by === VERSION) ? tries : "0"; // 예전 스크립트에서 실패한 것은 세지 않습니다
  if (turn === "ok") return [];
  if (+turn >= 3 && Date.now() - (+at || 0) < 216e5) { say(`세 번 실패해 6시간에 한 번만 다시 합니다. 이유: ${why || "적힌 내용 없음"}`); return []; }
  props.setProperty(prop, `${stamp}\n${+turn + 1}\n${Date.now()}\n\n${VERSION}`);
  try {
    const missing = splitScore(k, file, songs, link, library);
    props.setProperty(prop, stamp + "\n" + (missing ? "ok" : `${turn}\n\n\n${VERSION}`)); // 시간이 모자라면 다음 번에 이어서 합니다
    say(missing ? `${songs.length - missing.length}곡을 나눴습니다.` : "시간이 모자라 다음 번에 이어서 합니다.");
    if (library) return missing && missing.length === songs.length ? [`'${file.getName()}'에서 곡 라이브러리에 있는 곡을 찾지 못했습니다.`] : [];
    return missing && missing.length ? [`${k} 악보에서 제목을 찾지 못한 곡: ${missing.join(", ")}`] : [];
  } catch (e) {
    props.setProperty(prop, `${stamp}\n${+turn + 1}\n${Date.now()}\n${String(e.message).replace(/\s+/g, " ").slice(0, 300)}\n${VERSION}`);
    return [`${library ? file.getName() : k} 곡별 악보: ${e.message}`];
  }
}

function splitScore(k, file, songs, link, library) {
  const lib = pdfLib(), pdf = now(lib.PDFDocument.load(new Uint8Array(file.getBlob().getBytes()), { updateMetadata: false })), count = pdf.getPageCount(), cache = CacheService.getScriptCache();
  if (count > 150) throw new Error(`${k} 악보가 150쪽을 넘어 곡별로 나누지 못했습니다.`);
  const take = (pages, name) => {
    const part = now(lib.PDFDocument.create());
    now(part.copyPages(pdf, pages)).forEach((p) => part.addPage(p));
    return Utilities.newBlob(Array.from(new Int8Array(now(part.save()).buffer)), "application/pdf", name);
  };
  const texts = [];
  for (let i = 0; i < count; i++) { // 읽은 글은 6시간 적어 두어, 쪽이 많으면 여러 번에 나눠 읽습니다
    const key = `page ${file.getId()} ${file.getLastUpdated().getTime()} ${i}`;
    let text = cache.get(key);
    if (text === null) {
      if (Date.now() - BEGAN > 180000) return null;
      text = readPage(take([i], `임시 ${k} ${i + 1}`)) || "";
      cache.put(key, text.slice(0, 20000), 21600);
    }
    texts.push(text);
  }
  if (Date.now() - BEGAN > 180000) return null;
  const found = matchPages(texts, songs.map((x) => x.title), library && songs.map((x) => x.key)), folder = songFolder(), before = {}, old = [];
  for (const files = folder.getFiles(); files.hasNext();) { const f = files.next(), n = f.getName(); (before[n] = before[n] || []).push(f); }
  for (const { title, key } of songs) {
    if (!found[title]) continue;
    // 묶음과 쪽이 전과 같으면 만들어 둔 파일을 그대로 씁니다. 그래야 그 악보에 해 둔 필기가 남습니다
    const plain = title.replace(/[\\/]/g, " "), name = `${plain}${key ? ` (${key})` : ""} ${k}.pdf`, from = `${file.getId()} ${file.getLastUpdated().getTime()} ${found[title].join(",")}`;
    const mine = Object.keys(before).filter((n) => n === `${plain} ${k}.pdf` || (n.startsWith(plain + " (") && n.endsWith(`) ${k}.pdf`))).flatMap((n) => before[n]), kept = mine.find((f) => f.getDescription() === from);
    const made = kept || folder.createFile(take(found[title], name));
    if (!kept) made.setDescription(from);
    else if (kept.getName() !== name) kept.setName(name); // 키만 바뀜
    link(title, k, made);
    old.push(...mine.filter((f) => f !== made));
  }
  if (old.length) { // 같은 날짜의 예전 악보. 다른 곳에서 아직 쓰고 있으면 남겨 둡니다
    SpreadsheetApp.flush();
    const used = scoreIds();
    for (const f of old) if (!used.has(f.getId())) f.setTrashed(true);
  }
  return songs.map((x) => x.title).filter((t) => !found[t]);
}

// 쪽마다 어느 곡인지 정합니다. 제목이 없는 쪽은 앞 곡의 다음 쪽입니다. 결과: { 곡명: [쪽 번호(0부터)] }
// 콘티와 제목이 조금 다르면 비슷한 제목을 찾고, 그래도 없으면 앞뒤 곡 사이에서 하나만 비는 곡으로 봅니다. 모르는 곡은 앞 곡에 붙이지 않습니다.
// keys: 곡 라이브러리 전체에서 찾을 때의 기본 키. 이때는 제목 줄이 분명하고 키가 같은 곡만 찾습니다
function matchPages(texts, titles, keys) {
  const flat = (v) => norm(v).toLowerCase().replace(/[^\p{L}\p{N}]/gu, "");
  const longest = (list) => list.filter((a) => !list.some((b) => b !== a && flat(b).includes(flat(a)))); // '은혜'와 '주의 은혜'가 함께 맞으면 긴 제목
  const lines = texts.map((text) => String(text).split(/[\n\r\v]/).map((l) => norm(l).replace(/^(intro|outro|inst\w*)\s+(?=[^\s:([])/i, "")).filter(Boolean)); // 제목 옆의 Intro 표시는 뺍니다
  const KEY = /\(\s*([A-Ga-g][#♯b♭]?)m?\s*([-~→]|\)|,)/, first = (v) => ((String(v).match(/[A-Ga-g][#♯b♭]?/) || [""])[0]).toUpperCase().replace("♯", "#").replace(/B$|♭/, (x, i) => (i ? "b" : x));
  // 제목 줄: 줄 전체가 제목이거나, 제목 바로 뒤에 (키)가 있음
  const head = lines.map((page) => longest(titles.filter((t, n) => page.some((l, i) => {
    const cut = l.search(KEY);
    if (!keys) return flat(l) === flat(t) || (cut > 0 && flat(l.slice(0, cut)).endsWith(flat(t)));
    return cut > 0 ? flat(l.slice(0, cut)) === flat(t) && (!keys[n] || first(keys[n]) === first(l.slice(cut))) : i < 6 && flat(l) === flat(t);
  }))));
  // 목록에 없는 곡의 제목 줄: "다른 노래(G)". 코드나 송폼 줄은 뺍니다
  const other = lines.map((page, i) => (head[i].length ? "" : (page.map((l) => (l.match(/^([^[\]:|]{2,50}?)\s*\(\s*[A-G][#♯b♭]?m?\s*(?:[-~→]\s*[A-G][#♯b♭]?m?\s*)*\)$|^([^[\]:|]{2,50}?)\s*\(MR\)$/) || []).slice(1).find(Boolean) || "").find((x) => /[가-힣]{2}|[a-z]{3}/.test(x) && !/^(solo|tag)\b/i.test(x)) || "")));
  const sure = new Set(head.flat()), found = {}, seen = (t) => sure.has(t) || texts.some((x) => flat(x).includes(flat(t)));
  if (!keys) {
    const take = (i, t) => { head[i] = [t]; other[i] = ""; sure.add(t); };
    other.forEach((name, i) => { // 오타나 덧붙인 말
      const best = name && titles.filter((t) => !sure.has(t)).map((t) => [alike(t, name), t]).sort((a, b) => b[0] - a[0])[0];
      if (best && best[0] >= 0.6) take(i, best[1]);
    });
    other.forEach((name, i) => { // 이름이 전혀 다름: 앞뒤 곡 사이의 제목 하나와 모르는 제목 하나
      if (!name) return;
      const near = (step) => { let j = i + step; while (head[j] && !head[j].length) { if (other[j]) return null; j += step; } return head[j] ? titles.indexOf(head[j][step < 0 ? head[j].length - 1 : 0]) : step < 0 ? -1 : titles.length; };
      const a = near(-1), b = near(1);
      if (a !== null && b !== null && b - a === 2 && !seen(titles[a + 1])) take(i, titles[a + 1]);
    });
  }
  // 표지: 글이 두세 줄뿐이고 예배 이름("Saturday Evening Service")이 있는 쪽
  const cover = lines.map((page, i) => !head[i].length && page.length < 4 && page.some((l) => /\b(service|retreat)\b|예배$|수련회$/i.test(l)));
  let now = [];
  texts.forEach((text, i) => {
    const loose = keys || head[i].length ? [] : longest(titles.filter((t) => !sure.has(t) && flat(text).includes(flat(t))));
    const next = titles[titles.indexOf(now[now.length - 1]) + 1], blind = !keys && flat(text).length < 15 && next && !seen(next); // 글자를 거의 읽지 못한 쪽은, 바로 다음 곡이 어디에도 없으면 그 곡
    now = head[i].length ? head[i] : loose.length ? loose : blind ? [next] : other[i] || cover[i] ? [] : now.slice(-1);
    for (const t of now) (found[t] = found[t] || []).push(i);
  });
  return found;
}

// 한 쪽을 임시 구글 문서로 바꿔 글자를 읽고(그림 악보도 읽습니다) 임시 문서는 바로 지웁니다
function readPage(blob) {
  const id = Drive.Files.create({ name: blob.getName(), mimeType: "application/vnd.google-apps.document" }, blob, { ocrLanguage: "ko", fields: "id" }).id;
  try { return DocumentApp.openById(id).getBody().getText(); } finally { Drive.Files.remove(id); }
}

// 곡 라이브러리의 '악보 PDF' 칸. 더 최근 예배의 악보나 직접 넣은 파일(이름 끝에 날짜가 없음)은 바꾸지 않습니다
function linkSong(title, k, file) {
  const lib = readTab("곡 라이브러리"), i = lib.rows.findIndex((r) => same(r[lib.at("곡명")]) === same(title));
  let c = lib.at("악보 PDF");
  if (i < 0) return;
  if (c < 0) { c = lib.head.length; lib.sheet.getRange(1, c + 1).setValue("악보 PDF").setFontWeight("bold").setBackground("#3f51c4").setFontColor("#ffffff"); }
  const old = norm(lib.rows[i][c]), id = (old.match(/\/d\/([\w-]+)/) || [])[1];
  if (old) {
    let name = "";
    try { name = DriveApp.getFileById(id).getName(); } catch (e) { return; }
    const day = (name.match(/ (\d{6})\.pdf$/) || [])[1];
    if (!day || isoDate(day) > isoDate(k)) return;
  }
  lib.sheet.getRange(i + 2, c + 1).setValue("https://drive.google.com/file/d/" + file.getId() + "/view");
}

// PDF를 나누는 공개 라이브러리(pdf-lib 1.17.1). 내용이 바뀌었으면 쓰지 않습니다
function pdfLib() {
  const blob = UrlFetchApp.fetch("https://cdn.jsdelivr.net/npm/pdf-lib@1.17.1/dist/pdf-lib.min.js").getBlob(), lib = {};
  const sum = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, blob.getBytes()).map((b) => ((b + 256) % 256).toString(16).padStart(2, "0")).join("");
  if (sum !== "0f9a5cad07941f0826586c94e089d89b918c46e5c17cf2d5a3c6f666e3bc694f") throw new Error("pdf-lib 파일이 예상과 달라 악보를 나누지 않았습니다.");
  new Function("exports", "module", "setTimeout", "Promise", blob.getDataAsString("UTF-8"))(lib, { exports: lib }, (f) => JOBS.push(f), Now);
  return lib;
}

// Apps Script에는 기다리는 기능이 없어서, 약속(Promise)이 할 일을 줄 세워 두고 now()가 차례로 끝냅니다.
// 바로바로 이어서 부르면 큰 PDF에서 너무 깊이 겹쳐 멈춥니다
const JOBS = [];
class Now {
  constructor(run) {
    this.waiting = [];
    const end = (state, v) => {
      if (this.state) return;
      if (state === 1 && v && typeof v.then === "function") { v.then((x) => end(1, x), (e) => end(2, e)); return; }
      this.state = state; this.value = v;
      JOBS.push(...this.waiting.splice(0));
    };
    try { run((v) => end(1, v), (e) => end(2, e)); } catch (e) { end(2, e); }
  }
  then(good, bad) {
    return new Now((ok, no) => {
      const go = () => {
        const f = this.state === 1 ? good : bad;
        try { if (f) ok(f(this.value)); else (this.state === 1 ? ok : no)(this.value); } catch (e) { no(e); }
      };
      (this.state ? JOBS : this.waiting).push(go);
    });
  }
  static resolve(v) { return new Now((ok) => ok(v)); }
  static all(list) {
    return new Now((ok, no) => {
      const out = [];
      let left = list.length;
      if (!left) ok(out);
      list.forEach((x, i) => Now.resolve(x).then((v) => { out[i] = v; if (!--left) ok(out); }, no));
    });
  }
}

function now(promise) {
  while (!promise.state && JOBS.length) JOBS.shift()();
  if (promise.state === 1) return promise.value;
  throw promise.state === 2 ? promise.value : new Error("PDF를 처리하지 못했습니다.");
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
      savePlan(k, fullNames(plan));
      props.setProperty("doc" + k, stamp);
      done++;
    } catch (e) { problems.push(`${k} 문서: ${e.message}`); }
  }
  if (done) linkScores(); // 문서로 새로 생긴 날짜의 악보
  if (problems.length) throw new Error(problems.join("\n"));
}

// 문서 글을 곡, 인도자, 멤버, 유튜브로 나눕니다
function parseSetlist(text) {
  const RULE = /^[—–―ー─━_\-=]{4,}$/, KEY = "[A-G][#♯b♭]?m?";
  const TITLE = new RegExp(`^(.+?)\\s*\\(\\s*(${KEY}(?:\\s*[-~→>/]\\s*${KEY})?)\\s*(?:key|키)?\\s*(?:,\\s*(\\d{2,3})\\s*(?:bpm)?)?\\s*\\)$`, "i");
  const PART = /^(intro|outro|interlude|instrument(al)?|verse|v|pre-?chorus|p-?ch|chorus|ch|c|bridge|b|a|d|tag|ending|prayer|전주|간주|후주|후렴|\d절)\s*\d*(?![\p{L}\p{N}'])/iu;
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
  const props = PropertiesService.getScriptProperties(), replaced = JSON.parse(props.getProperty("replacedBpm") || "{}");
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
      const now = norm(lib.rows[i][col(h)]), old = h === "BPM" && replaced[same(x.title)];
      if (old && now && old.includes(norm(v))) continue; // 페이지에서 고치기 전 BPM이 문서에 남아 있는 것이라 되돌리지 않습니다
      if (old && v && v !== now && upcoming) delete replaced[same(x.title)]; // 인도자가 문서에 새 BPM을 적었습니다
      if (v && v !== now && (!now || upcoming)) lib.sheet.getRange(i + 2, col(h) + 1).setValue(v);
    }
  }
  props.setProperty("replacedBpm", JSON.stringify(replaced));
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
    if (!NOT_MEMBER.includes(part)) week.sheet.getRange(row, c + 1).setValue(names);
  }
}

/* ---------- 수련회 ---------- */

// '수련회 콘티' 폴더의 문서를 수련회 탭으로 옮깁니다. 문서 하나가 수련회 하나이고, 새로 생기거나 고친 문서만 가져옵니다.
function importRetreats() {
  const props = PropertiesService.getScriptProperties(), isNew = !props.getProperty("retreatFolder"), files = retreatFolder().getFiles(), problems = [];
  if (isNew) retreatHelp();
  while (files.hasNext()) {
    let f = files.next(), name = f.getName();
    try {
      if (f.getMimeType() === "application/vnd.google-apps.shortcut") f = DriveApp.getFileById(f.getTargetId());
      if (f.isTrashed() || f.getMimeType() !== "application/vnd.google-apps.document") continue;
      const stamp = `${f.getLastUpdated().getTime()} ${name}`, [old, was] = (props.getProperty("retreat" + f.getId()) || "").split("\n");
      if (old === stamp && retreatRows("수련회 콘티", was).length) continue;
      const plan = parseRetreat(DocumentApp.openById(f.getId()).getBody().getText(), name);
      saveRetreat(plan, was);
      props.setProperty("retreat" + f.getId(), stamp + "\n" + plan.name);
    } catch (e) { problems.push(`수련회 문서 '${name}': ${e.message}`); }
  }
  linkRetreatScores();
  if (problems.length) throw new Error(problems.join("\n"));
}

function retreatHelp() {
  const s = SpreadsheetApp.getActive().getSheetByName("사용법");
  if (s) s.getRange(s.getLastRow() + 2, 1).setWrap(true).setFontSize(12).setValue("수련회: 지난 수련회 문서를 복사해 아래 폴더에 두고, 제목을 수련회 시작 날짜로 바꿉니다. (예: 090426) 예배 제목에는 시간을 적습니다. (예: 금요일 저녁 7:30) 악보 PDF도 같은 날짜 이름으로 올립니다.\n" + retreatFolder().getUrl());
}

const flat = (v) => norm(v).toLowerCase().replace(/^the /, "").replace(/[^\p{L}\p{N}]/gu, "");
const DAY = "일월화수목금토";

// 예배 제목인지 봅니다: "금요일 저녁 7:30", "토요일 아침(홍길동 인도)", "Friday Evening", "찬양의 밤". 다른 글자가 섞여 있으면 null
function serviceTitle(line) {
  let s = norm(line).replace(/^\d+\s*[.)]\s*/, ""), day = -1, nth = 0, leader = "", time = null, slot = "";
  if (!s || s.length > 60) return null;
  s = s.replace(/[(（]\s*(?:인도자?\s*[::]?\s*([^()]+?)|([^()]+?)\s*인도)\s*[)）]/, (_, a, b) => { leader = a || b; return " "; });
  s = s.replace(/(오전|오후|am|pm)?\s*(\d{1,2})(?::(\d{2})|\s*시(?:\s*(\d{1,2})\s*분|\s*(반))?)\s*(am|pm)?/i, (_, a, h, m, m2, half, b) => { time = [a || b || "", +h, m || m2 || (half ? "30" : "00")]; return " "; });
  s = s.replace(/([월화수목금토일])요일|(주일)|\b(sun|mon|tues|wednes|thurs|fri|satur)day\b|(\d)\s*일\s*차/i, (_, a, b, c, d) => { if (d) nth = +d; else day = a ? DAY.indexOf(a) : b ? 0 : ["sun", "mon", "tues", "wednes", "thurs", "fri", "satur"].indexOf(c.toLowerCase()); return " "; });
  s = s.replace(/찬양의\s*밤|praise\s*night|새벽|dawn|아침|오전|morning|점심|오후|낮|afternoon|저녁|밤|evening|night/i, (x) => { slot = /찬양|praise/i.test(x) ? "찬양의 밤" : /새벽|dawn/i.test(x) ? "새벽" : /아침|오전|morning/i.test(x) ? "아침" : /점심|오후|낮|afternoon/i.test(x) ? "오후" : "저녁"; return " "; });
  if (!slot || (day < 0 && !nth && slot !== "찬양의 밤") || /[\p{L}\p{N}]/u.test(s.replace(/예배|집회|찬양|worship|service/gi, ""))) return null;
  const where = day >= 0 ? (day ? DAY[day] + "요일" : "주일") : nth ? nth + "일차" : "";
  return { id: slot === "찬양의 밤" ? slot : where + slot, name: slot === "찬양의 밤" ? slot : `${where} ${slot}`, day, nth, leader, time: time ? clock(time, /새벽|아침/.test(slot)) : "" };
}

// [오전/오후, 시, 분] → "오후 7:30"
function clock([half, h, m], morning) {
  const pm = /오후|pm/i.test(half) || (!half && (h >= 12 || !morning));
  return `${pm ? "오후" : "오전"} ${h % 12 || 12}:${m}`;
}

// 문서 글을 예배별 곡, 송폼, 멤버와 연습 일정으로 나눕니다. 문서의 List, Practice Plan, Member, 콘티 부분을 읽습니다
function parseRetreat(text, file) {
  const lines = String(text).normalize("NFC").split(/\r\n|[\n\r\v]/).map(norm), KEY = "[A-G][#♯b♭]?m?(?:\\s*[-~→>/]\\s*[A-G][#♯b♭]?m?)*";
  const SONG = new RegExp(`^(?:\\d+\\s*[.)]\\s*)?(?:(설교\\s*후\\s*찬양)\\s*[::]\\s*)?(.+?)\\s*\\(\\s*(${KEY})\\s*(?:key|키)?\\s*(?:;\\s*(.+?)|,\\s*\\d{2,3}\\s*(?:bpm)?)?\\s*\\)$`, "i");
  // 차례에도 같은 제목이 있으므로 마지막 것을 씁니다
  const heads = [["file", /^files?$/i], ["list", /^(list|곡\s*목록)$/i], ["practice", /^(practice plan|연습\s*(일정|계획))/i], ["member", /^(practice\s*)?(members?|멤버)$/i], ["plan", /^(콘티|setlist)$/i]]
    .map(([k, re]) => [k, lines.reduce((at, l, i) => (re.test(l) ? i : at), -1)]).filter((x) => x[1] >= 0).sort((a, b) => a[1] - b[1]);
  const part = (k) => { const i = heads.findIndex((x) => x[0] === k); return i < 0 ? [] : lines.slice(heads[i][1] + 1, heads[i + 1] ? heads[i + 1][1] : lines.length); };

  // 날짜
  const start = heads.length ? heads[0][1] : lines.length, dayLine = lines.find((l) => /^(날짜|일정|기간|date)\s*[::]/i.test(l)) || "", inName = (norm(file).match(/(?:^|\D)(\d{6})(?!\d)/) || [])[1];
  const year = (dayLine.match(/20\d\d/) || lines.slice(0, start).join(" ").match(/20\d\d/) || [])[0];
  const days = [...dayLine.replace(/(20\d\d)\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})\s*일?/g, "$2/$3/$1").matchAll(/(\d{1,2})\s*[/월.]\s*(\d{1,2})(?:\s*[/.]\s*(20\d\d|\d\d)(?!\d))?/g)].map((m) => `${m[3] ? "20" + m[3].slice(-2) : year}-${m[1].padStart(2, "0")}-${m[2].padStart(2, "0")}`);
  const first = days[0] || (inName ? isoDate(inName) : "");
  if (!/^20\d\d-/.test(first) || isNaN(new Date(first + "T00:00:00Z"))) throw new Error("문서 제목을 시작 날짜(예: 090426)로 바꾸거나, 맨 위에 '날짜: 9/4/2026 - 9/7/2026'을 적어 주세요.");
  const plus = (d, n) => new Date(Date.parse(d + "T00:00:00Z") + n * 864e5).toISOString().slice(0, 10);
  const plan = { name: lines.slice(0, start).find((l) => /수련회|retreat/i.test(l) && !/^(날짜|기간)/.test(l)) || norm(file), start: first, end: days[1] || "", services: [], practices: [] };

  const services = new Map(), open = (t) => { if (!services.has(t.id)) services.set(t.id, { ...t, list: [], songs: [], members: [], after: false }); const s = services.get(t.id); s.time = s.time || t.time; s.leader = s.leader || t.leader; return s; };
  const title = (l) => serviceTitle(l) || (services.has(flat(l)) ? services.get(flat(l)) : null);
  let s = null, song = null;

  // List: 곡, 키, 유튜브
  for (const l of part("list")) {
    if (!l) continue;
    const url = l.match(/https:\/\/[^\s()]+/), m = !url && l.match(SONG);
    if (url) {
      if (!song) continue;
      song.urls.push(cleanYoutube(url[0]));
      const note = norm(l.replace(url[0], "")).replace(/^\(|\)$/g, "");
      if (note) song.notes.push(`유튜브${song.urls.length > 1 ? " " + song.urls.length : ""}: ${note}`);
    } else if (m && s) s.list.push(song = { title: norm(m[2]), key: m[3], memo: [m[1], m[4]].filter(Boolean).join(", "), urls: [], notes: [] });
    else if (/^설교\s*후\s*찬양/.test(l)) { if (s) s.after = true; song = null; }
    else if (title(l)) { s = open(title(l)); song = null; }
    else if (/(예배|집회|밤|service)$/i.test(l) && l.length < 25) { s = open({ id: flat(l), name: l, day: -1, nth: 0, time: "", leader: "" }); song = null; }
  }

  // Member: 예배마다 "Drum: 이름"
  const PART = [[/^(인도|leader)/i, "인도자"], [/^(drum|드럼)/i, "드럼"], [/^(second|세컨|2nd)/i, "세컨"], [/^(piano|피아노|main key)/i, "피아노"], [/^(electric|일렉|eg$)/i, "일렉"], [/^(bass|베이스)/i, "베이스"], [/^(vocal|보컬|singer|싱어)/i, "보컬"]];
  s = null;
  for (const l of part("member")) {
    const m = l.match(/^([^::]{1,20}?)\s*[::]\s*(.*)$/), t = title(l);
    if (t) s = open(t);
    else if (m && s && m[2]) { const p = (PART.find(([re]) => re.test(m[1])) || [0, m[1]])[1]; if (p === "인도자") s.leader = m[2]; else s.members.push([p, m[2]]); }
  }

  // 콘티: 예배마다 주일 문서와 같은 모양. "제목(G; 메모)"의 메모는 아랫줄로 옮겨 읽습니다
  const texts = new Map();
  s = null;
  for (const l of heads.some((x) => x[0] === "plan" || x[0] === "list") ? part("plan") : lines) {
    const t = title(l), m = l.match(SONG);
    if (t) { s = open(t); if (!texts.has(s)) texts.set(s, []); }
    else if (s) texts.get(s).push(...(m && m[4] ? [`${m[1] ? m[1] + ": " : ""}${m[2]}(${m[3]})`, "* " + m[4].replace(/\s*;\s*/g, ", ")] : [l]));
  }
  for (const [x, body] of texts) {
    const got = parseSetlist(body.join("\n"));
    x.songs = got.items.filter((i) => i.title);
    x.leader = x.leader || got.leader;
    x.after = x.after || got.items.some((i) => /^설교\s*후\s*찬양/.test(i.part || ""));
  }
  if (![...services.values()].some((x) => x.list.length || x.songs.length)) throw new Error("예배별 곡을 찾지 못했습니다. '금요일 저녁' 같은 예배 제목과 '제목(키)' 모양의 곡이 있는지 확인해 주세요.");

  // List의 곡과 콘티의 송폼을 제목으로 맞춥니다. 띄어쓰기나 글자가 조금 달라도 같은 곡으로 봅니다
  let date = plan.start;
  for (const x of services.values()) {
    const list = x.list.flatMap((a) => a.title.split(/\s+\+\s+/).map((t, i, all) => ({ ...a, title: t, medley: all.length > 1, memo: i ? "" : [a.memo, ...a.notes].filter(Boolean).join(", ") }))), items = list.map((a) => ({ ...a, form: [] }));
    let at = 0;
    for (const f of x.songs) {
      const best = items.filter((i) => !i.used).map((i) => [i, alike(i.title, f.title)]).sort((a, b) => b[1] - a[1])[0];
      if (best && best[1] >= 0.6) {
        const i = best[0];
        Object.assign(i, { used: true, form: f.form, key: f.key || i.key, memo: [f.memo, i.memo].filter(Boolean).join(", ") });
        at = items.indexOf(i) + 1;
      } else items.splice(at++, 0, { ...f, urls: f.url ? [f.url] : [], used: true });
    }
    if (x.day >= 0) { date = plan.start; while (new Date(date + "T00:00:00Z").getUTCDay() !== x.day) date = plus(date, 1); }
    else if (x.nth) date = plus(plan.start, x.nth - 1);
    if (plan.end && date > plan.end) throw new Error(`'${x.name}'이 날짜(${plan.start} ~ ${plan.end}) 밖에 있습니다. 날짜와 요일을 확인해 주세요.`);
    if (!items.length && !x.members.length) continue;
    if (x.after) items.push({ part: "설교후 찬양" });
    plan.services.push({ date, name: x.name, time: x.time, leader: x.leader, members: x.members, items });
  }
  const last = plan.services.map((x) => x.date).sort().pop();

  // Practice Plan: "08/02 Sunday 4:30 PM to 7:45 PM" 아래에 연습할 곡
  let p = null;
  for (const l of part("practice")) {
    const m = l.match(/^(\d{1,2})\/(\d{1,2})(?:\/(?:20)?\d\d)?(?!\d)\s*(.*)$/);
    if (m) {
      const md = `-${m[1].padStart(2, "0")}-${m[2].padStart(2, "0")}`, y = +last.slice(0, 4), t = [...m[3].matchAll(/(\d{1,2}):(\d{2})\s*(am|pm)?/gi)].map((x) => clock([x[3] || "", +x[1], x[2]], false));
      const note = (m[3].match(/\(([^)]+)\)/) || [])[1];
      plan.practices.push(p = { date: (y + md > last ? y - 1 : y) + md, time: t.map((x, i) => (i && x.slice(0, 2) === t[0].slice(0, 2) ? x.slice(3) : x)).join(" - ") + (note ? ` (${note})` : ""), what: [] });
    } else if (l && p) p.what.push(l);
  }
  return plan;
}

// 두 제목이 얼마나 비슷한지 0~1
function alike(a, b) {
  a = flat(a); b = flat(b);
  if (a === b) return 1;
  if (Math.min(a.length, b.length) >= 4 && (a.includes(b) || b.includes(a))) return 0.9;
  const pairs = (x) => Array.from({ length: Math.max(x.length - 1, 0) }, (_, i) => x.slice(i, i + 2)), left = pairs(b), all = pairs(a).length + left.length;
  let hit = 0;
  for (const x of pairs(a)) { const i = left.indexOf(x); if (i >= 0) { hit++; left.splice(i, 1); } }
  return all ? (2 * hit) / all : 0;
}

// 수련회 탭에서 그 수련회의 줄. 탭이 아직 없으면 빈 목록
function retreatRows(tab, name) {
  if (!name || !SpreadsheetApp.getActive().getSheetByName(tab)) return [];
  const t = readTab(tab);
  return t.rows.filter((r) => norm(r[t.at("수련회")]) === name);
}

function saveRetreat(plan, was) {
  const ss = SpreadsheetApp.getActive(), items = plan.services.flatMap((x) => x.items), songs = items.filter((x) => x.title);
  for (const name of Object.keys(RETREAT_TABS)) makeTab(ss, name);
  fullNames({ members: plan.services.flatMap((x) => x.members), items }); // 성을 붙입니다

  // 곡 라이브러리: 새 곡은 추가하고, 이미 있는 곡은 빈 유튜브 칸만 채웁니다
  const lib = readTab("곡 라이브러리"), known = new Map(lib.rows.map((r, i) => [flat(r[lib.at("곡명")]), { title: norm(r[lib.at("곡명")]), row: i + 2, url: norm(r[lib.at("유튜브 링크")]) }])), fresh = [];
  for (const x of songs) {
    const url = x.medley ? "" : x.urls[0] || "", old = known.get(flat(x.title)); // 두 곡을 이은 영상은 그 곡의 링크로 쓰지 않습니다
    if (!old) {
      known.set(flat(x.title), { title: x.title, row: lib.rows.length + 2 + fresh.length, url });
      fresh.push(lib.head.map((h) => ({ "곡명": x.title, "기본 키": x.key, "유튜브 링크": url }[h] || "")));
      continue;
    }
    x.title = old.title;
    if (url && !old.url) {
      old.url = url;
      if (old.row > lib.rows.length + 1) fresh[old.row - lib.rows.length - 2][lib.at("유튜브 링크")] = url;
      else lib.sheet.getRange(old.row, lib.at("유튜브 링크") + 1).setValue(url);
    }
  }
  if (fresh.length) {
    makeRoom(lib.sheet, lib.rows.length + 1 + fresh.length);
    lib.sheet.getRange(lib.rows.length + 2, 1, fresh.length, lib.head.length).setValues(fresh);
  }

  // 수련회 탭. 이미 연결한 악보와 재생목록은 남깁니다
  const oldSongs = readTab("수련회 콘티"), oldInfo = readTab("수련회 예배"), mine = (r) => [plan.name, was].includes(norm(r[1])), pdfs = {};
  for (const r of oldSongs.rows) if (mine(r) && r[oldSongs.at("악보 PDF")]) pdfs[flat(r[oldSongs.at("곡")])] = r[oldSongs.at("악보 PDF")];
  const info = (oldInfo.rows.find((r) => mine(r) && r[oldInfo.at("찬양 플리")]) || [])[oldInfo.at("찬양 플리")] || "";
  putRetreat("수련회 콘티", plan, was, plan.services.flatMap((s) => s.items.map((x, i) => ({ "날짜": s.date, "예배": s.name, "순서": String(i + 1), "곡": x.title || "", "키": x.key || "", "송폼": (x.form || []).join("\n"), "메모": x.part || x.memo || "", "유튜브": (x.urls || []).join("\n"), "악보 PDF": (x.title && pdfs[flat(x.title)]) || "" }))));
  putRetreat("수련회 예배", plan, was, plan.services.map((s) => ({ ...Object.fromEntries(s.members), "날짜": s.date, "예배": s.name, "시간": s.time, "인도자": s.leader, "찬양 플리": info })));
  putRetreat("수련회 연습", plan, was, plan.practices.map((p) => ({ "날짜": p.date, "시간": p.time, "내용": p.what.join("\n") })));
}

// 그 수련회의 줄만 바꿉니다. 처음 보는 파트는 칸을 새로 만듭니다
function putRetreat(tab, plan, was, rows) {
  const t = readTab(tab), keep = t.rows.filter((r) => ![plan.name, was].includes(norm(r[1])) && r.some((v) => v !== ""));
  for (const h of new Set(rows.flatMap(Object.keys))) if (!t.head.includes(h)) t.sheet.getRange(1, t.head.push(h)).setValue(h).setFontWeight("bold");
  const out = [...keep.map((r) => t.head.map((_, i) => (r[i] === undefined ? "" : r[i]))), ...rows.map((x) => t.head.map((h) => (h === "수련회" ? plan.name : x[h] || "")))];
  while (out.length < t.rows.length) out.push(t.head.map(() => ""));
  if (!out.length) return;
  makeRoom(t.sheet, out.length + 1);
  t.sheet.getRange(2, 1, out.length, t.head.length).setValues(out);
}

function makeRoom(sheet, rows) {
  const more = rows - sheet.getMaxRows();
  if (more > 0) sheet.insertRowsAfter(sheet.getMaxRows(), more);
}

// 수련회 목록: 시트에 있는 이름, 시작 날짜, 끝 날짜
function retreats() {
  if (!SpreadsheetApp.getActive().getSheetByName("수련회 예배")) return [];
  const all = {};
  for (const r of readTab("수련회 예배").rows) {
    const k = dateKey(r[0]), name = norm(r[1]);
    if (!k || !name) continue;
    const x = (all[name] = all[name] || { name, start: isoDate(k), end: isoDate(k) });
    if (isoDate(k) < x.start) x.start = isoDate(k);
    if (isoDate(k) > x.end) x.end = isoDate(k);
  }
  return Object.values(all);
}

// '수련회 콘티' 폴더의 PDF: 이름에 시작 날짜(090426)가 있는 것. "090426 금요일 저녁"처럼 예배까지 적으면 그 예배의 악보입니다
function retreatPdfs() {
  const list = retreats(), files = list.length ? retreatFolder().getFiles() : { hasNext: () => false }, found = {};
  while (files.hasNext()) {
    const f = files.next(), k = (f.getName().match(/(?:^|\D)(\d{6})(?!\d)/) || [])[1], x = k && list.find((r) => r.start === isoDate(k));
    if (!x || f.isTrashed() || f.getMimeType() !== "application/pdf") continue;
    const t = serviceTitle(f.getName().replace(k, " ").replace(/(\.pdf)+$/i, "").replace(/악보/g, " ")), id = `${k} ${t ? t.name : ""}`;
    if (!found[id] || f.getLastUpdated() > found[id].file.getLastUpdated()) found[id] = { id, k, retreat: x.name, service: t ? t.name : "", file: f };
  }
  return Object.values(found).sort((a, b) => a.service.length - b.service.length); // 전체 악보를 먼저, 예배별 악보를 나중에
}

function linkRetreatScores() {
  const pdfs = retreatPdfs();
  if (!pdfs.length) return;
  const t = readTab("수련회 예배");
  t.rows.forEach((r, i) => {
    const hit = pdfs.filter((p) => p.retreat === norm(r[1]) && (!p.service || p.service === norm(r[t.at("예배")]))).pop(), url = hit && "https://drive.google.com/file/d/" + hit.file.getId() + "/view";
    if (url && r[t.at("악보 PDF")] !== url) t.sheet.getRange(i + 2, t.at("악보 PDF") + 1).setValue(url);
  });
}

// 수련회 악보도 곡마다 나눠 '찬양 라이브러리'에 넣고, 수련회 콘티와 곡 라이브러리에 연결합니다. 쪽이 많으면 10분마다 이어서 합니다
function splitRetreats() {
  if (typeof Drive === "undefined") return;
  const problems = [];
  for (const p of retreatPdfs()) {
    const t = readTab("수련회 콘티"), mine = (r) => norm(r[1]) === p.retreat && (!p.service || norm(r[t.at("예배")]) === p.service), songs = [];
    for (const r of t.rows) { const title = norm(r[t.at("곡")]); if (title && mine(r) && !songs.some((x) => x.title === title)) songs.push({ title, key: norm(r[t.at("키")]) }); }
    problems.push(...splitOnce("splitRetreat" + p.id, p.k, p.file, songs, (title, k, made) => {
      linkSong(title, k, made);
      t.rows.forEach((r, i) => { if (mine(r) && norm(r[t.at("곡")]) === title) t.sheet.getRange(i + 2, t.at("악보 PDF") + 1).setValue("https://drive.google.com/file/d/" + made.getId() + "/view"); });
    }));
  }
  if (problems.length) throw new Error(problems.join("\n"));
}

// 수련회용 재생목록 하나를 다시 씁니다: 다가오는(또는 지금) 수련회, 없으면 가장 최근 수련회의 전체 곡
function retreatPlaylist() {
  const today = Utilities.formatDate(new Date(), TIME_ZONE, "yyyy-MM-dd"), all = retreats().sort((a, b) => a.start.localeCompare(b.start)), x = all.find((r) => r.end >= today) || all[all.length - 1];
  if (!x) return;
  const t = readTab("수련회 콘티"), ids = [];
  for (const r of t.rows) {
    const id = norm(r[1]) === x.name && (String(r[t.at("유튜브")]).match(/youtu\.be\/([\w-]{11})(?![\w-])/) || [])[1];
    if (id && !ids.includes(id) && ids.length < 50) ids.push(id); // 재생목록은 한 번에 50곡까지 확인할 수 있습니다
  }
  if (ids.length < 2) return;
  fillPlaylist("listRetreat", x.start, `${x.name} 찬양 플리`, ids, (list) => {
    const info = readTab("수련회 예배"), c = info.at("찬양 플리"), url = "https://www.youtube.com/playlist?list=" + list;
    info.rows.forEach((r, i) => { const v = norm(r[1]) === x.name ? url : String(r[c]).includes("list=" + list) ? "" : r[c]; if (v !== r[c]) info.sheet.getRange(i + 2, c + 1).setValue(v); });
  });
}

/* ---------- 유튜브 재생목록 ---------- */

// 유튜브 재생목록 하나를 매주 다시 씁니다(일부 공개: 링크가 있는 사람만). 주소는 늘 같고,
// 다가오는 예배에 맞춰 제목("12월 27일 주일 찬양 플리")과 영상을 바꿉니다. 예배 다음 날 다음 주 것으로 넘어갑니다.
// Apps Script의 '서비스'에 YouTube Data API v3를 추가해야 작동하고, 없으면 건너뜁니다.
function updatePlaylist() {
  if (typeof YouTube === "undefined") return;
  weekPlaylist();
  retreatPlaylist();
}

function weekPlaylist() {
  const props = PropertiesService.getScriptProperties(), lib = readTab("곡 라이브러리"), set = readTab("셋리스트"), weeks = {}, video = {};
  const today = Utilities.formatDate(new Date(), TIME_ZONE, "yyyy-MM-dd");
  for (const r of lib.rows) video[same(r[lib.at("곡명")])] = (String(r[lib.at("유튜브 링크")]).match(/(?:youtu\.be\/|[?&]v=|\/(?:shorts|live|embed)\/)([\w-]{11})(?![\w-])/) || [])[1];
  let day = "";
  for (const r of set.rows) {
    day = r[set.at("날짜")] === "" ? day : dateKey(r[set.at("날짜")]);
    const id = video[same(r[set.at("곡")])];
    if (day && id && !(weeks[day] = weeks[day] || []).includes(id)) weeks[day].push(id);
  }
  const k = Object.keys(weeks).filter((x) => isoDate(x) >= today && weeks[x].length > 1).sort((a, b) => isoDate(a).localeCompare(isoDate(b)))[0];
  if (!k) return;
  const ids = weeks[k];
  // 적어 두는 것: 재생목록 주소, 날짜, 다 넣은 영상. 예전처럼 주마다 만든 것이 있으면 이번 주 것(없으면 가장 최근 것)을 이어서 씁니다
  const before = Object.keys(props.getProperties()).filter((p) => /^list\d{6}$/.test(p)).sort((a, b) => isoDate(b.slice(4)).localeCompare(isoDate(a.slice(4))));
  const first = before.includes("list" + k) ? "list" + k : before[0];
  if (!props.getProperty("list") && first) props.setProperty("list", props.getProperty(first).split(" ")[0]);
  fillPlaylist("list", k, playlistName(k), ids, (list) => linkPlaylist(k, list));
}

// 재생목록 하나의 제목과 영상을 맞춥니다. k: 지금 들어 있는 것이 어느 예배인지, link: 시트에 주소 적기
function fillPlaylist(prop, k, title, ids, link) {
  const props = PropertiesService.getScriptProperties();
  let [list, shown, done] = (props.getProperty(prop) || "").split(" ");
  if (shown === k && done === ids.join(",")) return;
  const old = list && playlistItems(list);
  let kept = 0; // 앞에서부터 이미 맞게 들어 있는 영상은 그대로 두고, 나머지만 지우고 다시 넣습니다
  if (old) {
    if (shown !== k) {
      YouTube.Playlists.update({ id: list, snippet: { title } }, "snippet");
      props.setProperty(prop, `${list} ${k} `);
    }
    while (kept < old.length && old[kept].contentDetails.videoId === ids[kept]) kept++;
    for (const x of old.slice(kept)) { YouTube.PlaylistItems.remove(x.id); Utilities.sleep(1000); }
  } else {
    list = YouTube.Playlists.insert({ snippet: { title }, status: { privacyStatus: "unlisted" } }, "snippet,status").id;
    props.setProperty(prop, `${list} ${k} `); // 중간에 멈춰도 같은 것을 또 만들지 않도록 바로 적어 둡니다
  }
  link(list);
  let added = kept;
  for (const videoId of ids.slice(kept)) {
    try { addVideo(list, videoId); added++; }
    catch (e) {
      if (!/not ?found|notFound|forbidden/i.test(e.message)) throw e;
      console.warn(`${k}: 재생목록에 넣을 수 없는 영상 ${videoId}`); // 지워졌거나 비공개인 영상만 빼고 계속합니다
    }
  }
  if (!added) throw new Error(`${title}: 넣을 수 있는 영상이 없습니다.`);
  props.setProperty(prop, `${list} ${k} ${ids.join(",")}`);
}

// '주간 정보'의 이번 주 줄에 주소를 적고, 같은 재생목록을 쓰던 지난주 칸은 비웁니다
function linkPlaylist(k, list) {
  const row = weekRow(k), week = readTab("주간 정보");
  let c = week.at("찬양 플리");
  if (c < 0) { c = week.head.length; week.sheet.getRange(1, c + 1).setValue("찬양 플리").setFontWeight("bold"); }
  week.rows.forEach((r, i) => { if (i + 2 !== row && String(r[c]).includes("list=" + list)) week.sheet.getRange(i + 2, c + 1).setValue(""); });
  week.sheet.getRange(row, c + 1).setValue("https://www.youtube.com/playlist?list=" + list);
}

// 재생목록만 다른 계정이 만들게 합니다. 시트의 편집자인 그 계정으로 로그인해서 한 번 실행합니다.
function usePlaylistAccount() {
  if (typeof YouTube === "undefined") throw new Error("왼쪽 '서비스'에 YouTube Data API v3를 먼저 추가해 주세요.");
  const props = PropertiesService.getScriptProperties(), mine = myChannel(), lock = LockService.getScriptLock();
  if (!mine) throw new Error("이 계정에는 유튜브 채널이 없습니다. 유튜브에서 채널을 만든 뒤 다시 실행해 주세요.");
  lock.waitLock(120000);
  try {
    if (otherChannel() !== mine.id) {
      const lists = Object.keys(props.getProperties()).filter((p) => /^list(\d{6}|Retreat)?$/.test(p));
      for (const p of lists) {
        const old = (YouTube.Playlists.list("snippet", { id: props.getProperty(p).split(" ")[0] }).items || [])[0];
        if (old && old.snippet.channelId === mine.id) throw new Error(`지금까지 재생목록을 만들던 계정(${mine.snippet.title})입니다. 새 계정으로 로그인해서 실행해 주세요.`);
      }
      lists.forEach((p) => props.deleteProperty(p)); // 예전 재생목록은 유튜브에 그대로 두고, 새 계정에 다시 만듭니다
      props.setProperty("playlistChannel", mine.id);
    }
    for (const t of ScriptApp.getProjectTriggers()) if (t.getHandlerFunction() === "playlistTurn") ScriptApp.deleteTrigger(t);
    ScriptApp.newTrigger("playlistTurn").timeBased().everyMinutes(10).create();
    updatePlaylist();
  } finally { lock.releaseLock(); }
  console.log(`완료했습니다. 이제 재생목록은 '${mine.snippet.title}' 채널에 만들어집니다.`);
}

function playlistTurn() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return;
  try {
    const mine = myChannel();
    if (mine && mine.id === otherChannel()) updatePlaylist(); // 그 뒤에 또 다른 계정으로 바뀌었으면 아무것도 하지 않습니다
  } finally { lock.releaseLock(); }
}

const otherChannel = () => PropertiesService.getScriptProperties().getProperty("playlistChannel");
const myChannel = () => (YouTube.Channels.list("snippet", { mine: true }).items || [])[0];

// 연달아 넣으면 유튜브가 "already exists" 같은 오류를 낼 때가 있어, 정말 들어갔는지 보고 아니면 쉬었다가 다시 넣습니다
function addVideo(list, videoId) {
  for (let turn = 1; ; turn++) {
    Utilities.sleep(turn * 1000);
    try { YouTube.PlaylistItems.insert({ snippet: { playlistId: list, resourceId: { kind: "youtube#video", videoId } } }, "snippet"); return; }
    catch (e) {
      if (turn > 4 || !/already exists|cannot be found|abort|unavailable|internal|backend|try again/i.test(e.message)) throw e;
      Utilities.sleep(turn * 1000);
      if ((playlistItems(list) || []).some((x) => x.contentDetails.videoId === videoId)) return;
    }
  }
}

// 재생목록 안의 영상들. 유튜브에서 지운 재생목록이면 null
function playlistItems(list) {
  try { return YouTube.PlaylistItems.list("id,contentDetails", { playlistId: list, maxResults: 50 }).items || []; }
  catch (e) { if (/not ?found|cannot be found/i.test(e.message)) return null; throw e; }
}

function playlistName(k) {
  const d = new Date(isoDate(k) + "T12:00:00Z").getUTCDay();
  return `${+k.slice(0, 2)}월 ${+k.slice(2, 4)}일 ${d ? "일월화수목금토"[d] + "요일" : "주일"} 찬양 플리`;
}

/* ---------- 모니터 영상 ---------- */

// 채널에 새로 올라온 영상 가운데 제목이 "[주일 찬양] 12/20/2026"인 것을 '주간 정보'의 그 날짜 줄에 적습니다.
// 셋리스트에 있는 최근 두 달 예배만 찾고, 이미 적힌 칸은 고치지 않습니다. 다른 영상으로 바꾸려면 칸을 직접 고칩니다.
function linkVideos() {
  if (typeof YouTube === "undefined") return;
  const week = readTab("주간 정보"), at = week.at("모니터 영상"), day = (n) => Utilities.formatDate(new Date(Date.now() - n * 864e5), TIME_ZONE, "yyyy-MM-dd");
  const has = new Set(week.rows.filter((r) => at >= 0 && norm(r[at])).map((r) => dateKey(r[0])));
  const need = new Set(readTab("셋리스트").rows.map((r) => dateKey(r[0])).filter((k) => k && !has.has(k) && isoDate(k) <= day(0) && isoDate(k) >= day(60)));
  if (!need.size) return;
  const uploads = YouTube.PlaylistItems.list("snippet", { playlistId: VIDEO_CHANNEL.replace(/^UC/, "UU"), maxResults: 50 }).items || [];
  for (const { snippet } of uploads) {
    const m = norm(snippet.title).match(/^\[\s*주일\s*찬양\s*\]\s*(\d{1,2})\/(\d{1,2})\/(?:20)?(\d{2})(?!\d)/), k = m && m[1].padStart(2, "0") + m[2].padStart(2, "0") + m[3];
    if (!need.delete(k)) continue; // 같은 날짜가 둘이면 가장 최근에 올린 것
    const row = weekRow(k), c = weekColumn("모니터 영상");
    week.sheet.getRange(row, c).setValue("https://youtu.be/" + snippet.resourceId.videoId);
  }
}

// '주간 정보'에서 그 칸의 번호. 없으면 맨 끝에 만듭니다
function weekColumn(name) {
  const week = readTab("주간 정보"), c = week.at(name);
  if (c >= 0) return c + 1;
  week.sheet.getRange(1, week.head.length + 1).setValue(name).setFontWeight("bold");
  return week.head.length + 1;
}

/* ---------- 새 소식 알림 (OneSignal) ---------- */

const NEWS = { // 이번에 새로 올라온 것 → 알림 글
  "콘티": "이번주 찬양 콘티가 올라왔어요!",
  "악보": "이번주 찬양 악보가 올라왔어요!",
  "공지": "이번주 멤버/연습 공지가 올라왔어요!",
  "콘티 악보": "이번주 찬양 콘티와 악보가 올라왔어요!",
  "콘티 공지": "이번주 찬양 콘티와 멤버/연습 공지가 올라왔어요!",
  "악보 공지": "이번주 찬양 악보와 멤버/연습 공지가 올라왔어요!",
  "콘티 악보 공지": "이번주 콘티, 악보, 멤버/연습 공지가 모두 올라왔어요!",
};

function thisWeek() {
  const today = Utilities.formatDate(new Date(), TIME_ZONE, "yyyy-MM-dd"), end = new Date(today + "T12:00:00Z");
  end.setUTCDate(end.getUTCDate() + ((7 - end.getUTCDay()) % 7));
  return { today, sunday: end.toISOString().slice(0, 10), hour: +Utilities.formatDate(new Date(), TIME_ZONE, "H") };
}

// 오늘부터 이번 주 일요일까지의 날짜에 올라와 있는 것. 예: ["122726 콘티", "122726 악보", "122726 멤버", "122626 연습"]
function weekNews() {
  const { today, sunday } = thisWeek(), news = new Set(), add = (k, what) => { if (k && isoDate(k) >= today && isoDate(k) <= sunday) news.add(k + " " + what); };
  const set = readTab("셋리스트"), week = readTab("주간 정보");
  let day = "";
  for (const r of set.rows) {
    day = r[set.at("날짜")] === "" ? day : dateKey(r[set.at("날짜")]);
    if (norm(r[set.at("곡")])) add(day, "콘티");
  }
  for (const r of week.rows) {
    if (norm(r[week.at("악보 PDF")])) add(dateKey(r[0]), "악보");
    if (r.some((v, c) => week.head[c] && !NOT_MEMBER.includes(week.head[c]) && norm(v))) add(dateKey(r[0]), "멤버");
  }
  if (SpreadsheetApp.getActive().getSheetByName("연습 일정")) for (const r of readTab("연습 일정").rows) if (r.slice(1).some(norm)) add(dateKey(r[0]), "연습");
  return [...news];
}

// 처음 올라온 것만 한 번 알립니다. 고친 것은 알리지 않고, 밤(오후 10시~오전 8시)에 올라온 것은 아침에 알립니다
function sendNews() {
  const props = PropertiesService.getScriptProperties(), hour = +Utilities.formatDate(new Date(), TIME_ZONE, "H");
  if (!PUSH_APP || !props.getProperty("pushKey") || hour < 8 || hour >= 22) return;
  const sent = (props.getProperty("news") || "").split(","), fresh = weekNews().filter((x) => !sent.includes(x));
  if (!fresh.length) return;
  const kinds = fresh.map((x) => x.slice(7).replace(/멤버|연습/, "공지"));
  push(NEWS[["콘티", "악보", "공지"].filter((x) => kinds.includes(x)).join(" ")]);
  props.setProperty("news", [...sent, ...fresh].filter(Boolean).slice(-40).join(","));
}

// 이번 주 콘티가 처음 올라온 뒤 바뀐 것을 '주간 정보'의 '바뀐 곡' 칸에 적고 알립니다.
// 고치는 동안 여러 번 울리지 않게, 20분 동안 그대로일 때 한 번만 보냅니다(예배 당일은 바로). 밤과 예배 당일 오후 1시 뒤에는 보내지 않습니다.
function sendChanges() {
  const props = PropertiesService.getScriptProperties(), saved = JSON.parse(props.getProperty("plans") || "{}"), { today, sunday, hour } = thisWeek(), set = readTab("셋리스트"), plans = {}, keep = {};
  let k = "";
  for (const r of set.rows) {
    k = r[set.at("날짜")] === "" ? k : dateKey(r[set.at("날짜")]);
    const title = norm(r[set.at("곡")]), form = norm(r[set.at("이번 주 송폼")]);
    if (title && k && isoDate(k) >= today && isoDate(k) <= sunday) (plans[k] = plans[k] || []).push([title, norm(r[set.at("이번 주 키")]), form && mark(form)]);
  }
  try {
    for (const k of Object.keys(plans)) {
      const p = (keep[k] = saved[k] || {}), now = mark(JSON.stringify(plans[k])), isToday = isoDate(k) === today;
      if (p.seen !== now) { p.seen = now; p.since = Date.now(); }
      const calm = isToday || Date.now() - p.since >= 19 * 6e4;
      if (!p.first) { if (calm) p.first = plans[k]; continue; }
      const list = planChanges(p.first, plans[k]), text = list.join("\n"), week = readTab("주간 정보"), row = week.rows.find((r) => dateKey(r[0]) === k), at = week.at("바뀐 곡");
      if (text !== String((row && at >= 0 && row[at]) || "")) week.sheet.getRange(weekRow(k), weekColumn("바뀐 곡")).setValue(text);
      if (!calm || text === (p.told || "")) continue;
      if (canPush()) {
        if (hour < 8 || hour >= 22) continue; // 아침에 보냅니다
        const day = `${+k.slice(0, 2)}월 ${+k.slice(2, 4)}일`;
        if (!isToday || hour < 13) push(list.length ? `${day} 콘티가 바뀌었어요. ${list.slice(0, 3).join(" / ")}${list.length > 3 ? ` 외 ${list.length - 3}개` : ""}` : `${day} 콘티가 처음 내용으로 돌아왔어요.`);
      }
      p.told = text;
    }
  } finally { props.setProperty("plans", JSON.stringify(keep)); }
}

const mark = (text) => Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, text, Utilities.Charset.UTF_8)).slice(0, 10);

// 처음 콘티와 지금 콘티의 다른 점. 비어 있던 키나 송폼을 채운 것은 바뀐 것으로 보지 않습니다
function planChanges(first, now) {
  const name = (list) => { const n = {}; return new Map(list.map((x) => { const t = same(x[0]); n[t] = (n[t] || 0) + 1; return [t + " " + n[t], x]; })); };
  const a = name(first), b = name(now), out = [];
  for (const [id, [title, key, form]] of b) {
    const old = a.get(id);
    if (!old) { out.push(title + ": 새 곡"); continue; }
    const what = [old[1] && key && old[1] !== key && `키 ${old[1]} → ${key}`, old[2] && form && old[2] !== form && "송폼"].filter(Boolean);
    if (what.length) out.push(`${title}: ${what.join(", ")}`);
  }
  for (const [id, x] of a) if (!b.has(id)) out.push(x[0] + ": 빠진 곡");
  if ([...a.keys()].filter((id) => b.has(id)).join("|") !== [...b.keys()].filter((id) => a.has(id)).join("|")) out.push("순서: 바뀜");
  return out;
}

// '공지' 탭에 새로 적은 글을 알립니다. 적는 중에 보내지 않도록 다음 차례(10분 뒤)에도 그대로일 때 보냅니다. 글을 고치면 고친 글로 다시 보냅니다
function sendNotices() {
  if (!SpreadsheetApp.getActive().getSheetByName("공지")) return;
  const props = PropertiesService.getScriptProperties(), saved = JSON.parse(props.getProperty("notices") || "null"), { today, hour } = thisWeek(), tab = readTab("공지"), text = tab.at("내용"), until = tab.at("언제까지");
  if (text < 0) return;
  const list = tab.rows.filter((r) => { const k = until < 0 ? "" : dateKey(r[until]); return norm(r[text]) && (!k || isoDate(k) >= today); }).map((r) => norm(r[text])), id = list.map(mark);
  if (!saved || !canPush()) { props.setProperty("notices", JSON.stringify({ told: id, seen: id })); return; } // 이미 있던 공지는 알리지 않습니다
  const told = saved.told.filter((x) => id.includes(x));
  try {
    if (hour >= 8 && hour < 22) list.forEach((t, i) => {
      if (told.includes(id[i]) || !saved.seen.includes(id[i])) return;
      push("공지: " + (t.length > 150 ? t.slice(0, 150) + "…" : t));
      told.push(id[i]);
    });
  } finally { props.setProperty("notices", JSON.stringify({ told, seen: id })); }
}

const canPush = () => !!(PUSH_APP && PropertiesService.getScriptProperties().getProperty("pushKey"));

// 알림을 켠 모든 기기로 보냅니다. 받을 기기가 하나도 없으면 false
function push(text) {
  const answer = UrlFetchApp.fetch("https://api.onesignal.com/notifications", {
    method: "post", contentType: "application/json", muteHttpExceptions: true,
    headers: { Authorization: "Key " + PropertiesService.getScriptProperties().getProperty("pushKey") },
    payload: JSON.stringify({ app_id: PUSH_APP, target_channel: "push", filters: [{ field: "session_count", relation: ">", value: "0" }], headings: { en: "동신 청년부 찬양팀" }, contents: { en: text }, web_url: PAGE_URL }),
  });
  const code = answer.getResponseCode(), body = answer.getContentText();
  if (code >= 300) throw new Error(`알림을 보내지 못했습니다 (${code}): ${body.slice(0, 300)}`);
  return !!JSON.parse(body).id;
}

function setPushKey() {
  const ui = SpreadsheetApp.getUi(), props = PropertiesService.getScriptProperties();
  const answer = ui.prompt("알림 열쇠", "OneSignal에서 만든 App API key(os_v2_app_ 로 시작)를 붙여넣어 주세요. 다른 사람에게 보내거나 시트에 적지 마세요.", ui.ButtonSet.OK_CANCEL), key = answer.getResponseText().trim();
  if (answer.getSelectedButton() !== ui.Button.OK) return;
  if (!/^os_v2_app_\w+$/.test(key)) { ui.alert("os_v2_app_ 로 시작하는 글자 전체를 다시 붙여넣어 주세요."); return; }
  if (!props.getProperty("pushKey")) props.setProperty("news", weekNews().join(",")); // 이미 올라와 있던 것은 알리지 않습니다
  props.setProperty("pushKey", key);
  ui.alert("알림 열쇠를 저장했습니다.");
}

function testPush() {
  const ui = SpreadsheetApp.getUi();
  if (!PUSH_APP || !PropertiesService.getScriptProperties().getProperty("pushKey")) { ui.alert("'알림 열쇠 넣기'를 먼저 해 주세요."); return; }
  if (ui.alert("알림을 켠 모든 팀원에게 시험 알림을 보냅니다. 보낼까요?", ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;
  try { ui.alert(push("시험 알림입니다. 잘 보이면 성공이에요!") ? "보냈습니다. 1분쯤 안에 도착합니다." : "아직 알림을 켠 기기가 없습니다. 앱에서 '알림 받기'를 먼저 켜 주세요."); }
  catch (e) { ui.alert(e.message); }
}

/* ---------- 앱에서 부르는 곳 (웹 앱) ---------- */

function setPassword() { askPassword("password", "BPM 수정 비밀번호", "페이지에서 BPM을 고칠 때 쓸 팀 비밀번호를"); }
function setLeader() { askPassword("leader", "인도자 비밀번호", "인도자가 악보 필기를 팀에 공유할 때 쓸 비밀번호를"); }
function askPassword(prop, title, what) {
  const ui = SpreadsheetApp.getUi(), props = PropertiesService.getScriptProperties(), answer = ui.prompt(title, what + " 6자 이상으로 정해 주세요. 다른 곳에서 쓰는 비밀번호는 쓰지 마세요.", ui.ButtonSet.OK_CANCEL);
  const word = answer.getResponseText().trim();
  if (answer.getSelectedButton() !== ui.Button.OK) return;
  if (word.length < 6) { ui.alert("6자 이상으로 다시 정해 주세요."); return; }
  if (word === props.getProperty(prop === "leader" ? "password" : "leader")) { ui.alert("BPM 수정 비밀번호와 인도자 비밀번호는 서로 다르게 정해 주세요."); return; }
  props.setProperty(prop, word);
  ui.alert("비밀번호를 정했습니다.");
}

// 틀리면 까닭을 돌려주고, 맞으면 아무것도 돌려주지 않습니다. 20번 틀리면 10분 동안 막습니다
function wrongPassword(prop, password) {
  const word = PropertiesService.getScriptProperties().getProperty(prop), cache = CacheService.getScriptCache(), key = prop === "leader" ? "wrongLeader" : "wrong", wrong = +(cache.get(key) || 0);
  if (!word) return { error: "시트 메뉴 '찬양팀'에서 비밀번호를 먼저 정해 주세요." };
  if (wrong >= 20) return { error: "비밀번호가 여러 번 틀렸습니다. 10분 뒤 다시 해 주세요." };
  if (String(password || "").trim() !== word) { cache.put(key, String(wrong + 1), 600); return { error: "비밀번호가 맞지 않습니다.", password: true }; }
}

function doPost(e) {
  let answer;
  try { const sent = JSON.parse(e.postData.contents); answer = sent.ink ? saveInk(sent) : saveBpm(sent); }
  catch (error) { console.error(error); answer = { error: "저장하지 못했습니다. 잠시 뒤 다시 눌러 주세요." }; }
  return ContentService.createTextOutput(JSON.stringify(answer)).setMimeType(ContentService.MimeType.JSON);
}

// 앱에서 악보를 열 때 PDF를 보내 줍니다. 누구나 부를 수 있는 주소이므로 시트의 '악보 PDF' 칸에 적힌 파일만 보내고, 드라이브의 다른 파일은 보내지 않습니다
function doGet(e) {
  let answer;
  try { const sent = (e && e.parameter) || {}; answer = sent.ink ? getInk(sent) : getScore(sent); }
  catch (error) { console.error(error); answer = { error: "악보를 가져오지 못했습니다. 잠시 뒤 다시 열어 주세요." }; }
  return ContentService.createTextOutput(JSON.stringify(answer)).setMimeType(ContentService.MimeType.JSON);
}

// have: 기기에 저장해 둔 악보가 고쳐진 때. 그대로면 파일을 다시 보내지 않습니다
function getScore({ score, have }) {
  const id = String(score || "");
  if (!isScore(id)) return { error: "시트에 연결된 악보가 아닙니다." };
  const file = DriveApp.getFileById(id), at = String(file.getLastUpdated().getTime());
  if (file.isTrashed() || file.getMimeType() !== "application/pdf") return { error: "악보 파일이 없거나 PDF가 아닙니다." };
  if (have === at) return { ok: true, at, same: true };
  if (file.getSize() > 30e6) return { error: "악보 파일이 30MB를 넘어 앱에서 열 수 없습니다." };
  return { ok: true, at, data: Utilities.base64Encode(file.getBlob().getBytes()) };
}

const isScore = (id) => /^[\w-]{10,}$/.test(id) && scoreIds().has(id);
function scoreIds() {
  const ids = new Set();
  for (const name of ["주간 정보", "곡 라이브러리", "수련회 예배", "수련회 콘티"]) {
    if (!SpreadsheetApp.getActive().getSheetByName(name)) continue;
    const { rows, at } = readTab(name), i = at("악보 PDF");
    if (i >= 0) for (const r of rows) { const m = String(r[i]).match(/\/file\/d\/([\w-]+)/) || String(r[i]).match(/[?&]id=([\w-]+)/); if (m) ids.add(m[1]); }
  }
  return ids;
}

/* ---------- 인도자 필기 공유 ---------- */

// 인도자가 공유한 필기를 악보마다 파일 하나로 '인도자 필기' 폴더에 둡니다. 멤버의 필기는 여기로 오지 않습니다.
// 스크립트 속성 'ink 악보ID'에 { file: 파일 ID, at: 공유한 때 }를 적어 둡니다
const inkFolder = () => innerFolder("inkFolder", "인도자 필기");
const inkInfo = (id) => JSON.parse(PropertiesService.getScriptProperties().getProperty("ink " + id) || "null") || { at: "" };

function getInk({ ink, have }) {
  const id = String(ink || "");
  if (!isScore(id)) return { error: "시트에 연결된 악보가 아닙니다." };
  const { file, at } = inkInfo(id);
  if (have === at) return { ok: true, at, same: true };
  return { ok: true, at, ink: at ? JSON.parse(DriveApp.getFileById(file).getBlob().getDataAsString("UTF-8")) : [] };
}

// base: 이 기기가 마지막으로 공유한 때. 그 뒤에 다른 기기에서 공유한 필기가 있으면 덮어쓰지 않고 먼저 묻습니다
function saveInk({ ink, pages, base, password }) {
  const no = wrongPassword("leader", password), id = String(ink || "");
  if (no) return no;
  if (!isScore(id)) return { error: "시트에 연결된 악보가 아닙니다." };
  const clean = cleanInk(pages);
  if (!clean) return { error: "필기가 너무 많거나 읽을 수 없어 공유하지 못했습니다." };
  const lock = LockService.getDocumentLock();
  lock.waitLock(10000);
  try {
    const old = inkInfo(id), at = String(Date.now()), text = JSON.stringify(clean);
    if (old.at && old.at !== String(base || "")) return { conflict: true, at: old.at };
    let file = null;
    try { file = old.file && DriveApp.getFileById(old.file); if (file && file.isTrashed()) file = null; } catch (e) {} // 파일을 지웠으면 새로 만듭니다
    if (file) file.setContent(text);
    else file = inkFolder().createFile(DriveApp.getFileById(id).getName().replace(/\.pdf$/i, "") + " 필기.json", text, "application/json");
    PropertiesService.getScriptProperties().setProperty("ink " + id, JSON.stringify({ file: file.getId(), at }));
    return { ok: true, at };
  } finally { lock.releaseLock(); }
}

// 정해진 모양의 획만 남깁니다
function cleanInk(pages) {
  if (!Array.isArray(pages) || pages.length > 300 || JSON.stringify(pages).length > 5e6) return null;
  const num = (n) => typeof n === "number" && isFinite(n);
  return pages.map((p) => (Array.isArray(p) ? p : []).filter((s) => s && (s.t === "pen" || s.t === "hl") && /^#[0-9a-f]{6}$/i.test(s.c) && num(s.w) && s.w > 0 && s.w < 100 && Array.isArray(s.p) && s.p.length && s.p.length % 3 === 0 && s.p.every(num)).map(({ t, c, w, p: at }) => ({ t, c, w, p: at, done: true })));
}

/* ---------- BPM 고치기 ---------- */

// 이미 있는 곡의 BPM 칸만 고칠 수 있습니다
function saveBpm({ title, bpm, password }) {
  const no = wrongPassword("password", password);
  if (no) return no;
  if (!/^\d{2,3}$/.test(bpm) || +bpm < 40 || +bpm > 220) return { error: "BPM은 40부터 220까지 넣을 수 있습니다." };
  const lib = readTab("곡 라이브러리"), i = lib.rows.findIndex((r) => same(r[lib.at("곡명")]) === same(title));
  if (!same(title) || i < 0) return { error: "곡 라이브러리에 없는 곡입니다." };
  // 바꾸기 전 값을 적어 두어, 문서에 남아 있는 예전 BPM이 다시 덮어쓰지 않게 합니다
  const props = PropertiesService.getScriptProperties(), replaced = JSON.parse(props.getProperty("replacedBpm") || "{}"), old = norm(lib.rows[i][lib.at("BPM")]), name = same(title);
  const list = [...new Set([...(replaced[name] || []), old])].filter((x) => x && x !== String(bpm)).slice(-5);
  delete replaced[name];
  props.setProperty("replacedBpm", JSON.stringify(Object.fromEntries([...Object.entries(replaced), ...(list.length ? [[name, list]] : [])].slice(-80))));
  lib.sheet.getRange(i + 2, lib.at("BPM") + 1).setValue(String(bpm));
  return { ok: true };
}
