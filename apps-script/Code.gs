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
};
const PAGE_URL = "https://tjeong211.github.io/dongshin-setlist/"; // 알림을 누르면 열리는 주소
const PUSH_APP = "6c91d7a3-5117-44af-97ce-f4f517a5d685"; // OneSignal App ID. config.js의 pushAppId와 같은 글자. 비워 두면 알림을 보내지 않습니다
const NOT_MEMBER = ["날짜", "악보 PDF", "찬양 플리"]; // '주간 정보'에서 멤버가 아닌 칸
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
  SpreadsheetApp.getUi().createMenu("찬양팀").addItem("문서와 악보 지금 가져오기", "syncNow").addItem("BPM 수정 비밀번호 정하기", "setPassword")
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
  for (const step of [tidyFolders, linkScores, importDocs, ...(otherChannel() ? [] : [updatePlaylist]), sendNews, splitScores]) { // 하나에 문제가 있어도 나머지는 합니다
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
  const props = PropertiesService.getScriptProperties(), pdfs = newestByDate("application/pdf"), set = readTab("셋리스트"), weeks = {}, problems = [], start = Date.now();
  let day = "";
  for (const r of set.rows) {
    day = r[set.at("날짜")] === "" ? day : dateKey(r[set.at("날짜")]);
    const title = norm(r[set.at("곡")]);
    if (day && title && !(weeks[day] = weeks[day] || []).some((x) => x.title === title)) weeks[day].push({ title, key: norm(r[set.at("이번 주 키")]) });
  }
  for (const k of Object.keys(pdfs).filter((x) => weeks[x]).sort((a, b) => isoDate(b).localeCompare(isoDate(a)))) {
    if (Date.now() - start > 90000) break;
    const stamp = ["v2", pdfs[k].getId(), pdfs[k].getLastUpdated().getTime(), ...weeks[k].map((x) => x.title)].join(" ");
    const [old, tries] = (props.getProperty("split" + k) || "").split("\n"), turn = old === stamp ? tries : "0";
    if (turn === "ok" || +turn >= 3) continue;
    props.setProperty("split" + k, `${stamp}\n${+turn + 1}`);
    try {
      const missing = splitScore(k, pdfs[k], weeks[k]);
      props.setProperty("split" + k, stamp + "\nok");
      if (missing.length) problems.push(`${k} 악보에서 제목을 찾지 못한 곡: ${missing.join(", ")}`);
    } catch (e) { problems.push(`${k} 곡별 악보: ${e.message}`); }
  }
  if (problems.length) throw new Error(problems.join("\n"));
}

function splitScore(k, file, songs) {
  const lib = pdfLib(), pdf = now(lib.PDFDocument.load(new Uint8Array(file.getBlob().getBytes()), { updateMetadata: false })), count = pdf.getPageCount();
  if (count > 40) throw new Error(`${k} 악보가 40쪽을 넘어 곡별로 나누지 못했습니다.`);
  const take = (pages, name) => {
    const part = now(lib.PDFDocument.create());
    now(part.copyPages(pdf, pages)).forEach((p) => part.addPage(p));
    return Utilities.newBlob(Array.from(new Int8Array(now(part.save()).buffer)), "application/pdf", name);
  };
  const texts = Array.from({ length: count }, (_, i) => readPage(take([i], `임시 ${k} ${i + 1}`)));
  const found = matchPages(texts, songs.map((x) => x.title)), folder = songFolder();
  for (const { title, key } of songs) {
    if (!found[title]) continue;
    const name = `${title.replace(/[\\/]/g, " ")}${key ? ` (${key})` : ""} ${k}.pdf`, before = folder.getFilesByName(name), made = folder.createFile(take(found[title], name));
    while (before.hasNext()) { const f = before.next(); if (f.getId() !== made.getId()) f.setTrashed(true); } // 같은 주 악보를 다시 올렸을 때 예전 것
    linkSong(title, k, made);
  }
  return songs.map((x) => x.title).filter((t) => !found[t]);
}

// 쪽마다 어느 곡인지 정합니다. 제목이 없는 쪽은 앞 곡의 다음 쪽입니다.
// 글자를 거의 읽지 못한 쪽은, 예배 순서에서 바로 다음 곡이 어디에도 없으면 그 곡으로 봅니다. 결과: { 곡명: [쪽 번호(0부터)] }
function matchPages(texts, titles) {
  const flat = (v) => norm(v).toLowerCase().replace(/[^\p{L}\p{N}]/gu, "");
  const longest = (list) => list.filter((a) => !list.some((b) => b !== a && flat(b).includes(flat(a)))); // '은혜'와 '주의 은혜'가 함께 맞으면 긴 제목
  // 제목 줄: 줄 전체가 제목이거나, 제목 바로 뒤에 (키)가 있음
  const head = texts.map((text) => longest(titles.filter((t) => String(text).split(/[\n\r\v]/).some((l) => {
    const cut = l.search(/\(\s*[A-Ga-g][#♯b♭]?m?\s*([-~→]|\)|,)/);
    return flat(l) === flat(t) || (cut > 0 && flat(l.slice(0, cut)).endsWith(flat(t)));
  }))));
  const sure = new Set(head.flat()), found = {}, seen = (t) => sure.has(t) || texts.some((x) => flat(x).includes(flat(t)));
  let now = [];
  texts.forEach((text, i) => {
    const loose = head[i].length ? [] : longest(titles.filter((t) => !sure.has(t) && flat(text).includes(flat(t))));
    const next = titles[titles.indexOf(now[now.length - 1]) + 1], blind = flat(text).length < 15 && next && !seen(next);
    now = head[i].length ? head[i] : loose.length ? loose : blind ? [next] : now.slice(-1);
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
  new Function("exports", "module", "setTimeout", "Promise", blob.getDataAsString("UTF-8"))(lib, { exports: lib }, (f) => f(), Now);
  return lib;
}

// Apps Script에는 기다리는 기능이 없어서, 약속(Promise)을 그 자리에서 바로 끝내는 것으로 바꿔 씁니다
class Now {
  constructor(run) {
    this.waiting = [];
    const end = (state, v) => {
      if (this.state) return;
      if (state === 1 && v && typeof v.then === "function") { v.then((x) => end(1, x), (e) => end(2, e)); return; }
      this.state = state; this.value = v;
      this.waiting.splice(0).forEach((f) => f());
    };
    try { run((v) => end(1, v), (e) => end(2, e)); } catch (e) { end(2, e); }
  }
  then(good, bad) {
    return new Now((ok, no) => {
      const go = () => {
        const f = this.state === 1 ? good : bad;
        try { if (f) ok(f(this.value)); else (this.state === 1 ? ok : no)(this.value); } catch (e) { no(e); }
      };
      this.state ? go() : this.waiting.push(go);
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
    if (!NOT_MEMBER.includes(part)) week.sheet.getRange(row, c + 1).setValue(names);
  }
}

/* ---------- 유튜브 재생목록 ---------- */

// 유튜브 재생목록 하나를 매주 다시 씁니다(일부 공개: 링크가 있는 사람만). 주소는 늘 같고,
// 다가오는 예배에 맞춰 제목("12월 27일 주일 찬양 플리")과 영상을 바꿉니다. 예배 다음 날 다음 주 것으로 넘어갑니다.
// Apps Script의 '서비스'에 YouTube Data API v3를 추가해야 작동하고, 없으면 건너뜁니다.
function updatePlaylist() {
  if (typeof YouTube === "undefined") return;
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
  let [list, shown, done] = (props.getProperty("list") || (first ? props.getProperty(first).split(" ")[0] : "")).split(" ");
  if (shown === k && done === ids.join(",")) return;
  const old = list && playlistItems(list);
  let kept = 0; // 앞에서부터 이미 맞게 들어 있는 영상은 그대로 두고, 나머지만 지우고 다시 넣습니다
  if (old) {
    if (shown !== k) {
      YouTube.Playlists.update({ id: list, snippet: { title: playlistName(k) } }, "snippet");
      props.setProperty("list", `${list} ${k} `);
    }
    while (kept < old.length && old[kept].contentDetails.videoId === ids[kept]) kept++;
    for (const x of old.slice(kept)) { YouTube.PlaylistItems.remove(x.id); Utilities.sleep(1000); }
  } else {
    list = YouTube.Playlists.insert({ snippet: { title: playlistName(k) }, status: { privacyStatus: "unlisted" } }, "snippet,status").id;
    props.setProperty("list", `${list} ${k} `); // 중간에 멈춰도 같은 것을 또 만들지 않도록 바로 적어 둡니다
  }
  linkPlaylist(k, list);
  let added = kept;
  for (const videoId of ids.slice(kept)) {
    try { addVideo(list, videoId); added++; }
    catch (e) {
      if (!/not ?found|notFound|forbidden/i.test(e.message)) throw e;
      console.warn(`${k}: 재생목록에 넣을 수 없는 영상 ${videoId}`); // 지워졌거나 비공개인 영상만 빼고 계속합니다
    }
  }
  if (!added) throw new Error(`${k} 재생목록: 넣을 수 있는 영상이 없습니다.`);
  props.setProperty("list", `${list} ${k} ${ids.join(",")}`);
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
      const lists = Object.keys(props.getProperties()).filter((p) => /^list(\d{6})?$/.test(p));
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

// 오늘부터 이번 주 일요일까지의 날짜에 올라와 있는 것. 예: ["122726 콘티", "122726 악보", "122726 멤버", "122626 연습"]
function weekNews() {
  const today = Utilities.formatDate(new Date(), TIME_ZONE, "yyyy-MM-dd"), end = new Date(today + "T12:00:00Z"), news = new Set();
  end.setUTCDate(end.getUTCDate() + ((7 - end.getUTCDay()) % 7));
  const sunday = end.toISOString().slice(0, 10), add = (k, what) => { if (k && isoDate(k) >= today && isoDate(k) <= sunday) news.add(k + " " + what); };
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

// 알림을 켠 모든 기기로 보냅니다. 받을 기기가 하나도 없으면 false
function push(text) {
  const answer = UrlFetchApp.fetch("https://api.onesignal.com/notifications", {
    method: "post", contentType: "application/json", muteHttpExceptions: true,
    headers: { Authorization: "Key " + PropertiesService.getScriptProperties().getProperty("pushKey") },
    payload: JSON.stringify({ app_id: PUSH_APP, target_channel: "push", filters: [{ field: "session_count", relation: ">", value: "0" }], headings: { en: "동신 찬양팀" }, contents: { en: text }, web_url: PAGE_URL }),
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

/* ---------- 페이지에서 BPM 고치기 (웹 앱) ---------- */

function setPassword() {
  const ui = SpreadsheetApp.getUi(), answer = ui.prompt("BPM 수정 비밀번호", "페이지에서 BPM을 고칠 때 쓸 팀 비밀번호를 6자 이상으로 정해 주세요. 다른 곳에서 쓰는 비밀번호는 쓰지 마세요.", ui.ButtonSet.OK_CANCEL);
  const word = answer.getResponseText().trim();
  if (answer.getSelectedButton() !== ui.Button.OK) return;
  if (word.length < 6) { ui.alert("6자 이상으로 다시 정해 주세요."); return; }
  PropertiesService.getScriptProperties().setProperty("password", word);
  ui.alert("비밀번호를 정했습니다.");
}

function doPost(e) {
  let answer;
  try { answer = saveBpm(JSON.parse(e.postData.contents)); }
  catch (error) { console.error(error); answer = { error: "저장하지 못했습니다. 잠시 뒤 다시 눌러 주세요." }; }
  return ContentService.createTextOutput(JSON.stringify(answer)).setMimeType(ContentService.MimeType.JSON);
}

// 이미 있는 곡의 BPM 칸만 고칠 수 있습니다
function saveBpm({ title, bpm, password }) {
  const word = PropertiesService.getScriptProperties().getProperty("password"), cache = CacheService.getScriptCache(), wrong = +(cache.get("wrong") || 0);
  if (!word) return { error: "시트 메뉴 '찬양팀'에서 비밀번호를 먼저 정해 주세요." };
  if (wrong >= 20) return { error: "비밀번호가 여러 번 틀렸습니다. 10분 뒤 다시 해 주세요." };
  if (String(password || "").trim() !== word) { cache.put("wrong", String(wrong + 1), 600); return { error: "비밀번호가 맞지 않습니다.", password: true }; }
  if (!/^\d{2,3}$/.test(bpm) || +bpm < 40 || +bpm > 220) return { error: "BPM은 40부터 220까지 넣을 수 있습니다." };
  const lib = readTab("곡 라이브러리"), i = lib.rows.findIndex((r) => same(r[lib.at("곡명")]) === same(title));
  if (!same(title) || i < 0) return { error: "곡 라이브러리에 없는 곡입니다." };
  lib.sheet.getRange(i + 2, lib.at("BPM") + 1).setValue(String(bpm));
  return { ok: true };
}
