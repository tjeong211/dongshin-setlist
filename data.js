// 시트를 읽어 화면에서 쓰기 좋은 모양으로 바꿉니다. 화면을 그리는 코드는 app.js에 있습니다.
(() => {
  const TZ = "America/Los_Angeles";
  const DAYS = ["일", "월", "화", "수", "목", "금", "토"];
  const NEED = {
    setlist: ["날짜", "인도자", "순서", "곡", "이번 주 키", "이번 주 송폼", "메모"],
    library: ["곡명", "아티스트", "기본 키", "BPM", "박자", "송폼", "유튜브 링크"],
  };
  const TAB = { setlist: "셋리스트", library: "곡 라이브러리", weekly: "주간 정보", practice: "연습 일정", notice: "공지", retreatSongs: "수련회 콘티", retreatInfo: "수련회 예배", retreatPractice: "수련회 연습" };
  const norm = (s) => String(s ?? "").normalize("NFC").replace(/\s+/g, " ").trim();

  // 날짜는 모두 "2026-12-27" 모양의 글자로 다룹니다.
  const today = (now = new Date()) => new Intl.DateTimeFormat("en-CA", { timeZone: TZ, year: "numeric", month: "2-digit", day: "2-digit" }).format(now);
  const utc = (d) => new Date(d + "T00:00:00Z");
  const weekday = (d) => DAYS[utc(d).getUTCDay()];
  const daysBetween = (a, b) => Math.round((utc(b) - utc(a)) / 864e5);
  const addDays = (d, n) => new Date(utc(d).getTime() + n * 864e5).toISOString().slice(0, 10);

  function toDate(v) {
    const s = norm(v);
    let m, y, mo, d;
    if ((m = s.match(/^Date\((\d+),(\d+),(\d+)/))) [y, mo, d] = [+m[1], +m[2] + 1, +m[3]];
    else if ((m = s.match(/^(\d{4})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})/))) [y, mo, d] = [+m[1], +m[2], +m[3]];
    else if ((m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/))) [mo, d, y] = [+m[1], +m[2], +m[3]];
    else return "";
    const t = new Date(Date.UTC(y, mo - 1, d));
    return t.getUTCMonth() === mo - 1 && t.getUTCDate() === d ? t.toISOString().slice(0, 10) : "";
  }

  // 악보 PDF 칸: Drive 공유 링크에서 파일 ID를 뽑아 보기와 다운로드 링크를 만듭니다.
  function parsePdf(cell) {
    const text = norm(cell);
    if (!text) return { pdf: null, pdfProblem: false };
    try {
      const u = new URL(text.match(/https:\/\/\S+/)[0]);
      const id = u.pathname.match(/\/file\/d\/([\w-]+)/)?.[1] || u.searchParams.get("id");
      if (u.hostname !== "drive.google.com" || !/^[\w-]+$/.test(id || "")) throw 0;
      const rk = u.searchParams.get("resourcekey"), key = rk ? "resourcekey=" + encodeURIComponent(rk) : "", file = "https://drive.google.com/file/d/" + id;
      return { pdfProblem: false, pdf: { id, view: file + "/view" + (key && "?" + key), download: `https://drive.google.com/uc?export=download&id=${id}${key && "&" + key}` } };
    } catch { return { pdf: null, pdfProblem: true }; } // 글자는 있는데 Drive 파일 링크가 아님
  }

  // 송폼: 여러 줄이면 한 줄에 한 부분("V1 x 2 (AG, P)"), 한 줄이면 " - "로 나눕니다.
  function parseForm(cell) {
    const lines = String(cell ?? "").split(/\r?\n/).map(norm).filter(Boolean);
    const parts = lines.length > 1 ? lines : (lines[0] || "").split(/\s+[-–]\s+|\s*[>→]\s*/).filter(Boolean);
    return parts.map((text) => {
      const m = text.match(/^([^:[(]+?)\s*(x\s*\d+)?\s*:?\s*([[(].*)?$/i);
      return m ? { text, name: m[1], times: m[2] || "", note: m[3] || "" } : { text, name: text, times: "", note: "" };
    });
  }

  // 바뀐 곡 칸: 스크립트가 한 줄에 하나씩 "곡명: 키 B → C"로 적습니다
  const changes = (cell) => String(cell ?? "").split(/\r?\n/).map(norm).filter((x) => x.includes(": ")).map((x) => { const i = x.lastIndexOf(": "); return { title: x.slice(0, i), what: x.slice(i + 2) }; });

  function youtube(v) {
    try {
      const u = new URL(norm(v));
      return u.protocol === "https:" && /^((www|m|music)\.)?youtube\.com$|^youtu\.be$/.test(u.hostname) ? u.href : "";
    } catch { return ""; }
  }

  function toObjects(rows, kind) {
    const head = (rows[0] || []).map(norm);
    const missing = NEED[kind].filter((n) => !head.includes(n));
    if (missing.length) throw new Error(`'${TAB[kind]}' 탭에서 ${missing.map((m) => `'${m}'`).join(", ")} 칸을 찾지 못했습니다.`);
    return rows.slice(1).map((r) => Object.fromEntries([...NEED[kind], "악보 PDF"].map((n) => [n, r[head.indexOf(n)] ?? ""])));
  }

  function build(raw) {
    const songs = [], byName = new Map();
    for (const r of toObjects(raw.library, "library")) {
      const title = norm(r["곡명"]);
      if (!title || byName.has(title)) continue;
      const song = { title, artist: norm(r["아티스트"]), key: norm(r["기본 키"]), bpm: norm(r["BPM"]), meter: norm(r["박자"]),
        form: parseForm(r["송폼"]), youtube: youtube(r["유튜브 링크"]), pdf: parsePdf(r["악보 PDF"]).pdf, last: "" };
      songs.push(song); byName.set(title, song);
    }
    const sets = new Map();
    let prev = "";
    toObjects(raw.setlist, "setlist").forEach((r, row) => {
      const title = norm(r["곡"]), memo = norm(r["메모"]), typed = norm(r["날짜"]);
      const date = typed ? toDate(r["날짜"]) : title || memo ? prev : "";
      if (typed) prev = date;
      if (!date) return;
      if (!sets.has(date)) sets.set(date, { date, leader: "", items: [] });
      const set = sets.get(date);
      set.leader ||= norm(r["인도자"]);
      const order = parseFloat(r["순서"]) || Infinity;
      // 곡 없이 메모만 있으면 사도신경 같은 예배 순서로 봅니다.
      if (!title) { if (memo) set.items.push({ part: memo, order, row }); return; }
      const lib = byName.get(title) || { title, artist: "", key: "", bpm: "", meter: "", form: [], youtube: "" };
      set.items.push({ ...lib, key: norm(r["이번 주 키"]) || lib.key, ...(norm(r["이번 주 송폼"]) && { form: parseForm(r["이번 주 송폼"]) }), memo, order, row });
    });
    const list = [...sets.values()].sort((a, b) => a.date.localeCompare(b.date));
    for (const s of list) s.items.sort((a, b) => (a.order === b.order ? a.row - b.row : a.order - b.order));
    // 주간 정보 탭: 날짜 한 줄에 악보 PDF와 파트별 이름. 파트 칸은 시트에서 자유롭게 늘릴 수 있습니다.
    const [head = [], ...rows] = raw.weekly || [], names = head.map(norm), at = names.indexOf("날짜"), pdf = names.indexOf("악보 PDF"), mix = names.indexOf("찬양 플리"), mon = names.indexOf("모니터 영상"), chg = names.indexOf("바뀐 곡");
    if (at >= 0) for (const r of rows) {
      const set = sets.get(toDate(r[at]));
      if (!set) continue;
      set.members = names.map((h, i) => [h, [at, pdf, mix, mon, chg].includes(i) ? "" : norm(r[i])]).filter(([h, n]) => h && n);
      Object.assign(set, parsePdf(r[pdf]), { playlist: youtube(r[mix]), video: youtube(r[mon]), changes: changes(r[chg]) });
    }
    return { songs: songs.sort((a, b) => a.title.localeCompare(b.title, "ko")), sets: list, practices: practices(raw.practice), notices: notices(raw.notice), retreats: retreats(raw, byName) };
  }

  // 수련회 탭 세 개: 예배마다 한 줄, 곡마다 한 줄, 연습마다 한 줄. 탭이 없으면 구글이 첫 번째 탭을 대신 보내므로 제목 줄을 확인합니다
  function retreats(raw, byName) {
    const read = (rows = []) => { const h = (rows[0] || []).map(norm); return h.includes("수련회") && h.includes("날짜") ? rows.slice(1).map((r) => Object.fromEntries(h.map((n, i) => [n, r[i] ?? ""]))) : []; };
    const all = new Map(), services = new Map(), NOT = ["날짜", "수련회", "예배", "시간", "인도자", "악보 PDF", "찬양 플리", ""];
    const id = (r) => [norm(r["수련회"]), toDate(r["날짜"]), norm(r["예배"])].join("|");
    for (const r of read(raw.retreatInfo)) {
      const name = norm(r["수련회"]), date = toDate(r["날짜"]);
      if (!name || !date) continue;
      if (!all.has(name)) all.set(name, { name, services: [], practices: [], playlist: "" });
      const t = all.get(name), s = { retreat: true, date, name: norm(r["예배"]), time: norm(r["시간"]), leader: norm(r["인도자"]), items: [], playlist: "", ...parsePdf(r["악보 PDF"]),
        members: Object.entries(r).map(([h, v]) => [h, norm(v)]).filter(([h, v]) => v && !NOT.includes(h)) };
      t.playlist ||= youtube(r["찬양 플리"]);
      t.services.push(s); services.set(id(r), s);
    }
    read(raw.retreatSongs).forEach((r, row) => {
      const s = services.get(id(r)), title = norm(r["곡"]), memo = norm(r["메모"]), order = parseFloat(r["순서"]) || Infinity;
      if (!s || (!title && !memo)) return;
      if (!title) { s.items.push({ part: memo, order, row }); return; }
      const lib = byName.get(title) || { title, artist: "", key: "", bpm: "", meter: "", form: [], youtube: "" }, key = norm(r["키"]) || lib.key;
      const links = String(r["유튜브"] || "").split(/\s+/).map(youtube).filter(Boolean);
      s.items.push({ ...lib, key, form: parseForm(r["송폼"]), memo, order, row, youtube: links[0] || lib.youtube, more: links.slice(1), pdf: parsePdf(r["악보 PDF"]).pdf || (key === lib.key ? lib.pdf : null) });
    });
    for (const r of read(raw.retreatPractice)) {
      const name = norm(r["수련회"]);
      if (!name || !toDate(r["날짜"])) continue;
      if (!all.has(name)) all.set(name, { name, services: [], practices: [], playlist: "" }); // 콘티보다 연습 일정이 먼저 나온 수련회
      all.get(name).practices.push({ date: toDate(r["날짜"]), time: norm(r["시간"]), what: String(r["내용"] || "").split(/\r?\n/).map(norm).filter(Boolean) });
    }
    for (const t of all.values()) {
      for (const s of t.services) s.items.sort((a, b) => (a.order === b.order ? a.row - b.row : a.order - b.order));
      t.practices.sort((a, b) => a.date.localeCompare(b.date));
      const days = (t.services.length ? t.services : t.practices.slice(-1)).map((s) => s.date).sort(); // 콘티가 없으면 마지막 연습 날
      t.start = days[0]; t.end = days[days.length - 1];
    }
    // 나중에 올라온 콘티의 수련회 이름이 조금 다르면(동계, 겨울) 마지막 연습 뒤 2주 안에 시작하는 수련회의 연습으로 봅니다
    for (const t of all.values()) {
      const real = !t.services.length && [...all.values()].find((x) => x.services.length && x.start >= t.end && daysBetween(t.end, x.start) <= 14);
      if (!real) continue;
      if (!real.practices.length) real.practices = t.practices;
      all.delete(t.name);
    }
    return [...all.values()].sort((a, b) => a.start.localeCompare(b.start));
  }

  // 예배가 끝나는 시각(분). 시간이 적혀 있으면 시작 두 시간 뒤, 없으면 이름으로 어림합니다
  function endOf(s) {
    const m = s.time.match(/(오전|오후)\s*(\d{1,2}):(\d{2})/);
    if (m) return ((+m[2] % 12) + (m[1] === "오후" ? 12 : 0)) * 60 + +m[3] + 120;
    return /새벽/.test(s.name) ? 480 : /아침|오전/.test(s.name) ? 720 : /오후|점심/.test(s.name) ? 1020 : 1440;
  }

  // 연습 일정 탭: 날짜, 시간, 장소. 이 탭이 없으면 구글이 첫 번째 탭을 대신 보내므로 제목 줄을 확인합니다.
  function practices([head = [], ...rows] = []) {
    const [d, t, p] = ["날짜", "시간", "장소"].map((h) => head.map(norm).indexOf(h));
    if (d < 0 || t < 0 || p < 0) return [];
    return rows.map((r) => ({ date: toDate(r[d]), time: norm(r[t]), place: norm(r[p]) })).filter((x) => x.date).sort((a, b) => a.date.localeCompare(b.date));
  }

  // 공지 탭: 내용, 언제까지. 언제까지가 비어 있으면 지울 때까지 보입니다. 탭이 없으면 구글이 첫 번째 탭을 대신 보내므로 제목 줄을 확인합니다
  function notices([head = [], ...rows] = []) {
    const [t, u] = ["내용", "언제까지"].map((h) => head.map(norm).indexOf(h));
    return t < 0 || u < 0 ? [] : rows.map((r) => ({ text: norm(r[t]), until: toDate(r[u]) })).filter((x) => x.text);
  }

  // 오늘 날짜에 따라 달라지는 것: 이번 주, 지난 기록, 마지막으로 부른 날짜
  const minutes = (d = new Date()) => { const [h, m] = new Intl.DateTimeFormat("en-GB", { timeZone: TZ, hour: "2-digit", minute: "2-digit", hourCycle: "h23" }).format(d).split(":"); return +h * 60 + +m; };
  function view(data, now, clock = minutes()) {
    const past = data.sets.filter((s) => s.date < now && s.items.some((i) => i.title)).reverse();
    const last = new Map();
    for (const s of data.sets) if (s.date <= now) for (const i of s.items) if (i.title) last.set(i.title, s.date);
    for (const t of data.retreats) for (const s of t.services) if (s.date <= now) for (const i of s.items) if (i.title && s.date > (last.get(i.title) || "")) last.set(i.title, s.date);
    // 수련회: 다가오는 것이나 지금 하는 것을 먼저, 없으면 가장 최근 것
    const list = data.retreats.map((t) => ({ ...t, next: t.services.find((s) => s.date > now || (s.date === now && endOf(s) > clock)) || null })), retreat = list.find((t) => t.end >= now) || list[list.length - 1] || null;
    return { retreat, retreats: list, week: data.sets.find((s) => s.date >= now && s.items.some((i) => i.title)) || null, past, practices: [...data.practices, ...data.retreats.flatMap((t) => t.practices.map((x) => ({ ...x, camp: true })))].filter((x) => x.date >= now).sort((a, b) => a.date.localeCompare(b.date)), notices: data.notices.filter((x) => !x.until || x.until >= now), songs: data.songs.map((s) => ({ ...s, last: last.get(s.title) || "" })) };
  }

  const service = (date) => (CONFIG.services || []).filter((s) => s.day === weekday(date) && (s.from || "") <= date).sort((a, b) => (a.from || "").localeCompare(b.from || "")).pop();
  function nextService(now) {
    for (let i = 0; i < 7; i++) if (service(addDays(now, i))) return addDays(now, i);
    return now;
  }

  async function readTab(kind) {
    const url = `https://docs.google.com/spreadsheets/d/${encodeURIComponent(CONFIG.sheetId.trim())}/gviz/tq?tqx=out:json&headers=1&sheet=${encodeURIComponent(TAB[kind])}`;
    const ctl = new AbortController(), timer = setTimeout(() => ctl.abort(), 15000);
    let body;
    try {
      const res = await fetch(url, { signal: ctl.signal, credentials: "omit" });
      body = await res.text();
      body = JSON.parse(body.slice(body.indexOf("{"), body.lastIndexOf("}") + 1));
      if (body.status === "error") throw new Error("error");
    } catch { throw new Error("시트를 열지 못했습니다. 인터넷 연결과 시트 공유 설정을 확인해 주세요."); } finally { clearTimeout(timer); }
    return [body.table.cols.map((c) => c.label), ...body.table.rows.map((r) => r.c.map((c) => (c == null ? "" : c.v == null ? "" : /^Date\(/.test(c.v) ? c.v : typeof c.v === "string" ? c.v : c.f ?? c.v)))];
  }

  async function load() {
    if (!CONFIG.sheetId?.trim()) return build(SAMPLE(nextSunday(today())));
    const [setlist, library, weekly, practice, notice, retreatSongs, retreatInfo, retreatPractice] = await Promise.all([readTab("setlist"), readTab("library"), readTab("weekly").catch(() => []), readTab("practice").catch(() => []), readTab("notice").catch(() => []), ...["retreatSongs", "retreatInfo", "retreatPractice"].map((k) => readTab(k).catch(() => []))]);
    // 주간 정보 탭이 없으면 구글이 첫 번째 탭을 대신 보내므로 걸러냅니다.
    return build({ setlist, library, weekly: weekly[0]?.map(norm).includes("곡") ? [] : weekly, practice, notice, retreatSongs, retreatInfo, retreatPractice });
  }
  const nextSunday = (d) => addDays(d, (7 - utc(d).getUTCDay()) % 7);

  window.DATA = { load, build, view, today, weekday, daysBetween, service, nextService, parsePdf, parseForm, toDate };
})();
