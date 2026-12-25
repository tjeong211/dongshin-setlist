// 시트를 읽어 화면에서 쓰기 좋은 모양으로 바꿉니다. 화면을 그리는 코드는 app.js에 있습니다.
(() => {
  const TZ = "America/Los_Angeles";
  const DAYS = ["일", "월", "화", "수", "목", "금", "토"];
  const NEED = {
    setlist: ["날짜", "인도자", "순서", "곡", "이번 주 키", "이번 주 송폼", "메모"],
    library: ["곡명", "아티스트", "기본 키", "BPM", "박자", "송폼", "유튜브 링크"],
  };
  const TAB = { setlist: "셋리스트", library: "곡 라이브러리", weekly: "주간 정보", practice: "연습 일정" };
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
      return { pdfProblem: false, pdf: { view: file + "/view" + (key && "?" + key), embed: file + "/preview" + (key && "?" + key), download: `https://drive.google.com/uc?export=download&id=${id}${key && "&" + key}` } };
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
    const [head = [], ...rows] = raw.weekly || [], names = head.map(norm), at = names.indexOf("날짜"), pdf = names.indexOf("악보 PDF"), mix = names.indexOf("찬양 플리");
    if (at >= 0) for (const r of rows) {
      const set = sets.get(toDate(r[at]));
      if (!set) continue;
      set.members = names.map((h, i) => [h, i === at || i === pdf || i === mix ? "" : norm(r[i])]).filter(([h, n]) => h && n);
      Object.assign(set, parsePdf(r[pdf]), { playlist: mix < 0 ? "" : youtube(r[mix]) });
    }
    return { songs: songs.sort((a, b) => a.title.localeCompare(b.title, "ko")), sets: list, practices: practices(raw.practice) };
  }

  // 연습 일정 탭: 날짜, 시간, 장소. 이 탭이 없으면 구글이 첫 번째 탭을 대신 보내므로 제목 줄을 확인합니다.
  function practices([head = [], ...rows] = []) {
    const [d, t, p] = ["날짜", "시간", "장소"].map((h) => head.map(norm).indexOf(h));
    if (d < 0 || t < 0 || p < 0) return [];
    return rows.map((r) => ({ date: toDate(r[d]), time: norm(r[t]), place: norm(r[p]) })).filter((x) => x.date).sort((a, b) => a.date.localeCompare(b.date));
  }

  // 오늘 날짜에 따라 달라지는 것: 이번 주, 지난 기록, 마지막으로 부른 날짜
  function view(data, now) {
    const past = data.sets.filter((s) => s.date < now && s.items.some((i) => i.title)).reverse();
    const last = new Map();
    for (const s of data.sets) if (s.date <= now) for (const i of s.items) if (i.title) last.set(i.title, s.date);
    return { week: data.sets.find((s) => s.date >= now && s.items.some((i) => i.title)) || null, past, practices: data.practices.filter((x) => x.date >= now), songs: data.songs.map((s) => ({ ...s, last: last.get(s.title) || "" })) };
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
    const [setlist, library, weekly, practice] = await Promise.all([readTab("setlist"), readTab("library"), readTab("weekly").catch(() => []), readTab("practice").catch(() => [])]);
    // 주간 정보 탭이 없으면 구글이 첫 번째 탭을 대신 보내므로 걸러냅니다.
    return build({ setlist, library, weekly: weekly[0]?.map(norm).includes("곡") ? [] : weekly, practice });
  }
  const nextSunday = (d) => addDays(d, (7 - utc(d).getUTCDay()) % 7);

  window.DATA = { load, build, view, today, weekday, daysBetween, service, nextService, parsePdf, parseForm, toDate };
})();
