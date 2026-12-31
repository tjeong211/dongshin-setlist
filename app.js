// 화면을 그립니다. 데이터를 읽고 정리하는 코드는 data.js에 있습니다.
(() => {
  const $ = (s) => document.querySelector(s);
  const NONE = "미정", sample = !CONFIG.sheetId?.trim(), embed = CONFIG.sheetMusicMode === "embed";
  const esc = (s) => String(s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]);
  const store = { get: (k) => { try { return localStorage.getItem(k); } catch { return null; } }, set: (k, v) => { try { localStorage.setItem(k, v); } catch {} } };
  const P = {
    doc: '<path d="M14 3H6v18h12V7zM14 3v4h4M9 12h6M9 16h6"/>', down: '<path d="M12 4v11M7 11l5 5 5-5M5 20h14"/>', cal: '<path d="M4 6h16v14H4zM4 10.5h16M8.5 3.5V8M15.5 3.5V8"/>', play: '<path d="M7 4.5v15l12-7.5z"/>',
    find: '<circle cx="11" cy="11" r="7"/><path d="m20 20-4-4"/>', open: '<path d="m5 9 7 7 7-7"/>', l: '<path d="m15 5-7 7 7 7"/>', r: '<path d="m9 5 7 7-7 7"/>', tl: '<path d="M16 5v14L6 12z"/>', tr: '<path d="M8 5v14l10-7z"/>', x: '<path d="M6 6l12 12M18 6 6 18"/>',
    swap: '<path d="M4 9h15l-4-4M20 15H5l4 4"/>',
    mega: '<path d="M4 10v4h4l9 5V5l-9 5zM20 10v4"/>',
    note: '<path d="M9 18V5l11-2v13"/><circle cx="6.5" cy="18" r="2.5"/><circle cx="17.5" cy="16" r="2.5"/>',
    color: '<path d="M12 3a9 9 0 1 0 0 18c1.6 0 2.2-1 1.8-2.2-.5-1.5.4-2.8 2-2.8H18a3 3 0 0 0 3-3c0-5.5-4-10-9-10z"/><path d="M7.5 12h.01M10 7.5h.01M15 7.5h.01" stroke-width="2.6"/>',
    bell: '<path d="M6 16V11a6 6 0 0 1 12 0v5l1.5 2h-15zM10 21h4"/>',
    moon: '<path d="M20 14.5A8.5 8.5 0 0 1 9.5 4 8.5 8.5 0 1 0 20 14.5z"/>', sun: '<circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M2 12h2M20 12h2M5 5l1.4 1.4M17.6 17.6 19 19M5 19l1.4-1.4M17.6 6.4 19 5"/>',
  };
  const ic = (n) => `<svg viewBox="0 0 24 24" aria-hidden="true">${P[n]}</svg>`;
  const long = (k) => (k.length > 2 ? " long" : "");
  const keyBox = (k) => `<span class="key${long(k || NONE)}">${esc(k || NONE)}</span>`;
  const korean = (d) => `${+d.slice(5, 7)}월 ${+d.slice(8)}일`;
  const color = (i) => "c" + ((i % 5) + 1);

  let data, v, day, error = "", cur = 0, month = "", showOld = false, query = "", formOpen = matchMedia("(min-width:700px)").matches, lastLoad = 0, readAt = 0;

  /* 화면 색: 밝은 모드와 어두운 모드는 기기 설정을 따르고, 직접 고르면 이 기기에 기억합니다. 실제 색은 style.css에 있습니다 */
  const COLORS = [["", "기본 블루", "#3f51c4", "#edf0fa", "#23285c"], ["espresso", "에스프레소 & 크림", "#2c221e", "#eae3dc", "#9e8a78"], ["sage", "세이지 & 버터", "#4e6353", "#efe7c8", "#d8ddd4"], ["cobalt", "코발트 & 클라우드", "#1d4ed8", "#f3f4f6", "#111827"], ["terracotta", "테라코타 & 잉크", "#b85d3b", "#f4ece4", "#2b2b2b"]];
  const dark = matchMedia("(prefers-color-scheme:dark)"), root = document.documentElement;
  function theme() {
    root.dataset.theme = store.get("theme") || (dark.matches ? "dark" : "light");
    root.dataset.color = COLORS.some(([id]) => id && id === store.get("color")) ? store.get("color") : "";
  }
  function openLook() {
    let box = $("#look");
    if (!box) {
      box = document.body.appendChild(Object.assign(document.createElement("dialog"), { id: "look" }));
      box.setAttribute("aria-labelledby", "lt");
      box.onchange = ({ target: i }) => { store.set(i.name, i.value); theme(); };
    }
    const pick = (name, value, on, body) => `<label><input type="radio" name="${name}" value="${value}"${on ? " checked" : ""}>${body}</label>`;
    box.innerHTML = `<div class="th"><h2 id="lt" tabindex="-1" autofocus>화면 색</h2><button class="ic" data-close aria-label="닫기">${ic("x")}</button></div>
      <fieldset class="md" aria-label="밝기">${pick("theme", "light", root.dataset.theme === "light", ic("sun") + "밝게")}${pick("theme", "dark", root.dataset.theme === "dark", ic("moon") + "어둡게")}</fieldset>
      <fieldset aria-label="색 조합">${COLORS.map(([id, name, ...c]) => pick("color", id, root.dataset.color === id, `${name}<span class="sw">${c.map((x) => `<i style="background:${x}"></i>`).join("")}</span>`)).join("")}</fieldset>`;
    box.showModal();
  }
  dark.addEventListener("change", theme);
  $("#theme").innerHTML = ic("color");
  $("#theme").setAttribute("aria-label", "화면 색 고르기");
  $("#theme").onclick = openLook;

  /* 곡 하나에 붙는 부분들 */
  const chorus = (f) => (/^(후렴|chorus|ch|c)\s*\d*$/i.test(f.name) ? ' class="h"' : "");
  const form = (s) => (s.form.some((f) => f.note || f.times) ? `<ol class="ar" aria-label="송폼">${s.form.map((f) => `<li${chorus(f)}><b>${esc(f.name)}</b><span>${f.times ? `<i>${esc(f.times)}</i> ` : ""}${esc(f.note.replace(/x (?=\d)/g, "x\u00a0"))}</span></li>`).join("")}</ol>`
    : s.form.length ? `<ol class="fm" aria-label="송폼">${s.form.map((f) => `<li${chorus(f)}>${esc(f.text)}</li>`).join("")}</ol>` : `<p class="fm"><span>송폼 ${NONE}</span></p>`);
  const ext = (href, label, icon, cls = "") => `<a class="${cls}" href="${esc(href)}" target="_blank" rel="noopener noreferrer">${ic(icon)}${label}</a>`;
  const tube = (s) => (s.youtube ? [s.youtube, ...(s.more || [])].map((u, i) => ext(u, "유튜브" + (i ? " " + (i + 1) : ""), "play")).join("") : `<span class="none">유튜브 ${NONE}</span>`);
  // 악보 버튼. sheetMusicMode가 "embed"면 앱 안에서(score.js), "drive"면 새 탭에서 엽니다
  const scoreView = (pdf, name, label, cls = "", icon = true) => (embed ? `<button class="${cls}" data-view="${esc(pdf.id)}" data-name="${esc(name)}">${icon ? ic("doc") : ""}${label}</button>` : icon ? ext(pdf.view, label, "doc", cls) : `<a href="${esc(pdf.view)}" target="_blank" rel="noopener noreferrer" aria-label="악보 보기">${label}</a>`);
  const scoreDown = (pdf, name) => (embed ? `<button data-down="${esc(pdf.id)}" data-name="${esc(name)}">${ic("down")}다운로드</button>` : ext(pdf.download, "다운로드", "down"));
  const scoreName = (w) => `${w.retreat ? w.name : korean(w.date)} 악보`;
  function pdfButtons(w) {
    if (w.retreat && !w.pdf && !w.pdfProblem && w.items.some((x) => x.pdf)) return ""; // 곡마다 악보 버튼이 있습니다
    const video = w.video ? ext(w.video, "모니터 영상", "play") : "";
    if (!w.pdf) return `<div class="pdf"><div class="bt">${video}<span class="none">${w.pdfProblem ? "악보 링크 확인 필요" : w.date < day ? "악보 없음" : "악보 준비 중"}</span></div></div>`;
    return `<div class="pdf"><div class="bt">${scoreView(w.pdf, scoreName(w), "악보 보기", "p")}${scoreDown(w.pdf, scoreName(w))}</div>${video && `<div class="bt">${video}</div>`}</div>`;
  }

  /* 카톡에 붙여넣을 글: 팀에서 쓰던 모양 그대로 */
  // 화면에 펼친 예배: 이번 주, 지난 셋리스트에서 고른 날(#past/2026-12-20), 수련회에서 고른 예배(#retreat/2026-09-04/3)
  const camp = () => { const start = location.hash.split("/")[1]; return start ? v?.retreats.find((t) => t.start === start) : v?.retreat; };
  const meeting = () => { const m = page() === "retreat" && location.hash.match(/\/(\d+)$/), s = m && camp()?.services[m[1]]; return s && s.items.some((x) => x.title) ? s : null; };
  const picked = () => v?.past.find((s) => location.hash === "#past/" + s.date) || meeting();
  const shown = () => picked() || v.week || (page() === "home" && v.past[0]) || null; // 새 콘티가 올라올 때까지 홈에는 지난 예배의 플리가 보입니다
  const songs = () => shown().items.filter((x) => x.title);
  const mmddyy = () => shown().date.slice(5, 7) + shown().date.slice(8) + shown().date.slice(2, 4);
  const memberTitle = () => `🎸${shown().retreat ? shown().name + " " : mmddyy()}Member🎸`;
  const memberText = () => [memberTitle(), ...shown().members.map(([p, n]) => `${p}: ${n}`)].join("\n");
  // 시트에 적힌 재생목록을 씁니다. 아직 없으면 그 주의 영상을 주소로만 묶은 임시 재생목록을 씁니다(유튜브에 이름이 안 나옵니다)
  const dayName = (d) => `${korean(d)} ${DATA.weekday(d) === "일" ? "주일" : DATA.weekday(d) + "요일"}`;
  const videoId = (url) => (url.match(/(?:youtu\.be\/|[?&]v=|\/(?:shorts|live|embed)\/)([\w-]{11})(?![\w-])/) || [])[1];
  function playlist() {
    // 폰의 유튜브 앱은 "영상+목록" 주소를 제대로 열지 못해서 재생목록 화면 주소로 바꿉니다
    const id = (shown().playlist || "").match(/[?&]list=([\w-]+)/)?.[1];
    if (id) return `https://www.youtube.com/playlist?list=${id}`;
    const ids = [...new Set(songs().map((x) => videoId(x.youtube)).filter(Boolean))];
    return ids.length > 1 ? `https://www.youtube.com/watch_videos?video_ids=${ids.join(",")}` : "";
  }
  function setText() {
    const line = "——————————————————", ab = Object.entries(CONFIG.abbreviations || {}), name = (x) => `${x.title}(${x.key || NONE})`;
    const body = shown().items.map((x) => x.part || [name(x), ...x.form.map((f) => f.text), ...(x.memo ? [`* ${x.memo}`] : [])].join("\n")).join("\n\n");
    const ref = songs().map((x, i) => `${i + 1}. ${name(x)}${x.youtube ? "\n" + x.youtube : ""}`).join("\n");
    return [shown().retreat ? `${shown().name} (${korean(shown().date)})` : mmddyy(), "", body, line, ...(ab.length ? [...ab.map(([a, b]) => `${a}: ${b}`), line] : []), "Reference", ref, ...(playlist() ? ["", "찬양 플리", playlist()] : []), ...(shown().pdf ? ["", "악보 PDF", shown().pdf.view] : [])].join("\n");
  }

  // 콘티를 알린 뒤 바뀐 것. 예배가 지나면 보이지 않습니다
  const changed = () => (shown().date >= day && shown().changes) || [];

  /* 홈: 이번 주 플리와 소식 */
  const near = (d) => { const n = DATA.daysBetween(day, d); return n < 0 ? "지난 연습" : n === 0 ? "오늘" : n === 1 ? "내일" : n + "일 뒤"; };
  function home() {
    const w = shown(), p = v.practices[0], soon = p && DATA.daysBetween(day, p.date), list = w && playlist(), n = w ? songs().length : 0, seen = v.past.find((s) => s.video);
    // 한 줄에 세 곡. 남는 곡은 마지막 줄을 채우고, 네 곡이면 두 줄로 나눕니다
    const wide = (i) => (n === 4 || (n % 3 === 2 && i >= n - 2) ? " two" : n % 3 === 1 && i === n - 1 ? " one" : "");
    const tile = (x, i) => { const id = videoId(x.youtube), c = `${color(i)}${wide(i)}`; return id ? `<a class="${c}" href="${esc(x.youtube)}" target="_blank" rel="noopener noreferrer" aria-label="${esc(x.title)} 듣기"><b>${esc(x.title)}</b><img src="https://i.ytimg.com/vi/${id}/mqdefault.jpg" alt="" referrerpolicy="no-referrer"><i>${ic("play")}</i></a>` : `<div class="${c}"><b>${esc(x.title)}</b></div>`; };
    const score = !w?.pdf ? "" : scoreView(w.pdf, scoreName(w), "악보 보기"), play = list ? ext(list, "플리 듣기", "play") : "";
    // 연습 날과 예배 날에는 악보 버튼이, 평소에는 플리 버튼이 앞에 크게 나옵니다
    const buttons = (soon === 0 || w?.date === day ? [score, play] : [play, score]).filter(Boolean);
    const album = w ? `<section class="alb" aria-label="플리"><div class="tiles">${songs().map(tile).join("")}</div><h2>${dayName(w.date)} 플리</h2><p>${w !== v.week ? `${korean(DATA.nextService(day))} 콘티는 아직 준비 중입니다` : `${n}곡${songs().some((x) => videoId(x.youtube)) ? ", 그림을 누르면 그 곡만 듣기" : ""}`}</p>${buttons.length ? `<div class="hb">${buttons.join("")}</div>` : ""}</section>`
      : `<div class="msg">${korean(DATA.nextService(day))} 셋리스트가 아직 없습니다<small>올라오면 여기에 플리가 보입니다.</small></div>`;
    const rows = [
      p && `<li><i class="c2">${ic("cal")}</i><span><b>${soon < 2 ? near(p.date) : soon < 7 ? DATA.weekday(p.date) + "요일에" : korean(p.date) + "에"} ${p.camp ? "수련회 " : ""}연습이 있어요</b><small>${esc([p.time || "시간 " + NONE, p.place].filter(Boolean).join(", "))}</small></span><button data-plan>${near(p.date)}</button></li>`,
      w && changed().length && `<li><i class="c3">${ic("swap")}</i><span><b>콘티가 바뀌었어요</b><small>${esc(`${changed()[0].title}: ${changed()[0].what}`)}${changed().length > 1 ? ` 외 ${changed().length - 1}개` : ""}</small></span><a href="#week" aria-label="바뀐 콘티 보기">보기</a></li>`,
      v.week?.pdf && `<li><i class="c1">${ic("doc")}</i><span><b>악보가 올라왔어요</b><small>${dayName(w.date)}</small></span>${scoreView(w.pdf, scoreName(w), "보기", "", false)}</li>`,
      seen && DATA.daysBetween(seen.date, day) < 14 && `<li><i class="c4">${ic("play")}</i><span><b>모니터 영상이 올라왔어요</b><small>${dayName(seen.date)}</small></span><a href="${esc(seen.video)}" target="_blank" rel="noopener noreferrer" aria-label="모니터 영상 보기">보기</a></li>`,
    ].filter(Boolean);
    return `<div class="home">${album}<section class="news"><h2>소식</h2>${v.notices.map((x) => `<div class="pin"><p>${ic("mega")}공지</p><b>${esc(x.text)}</b></div>`).join("")}${rows.length ? `<ul>${rows.join("")}</ul>` : v.notices.length ? "" : '<div class="msg">새 소식이 없습니다</div>'}</section></div>`;
  }

  /* 화면 1: 이번 주 */
  function week() {
    if (!shown()) return `<div class="msg">${korean(DATA.nextService(day))} 셋리스트가 아직 없습니다<small>인도자가 시트에 입력하면 여기에 바로 보입니다.</small></div><button class="cta" data-plan>${ic("cal")}연습 일정 보기</button>`;
    const items = songs();
    let n = 0;
    cur = Math.min(cur, items.length - 1);
    const s = items[cur];
    const news = changed(), gone = news.filter((c) => c.what === "빠진 곡").map((c) => c.title), order = news.some((c) => c.title === "순서" && c.what === "바뀜");
    const mark = (x) => { const c = news.find((n) => n.title === x.title && n.what !== "빠진 곡"); return c ? `<small class="ch">${c.what === "새 곡" ? "새로 들어온 곡" : "변경됨, " + esc(c.what)}</small>` : ""; };
    const rows = shown().items.map((x) => { if (x.part) return `<li class="part">${esc(x.part)}</li>`; const i = n++; return `<li><button class="o" data-go="${i}" ${i === cur ? 'aria-current="true"' : ""}><span class="key ${color(i)}">${i + 1}</span><span><b>${esc(x.title)}</b>${mark(x)}${x.memo ? `<small>${esc(x.memo)}</small>` : ""}</span><span class="n">${esc(x.key || NONE)}<small>키</small></span><span class="n">${esc(x.bpm || NONE)}<small>BPM</small></span></button></li>`; }).join("");
    const mem = shown().members, ab = Object.entries(CONFIG.abbreviations || {});
    return `<div class="wk">${pdfButtons(shown())}<section class="now" aria-label="고른 곡"><div class="cov ${color(cur)}"><h2>${esc(s.title)}</h2><div class="hero"><div class="k${long(s.key || NONE)}">${esc(s.key || NONE)}</div>${CONFIG.saveUrl ? `<button class="b" data-bpm aria-label="BPM ${esc(s.bpm || NONE)}, 고치기">` : `<div class="b">`}${esc(s.bpm || NONE)}<small>BPM, 박자 ${esc(s.meter || NONE)}</small>${CONFIG.saveUrl ? "</button>" : "</div>"}</div></div>${s.memo ? `<p class="memo">${esc(s.memo)}</p>` : ""}<div class="bt"><button data-form aria-expanded="${formOpen}">${ic("open")}송폼 ${formOpen ? "접기" : "보기"}</button>${shown().retreat && s.pdf ? scoreView(s.pdf, s.title, "악보") : ""}${tube(s)}</div>${formOpen ? form(s) : ""}</section>
      <div class="col"><section class="side"><div class="sh"><h2>예배 순서</h2><button data-copy="set">카톡용 복사</button></div>${gone.length || order ? `<p class="ch">${[order && "순서가 바뀌었습니다", gone.length && "빠진 곡: " + esc(gone.join(", "))].filter(Boolean).join("<br>")}</p>` : ""}<ol>${rows}</ol></section>${mem?.length ? `<section class="side"><div class="sh"><h2>${esc(memberTitle())}</h2><button data-copy="mem">복사</button></div><dl>${mem.map(([p, names]) => `<div><dt>${esc(p)}</dt><dd>${names.split(/\s*,\s*/).map((n, i, all) => `<span>${esc(n)}${i < all.length - 1 ? "," : ""}</span>`).join(" ")}</dd></div>`).join("")}</dl></section>` : ""}${ab.length ? `<details class="side ab"><summary>송폼 약어 보기${ic("open")}</summary><dl>${ab.map(([a, b]) => `<div><dt>${esc(a)}</dt><dd>${esc(b)}</dd></div>`).join("")}</dl></details>` : ""}</div></div>`;
  }

  /* 화면 2: 곡 라이브러리 */
  const plain = (s) => s.toLowerCase().replace(/\s/g, "");
  // 적히지 않은 것은 '미정'이라고 쓰지 않고 숨깁니다
  const card = (s, info) => {
    const more = [s.meter && `<small>박자 ${esc(s.meter)}</small>`, s.form.length && form(s), s.pdf && `<div class="bt">${scoreView(s.pdf, s.title, "악보 보기", "p")}${scoreDown(s.pdf, s.title)}</div>`, s.youtube && `<div class="bt">${tube(s)}</div>`].filter(Boolean);
    return `<details data-title="${esc(s.title)}"><summary>${s.key ? keyBox(s.key) : `<span class="key">${ic("note")}</span>`}<span><b>${esc(s.title)}</b>${info}</span><span class="n">${s.bpm ? `${esc(s.bpm)}<small>BPM</small>` : ""}</span>${ic("open")}</summary><div class="more">${more.join("") || "<small>아직 적힌 내용이 없습니다</small>"}</div></details>`;
  };
  // 넓은 화면에서는 왼쪽과 오른쪽을 따로 쌓아서, 한쪽 곡을 펼쳐도 다른 쪽이 움직이지 않습니다
  const wide = matchMedia("(min-width:700px)");
  wide.addEventListener("change", () => { if ($(".lib")) draw(); });
  const lib = (cards) => `<div class="lib">${wide.matches ? [0, 1].map((side) => `<div>${cards.filter((_, i) => i % 2 === side).join("")}</div>`).join("") : cards.join("")}</div>`;
  function songList() {
    const hit = v.songs.filter((s) => plain(s.title + "\n" + s.artist).includes(plain(query)));
    if (!hit.length) return `<div class="msg">${query ? `'${esc(query)}'에 맞는 곡이 없습니다<small>곡명이나 아티스트 일부만 입력해 보세요.</small>` : "아직 등록된 곡이 없습니다"}</div>`;
    return `<p class="cnt">${hit.length}곡</p>${lib(hit.map((s) => card(s, `${s.artist ? `<small>${esc(s.artist)}</small>` : ""}<small>${s.last ? `마지막 ${s.last.slice(0, 4) === day.slice(0, 4) ? "" : s.last.slice(0, 4) + "년 "}${korean(s.last)}` : "부른 기록 없음"}</small>`)))}`;
  }
  const library = () => `<label class="find">${ic("find")}<input id="q" type="search" placeholder="곡명, 아티스트 검색" aria-label="곡 검색" autocomplete="off" value="${esc(query)}"></label><div id="hits">${songList()}</div>`;

  /* 화면 3: 지난 셋리스트 */
  function past() {
    if (!v.past.length) return '<div class="msg">지난 예배가 아직 없습니다<small>예배 다음 날부터 여기에 쌓입니다.</small></div>';
    // 기록이 있는 최근 세 달만 먼저 보이고, 그 전은 + 버튼을 누르면 나옵니다
    const months = [...new Set(v.past.map((s) => s.date.slice(0, 7)))], recent = months.slice(0, 3), older = months.slice(3);
    if (!older.length) showOld = false;
    const open = showOld ? months : recent;
    if (!open.includes(month)) month = "";
    const label = (m) => `${m.slice(0, 4) === day.slice(0, 4) ? "" : m.slice(0, 4) + "년 "}${+m.slice(5)}월`;
    const more = older.length ? `<button data-old aria-expanded="${showOld}">${showOld ? "− 이전 달 접기" : "+ 이전 달"}</button>` : "";
    return `<div class="chips" role="group" aria-label="달 고르기">${["", ...open].map((m) => `<button data-month="${m}" aria-pressed="${m === month}">${m ? label(m) : "모든 셋리스트"}</button>`).join("")}${more}</div>${(month ? [month] : open).map((m) => `<section class="pg"><h2>${m.slice(0, 4)}년 ${+m.slice(5)}월</h2><ul>${v.past.filter((s) => s.date.startsWith(m)).map((s) => `<li class="set"><h3>${korean(s.date)} (${DATA.weekday(s.date)})<span>인도 ${esc(s.leader || NONE)}</span></h3><ol>${s.items.filter((x) => x.title).map((x) => `<li>${keyBox(x.key)}${esc(x.title)}</li>`).join("")}</ol>${s.video ? `<div class="bt">${ext(s.video, "모니터 영상", "play")}</div>` : ""}<a class="see" href="#past/${s.date}" aria-label="${korean(s.date)} 자세히 보기">자세히 보기${ic("r")}</a></li>`).join("")}</ul></section>`).join("")}`;
  }

  /* 화면 4: 수련회 */
  let campDay = "", allSongs = false;
  function retreat() {
    const t = camp();
    if (!t) return '<div class="msg">수련회 콘티가 아직 없습니다<small>인도자가 수련회 콘티 폴더에 문서를 올리면 여기에 보입니다.</small></div>';
    const others = v.retreats.filter((x) => x !== t).reverse(), rest = others.length ? `<section class="pg"><h2>다른 수련회</h2><ul class="mt">${others.map((x) => `<li><a href="#retreat/${x.start}"><span><b>${esc(x.name)}</b><small>${x.services.length ? `${x.start.slice(0, 4)}년 ${span(x)}` : "콘티 준비 중"}</small></span>${ic("r")}</a></li>`).join("")}</ul></section>` : "";
    if (!t.services.length) return `<div class="msg">수련회 콘티는 아직 준비 중입니다<small>예배와 곡이 정해지면 여기에 보입니다.</small></div><button class="cta" data-plan>${ic("cal")}수련회 연습 일정 보기</button>${rest}`;
    const days = [...new Set(t.services.map((s) => s.date))], n = (s) => s.items.filter((x) => x.title).length;
    const open = days.includes(campDay) ? campDay : t.next?.date || days[0];
    const list = allSongs ? campSongs(t) : `<ul class="mt">${t.services.map((s, i) => (s.date !== open ? "" : `<li><a href="#retreat/${t.start}/${i}" ${n(s) ? "" : 'aria-disabled="true"'}${s === t.next ? ' class="next"' : ""}><span>${s === t.next ? "<i>다음 예배</i>" : ""}<b>${esc(s.name)}</b><small>${[s.time, s.leader && "인도 " + s.leader].filter(Boolean).map(esc).join(", ")}</small></span><span class="n">${n(s) ? `${n(s)}<small>곡</small>` : "<small>준비 중</small>"}</span>${ic("r")}</a></li>`)).join("")}</ul>`;
    return `<div class="chips" role="group" aria-label="날짜 고르기">${days.map((d) => `<button data-day="${d}" aria-pressed="${!allSongs && d === open}">${dayLabel(d)}<small>${+d.slice(5, 7)}/${+d.slice(8)}</small></button>`).join("")}<button data-day="all" aria-pressed="${allSongs}">전체 곡</button></div>${list}${rest}`;
  }
  const dayLabel = (d) => (DATA.weekday(d) === "일" ? "주일" : DATA.weekday(d));
  const span = (t) => (t.start === t.end ? korean(t.start) : `${korean(t.start)} - ${t.start.slice(5, 7) === t.end.slice(5, 7) ? +t.end.slice(8) + "일" : korean(t.end)}`);
  // 여러 예배에서 부르는 곡도 한 번만 보여줍니다
  function campSongs(t) {
    const all = new Map();
    t.services.forEach((s) => s.items.forEach((x) => { if (x.title) all.has(x.title) ? all.get(x.title).at.push([s, x]) : all.set(x.title, { ...x, at: [[s, x]] }); }));
    return `<p class="cnt">${all.size}곡</p>${lib([...all.values()].map((x) => card({ ...x, form: x.form.length ? x.form : x.at.map((a) => a[1].form).find((f) => f.length) || [] }, `<small>${x.at.map(([s, y]) => esc(s.name + (y.key !== x.key ? ` (${y.key})` : ""))).join(", ")}</small>`)))}`;
  }

  /* 악보 화면: 처음 누를 때 score.js를 불러옵니다 */
  let late = false; // 악보를 보는 동안 새 내용이 왔는지
  async function score(what, id, name) {
    if (sample) return toast("샘플이라 악보 파일이 없습니다");
    try { const s = await import("./score.js"); await (what === "open" ? s.open(id, name) : s.download(id, name, toast)); }
    catch (e) { console.error(e); toast("악보 화면을 열지 못했습니다. 인터넷을 확인해 주세요."); }
  }

  const PAGES = { home, week, library, past, retreat };
  // 처음 열면 홈, 수련회 기간에는 수련회가 먼저 보입니다
  const page = () => { const p = location.hash.slice(1).split("/")[0]; return PAGES[p] ? p : v?.retreat?.services.length && v.retreat.start <= day && day <= v.retreat.end ? "retreat" : "home"; };
  // 아래 메뉴: 고른 탭으로 옮깁니다. 처음 열 때는 움직이지 않습니다
  function moveNav(p) {
    const nav = $(".nav"), tabs = [...nav.querySelectorAll("a")], i = tabs.findIndex((a) => a.hash === "#" + p), was = tabs.findIndex((a) => a.getAttribute("aria-current"));
    if (i === was) return;
    nav.classList.toggle("left", i < was);
    nav.style.setProperty("--i", i);
    tabs.forEach((a, n) => { n === i ? a.setAttribute("aria-current", "page") : a.removeAttribute("aria-current"); a.classList.toggle("go", n === i && was >= 0); });
  }
  function draw() {
    const p = page(), old = (p === "past" || p === "retreat") && picked(), t = p === "retreat" && camp(), w = old || v?.week, main = $("#main");
    moveNav(p);
    let title = { home: CONFIG.teamName, week: "이번 주", library: "찬양곡", past: "지난 예배", retreat: "수련회" }[p], sub = "", list = "";
    if (t && old) {
      title = old.name;
      sub = [korean(old.date), old.time, `인도 ${old.leader || NONE}`].filter(Boolean).join(", ");
    } else if (t) {
      const left = DATA.daysBetween(day, t.start);
      title = t.name;
      const go = t.practices.filter((x) => x.date >= day);
      sub = !t.services.length ? (go.length ? `연습 ${go.length}번 남음, 다음 연습 ${near(go[0].date)}` : "콘티 준비 중") : `${span(t)}, ${left > 0 ? left + "일 뒤" : day <= t.end ? "진행 중" : "지난 수련회"}`;
      list = t.playlist;
    } else if ((p === "week" || old) && w) {
      const left = DATA.daysBetween(day, w.date), time = DATA.service(w.date)?.time;
      title = dayName(w.date);
      sub = `${left < 0 ? "지난 예배" : left === 0 ? "오늘" : left === 1 ? "내일" : left + "일 뒤"}${time ? ", " + time : ""}, 인도 ${w.leader || NONE}`;
      list = playlist();
    }
    $("#title").textContent = title; $("#sub").textContent = sub;
    const a = $("#list");
    a.hidden = !list; a.href = list || "#"; a.innerHTML = `${ic("play")}${t ? "수련회" : esc(title)} 찬양 플리`;
    $("#when").hidden = !v || !((p === "week" && w) || (t && !old && t.services.length && t.practices.length)); $("#when").innerHTML = `${ic("cal")}연습 일정`;
    document.title = title === CONFIG.teamName ? title : `${title} | ${CONFIG.teamName}`;
    main.innerHTML = v ? (old ? `<a class="back" href="${t ? "#retreat/" + t.start : "#past"}">${ic("l")}${t ? esc(t.name) : "지난 예배"}</a>${week()}` : PAGES[p]()) : `<div class="msg">셋리스트를 불러오지 못했습니다<small>${esc(error)}</small><button id="retry">다시 불러오기</button></div>`;
    const note = $("#notice");
    note.textContent = v && error ? `${readTime()}에 읽은 내용입니다. ${navigator.onLine === false ? "인터넷이 연결되면 새 내용으로 바뀝니다." : error}` : sample && v ? "샘플 데이터입니다" : "";
    note.hidden = !note.textContent;
  }
  const refresh = () => { day = DATA.today(); v = data ? DATA.view(data, day) : null; };

  /* 마지막으로 읽은 내용을 기기에 저장해 두고, 다음에 열 때 먼저 보여준 뒤 시트를 새로 읽습니다 */
  const SAVED = "data " + CONFIG.sheetId;
  const readTime = () => new Intl.DateTimeFormat("ko-KR", { month: "long", day: "numeric", hour: "numeric", minute: "2-digit" }).format(readAt);
  function openSaved() {
    if (sample) return;
    try {
      const s = JSON.parse(store.get(SAVED));
      if (!s?.data) return;
      data = s.data; readAt = s.at; refresh(); draw();
    } catch { data = v = undefined; } // 앱이 바뀌어 예전 내용을 쓸 수 없으면 새로 읽을 때까지 기다립니다
  }

  async function load() {
    lastLoad = Date.now();
    const before = JSON.stringify(data), hadError = error, d0 = day;
    try { data = await DATA.load(); error = ""; readAt = Date.now(); if (!sample) store.set(SAVED, JSON.stringify({ at: readAt, data })); } catch (e) { error = e.message; }
    if (DATA.today() === d0 && before && JSON.stringify(data) === before && hadError === error) return;
    refresh();
    if ($("#viewer").open) late = true;
    if ($("#viewer").open || $("#tempo").open || $("#plan").open || $("#push").open) return; // 악보를 보는 중에는 화면을 바꾸지 않습니다
    if (page() === "library" && $("#q") && !hadError && !error) $("#hits").innerHTML = songList(); else draw();
  }

  /* 연습 일정: 시트의 '연습 일정' 탭에서 오늘부터의 연습을 보여줍니다 */
  function openPlan() {
    const t = page() === "retreat" && camp(), left = t && t.practices.filter((x) => x.date >= day), plans = t ? (left.length ? left : t.practices) : v.practices;
    $("#plan").innerHTML = `<div class="th"><h2 id="pt" tabindex="-1" autofocus>${t ? "수련회 " : ""}연습 일정</h2><button class="ic" data-close aria-label="닫기">${ic("x")}</button></div>
      ${plans.length ? `<ul>${plans.map((x) => `<li><h3>${dayName(x.date)}<small>${!t && x.camp ? "수련회 연습, " : ""}${near(x.date)}</small></h3><dl><dt>시간</dt><dd>${esc(x.time || NONE)}</dd>${x.what ? "" : `<dt>장소</dt><dd>${esc(x.place || NONE)}</dd>`}</dl>${x.what?.length ? `<ul class="wh">${x.what.map((w) => `<li>${esc(w)}</li>`).join("")}</ul>` : ""}</li>`).join("")}</ul>` : '<p class="msg">예정된 연습이 없습니다</p>'}`;
    $("#plan").showModal();
  }
  $("#plan").addEventListener("close", () => { draw(); ($("[data-plan]") || $("#when")).focus({ preventScroll: true }); });

  /* 휴대폰 알림: 켜는 사람만 OneSignal을 불러옵니다. 알림은 Apps Script의 sendNews가 보냅니다 */
  let oneSignal;
  function startPush() {
    return (oneSignal ||= new Promise((done, fail) => {
      const base = location.pathname.replace(/[^/]*$/, "") + "push/", tag = document.createElement("script");
      (window.OneSignalDeferred ||= []).push(async (o) => {
        try {
          await o.init({ appId: CONFIG.pushAppId, serviceWorkerPath: base.slice(1) + "OneSignalSDKWorker.js", serviceWorkerParam: { scope: base }, welcomeNotification: { title: CONFIG.teamName, message: "알림을 켰습니다. 새 소식이 올라오면 알려 드릴게요!" } });
          done(o);
        } catch (e) { fail(e); }
      });
      tag.src = "https://cdn.onesignal.com/sdks/web/v16/OneSignalSDK.page.js";
      tag.onerror = fail;
      document.head.append(tag);
      setTimeout(fail, 20000);
    }));
  }
  const pushOn = () => store.get("push") === "on" && window.Notification?.permission === "granted";
  function bell() {
    $("#bell").hidden = !CONFIG.pushAppId;
    $("#bell").innerHTML = ic("bell");
    $("#bell").setAttribute("aria-pressed", pushOn());
  }
  function openPush() {
    const apple = /iPhone|iPad|iPod/.test(navigator.userAgent) || (navigator.platform === "MacIntel" && navigator.maxTouchPoints > 1);
    const able = "Notification" in window && "serviceWorker" in navigator && "PushManager" in window, on = pushOn();
    let body;
    if (apple && !navigator.standalone) body = "<p>아이폰과 아이패드는 홈 화면에 추가한 앱에서만 알림을 받을 수 있습니다.</p><ol><li>홈 화면에 예전 셋리스트 아이콘이 있으면 지웁니다.</li><li>사파리로 이 페이지를 열고 공유 버튼을 누릅니다.</li><li>'홈 화면에 추가'를 누릅니다.</li><li>새 아이콘으로 열어 종 모양을 다시 누릅니다.</li></ol>";
    else if (!able) body = `<p>${apple ? "휴대폰 설정에서 iOS를 16.4 이상으로 업데이트해 주세요." : "이 브라우저는 알림을 받을 수 없습니다. 카톡에서 여셨다면 크롬으로 열어 주세요."}</p>`;
    else if (Notification.permission === "denied") body = "<p>이 기기에서 알림이 막혀 있습니다. 휴대폰 설정의 알림에서 이 앱(또는 브라우저)을 허용한 뒤 다시 열어 주세요.</p>";
    else body = `<p>${on ? "이 기기로 알림을 받고 있습니다." : "이번 주 콘티, 악보, 공지가 올라오거나 콘티가 바뀌면 이 기기로 알려 드립니다."}</p>${on ? "" : "<p>누르면 이 기기의 알림 주소가 알림 서비스 OneSignal에 저장됩니다. 언제든 끌 수 있습니다.</p>"}<p role="alert"></p><button class="p ${on ? "off" : ""}" data-push="${on ? "off" : "on"}" disabled>준비하는 중</button>`;
    $("#push").innerHTML = `<div class="th"><h2 id="nt" tabindex="-1" autofocus>알림 받기</h2><button class="ic" data-close aria-label="닫기">${ic("x")}</button></div>${body}`;
    $("#push").showModal();
    const button = $("#push [data-push]");
    // 아이폰은 누른 바로 그 순간에만 허용을 물을 수 있어서, 미리 불러온 뒤 버튼을 켭니다
    if (button) startPush().then(() => { button.disabled = false; button.textContent = on ? "알림 끄기" : "알림 받기"; }, () => { oneSignal = null; $("#push [role=alert]").textContent = "알림을 준비하지 못했습니다. 인터넷이나 광고 차단을 확인하고 앱을 다시 열어 주세요."; button.remove(); });
  }
  async function setPush(button) {
    const want = button.dataset.push === "on", say = $("#push [role=alert]"), o = window.OneSignal;
    button.disabled = true;
    try {
      await (want ? o.User.PushSubscription.optIn() : o.User.PushSubscription.optOut());
      if (want && Notification.permission !== "granted") { say.textContent = "알림을 허용해야 받을 수 있습니다."; button.disabled = false; return; }
      store.set("push", want ? "on" : "");
      bell(); $("#push").close(); toast(want ? "알림을 켰습니다" : "알림을 껐습니다");
    } catch { say.textContent = "바꾸지 못했습니다. 잠시 뒤 다시 눌러 주세요."; button.disabled = false; }
  }
  $("#push").addEventListener("close", () => { draw(); $("#bell").focus({ preventScroll: true }); });

  /* BPM 고치기: 눈금을 좌우로 밀거나 삼각형 버튼으로 바꾸고, 시트의 곡 라이브러리에 저장합니다 */
  const LOW = 40, HIGH = 220, GAP = 12; // 눈금 하나가 12px
  let tempo = 0;
  function openTempo() {
    const s = songs()[cur], box = $("#tempo"), key = store.get("password");
    box.innerHTML = `<form><div class="th"><h2 id="tt" tabindex="-1" autofocus>${esc(s.title)}</h2><button type="button" class="ic" data-close aria-label="닫기">${ic("x")}</button></div>
      <div class="tn"><button type="button" data-step="-1" aria-label="1 느리게">${ic("tl")}</button><output aria-live="polite"></output><button type="button" data-step="1" aria-label="1 빠르게">${ic("tr")}</button></div>
      <div class="ru" tabindex="-1" aria-hidden="true"><div style="width:calc(100% + ${(HIGH - LOW) * GAP}px)">${Array.from({ length: (HIGH - LOW) / 10 + 1 }, (_, i) => `<i style="left:calc(50cqw + ${i * 10 * GAP}px)">${LOW + i * 10}</i>`).join("")}</div></div>
      <label ${key ? "hidden" : ""}>팀 비밀번호<input type="password" autocomplete="off" value="${esc(key || "")}"></label><p role="alert"></p><button class="p">저장</button></form>`;
    box.dataset.title = s.title;
    box.showModal();
    const ruler = box.querySelector(".ru");
    ruler.onscroll = () => showTempo(LOW + Math.round(ruler.scrollLeft / GAP));
    setTempo(+s.bpm || 80);
    box.querySelector("form").onsubmit = saveTempo;
  }
  function showTempo(n) { tempo = Math.min(HIGH, Math.max(LOW, n)); $("#tempo output").innerHTML = `${tempo}<small>BPM</small>`; }
  function setTempo(n) { showTempo(Math.round(n)); $("#tempo .ru").scrollLeft = (tempo - LOW) * GAP; }
  async function saveTempo(e) {
    e.preventDefault();
    const box = $("#tempo"), title = box.dataset.title, bpm = String(tempo), input = box.querySelector("input"), say = box.querySelector("[role=alert]"), button = box.querySelector(".p");
    if (!input.value) { say.textContent = "팀 비밀번호를 넣어 주세요."; input.focus(); return; }
    button.disabled = true; button.textContent = "저장하는 중"; say.textContent = "";
    let answer;
    try { answer = await (await fetch(CONFIG.saveUrl, { method: "POST", body: JSON.stringify({ title, bpm, password: input.value }), signal: AbortSignal.timeout(20000) })).json(); }
    catch { answer = { error: "저장하지 못했습니다. 인터넷을 확인하고 다시 눌러 주세요." }; }
    button.disabled = false; button.textContent = "저장";
    if (answer.ok) {
      store.set("password", input.value);
      for (const x of [...data.songs, ...data.sets.flatMap((s) => s.items), ...data.retreats.flatMap((t) => t.services.flatMap((s) => s.items))]) if (x.title === title) x.bpm = bpm;
      refresh(); box.close(); toast(`${title} BPM을 ${bpm}으로 저장했습니다.`);
    } else {
      say.textContent = answer.error;
      if (answer.password) { store.set("password", ""); input.value = ""; input.closest("label").hidden = false; input.focus(); }
    }
  }
  $("#tempo").addEventListener("close", () => { $("#tempo").innerHTML = ""; draw(); $("[data-bpm]")?.focus({ preventScroll: true }); });
  for (const id of ["#tempo", "#plan", "#push"]) $(id).addEventListener("click", (e) => { if (e.target === $(id)) e.target.close(); });

  let timer;
  function toast(t) { const e = $("#toast"); e.textContent = t; e.hidden = false; clearTimeout(timer); timer = setTimeout(() => (e.hidden = true), 2600); }

  document.addEventListener("click", (e) => {
    const b = e.target.closest("button,a"); if (!b) return;
    if (b.getAttribute("aria-disabled")) { e.preventDefault(); toast("이 예배의 곡이 아직 없습니다"); return; }
    if (b.tagName === "A") { if (sample && /google\.com/.test(b.hostname)) { e.preventDefault(); toast("샘플이라 악보 파일이 없습니다"); } return; }
    const d = b.dataset;
    if (b.id === "retry") { $("#main").innerHTML = '<p class="msg">불러오는 중입니다</p>'; load().then(draw); }
    else if (b.id === "when" || "plan" in d) openPlan();
    else if (b.id === "bell") openPush();
    else if (d.push) setPush(b);
    else if (d.copy) navigator.clipboard.writeText(d.copy === "mem" ? memberText() : setText()).then(() => toast("복사했습니다. 카톡에 붙여넣으세요."), () => toast("복사하지 못했습니다. 다시 눌러 주세요."));
    else if (d.go) { cur = +d.go; draw(); $(`[data-go="${cur}"]`).focus({ preventScroll: true }); if ($(".cov").getBoundingClientRect().top < 0) $(".cov").scrollIntoView(); }
    else if (d.view) score("open", d.view, d.name);
    else if (d.down) score("download", d.down, d.name);
    else if ("form" in d) { formOpen = !formOpen; draw(); $("[data-form]").focus({ preventScroll: true }); }
    else if ("close" in d) b.closest("dialog").close();
    else if ("bpm" in d) openTempo();
    else if (d.step) setTempo(tempo + +d.step);
    else if ("month" in d) { month = d.month; draw(); $(`[data-month="${month}"]`)?.focus({ preventScroll: true }); }
    else if (d.day) { allSongs = d.day === "all"; if (!allSongs) campDay = d.day; draw(); $(`[data-day="${d.day}"]`)?.focus({ preventScroll: true }); }
    else if ("old" in d) { showOld = !showOld; draw(); $("[data-old]")?.focus({ preventScroll: true }); }
  });
  $("#viewer").addEventListener("close", () => { if (late) { late = false; draw(); } });
  document.addEventListener("input", (e) => { if (e.target.id === "q") { query = e.target.value.trim(); $("#hits").innerHTML = songList(); } });
  addEventListener("hashchange", () => { for (const id of ["#tempo", "#plan", "#push"]) if ($(id).open) $(id).close(); if ($("#viewer").open) $("#viewer").close(); cur = 0; draw(); scrollTo({ top: 0, behavior: "instant" }); });
  // 화면으로 돌아왔을 때 날짜가 바뀌었거나 1분이 지났으면 시트를 다시 읽습니다
  document.addEventListener("visibilitychange", () => { if (!document.hidden && (DATA.today() !== day || Date.now() - lastLoad > 6e4)) load(); });

  addEventListener("online", load);

  // 앱을 고쳐 올렸을 때: 브라우저에 저장된 예전 파일로 열렸으면 새 파일을 받아 한 번 새로 엽니다
  const FILES = ["./", "style.css", "config.js", "sample-data.js", "data.js", "app.js", "score.js", "score.css"];
  const get = (cache) => Promise.all(FILES.map((f) => fetch(f, { cache }).then((r) => (r.ok ? r : Promise.reject()))));
  const text = (list) => Promise.all(list.map((r) => r.text())).then((t) => t.join("\n"));
  const opened = get("force-cache").then(text);
  opened.catch(() => {});
  async function update() {
    try {
      const old = await opened, fresh = await get("no-cache"), copy = fresh.map((r) => r.clone());
      if (old === (await text(fresh))) return;
      if (window.caches) await caches.open("app").then((c) => Promise.all(copy.map((r, i) => c.put(FILES[i], r)))); // 여덟 개를 모두 받은 뒤에 함께 바꿉니다
      if (document.querySelector("dialog[open]") || query || Date.now() - sessionStorage.getItem("updated") < 6e5) return;
      sessionStorage.setItem("updated", Date.now());
      location.reload();
    } catch {} // 인터넷이 끊겼으면 다음에 다시 봅니다
  }
  document.addEventListener("visibilitychange", () => { if (!document.hidden) update(); });
  update();
  navigator.serviceWorker?.register("sw.js").catch(() => {}); // 인터넷이 없을 때 앱을 여는 파일

  theme();
  bell();
  moveNav(page());
  if (CONFIG.pushAppId && pushOn()) startPush().catch(() => {}); // 켜 둔 기기는 알림 주소를 최신으로 유지합니다
  openSaved();
  load();
})();
