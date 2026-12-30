// 앱 안에서 악보를 보고 그 위에 필기합니다. 악보를 처음 열 때만 불러옵니다.
// 악보는 Apps Script(getScore)에서 받아 기기에 저장해 두고, 필기도 이 기기에만 저장합니다.
// 인도자가 공유한 필기(lead)만 서버에서 받아 내 필기 아래에 겹쳐 보여주고, 지우개는 내 필기에만 닿습니다.
// 필기는 쪽 너비를 1로 본 좌표라서, 화면 크기가 달라도 같은 자리에 보입니다.
const $ = (s) => document.querySelector(s), box = $("#viewer"), PDFJS = new URL("pdfjs-4.10.38/", import.meta.url).href, CDN = "https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/";
const svg = (d) => `<svg viewBox="0 0 24 24" aria-hidden="true">${d}</svg>`;
box.innerHTML = `<div class="sc-head"><div class="sc-top">
  <button data-close aria-label="악보 닫기">${svg('<path d="M6 6l12 12M18 6 6 18"/>')}</button><h2 id="sc-name"></h2>
  <button id="sc-send" aria-label="인도자 필기 공유">${svg('<path d="M12 15V4M8 7.5l4-4 4 4M5 12v8h14v-8"/>')}</button>
  <button id="undo" aria-label="되돌리기">${svg('<path d="M9 6 4 11l5 5M4 11h10a5 5 0 0 1 0 10h-3"/>')}</button>
  <button id="redo" aria-label="다시 하기">${svg('<path d="m15 6 5 5-5 5M20 11H10a5 5 0 0 0 0 10h3"/>')}</button>
</div><div class="sc-bar" role="toolbar" aria-label="필기 도구">
  <div class="sc-tools">
    <button data-tool="pen" aria-label="펜">${svg('<path d="m4 20 1-5L16 4l4 4L9 19zM13 7l4 4"/>')}</button>
    <button data-tool="hl" aria-label="형광펜">${svg('<path d="m9 15-3-3 9-9 6 6-9 9zM6 12l-2 5 3 3 5-2M3 22h9"/>')}</button>
    <button data-tool="er" aria-label="지우개">${svg('<path d="m8 20-5-5L14 4l7 7-9 9zM8.5 9.5l7 7M7 20h14"/>')}</button>
    <button data-tool="hand" aria-label="보기만 하기">${svg('<path d="M2 12s4-7 10-7 10 7 10 7-4 7-10 7S2 12 2 12z"/><circle cx="12" cy="12" r="3"/>')}</button>
  </div><div class="sc-opts" id="opts"></div><div class="sc-nav"><button id="prev" aria-label="앞쪽">${svg('<path d="m15 5-7 7 7 7"/>')}</button><span id="count"></span><button id="next" aria-label="다음 쪽">${svg('<path d="m9 5 7 7-7 7"/>')}</button><button id="lead" aria-pressed="true" hidden>인도자 필기</button></div><button id="finger" class="sc-txt" aria-pressed="false">손가락으로 쓰기</button>
</div></div>
<div id="stage" aria-label="악보" tabindex="-1" autofocus><div id="paper"><canvas id="ink-lead"></canvas><canvas id="ink-hl"></canvas><canvas id="ink"></canvas></div><div id="ring" hidden></div><div id="sc-msg" role="status" hidden></div></div>

<div id="sc-toast" role="status" hidden></div>
<dialog id="sc-share" aria-labelledby="sc-st"></dialog>`;
const stage = $("#stage"), paper = $("#paper");

let W = 1, H = 1, ratio = 1.294, tx = 0, ty = 0, z = 1, turn = 0; // 쪽의 크기, 위치, 확대

/* ---------- 도구 ---------- */
const FIRST = { pen: "#1a2040", hl: "#ffe14d" }; // 늘 있는 첫 번째 색. 나머지 세 칸(mine)은 쓰는 사람이 바꿉니다
const RANGE = { pen: [0.7, 14], hl: [5, 60], er: [5, 90] }; // 가장 가는 것과 굵은 것. 쪽 너비를 1000으로 본 굵기
// 슬라이더 0~100. 가는 쪽을 더 촘촘하게 고를 수 있도록 같은 비율로 커집니다
const toSize = (t, v) => RANGE[t][0] * (RANGE[t][1] / RANGE[t][0]) ** (v / 100), toSlide = (t, w) => Math.round((100 * Math.log(w / RANGE[t][0])) / Math.log(RANGE[t][1] / RANGE[t][0]));
const mm = (w) => ((w * 215.9) / 1000).toFixed(w < 46 ? 1 : 0) + " mm"; // 레터 용지에 인쇄했을 때의 굵기
const DEFAULT = { tool: "hand", pen: { c: 1, size: 2.8, mine: ["#d92d3a", "#1f5fe0", "#0f8a5f"] }, hl: { c: 0, size: 20, mine: ["#8ff0a4", "#ff9ecb", "#8fd3ff"] }, er: { size: 22, whole: true }, finger: innerWidth < 600, lead: true };
let set = DEFAULT;
try { const old = JSON.parse(localStorage.getItem("score-set") || "{}"); set = { ...DEFAULT, ...old }; for (const t of ["pen", "hl", "er"]) set[t] = { ...DEFAULT[t], ...old[t] }; } catch {}
const remember = () => { try { localStorage.setItem("score-set", JSON.stringify(set)); } catch {} };
const colorOf = (t) => [FIRST[t], ...set[t].mine][set[t].c];

function drawTools() {
  const t = set.tool, o = $("#opts");
  box.querySelectorAll("[data-tool]").forEach((b) => b.setAttribute("aria-pressed", b.dataset.tool === t));
  $("#finger").setAttribute("aria-pressed", set.finger);
  stage.classList.toggle("hand", t === "hand");
  const widths = () => `<div class="sc-size"><b class="sc-dot"><i></i></b><input type="range" id="size" min="0" max="100" value="${toSlide(t, set[t].size)}" aria-label="${t === "er" ? "지우개 크기" : "굵기"}"><output for="size"></output></div>`;
  if (t === "hand") o.innerHTML = "<p>화면 양쪽 끝을 누르면 쪽이 넘어갑니다</p>";
  else if (t === "er") o.innerHTML = `<button class="sc-md" data-whole="1" aria-pressed="${set.er.whole}">한 획씩</button><button class="sc-md" data-whole="" aria-pressed="${!set.er.whole}">조금씩</button><button class="sc-md" data-clear>이 쪽 모두 지우기</button><hr>${widths()}`;
  else o.innerHTML = [FIRST[t], ...set[t].mine].map((c, i) => {
    const on = set[t].c === i, face = `<i style="--c:${c}"></i>`;
    // 고른 칸을 한 번 더 누르면 색을 바꾸는 창이 열립니다
    return i && on ? `<label class="sc-sw on">${face}<svg viewBox="0 0 24 24" aria-hidden="true"><path d="m4 20 1-5L16 4l4 4L9 19z"/></svg><input type="color" id="own" aria-label="${i}번 내 색, 누르면 바꾸기" value="${c}"></label>` : `<button class="sc-sw" data-c="${i}" aria-label="${i ? i + "번 내 색" : t === "pen" ? "검정" : "노랑"}" aria-pressed="${on}">${face}</button>`;
  }).join("") + `<hr>${widths()}`;
  showSize();
}
// 슬라이더 왼쪽 점은 지금 악보에 써질 실제 크기입니다
function showSize() {
  const t = set.tool, o = $("#size"); if (!o) return;
  const { size } = set[t], dot = $(".sc-dot i"), d = Math.min(38, Math.max(1, (size / 1000) * W * z));
  dot.style.cssText = `width:${d}px;height:${d}px;background:${t === "er" ? "transparent" : colorOf(t)}`; dot.parentElement.classList.toggle("er", t === "er");
  o.style.setProperty("--v", o.value + "%"); o.setAttribute("aria-valuetext", mm(size)); $(".sc-size output").textContent = mm(size);
}
$(".sc-tools").onclick = (e) => { const b = e.target.closest("[data-tool]"); if (b) { set.tool = b.dataset.tool; remember(); drawTools(); } };
$("#opts").onclick = (e) => {
  const b = e.target.closest("button"), d = b?.dataset; if (!b) return;
  if ("clear" in d) { if (marks().length) { change([]); toast("이 쪽 필기를 지웠습니다. 되돌리기를 누르면 살아납니다."); } return; }
  if (d.c) { set[set.tool].c = +d.c; if (+d.c && !set.told) { set.told = true; toast("한 번 더 누르면 원하는 색으로 바꿀 수 있습니다"); } }
  if ("whole" in d) set.er.whole = !!d.whole;
  remember(); drawTools();
};
$("#opts").addEventListener("input", (e) => {
  if (e.target.id === "size") { set[set.tool].size = Math.round(toSize(set.tool, +e.target.value) * 100) / 100; showSize(); remember(); return; }
  if (e.target.id === "own") { const t = set.tool; set[t].mine = set[t].mine.map((c, i) => (i === set[t].c - 1 ? e.target.value : c)); e.target.parentElement.querySelector("i").style.setProperty("--c", e.target.value); showSize(); remember(); }
});
$("#finger").onclick = () => { set.finger = !set.finger; remember(); drawTools(); toast(set.finger ? "손가락으로 씁니다. 두 손가락으로 옮기거나 확대하세요." : "펜으로만 씁니다. 손가락으로 넘기거나 확대하세요."); };

/* ---------- 기기에 저장하기 ---------- */
let db = null;
const ready = new Promise((ok) => {
  try {
    const r = indexedDB.open("score", 1);
    r.onupgradeneeded = () => { r.result.createObjectStore("files"); r.result.createObjectStore("ink"); };
    r.onsuccess = () => { db = r.result; ok(); };
    r.onerror = () => ok();
  } catch { ok(); }
});
const ask = (store, mode, f) => new Promise((ok, no) => { if (!db) return ok(undefined); const t = db.transaction(store, mode), r = f(t.objectStore(store)); t.oncomplete = () => ok(r.result); t.onerror = t.onabort = () => no(t.error); });
const load = (store, key) => ask(store, "readonly", (s) => s.get(key)).catch(() => undefined);
let warned = false;
const save = (store, key, v) => ask(store, "readwrite", (s) => s.put(v, key)).catch(() => { if (!warned) { warned = true; toast("이 기기에 저장하지 못했습니다. 저장 공간을 확인해 주세요."); } });

/* ---------- 악보 ---------- */
let doc = null, page = 0, ink = [], past = [], future = [];
const marks = () => ink[page] || [];
const persist = () => { save("ink", doc.id, ink); if (mine.at && !mine.changed) { mine.changed = true; save("ink", "mine " + doc.id, mine); drawLead(); } };
function change(list, before = marks()) {
  past.push([page, before]); if (past.length > 200) past.shift();
  future = []; ink[page] = list; redraw(); buttons(); persist();
}
function step(from, to) {
  const last = from.pop(); if (!last) return;
  to.push([last[0], ink[last[0]] || []]);
  ink[last[0]] = last[1];
  if (last[0] !== page) go(last[0]); else redraw();
  buttons(); persist();
}
$("#undo").onclick = () => step(past, future);
$("#redo").onclick = () => step(future, past);
function buttons() {
  $("#undo").disabled = !past.length; $("#redo").disabled = !future.length;
  $("#prev").disabled = page === 0; $("#next").disabled = !doc || page >= doc.count - 1;
  $(".sc-nav").hidden = $("#sc-send").hidden = !doc; wake();
  $("#count").textContent = doc ? `${page + 1} / ${doc.count}` : "";
}

/* ---------- 악보 받기 ---------- */
// 한 번 연 악보는 기기에 두어 바로 열리고 인터넷이 없어도 보입니다. 최근 30개만 남기고, 필기는 지우지 않습니다
const KEEP = 30, mem = new Map(), drive = (id) => `https://drive.google.com/file/d/${id}/view`;
const call = async (query, options) => (await fetch(CONFIG.saveUrl + query, { signal: AbortSignal.timeout(90000), ...options })).json();
class Trouble extends Error {}
async function receive(id, have = "") {
  let a;
  try { a = await call(`?score=${encodeURIComponent(id)}&have=${have}`); }
  catch { throw new Trouble(navigator.onLine === false ? "인터넷이 연결되어 있지 않습니다. 한 번 연 악보만 인터넷 없이 볼 수 있습니다." : "악보를 받지 못했습니다. 잠시 뒤 다시 열어 주세요."); }
  if (!a.ok) throw new Trouble(a.error || "악보를 받지 못했습니다.");
  if (a.same) return null;
  const bin = atob(a.data), bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  const file = { bytes, at: a.at };
  mem.clear(); mem.set(id, file); await save("files", id, file); recent(id);
  return file;
}
const kept = async (id) => { await ready; return mem.get(id) || (await load("files", id)); };
function recent(id) {
  try {
    const list = [id, ...JSON.parse(localStorage.getItem("scores") || "[]").filter((x) => x !== id)];
    for (const old of list.splice(KEEP)) ask("files", "readwrite", (s) => s.delete(old)).catch(() => {});
    localStorage.setItem("scores", JSON.stringify(list));
  } catch {}
}

let pdfjs;
async function readPdf(bytes) {
  if (!pdfjs) { const lib = await import(PDFJS + "pdf.min.mjs"); lib.GlobalWorkerOptions.workerSrc = PDFJS + "pdf.worker.min.mjs"; pdfjs = lib; }
  const pdf = await pdfjs.getDocument({ data: bytes.slice(), isEvalSupported: false, cMapUrl: CDN + "cmaps/", cMapPacked: true, standardFontDataUrl: CDN + "standard_fonts/" }).promise;
  return { count: pdf.numPages, close: () => pdf.destroy(), size: async (i) => { const v = (await pdf.getPage(i + 1)).getViewport({ scale: 1 }); return [v.width, v.height]; },
    draw: async (i, canvas) => { const p = await pdf.getPage(i + 1), v = p.getViewport({ scale: 1 }); await p.render({ canvasContext: canvas.getContext("2d"), viewport: p.getViewport({ scale: canvas.width / v.width }) }).promise; } };
}

/* ---------- 열고 닫기 ---------- */
let visit = 0;
const NOBODY = { at: "", ink: [] };
let lead = NOBODY, mine = {}; // 공유된 인도자 필기, 이 기기에서 공유한 때 { at, changed }
function say(text, id) {
  const e = $("#sc-msg"); e.hidden = !text; e.textContent = text || "";
  if (text && id) { const a = document.createElement("a"); a.href = drive(id); a.target = "_blank"; a.rel = "noopener noreferrer"; a.textContent = "Drive에서 열기"; e.append(a); }
}
function shut() { visit++; stop(); clearTimeout(wait); turn++; doc?.close(); doc = null; ink = []; lead = NOBODY; mine = {}; past = []; future = []; cache.clear(); fingers.clear(); g = null; paper.hidden = true; paper.querySelector(".pic")?.remove(); $("#sc-toast").hidden = true; if ($("#sc-share").open) $("#sc-share").close(); buttons(); drawLead(); }
box.addEventListener("close", shut);
async function use(id, file, at, me) {
  const source = await readPdf(file.bytes), saved = await load("ink", id), shared = await load("ink", "lead " + id), sent = await load("ink", "mine " + id);
  if (me !== visit) return source.close();
  stop(); doc?.close(); doc = { id, ...source }; ink = saved || []; lead = shared || NOBODY; mine = sent || {}; past = []; future = []; cache.clear();
  paper.hidden = false; say(""); await go(at);
}
export async function open(id, name) {
  shut();
  const me = visit;
  $("#sc-name").textContent = name; drawTools(); say("악보를 불러오는 중입니다");
  setTimeout(() => { if (me === visit && !doc && $("#sc-msg").textContent === "악보를 불러오는 중입니다") say("처음 여는 악보는 10초쯤 걸립니다. 다음부터는 바로 열립니다."); }, 1500);
  if (!box.open) box.showModal();
  followLead(id, me);
  try {
    let file = await kept(id);
    if (file) {
      recent(id); await use(id, file, 0, me);
      // 저장해 둔 악보를 먼저 보여주고, 드라이브에서 바뀌었으면 새 악보로 바꿉니다
      const fresh = await receive(id, file.at).catch(() => null);
      if (fresh && me === visit) { while (now) await new Promise((ok) => setTimeout(ok, 300)); if (me === visit) { await use(id, fresh, page, me); toast("새로 올라온 악보로 바꿨습니다"); } }
    } else { file = await receive(id); if (me === visit) await use(id, file, 0, me); }
    navigator.storage?.persist?.().catch(() => {}); // 기기가 필기를 마음대로 지우지 않게 부탁합니다
  } catch (e) {
    if (me !== visit) return;
    if (!(e instanceof Trouble)) console.error(e);
    if (!doc) say(e instanceof Trouble ? e.message : "이 악보를 열지 못했습니다. 인터넷을 확인하고 다시 열어 주세요.", id);
  }
}
// 공유된 인도자 필기가 바뀌었는지 보고, 바뀌었으면 받아 둡니다
async function followLead(id, me) {
  await ready;
  const old = (await load("ink", "lead " + id)) || NOBODY;
  try {
    const a = await call(`?ink=${encodeURIComponent(id)}&have=${old.at}`);
    if (!a.ok || a.same) return;
    const fresh = { at: a.at, ink: a.ink };
    await save("ink", "lead " + id, fresh);
    if (me === visit && doc?.id === id) { lead = fresh; drawLead(); }
  } catch {} // 인터넷이 없으면 전에 받은 필기를 보여줍니다
}

/* ---------- 인도자 필기 공유 ---------- */
const share = $("#sc-share"), word = { get: () => { try { return localStorage.getItem("leader") || ""; } catch { return ""; } }, set: (v) => { try { localStorage.setItem("leader", v); } catch {} } };
$("#sc-send").onclick = () => {
  const shut = `<button data-close aria-label="닫기">${svg('<path d="M6 6l12 12M18 6 6 18"/>')}</button>`;
  share.innerHTML = `<form><div class="sc-th"><h2 id="sc-st" tabindex="-1" autofocus>인도자 필기 공유</h2>${shut.replace("<button", '<button type="button"')}</div><p>이 악보에 쓴 내 필기를 팀 모두에게 보여줍니다. 팀원은 보기만 할 수 있습니다. 공유하지 않은 필기는 나만 봅니다.</p>
    <label ${word.get() ? "hidden" : ""}>인도자 비밀번호<input type="password" autocomplete="off"></label><div role="alert"></div><button class="p">${mine.at ? "다시 공유하기" : "공유하기"}</button><button type="button" class="q" data-join hidden>공유된 필기를 불러와 이어 쓰기</button></form>`;
  share.querySelector("input").value = word.get();
  share.showModal();
};
share.addEventListener("click", (e) => { if (e.target === share) share.close(); else if (e.target.closest("[data-join]")) join(); });
share.addEventListener("submit", (e) => { e.preventDefault(); send(); });
let base = null; // 덮어쓰기로 한 다른 필기의 공유한 때
share.addEventListener("close", () => { base = null; share.innerHTML = ""; });
async function send() {
  const id = doc.id, me = visit, input = share.querySelector("input"), alert = share.querySelector("[role=alert]"), go = share.querySelector(".p"), text = go.textContent;
  if (!input.value.trim()) { alert.textContent = "인도자 비밀번호를 넣어 주세요."; input.focus(); return; }
  if (!mine.at && !base && !ink.some((p) => p?.length)) { alert.textContent = "아직 쓴 필기가 없습니다."; return; }
  go.disabled = true; go.textContent = "공유하는 중"; alert.textContent = "";
  const tidy = Array.from(ink, (p) => (p || []).map((s) => ({ t: s.t, c: s.c, w: s.w, p: s.p.map((v, i) => (i % 3 === 2 ? Math.round(v * 100) / 100 : Math.round(v * 1e4) / 1e4)) })));
  let a;
  try { a = await call("", { method: "POST", body: JSON.stringify({ ink: id, pages: tidy, base: base || mine.at || "", password: input.value }) }); }
  catch { a = { error: "공유하지 못했습니다. 인터넷을 확인하고 다시 눌러 주세요." }; }
  if (me !== visit) return;
  if (a.ok) {
    word.set(input.value); mine = { at: a.at }; lead = { at: a.at, ink: tidy };
    save("ink", "mine " + id, mine); save("ink", "lead " + id, lead);
    share.close(); drawLead(); toast("필기를 팀에 공유했습니다"); return;
  }
  if (!share.open) return;
  go.disabled = false; go.textContent = text;
  if (a.conflict) {
    word.set(input.value); input.closest("label").hidden = true; base = a.at;
    alert.textContent = "다른 기기에서 공유한 필기가 이미 있습니다. 내 필기로 바꾸면 그 필기는 사라집니다."; go.textContent = "내 필기로 바꾸기"; share.querySelector("[data-join]").hidden = false; return;
  }
  alert.textContent = a.error;
  if (a.password) { word.set(""); input.value = ""; input.closest("label").hidden = false; input.focus(); }
}
// 다른 기기에서 공유한 필기를 내 필기에 합쳐서 이어서 고칩니다
async function join() {
  const id = doc.id, me = visit;
  await followLead(id, me);
  if (me !== visit || !share.open) return;
  if (lead.at !== base) { share.querySelector("[role=alert]").textContent = "불러오지 못했습니다. 인터넷을 확인하고 다시 눌러 주세요."; return; }
  ink = Array.from({ length: Math.max(ink.length, lead.ink.length) }, (_, i) => [...(lead.ink[i] || []).map((s) => ({ ...s, done: true })), ...(ink[i] || [])]);
  mine = { at: lead.at, changed: true }; past = []; future = [];
  save("ink", id, ink); save("ink", "mine " + id, mine);
  share.close(); redraw(); drawLead(); buttons(); toast("불러왔습니다. 고친 뒤 다시 공유해 주세요.");
}

// 원본 PDF 내려받기. 휴대폰과 아이패드에서는 공유 창이 열려 파일이나 굿노트로 보낼 수 있습니다
export async function download(id, name, tell) {
  try {
    let file = await kept(id);
    if (!file) { tell("악보를 받는 중입니다"); file = await receive(id); }
    const pdf = new File([file.bytes], name + ".pdf", { type: "application/pdf" });
    if (matchMedia("(pointer:coarse)").matches && navigator.canShare?.({ files: [pdf] })) {
      try { await navigator.share({ files: [pdf] }); } catch (e) { if (e.name === "NotAllowedError") tell("준비됐습니다. 다운로드를 한 번 더 눌러 주세요."); else if (e.name !== "AbortError") throw e; }
      return;
    }
    const a = document.createElement("a"); a.href = URL.createObjectURL(pdf); a.download = pdf.name; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 60000);
  } catch (e) { tell(e instanceof Trouble ? e.message : "내려받지 못했습니다. 다시 눌러 주세요."); }
}

/* ---------- 화면 ---------- */
const cache = new Map(), hlC = $("#ink-hl"), inkC = $("#ink"), leadC = $("#ink-lead"), lead2 = leadC.getContext("2d"), hl2 = hlC.getContext("2d"), ink2 = inkC.getContext("2d");
const place = () => { paper.style.transform = `translate(${tx}px,${ty}px) scale(${z})`; showSize(); };
function clamp() {
  const sw = stage.clientWidth, sh = stage.clientHeight, one = (t, size, room) => (size <= room ? (room - size) / 2 : Math.min(GAP, Math.max(room - size - GAP, t)));
  tx = one(tx, W * z, sw); ty = one(ty, H * z, sh);
}
// 확대하면 그만큼 선명하게 다시 그립니다. 아이패드가 감당하는 크기를 넘지 않게 합니다
const sharp = () => Math.min((devicePixelRatio || 1) * z, Math.sqrt(9e6 / (W * H)));
const GAP = 12; // 악보와 화면 가장자리 사이
function fit() {
  const sw = stage.clientWidth - 2 * GAP, sh = stage.clientHeight - 2 * GAP;
  W = Math.min(sw, sh / ratio); if (sw < 600) W = sw; H = W * ratio;
  paper.style.width = W + "px"; paper.style.height = H + "px";
}
async function picture(i, res) {
  const w = Math.round(W * res), key = i + ":" + w;
  if (cache.has(key)) return cache.get(key);
  const c = document.createElement("canvas"); c.width = w; c.height = Math.round(H * res);
  const job = doc.draw(i, c).then(() => c);
  cache.set(key, job); job.catch(() => cache.delete(key));
  while (cache.size > (z > 1.5 ? 2 : 4)) { const old = cache.keys().next().value; if (old === key) break; cache.delete(old); }
  return job;
}
async function show() {
  const me = ++turn, d = doc, res = sharp();
  for (const c of [leadC, hlC, inkC]) { c.width = Math.round(W * res); c.height = Math.round(H * res); }
  redraw(); drawLead();
  try {
    const c = await picture(page, res);
    if (me !== turn || d !== doc) return;
    paper.querySelector(".pic")?.remove(); c.className = "pic"; paper.prepend(c);
    if (z === 1 && page + 1 < doc.count) { const [w, h] = await doc.size(page + 1); if (me === turn && Math.abs(h / w - ratio) < 0.001) picture(page + 1, res).catch(() => {}); } // 다음 쪽을 미리 그려 둡니다
  } catch (e) { if (me === turn) { console.error(e); toast("이 쪽을 그리지 못했습니다."); } }
}
async function go(i) {
  if (!doc) return;
  page = Math.min(doc.count - 1, Math.max(0, i)); stop();
  const d = doc, [w, h] = await d.size(page);
  if (d !== doc) return;
  ratio = h / w; z = 1; tx = ty = 0; fit(); clamp(); if (H > stage.clientHeight) ty = GAP; place();
  paper.querySelector(".pic")?.remove(); buttons(); await show();
}
$("#prev").onclick = () => go(page - 1);
$("#next").onclick = () => go(page + 1);
let wait;
const later = () => { clearTimeout(wait); wait = setTimeout(show, 160); };
new ResizeObserver(() => { if (!doc || !stage.clientWidth) return; fit(); clamp(); place(); later(); }).observe(stage);

/* ---------- 필기 그리기 ---------- */
// 획 하나: { t: 도구, c: 색, w: 굵기, p: [x, y, 누르는 힘, ...] }
function draw(s, from = 0, g = s.t === "hl" ? hl2 : ink2) {
  const k = g.canvas.width, p = s.p, n = p.length / 3, wide = (i) => (s.w / 1000) * k * (s.t === "hl" ? 1 : 0.45 + 0.9 * p[i * 3 + 2]);
  g.strokeStyle = g.fillStyle = s.c; g.lineCap = "round"; g.lineJoin = "round";
  const x = (i) => p[i * 3] * k, y = (i) => p[i * 3 + 1] * k;
  if (n === 1) { g.beginPath(); g.arc(x(0), y(0), wide(0) / 2, 0, 7); g.fill(); return; }
  for (let i = Math.max(1, from); i < n; i++) { // 점 사이의 가운데를 이어 부드럽게 합니다
    const a = i === 1 ? [x(0), y(0)] : [(x(i - 2) + x(i - 1)) / 2, (y(i - 2) + y(i - 1)) / 2], b = i === n - 1 && s.done ? [x(i), y(i)] : [(x(i - 1) + x(i)) / 2, (y(i - 1) + y(i)) / 2];
    g.lineWidth = (wide(i - 1) + wide(i)) / 2; g.beginPath(); g.moveTo(...a); g.quadraticCurveTo(x(i - 1), y(i - 1), ...b); g.stroke();
  }
}
function redraw() {
  hl2.clearRect(0, 0, hlC.width, hlC.height); ink2.clearRect(0, 0, inkC.width, inkC.height);
  for (const s of marks()) draw(s);
  if (now?.s) draw(now.s);
}
// 인도자 필기: 형광펜을 먼저 그려 옅게 만든 뒤 펜을 그립니다
function drawLead() {
  const other = !!lead.at && lead.at !== mine.at, some = other && lead.ink.some((p) => p?.length), on = some && set.lead, list = (on && lead.ink[page]) || [], b = $("#lead");
  b.hidden = !some; b.setAttribute("aria-pressed", set.lead);
  $("#sc-send").classList.toggle("new", !!mine.changed); $("#sc-send").setAttribute("aria-label", mine.changed ? "인도자 필기 공유, 공유한 뒤 바뀐 필기가 있음" : "인도자 필기 공유");
  lead2.globalCompositeOperation = "source-over"; lead2.clearRect(0, 0, leadC.width, leadC.height);
  for (const s of list) if (s.t === "hl") draw(s, 0, lead2);
  lead2.globalCompositeOperation = "destination-in"; lead2.fillStyle = "#0000008c"; lead2.fillRect(0, 0, leadC.width, leadC.height);
  lead2.globalCompositeOperation = "source-over";
  for (const s of list) if (s.t === "pen") draw(s, 0, lead2);
}
$("#lead").onclick = () => { set.lead = !set.lead; remember(); drawLead(); toast(set.lead ? "인도자 필기를 켰습니다" : "인도자 필기를 껐습니다"); };

/* ---------- 쓰기와 지우기 ---------- */
let now = null; // 지금 긋고 있는 것
const at = (e) => { const r = stage.getBoundingClientRect(); return [(e.clientX - r.left - tx) / z / W, (e.clientY - r.top - ty) / z / W]; };
const force = (e) => (e.pointerType === "pen" && e.pressure ? Math.min(1, e.pressure) : 0.5);
function begin(e) {
  const tool = e.buttons & 32 ? "er" : set.tool, [x, y] = at(e); // 32: 펜 뒤쪽 지우개
  if (tool === "er") { now = { id: e.pointerId, er: true, before: marks(), last: [x, y] }; ring(e); erase(x, y); return; }
  now = { id: e.pointerId, s: { t: tool, c: colorOf(tool), w: set[tool].size, p: [x, y, force(e)] } };
  draw(now.s); hold(e);
}
function move(e) {
  const list = e.getCoalescedEvents?.(), all = list?.length ? list : [e];
  if (now.er) {
    ring(e);
    for (const c of all) { const [x, y] = at(c), [a, b] = now.last, n = Math.max(1, Math.ceil(Math.hypot(x - a, y - b) / 0.006)); for (let i = 1; i <= n; i++) erase(a + ((x - a) * i) / n, b + ((y - b) * i) / n, true); now.last = [x, y]; }
    redraw(); return;
  }
  const { s } = now, p = s.p, from = p.length / 3;
  if (now.line) { const [x, y] = at(e); s.p = straight(p, x, y); redraw(); return; }
  for (const c of all) {
    const [x, y] = at(c), n = p.length, gap = Math.hypot(x - p[n - 3], y - p[n - 2]) * W * z;
    if (gap < 1) continue;
    p.push(x, y, p[n - 1] * 0.6 + force(c) * 0.4);
  }
  if (p.length / 3 > from) draw(s, from);
  if (Math.hypot(e.clientX - now.hx, e.clientY - now.hy) > 6) hold(e);
}
// 긋다가 끝에서 잠깐 멈추면 반듯한 선이 됩니다
function hold(e) {
  now.hx = e.clientX; now.hy = e.clientY; clearTimeout(now.timer);
  now.timer = setTimeout(() => { const p = now?.s?.p; if (!p || Math.hypot(p.at(-3) - p[0], p.at(-2) - p[1]) < 0.04) return; now.line = true; now.s.p = straight(p, p.at(-3), p.at(-2)); redraw(); }, 550);
}
function straight(p, x, y) {
  const [a, b] = p; if (Math.abs(y - b) < Math.abs(x - a) * 0.05) y = b;
  return Array.from({ length: 25 }, (_, i) => [a + ((x - a) * i) / 24, b + ((y - b) * i) / 24, 0.5]).flat();
}
function end() {
  if (!now) return;
  const n = now; now = null; clearTimeout(n.timer); $("#ring").hidden = true;
  if (n.er) { const after = marks(); if (after !== n.before) { ink[page] = n.before; change(after, n.before); } return; }
  n.s.done = true; n.s.p = n.s.p.map((v) => Math.round(v * 1e5) / 1e5);
  change([...marks(), n.s]);
}
function stop() { if (!now) return; const n = now; now = null; clearTimeout(n.timer); $("#ring").hidden = true; if (n.er) ink[page] = n.before; redraw(); }
function erase(x, y, quiet) {
  const r = set.er.size / 2000, out = []; let hit = false;
  for (const s of marks()) {
    const reach = r + s.w / 2000, near = (i) => { // 점 사이의 선까지 잰 거리
      const p = s.p, a = p[i], b = p[i + 1], c = p[i + 3] ?? a, d = p[i + 4] ?? b, l = (c - a) ** 2 + (d - b) ** 2, t = l ? Math.min(1, Math.max(0, ((x - a) * (c - a) + (y - b) * (d - b)) / l)) : 0;
      return Math.hypot(a + t * (c - a) - x, b + t * (d - b) - y) < reach;
    };
    let any = false; for (let i = 0; i < s.p.length && !any; i += 3) any = near(i);
    if (!any) { out.push(s); continue; }
    hit = true; if (set.er.whole) continue;
    // 조금씩: 닿은 곳만 빼고 남은 조각을 새 획으로 나눕니다
    const fine = []; for (let i = 0; i < s.p.length; i += 3) { const [a, b, f] = s.p.slice(i, i + 3), [c, d, h] = i + 3 < s.p.length ? s.p.slice(i + 3, i + 6) : [a, b, f], n = Math.max(1, Math.ceil(Math.hypot(c - a, d - b) / 0.004)); for (let j = 0; j < (i + 3 < s.p.length ? n : 1); j++) fine.push([a + ((c - a) * j) / n, b + ((d - b) * j) / n, f + ((h - f) * j) / n]); }
    let part = []; const keep = () => { if (part.length > 1) out.push({ ...s, done: true, p: part.flat() }); part = []; };
    for (const q of fine) Math.hypot(q[0] - x, q[1] - y) < reach ? keep() : part.push(q);
    keep();
  }
  if (hit) { ink[page] = out; if (!quiet) redraw(); }
}
function ring(e) { const r = stage.getBoundingClientRect(), d = (set.er.size / 1000) * W * z, o = $("#ring"); o.hidden = false; o.style.cssText = `left:${e.clientX - r.left}px;top:${e.clientY - r.top}px;width:${d}px;height:${d}px`; }

/* ---------- 펜과 손가락 ---------- */
const fingers = new Map(); let g = null, penAt = 0;
const mid = () => { const p = [...fingers.values()], r = stage.getBoundingClientRect(), n = p.length; return { x: p.reduce((a, q) => a + q.x, 0) / n - r.left, y: p.reduce((a, q) => a + q.y, 0) / n - r.top, d: n > 1 ? Math.hypot(p[0].x - p[1].x, p[0].y - p[1].y) : 0 }; };
const grab = () => { const m = mid(); g = { ...m, tx, ty, z, sx: g?.sx ?? m.x, sy: g?.sy ?? m.y, t: g?.t ?? Date.now(), many: g?.many || fingers.size > 1, far: g?.far || false }; };
stage.addEventListener("pointerdown", (e) => {
  if (!doc || (e.pointerType === "mouse" && e.button)) return;
  const pen = e.pointerType === "pen"; if (pen) penAt = Date.now();
  if (e.pointerType === "touch") {
    if (now && !now.touch) return; // 펜으로 쓰는 동안 닿은 손바닥
    if (Date.now() - penAt < 400) return;
    if (now?.touch) stop(); // 두 번째 손가락이 닿으면 쓰기를 멈추고 확대합니다
  } else if (now) return;
  try { stage.setPointerCapture(e.pointerId); } catch {}
  if (set.tool !== "hand" && (e.pointerType !== "touch" || (set.finger && !fingers.size))) {
    if (pen) { fingers.clear(); if (g) { g = null; clamp(); place(); } }
    begin(e); if (e.pointerType === "touch") { now.touch = true; fingers.set(e.pointerId, { x: e.clientX, y: e.clientY }); }
    return;
  }
  fingers.set(e.pointerId, { x: e.clientX, y: e.clientY }); paper.classList.remove("slide"); grab();
});
stage.addEventListener("pointermove", (e) => {
  if (e.pointerType === "pen") penAt = Date.now();
  if (fingers.has(e.pointerId)) fingers.set(e.pointerId, { x: e.clientX, y: e.clientY });
  if (now) { if (e.pointerId === now.id) move(e); return; }
  if (!g || !fingers.has(e.pointerId)) return;
  const m = mid();
  if (Math.hypot(m.x - g.sx, m.y - g.sy) > 8) g.far = true;
  if (fingers.size > 1 && g.d) z = Math.min(6, Math.max(0.8, (g.z * m.d) / g.d));
  tx = m.x - ((g.x - g.tx) * z) / g.z; ty = m.y - ((g.y - g.ty) * z) / g.z;
  if (z <= 1.01 && fingers.size === 1 && H <= stage.clientHeight) ty = g.ty;
  place();
});
function up(e) {
  if (now && e.pointerId === now.id) { fingers.delete(e.pointerId); e.type === "pointercancel" ? stop() : end(); return; }
  if (!fingers.delete(e.pointerId) || !g) return;
  if (fingers.size) { grab(); return; }
  const r = stage.getBoundingClientRect(), dx = e.clientX - r.left - g.sx, was = g; g = null;
  if (z < 1) z = 1;
  if (!was.many && z <= 1.01) {
    if (was.far && Math.abs(dx) > 50 && Math.abs(dx) > Math.abs(e.clientY - r.top - was.sy)) { const to = page + (dx < 0 ? 1 : -1); if (to >= 0 && to < doc.count) { go(to); return; } }
    if (!was.far && set.tool === "hand" && Date.now() - was.t < 400) { const at = was.sx / stage.clientWidth, to = page + (at > 0.7 ? 1 : at < 0.3 ? -1 : 0); if (to !== page && to >= 0 && to < doc.count) { go(to); return; } }
  }
  paper.classList.add("slide"); clamp(); place(); setTimeout(() => paper.classList.remove("slide"), 220);
  if (Math.abs(z - was.z) > 0.01 || was.many) later();
}
stage.addEventListener("pointerup", up);
stage.addEventListener("pointercancel", up);
for (const t of ["touchstart", "touchmove", "gesturestart", "contextmenu"]) stage.addEventListener(t, (e) => { if (!e.target.closest("a")) e.preventDefault(); }, { passive: false });
stage.addEventListener("wheel", (e) => {
  e.preventDefault(); const r = stage.getBoundingClientRect(), x = e.clientX - r.left, y = e.clientY - r.top;
  if (e.ctrlKey || e.metaKey) { const to = Math.min(6, Math.max(1, z * Math.exp(-e.deltaY / 200))); tx = x - ((x - tx) * to) / z; ty = y - ((y - ty) * to) / z; z = to; later(); } else { tx -= e.deltaX; ty -= e.deltaY; }
  clamp(); place();
}, { passive: false });
addEventListener("keydown", (e) => {
  if (!doc || !box.open || share.open || e.target.tagName === "INPUT") return;
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "z") { e.preventDefault(); step(...(e.shiftKey ? [future, past] : [past, future])); }
  else if (e.key === "ArrowRight" || e.key === "PageDown") go(page + 1);
  else if (e.key === "ArrowLeft" || e.key === "PageUp") go(page - 1);
});

// 휴대폰에서는 쪽 번호가 악보 위에 떠 있으므로 잠시 뒤 숨고, 화면을 건드리면 다시 나옵니다. 넓은 화면에서는 도구 막대 안에 있습니다
let nt; function wake() { const n = $(".sc-nav"); n.classList.remove("rest"); clearTimeout(nt); nt = setTimeout(() => n.classList.add("rest"), 3000); }
for (const t of ["pointerup", "pointermove", "focusin", "keydown"]) box.addEventListener(t, () => { if (!now) wake(); });

let tt; function toast(t) { const e = $("#sc-toast"); e.textContent = t; e.hidden = false; clearTimeout(tt); tt = setTimeout(() => (e.hidden = true), 2800); }

buttons();
