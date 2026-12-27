import { blocksHtml } from "./render/blocks-html.js";

const $ = (id) => document.getElementById(id);
const state = { doc: null, active: "original", mode: "single", view: "pages", urls: [], diff: null, diffCursor: -1 };

// ---- worker RPC -------------------------------------------------------------
function connect(file) {
  const worker = new Worker(new URL(file, import.meta.url), { type: "module" });
  const pending = new Map();
  let seq = 0;
  worker.onmessage = (ev) => {
    const m = ev.data;
    if (m.ready) { $("ver").textContent = `· kordoc ${m.version}`; return; }
    const p = pending.get(m.id);
    if (!p) return;
    pending.delete(m.id);
    m.ok ? p.resolve(m.result) : p.reject(new Error(m.error));
  };
  const drop = (err) => { for (const p of pending.values()) p.reject(err); pending.clear(); };
  worker.onerror = (e) => {
    const err = new Error("작업 스레드 오류: " + (e.message || "불러오지 못했습니다"));
    toast(err.message);
    drop(err);
  };
  const call = (cmd, payload, transfer = []) => new Promise((resolve, reject) => {
    pending.set(++seq, { resolve, reject });
    worker.postMessage({ id: seq, cmd, ...payload }, transfer);
  });
  return { call, stop: () => { worker.terminate(); drop(new Error("작업이 중단되었습니다. 다시 시도하세요")); } };
}
const { call } = connect("./worker.js");

// ---- ui helpers --------------------------------------------------------------
let toastTimer;
function toast(msg) {
  const t = $("toast");
  t.textContent = msg; t.hidden = false;
  clearTimeout(toastTimer); toastTimer = setTimeout(() => (t.hidden = true), 4000);
}
const busy = (on, text = "변환 중…") => { $("busy").hidden = !on; $("busytext").textContent = text; };
const tabByKey = (k) => (k === "other" ? state.doc?.other : state.doc?.tabs.find((t) => t.key === k));
const esc = (s) => String(s).replace(/[&<>]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" }[c]));
function releaseUrls() { stopPages(); state.urls.forEach(URL.revokeObjectURL); state.urls = []; }

function renderInto(el, tab) {
  if (!tab) { el.innerHTML = ""; return; }
  if (tab.error) { el.innerHTML = `<p class="error">변환하지 못했습니다: ${esc(tab.error)}</p>`; return; }
  if (tab.key === "md") { el.innerHTML = `<pre>${esc(tab.text)}</pre>`; return; }
  el.innerHTML = blocksHtml(tab.blocks, state.urls) || `<p class="muted">내용이 없습니다</p>`;
}

// ---- page view (rhwp) ----------------------------------------------------------
const hasPages = (tab) => /^hwpx?$/.test(tab.ext) && !!tab.bytes;
let pagesWorker = null; // started on first use
let pagesRun = 0;       // a newer view makes older answers void
let pagesSeen = null;
// WASM may be broken after an error, and a failed download is worth another try
function dropPagesWorker(w) { if (pagesWorker === w) pagesWorker = null; w.stop(); }
function stopPages() { pagesRun++; pagesSeen?.disconnect(); pagesSeen = null; }

async function showPages(el, tab) {
  const run = pagesRun;
  const mine = pagesWorker ??= connect("./pages-worker.js");
  const fail = (e) => {
    dropPagesWorker(mine);
    if (run !== pagesRun) return;
    state.view = "blocks"; // the structure needs no download
    showSingle();
    toast(`쪽 모양을 그리지 못해 구조로 보여 줍니다: ${e.message}`);
  };
  el.innerHTML = `<p class="muted">쪽 모양을 준비하는 중… 처음 한 번은 약 12MB를 내려받습니다. 기다리는 동안 "구조"로 볼 수 있습니다.</p>`;
  let pages;
  try { pages = await mine.call("open", { bytes: tab.bytes }); } catch (e) { return fail(e); }
  if (run !== pagesRun) return;
  $("tabnote").textContent += ` · ${pages.length}쪽`;
  el.innerHTML = "";
  el.scrollTop = 0;
  // As pictures: nothing inside a document's SVG can run or load
  const imgs = pages.map((p, i) => {
    const img = new Image(Math.round(p.width), Math.round(p.height));
    img.alt = `${i + 1}쪽`;
    el.append(img);
    return img;
  });
  // ponytail: drawn pages stay in memory, drop far ones if very long documents get heavy
  const draw = async (i) => {
    const img = imgs[i];
    if (!img || img.dataset.drawn) return;
    img.dataset.drawn = "1";
    try {
      const svg = await mine.call("page", { i });
      if (run !== pagesRun) return;
      const u = URL.createObjectURL(new Blob([svg], { type: "image/svg+xml" }));
      state.urls.push(u);
      img.src = u;
    } catch (e) { fail(e); }
  };
  pagesSeen = new IntersectionObserver((es) => {
    for (const e of es) if (e.isIntersecting) { const i = imgs.indexOf(e.target); draw(i); draw(i + 1); }
  });
  imgs.forEach((img) => pagesSeen.observe(img));
}

for (const view of ["blocks", "pages"]) $(`view-${view}`).addEventListener("click", () => { state.view = view; showSingle(); });

// ---- PDF: the browser prints the pages ------------------------------------------
// Tabs without pages of their own print the first that has them: the original HWP/HWPX, or the HWPX made from a DOCX
const printable = (tab) => (hasPages(tab) ? tab : state.doc.tabs.find(hasPages));
// The same for looking, but only for an original: a DOCX made from HWP must not pass for the HWP it came from
const viewable = (tab) => (hasPages(tab) || tab.original ? printable(tab) : undefined);
$("print").addEventListener("click", async () => {
  const shown = tabByKey(state.active), tab = printable(shown), run = pagesRun, sheets = $("sheets");
  const mine = pagesWorker ??= connect("./pages-worker.js");
  const urls = [], clear = () => { sheets.replaceChildren(); urls.forEach(URL.revokeObjectURL); };
  const say = (at) => busy(true, `쪽을 그리는 중… ${at} 인쇄 창이 열리면 대상을 "PDF로 저장"으로 고르세요.${shown.ext === "docx" ? " 한글 문서로 바꾼 모양이라 Word와 조금 다를 수 있습니다." : ""}`);
  say("처음 한 번은 약 12MB를 내려받습니다.");
  try {
    const pages = await mine.call("open", { bytes: tab.bytes });
    const sizes = [...new Set(pages.map((p) => `${p.width}px ${p.height}px`))];
    const style = document.createElement("style");
    style.textContent = sizes.map((s, i) => `@page s${i} { size: ${s}; margin: 0 }`).join("\n");
    sheets.append(style);
    for (const [i, p] of pages.entries()) {
      say(`${i + 1}/${pages.length}쪽.`);
      // rhwp draws bold letters twice, filled and outlined; a PDF would hold their text twice
      const svg = (await mine.call("page", { i })).replace(/(<text[^>]* fill="([^"]*)") stroke="\2" stroke-width="[^"]*"/g, '$1 font-weight="bold"');
      if (run !== pagesRun) return clear(); // another document or tab meanwhile
      const img = new Image();
      urls.push(img.src = URL.createObjectURL(new Blob([svg], { type: "image/svg+xml" })));
      img.style.cssText = `page: s${sizes.indexOf(`${p.width}px ${p.height}px`)}; width: ${p.width}px; height: ${p.height}px`;
      sheets.append(img);
      await img.decode();
    }
  } catch (e) {
    clear();
    dropPagesWorker(mine);
    if (run === pagesRun) showSingle(); // the page view may have used the same worker
    return toast(`PDF로 저장할 쪽을 그리지 못했습니다: ${e.message}`);
  } finally { busy(false); }
  const title = document.title;
  document.title = state.doc.base; // the file name the browser suggests
  addEventListener("afterprint", () => { document.title = title; clear(); }, { once: true });
  print();
});

// ---- HWP file (rhwp) -----------------------------------------------------------
function askHwp(el, tab) {
  el.innerHTML = (tab.failed ? `<p class="error">HWP 파일을 만들지 못했습니다: ${esc(tab.failed)}</p>` : "")
    + `<p class="muted">HWPX와 같은 내용의 HWP 파일을 만듭니다. 처음 한 번은 약 12MB를 내려받습니다.</p>`
    + `<button id="makehwp" class="btn primary" type="button"${tab.making ? " disabled" : ""}>${tab.making ? "만드는 중…" : "HWP 파일 만들기"}</button>`;
  $("makehwp").addEventListener("click", () => makeHwp(tab));
}

async function makeHwp(tab) {
  const doc = state.doc, mine = pagesWorker ??= connect("./pages-worker.js");
  const refresh = () => { if (state.doc === doc && state.active === "hwp" && state.mode === "single") showSingle(); };
  tab.making = true;
  refresh();
  try {
    const { bytes, warnings } = await mine.call("hwp", { bytes: tabByKey(tab.from).bytes }).catch((e) => { dropPagesWorker(mine); throw e; });
    Object.assign(tab, await call("hwp", { doc: doc.id, bytes, warnings }), { pending: false });
    if (state.doc === doc) buildCompareSelects();
  } catch (e) { tab.failed = e.message; }
  tab.making = false;
  refresh();
}

// ---- open --------------------------------------------------------------------
function readable(name) {
  const ok = /\.(hwp|hwpx|docx)$/i.test(name);
  if (!ok) toast("hwp, hwpx, docx 파일만 열 수 있습니다");
  return ok;
}

async function openFile(name, buffer) {
  if (!readable(name)) return;
  busy(true, `${name} 읽는 중…`);
  try {
    const doc = await call("open", { name, bytes: buffer }, [buffer]);
    releaseUrls();
    state.doc = doc; state.active = "original"; state.diff = null;
    $("empty").hidden = true; $("doc").hidden = false;
    $("docname").textContent = doc.name;
    $("docmeta").textContent = `${doc.type.toUpperCase()} · ${doc.tabs.filter((t) => !t.original && !t.pending).length}가지 형식으로 변환 · ${doc.totalMs}ms`;
    buildTabs(); buildCompareSelects();
    setMode(state.mode);
  } catch (e) {
    toast(e.message);
  } finally { busy(false); }
}

for (const b of document.querySelectorAll("[data-pick]")) b.addEventListener("click", () => $(b.dataset.pick).click());
$("file").addEventListener("change", async (e) => {
  const f = e.target.files?.[0];
  if (f) await openFile(f.name, await f.arrayBuffer());
  e.target.value = "";
});
for (const ev of ["dragenter", "dragover"]) document.addEventListener(ev, (e) => { e.preventDefault(); $("empty").classList.add("over"); });
for (const ev of ["dragleave", "drop"]) document.addEventListener(ev, (e) => { e.preventDefault(); $("empty").classList.remove("over"); });
document.addEventListener("drop", async (e) => {
  const f = e.dataTransfer?.files?.[0];
  if (f) await openFile(f.name, await f.arrayBuffer());
});

// ---- single view -------------------------------------------------------------
function buildTabs() {
  const nav = $("tabs");
  nav.innerHTML = "";
  for (const t of state.doc.tabs) {
    const b = document.createElement("button");
    b.type = "button"; b.className = "tab"; b.role = "tab"; b.dataset.key = t.key;
    b.innerHTML = esc(t.label) + (t.error ? ' <span class="err">!</span>' : "");
    b.addEventListener("click", () => { state.active = t.key; showSingle(); });
    nav.appendChild(b);
  }
}

function showSingle() {
  releaseUrls();
  const tab = tabByKey(state.active);
  for (const b of $("tabs").children) b.setAttribute("aria-selected", b.classList.toggle("on", b.dataset.key === state.active));
  const bits = [];
  if (tab.original) bits.push("원본 파일을 읽은 결과");
  else if (tab.key !== "md" && !tab.pending) bits.push("변환한 파일을 다시 읽은 결과");
  if (tab.note) bits.push(tab.note);
  if (tab.ms) bits.push(`${tab.ms}ms`);
  const paged = viewable(tab), pages = state.view === "pages" && !!paged;
  if (tab.ext === "docx") bits.push(pages ? "HWPX로 바꾼 모양이라 Word와 조금 다를 수 있습니다" : paged ? "글꼴과 배치는 \"쪽 모양\"에서 보세요" : "쪽 모양은 Word에서 확인하세요");
  else if (pages && !tab.original) bits.push("한글에서 연 쪽 나눔과 조금 다를 수 있습니다");
  $("views").hidden = !paged;
  $("print").hidden = !printable(tab);
  $("view-blocks").classList.toggle("on", !pages);
  $("view-pages").classList.toggle("on", pages);
  $("tabnote").textContent = bits.join(" · ");
  const dl = $("download");
  dl.disabled = !tab.bytes;
  dl.textContent = `내려받기 (.${tab.ext})`;
  const w = $("warnings");
  w.hidden = !(tab.warnings && tab.warnings.length);
  w.innerHTML = (tab.warnings || []).slice(0, 8).map((x) => `<li>${esc(x)}</li>`).join("");
  $("pane").classList.toggle("pages", pages);
  tab.pending ? askHwp($("pane"), tab) : pages ? showPages($("pane"), paged) : renderInto($("pane"), tab);
}

$("download").addEventListener("click", () => {
  const tab = tabByKey(state.active);
  if (!tab?.bytes) return;
  const a = document.createElement("a");
  a.href = URL.createObjectURL(new Blob([tab.bytes], { type: tab.mime || "application/octet-stream" }));
  a.download = tab.original ? state.doc.name : `${state.doc.base}.${tab.ext}`;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 2000);
});

// ---- compare view ------------------------------------------------------------
const comparable = () => [...state.doc.tabs, ...(state.doc.other ? [state.doc.other] : [])].filter((t) => t.blocks && !t.error);

function buildCompareSelects() {
  const kept = state.mode === "compare" ? [$("left").value, $("right").value] : []; // an HWP file may arrive during a comparison
  const opts = comparable().map((t) => `<option value="${t.key}">${esc(t.label)}</option>`).join("");
  $("left").innerHTML = opts; $("right").innerHTML = opts;
  const c = comparable();
  const pick = (k, i) => (c.find((t) => t.key === k) ?? c[i] ?? c[0])?.key ?? "";
  $("left").value = pick(kept[0], 0);
  $("right").value = pick(kept[1], 1);
}

// A second file, such as a later version of the document; it only takes part in the comparison
$("other").addEventListener("change", async (e) => {
  const f = e.target.files?.[0], doc = state.doc;
  e.target.value = "";
  if (!f || !readable(f.name)) return;
  busy(true, `${f.name} 읽는 중…`);
  try {
    const bytes = await f.arrayBuffer();
    doc.other = await call("other", { doc: doc.id, name: f.name, bytes }, [bytes]);
    if (state.doc !== doc) return;
    buildCompareSelects();
    $("left").value = "original"; $("right").value = "other";
    await showCompare();
  } catch (err) { toast(`${f.name}: ${err.message}`); } finally { busy(false); }
});

// The block or table cell a line came from; the one around it if that is not drawn by itself
function placeIn(pane, at) {
  for (; at; at = at.slice(0, Math.max(0, at.lastIndexOf(".")))) {
    const el = $(pane).querySelector(`[data-i="${at}"]`);
    if (el) return el;
  }
  return null;
}

async function showCompare() {
  releaseUrls();
  const a = $("left").value, b = $("right").value;
  renderInto($("paneL"), tabByKey(a));
  renderInto($("paneR"), tabByKey(b));
  $("stats").innerHTML = "";
  state.diff = null; state.diffCursor = -1;
  if (!a || !b) return;
  try {
    const d = await call("diff", { a, b });
    state.diff = d;
    const s = d.stats;
    $("stats").innerHTML =
      `<span class="chip">같음 ${s.unchanged}</span>` +
      `<span class="chip modified">달라짐 ${s.modified}</span>` +
      `<span class="chip removed">왼쪽만 ${s.removed}</span>` +
      `<span class="chip added">오른쪽만 ${s.added}</span>`;
    for (const p of d.pairs) {
      if (p.type === "unchanged") continue;
      placeIn("paneL", p.a)?.classList.add(p.type);
      placeIn("paneR", p.b)?.classList.add(p.type);
    }
    $("next").disabled = !(s.modified + s.removed + s.added);
  } catch (e) { toast(e.message); }
}

$("left").addEventListener("change", showCompare);
$("right").addEventListener("change", showCompare);

$("next").addEventListener("click", () => {
  const changes = (state.diff?.pairs || []).filter((p) => p.type !== "unchanged");
  if (!changes.length) return;
  state.diffCursor = (state.diffCursor + 1) % changes.length;
  const p = changes[state.diffCursor];
  document.querySelectorAll(".focus").forEach((el) => el.classList.remove("focus"));
  syncing = true; // each pane goes to its own place
  requestAnimationFrame(() => (syncing = false));
  const before = state.diff.pairs.slice(0, state.diff.pairs.indexOf(p));
  for (const [pane, side] of [["paneL", "a"], ["paneR", "b"]]) {
    // On one side only: the other pane shows the last place before it that both have
    const el = placeIn(pane, p[side] ?? before.findLast((q) => q.a && q.b)?.[side]);
    if (el) { if (p[side]) el.classList.add("focus"); $(pane).scrollTop += el.getBoundingClientRect().top - $(pane).getBoundingClientRect().top - 40; }
  }
});

// Scroll the two panes together, proportionally
let syncing = false;
for (const [from, to] of [["paneL", "paneR"], ["paneR", "paneL"]]) {
  $(from).addEventListener("scroll", () => {
    if (syncing) return;
    syncing = true;
    const f = $(from), t = $(to);
    const ratio = f.scrollTop / Math.max(1, f.scrollHeight - f.clientHeight);
    t.scrollTop = ratio * (t.scrollHeight - t.clientHeight);
    requestAnimationFrame(() => (syncing = false));
  });
}

// ---- mode switch ---------------------------------------------------------------
function setMode(mode) {
  state.mode = mode;
  $("mode-single").classList.toggle("on", mode === "single");
  $("mode-compare").classList.toggle("on", mode === "compare");
  $("single").hidden = mode !== "single";
  $("compare").hidden = mode !== "compare";
  if (!state.doc) return;
  mode === "single" ? showSingle() : showCompare();
}
$("mode-single").addEventListener("click", () => setMode("single"));
$("mode-compare").addEventListener("click", () => setMode("compare"));
