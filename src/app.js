import { blocksHtml } from "./render/blocks-html.js";

const $ = (id) => document.getElementById(id);
const state = { doc: null, active: "original", mode: "single", view: "pages", compareView: "pages", urls: [], diff: null, diffCursor: -1, editing: null, dirty: false };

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
  clearTimeout(toastTimer); toastTimer = setTimeout(() => (t.hidden = true), Math.max(4000, msg.length * 120));
}
const turn = (id, on) => $(id).setAttribute("aria-pressed", $(id).classList.toggle("on", on)); // one choice in a row of them
const busy = (on, text = "변환 중…") => { $("busy").hidden = !on; $("busytext").textContent = text; };
const tabByKey = (k) => (k === "other" ? state.doc?.other : state.doc?.tabs.find((t) => t.key === k));
const esc = (s) => String(s).replace(/[&<>]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" }[c]));
function releaseUrls() { stopPages(); state.urls.forEach(URL.revokeObjectURL); state.urls = []; }

function renderInto(el, tab) {
  if (!tab) { el.innerHTML = ""; return; }
  if (tab.error) { el.innerHTML = `<p class="error">변환하지 못했습니다: ${esc(tab.error)}</p>`; return; }
  el.innerHTML = blocksHtml(tab.blocks, state.urls) || `<p class="muted">내용이 없습니다</p>`;
}

// ---- page view (rhwp) ----------------------------------------------------------
const hasPages = (tab) => /^hwpx?$/.test(tab.ext) && !!tab.bytes;
let pagesWorker = null; // started on first use
let pagesRun = 0;       // a newer view makes older answers void
let pagesSeen = [];
let overlay = null;     // both documents over each other: { l, r, pages, pairs, at }
let opened = null;      // the pages on screen: { tab, worker, imgs, lay }
// WASM may be broken after an error, and a failed download is worth another try
function dropPagesWorker(w) { if (pagesWorker === w) pagesWorker = null; w.stop(); }
function stopPages() { pagesRun++; pagesSeen.forEach((o) => o.disconnect()); pagesSeen = []; opened = null; }

async function showPages(el, tab) {
  const drawn = await drawPages(el, () => pageBytes(tab), ' 기다리는 동안 "구조"로 볼 수 있습니다.', (e) => {
    if (state.editing) setEditing(false);
    state.view = "blocks"; // the structure needs no download
    showSingle();
    toast(`쪽 모양을 그리지 못해 구조로 보여 줍니다: ${e.message}`);
  });
  if (!drawn) return;
  $("tabnote").textContent += ` · ${drawn.imgs.length}쪽`;
  opened = { tab, ...drawn };
  $("edit").disabled = $("edit").hidden;
}

// The pages of a file into an element, or undefined if that failed or something else is shown meanwhile.
// right: beside another document that stays open
async function drawPages(el, getBytes, meanwhile, onFail, right = false) {
  const run = pagesRun;
  const mine = pagesWorker ??= connect("./pages-worker.js");
  const fail = (e) => {
    if (run !== pagesRun) return; // about pages no longer wanted; the worker may serve others by now
    dropPagesWorker(mine);
    onFail(e);
  };
  el.innerHTML = `<p class="muted">쪽 모양을 준비하는 중… 처음 한 번은 약 12MB를 내려받습니다.${meanwhile}</p>`;
  let pages;
  try {
    const bytes = await getBytes();
    if (run !== pagesRun) return;
    pages = await mine.call("open", { bytes, right });
  } catch (e) { return fail(e); }
  if (run !== pagesRun) return;
  el.innerHTML = "";
  el.scrollTop = 0;
  // As pictures: nothing inside a document's SVG can run or load
  const imgs = [];
  // ponytail: drawn pages stay in memory, drop far ones if very long documents get heavy
  const draw = (i) => {
    const img = imgs[i];
    if (img && !img.dataset.drawn) { img.dataset.drawn = "1"; img.drawing = paint(img, i); }
    return img?.drawing;
  };
  const paint = async (img, i) => {
    try {
      const svg = await mine.call("page", { i, right });
      if (run !== pagesRun) return;
      const u = URL.createObjectURL(new Blob([svg], { type: "image/svg+xml" }));
      state.urls.push(u);
      img.src = u;
    } catch (e) { fail(e); }
  };
  const seen = new IntersectionObserver((es) => {
    for (const e of es) if (e.isIntersecting) { const i = imgs.indexOf(e.target); draw(i); draw(i + 1); }
  });
  pagesSeen.push(seen);
  // Again after a change to the document: old pictures stay until the new ones are drawn
  const lay = (sizes) => {
    while (imgs.length > sizes.length) imgs.pop().remove();
    sizes.forEach((p, i) => {
      if (!imgs[i]) { imgs[i] = new Image(); imgs[i].alt = `${i + 1}쪽`; el.append(imgs[i]); }
      const img = imgs[i];
      img.width = Math.round(p.width); img.height = Math.round(p.height);
      img.width0 = p.width; img.height0 = p.height; // as img.width tells the size on screen
      delete img.dataset.drawn;
      seen.unobserve(img); seen.observe(img); // reports the visible ones once more
    });
  };
  lay(pages);
  return { worker: mine, imgs, lay, draw };
}

for (const view of ["blocks", "pages"]) $(`view-${view}`).addEventListener("click", () => { state.view = view; showSingle(); });

// ---- PDF: the browser prints the pages ------------------------------------------
// Tabs without pages of their own print the first that has them: the HWPX made from an original DOCX
const printable = (tab) => (hasPages(tab) ? tab : state.doc.tabs.find(hasPages));
// A DOCX made from HWP must not pass for the HWP it came from: its pages are drawn from that very file, by way of HWPX
const madeDocx = (tab) => tab.ext === "docx" && !tab.original && !!tab.bytes;
const viewable = (tab) => (madeDocx(tab) ? tab : hasPages(tab) || tab.original ? printable(tab) : undefined);
const pageBytes = (tab) => (hasPages(tab) ? tab.bytes : (tab.original && printable(tab)?.bytes) || call("pages", { key: tab.key }));
$("print").addEventListener("click", async () => {
  const shown = tabByKey(state.active), tab = viewable(shown) ?? printable(shown), run = pagesRun, sheets = $("sheets");
  const mine = pagesWorker ??= connect("./pages-worker.js");
  const urls = [], clear = () => { sheets.replaceChildren(); urls.forEach(URL.revokeObjectURL); };
  const say = (at) => busy(true, `쪽을 그리는 중… ${at} 인쇄 창이 열리면 대상을 "PDF로 저장"으로 고르세요.${shown.ext === "docx" ? " 한글 문서로 바꾼 모양이라 Word와 조금 다를 수 있습니다." : ""}`);
  say("처음 한 번은 약 12MB를 내려받습니다.");
  try {
    const pages = await mine.call("open", { bytes: await pageBytes(tab) });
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

// ---- small corrections (rhwp) ----------------------------------------------------
// The text of one paragraph is changed in an ordinary text field, which leaves typing Korean to the browser.
// Nothing here touches the open document: the result opens as a new one, through the same steps as any file.
function setEditing(on) {
  state.editing = on ? opened : null;
  state.dirty = false;
  document.body.classList.toggle("editing", on);
  $("editbar").hidden = !on;
  $("replace").reset();
  $("undo").disabled = $("editdone").disabled = true;
  closeBox();
}
const closeBox = () => { $("editbox")?.remove(); };
function changed(pages, any = true, back = any) {
  state.editing.lay(pages);
  state.dirty = any;
  $("undo").disabled = !back;
  $("editdone").disabled = !any;
}
// One at a time, in order. An error leaves the document as it was, unless rhwp itself has stopped.
let editQueue = Promise.resolve();
const queued = (fn) => (editQueue = editQueue.then(async () => {
  if (!state.editing) return;
  try { await fn(state.editing.worker.call); } catch (e) { toast(`고치지 못했습니다: ${e.message}`); }
}));
const commitBox = () => {
  const box = $("editbox");
  if (!box) return;
  const { at, before } = box, text = box.elements.text.value;
  closeBox();
  if (text !== before) queued(async (ask) => changed(await ask("edit", { at, text })));
};

$("edit").addEventListener("click", () => { if (opened) setEditing(true); });
$("pane").addEventListener("click", (e) => {
  if (!state.editing || e.target.closest("#editbox")) return;
  commitBox();
  const i = state.editing.imgs.indexOf(e.target);
  if (i < 0) return;
  const img = e.target, r = img.getBoundingClientRect(), k = img.getAttribute("width") / r.width, x = e.clientX - r.left, y = e.clientY - r.top; // narrow screens shrink the page
  queued(async (ask) => {
    const hit = await ask("hit", { i, x: x * k, y: y * k });
    if (!hit) return toast("머리말, 꼬리말, 각주는 눌러서 고칠 수 없습니다. 찾아 바꾸기를 쓰세요");
    closeBox();
    const box = document.createElement("form");
    box.id = "editbox"; box.at = hit.at; box.before = hit.text;
    box.innerHTML = `<textarea name="text" aria-label="이 문단의 글" rows="${Math.min(8, 2 + Math.floor(hit.text.length / 32))}"></textarea>
      <div><small>Enter 적용 · Shift+Enter 줄 바꿈</small><button class="btn" type="button">취소</button><button class="btn primary">적용</button></div>`;
    const field = box.elements.text;
    field.value = hit.text;
    const pane = $("pane"), w = Math.min(440, pane.clientWidth - 16);
    box.style.width = `${w}px`;
    box.style.left = `${Math.max(8, Math.min(img.offsetLeft + x - 40, pane.clientWidth - w - 8))}px`;
    box.style.top = `${img.offsetTop + y + 14}px`;
    box.querySelector("button").addEventListener("click", closeBox);
    box.addEventListener("submit", (ev) => { ev.preventDefault(); commitBox(); });
    box.addEventListener("keydown", (ev) => {
      if (ev.isComposing) return; // Enter that only ends a Korean syllable
      if (ev.key === "Escape") closeBox();
      else if (ev.key === "Enter" && !ev.shiftKey && ev.target === field) { ev.preventDefault(); commitBox(); }
    });
    pane.append(box);
    field.focus();
    box.scrollIntoView({ block: "nearest" });
  });
});
$("replace").addEventListener("submit", (e) => {
  e.preventDefault();
  commitBox();
  const { find, to } = e.target.elements;
  if (find.value) queued(async (ask) => {
    const { count, pages } = await ask("replace", { find: find.value, text: to.value });
    if (count) changed(pages);
    toast(count ? `${count}곳을 바꿨습니다` : "찾는 글이 없습니다");
  });
});
$("undo").addEventListener("click", () => { closeBox(); queued(async (ask) => { const { left, edits, pages } = await ask("undo"); changed(pages, edits > 0, left > 0); }); });
$("editcancel").addEventListener("click", () => {
  if (state.dirty && !confirm("고친 내용을 버릴까요?")) return;
  setEditing(false);
  showSingle(); // the worker holds the changed document
});
$("editdone").addEventListener("click", () => {
  commitBox();
  queued(async (ask) => {
    const { tab } = state.editing, was = state.doc;
    const { bytes, warnings } = await ask("save", { ext: tab.ext });
    const name = `${was.base.replace(/-수정본$/, "")}-수정본.${tab.ext}`;
    if (!await openFile(name, bytes.buffer, true)) return; // still editing
    const doc = state.doc, first = doc.tabs[0];
    first.label = `수정본 (${tab.ext.toUpperCase()})`;
    first.warnings = [...(first.warnings || []), ...warnings];
    state.dirty = true; // until it is downloaded
    buildTabs(); showSingle();
    toast("수정본을 열었습니다. 내려받아야 저장됩니다");
    // The document before the change, to compare with
    try {
      const other = await call("other", { doc: doc.id, name: `고치기 전 (${tab.ext.toUpperCase()})`, bytes: tab.bytes });
      if (state.doc !== doc) return;
      doc.other = other;
      buildCompareSelects();
      if (state.mode === "single") $("right").value = "other";
    } catch { /* only the comparison is missing */ }
  });
});
addEventListener("beforeunload", (e) => { if (state.dirty) e.preventDefault(); });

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
// Phones choose files by MIME type, and most have none for HWP: such files would be greyed out
if (matchMedia("(pointer: coarse)").matches) for (const id of ["file", "other"]) $(id).removeAttribute("accept");
// KakaoTalk's own browser opens no file chooser; this address makes it hand the page to the phone's browser
if (/KAKAOTALK/i.test(navigator.userAgent)) {
  $("inapp").hidden = false;
  $("outside").href = "kakaotalk://web/openExternal?url=" + encodeURIComponent(location.href);
}

// Name and content of a chosen file, or null after telling why not.
// Phone apps may hand over a file without its extension, so the content decides then.
async function readFile(f) {
  let bytes;
  try { bytes = await f.arrayBuffer(); } catch {
    toast("파일을 읽지 못했습니다. 클라우드에 있는 파일이면 기기에 내려받은 뒤 다시 여세요");
    return null;
  }
  if (/\.(hwp|hwpx|docx)$/i.test(f.name)) return { name: f.name, bytes };
  const text = new TextDecoder("latin1").decode(bytes);
  const ext = text.startsWith("PK") ? (text.includes("Contents/content.hpf") ? "hwpx" : text.includes("word/document.xml") ? "docx" : "")
    : /^(HWP|\xd0\xcf\x11\xe0)/.test(text) && text.includes("HWP Document File") ? "hwp" : "";
  if (ext) return { name: `${f.name}.${ext}`, bytes };
  toast("hwp, hwpx, docx 파일만 열 수 있습니다");
  return null;
}

async function openFile(name, buffer, edited = false) {
  if (!edited && state.dirty && !confirm("고친 문서를 아직 내려받지 않았습니다. 버리고 다른 문서를 열까요?")) return;
  busy(true, `${name} 읽는 중…`);
  try {
    const doc = await call("open", { name, bytes: buffer }, [buffer]);
    setEditing(false);
    releaseUrls();
    state.doc = doc; state.active = "original"; state.diff = null;
    $("empty").hidden = true; $("doc").hidden = false;
    $("docname").textContent = doc.name;
    $("docmeta").textContent = `${doc.type.toUpperCase()} · ${doc.tabs.filter((t) => !t.original && !t.pending).length}가지 형식으로 변환 · ${doc.totalMs}ms`;
    buildTabs(); buildCompareSelects();
    setMode(state.mode);
    return true;
  } catch (e) {
    toast(e.message);
  } finally { busy(false); }
}

for (const b of document.querySelectorAll("[data-pick]")) b.addEventListener("click", () => $(b.dataset.pick).click());
$("file").addEventListener("change", async (e) => {
  const f = e.target.files?.[0], file = f && await readFile(f);
  if (file) await openFile(file.name, file.bytes);
  e.target.value = "";
});
for (const ev of ["dragenter", "dragover"]) document.addEventListener(ev, (e) => { e.preventDefault(); $("empty").classList.add("over"); });
for (const ev of ["dragleave", "drop"]) document.addEventListener(ev, (e) => { e.preventDefault(); $("empty").classList.remove("over"); });
document.addEventListener("drop", async (e) => {
  const f = e.dataTransfer?.files?.[0], file = f && await readFile(f);
  if (file) await openFile(file.name, file.bytes);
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
  else if (!tab.pending) bits.push("변환한 파일을 다시 읽은 결과");
  if (tab.note) bits.push(tab.note);
  if (tab.ms) bits.push(`${tab.ms}ms`);
  const paged = viewable(tab), pages = state.view === "pages" && !!paged;
  if (tab.ext === "docx") bits.push(pages ? "HWPX로 바꾼 모양이라 Word와 조금 다를 수 있습니다" : paged ? "글꼴과 배치는 \"쪽 모양\"에서 보세요" : "쪽 모양은 Word에서 확인하세요");
  else if (pages && !tab.original) bits.push("한글에서 연 쪽 나눔과 조금 다를 수 있습니다");
  $("views").hidden = !paged;
  $("print").hidden = !printable(tab);
  $("edit").hidden = !pages || paged.ext === "docx"; // a corrected DOCX would come back as HWPX
  $("edit").disabled = true; // until the pages are there
  turn("view-blocks", !pages);
  turn("view-pages", pages);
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
  state.dirty = false;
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
  const file = f && await readFile(f);
  if (!file) return;
  const { name, bytes } = file;
  busy(true, `${name} 읽는 중…`);
  try {
    doc.other = await call("other", { doc: doc.id, name, bytes }, [bytes]);
    if (state.doc !== doc) return;
    buildCompareSelects();
    $("left").value = "original"; $("right").value = "other";
    await showCompare();
  } catch (err) { toast(`${name}: ${err.message}`); } finally { busy(false); }
});

// The block or table cell a line came from; the one around it if that is not drawn by itself
function placeIn(pane, at) {
  for (; at; at = at.slice(0, Math.max(0, at.lastIndexOf(".")))) {
    const el = $(pane).querySelector(`[data-i="${at}"]`);
    if (el) return el;
  }
  return null;
}

// Both documents as pages. A DOCX is drawn by way of HWPX, made from that very file
async function comparePages(a, b, diffed) {
  const fail = (e) => {
    state.compareView = "blocks";
    showCompare(true);
    toast(`쪽 모양을 그리지 못해 글과 그림만 견줘 보여 줍니다: ${e.message}`);
  };
  const run = pagesRun, over = state.compareView === "over", marked = state.compareView === "blocks", sides = [];
  let lost = 0;
  $("paneR").innerHTML = "";
  for (const [el, tab, right] of [["paneL", a, false], ["paneR", b, true]]) { // the first one closes what was open
    const drawn = await drawPages($(el), () => pageBytes(tab), "", fail, right);
    if (!drawn || run !== pagesRun) return;
    sides.push(drawn);
  }
  if (over) {
    let pairs;
    try { pairs = await sides[0].worker.call("pair"); } catch (e) { if (run === pagesRun) fail(e); return; }
    if (run !== pagesRun) return;
    layOver(sides, pairs);
  }
  if (marked) {
    try {
      const d = await diffed;
      if (run !== pagesRun) return;
      lost = await markPages(sides, [a, b], d, run);
    } catch (e) { if (run === pagesRun) toast(`달라진 곳을 쪽에 표시하지 못했습니다: ${e.message}`); return; }
    if (run !== pagesRun) return;
  }
  $("cmpnote").textContent = [
    `왼쪽 ${sides[0].imgs.length}쪽, 오른쪽 ${sides[1].imgs.length}쪽`,
    [a, b].some((t) => t.ext === "docx") && "DOCX는 HWPX로 바꾼 모양이라 쪽 나눔이 Word와 조금 다를 수 있습니다",
    marked ? "글과 그림이 달라진 곳을 쪽 위에 표시합니다. 크기나 간격은 \"겹쳐 보기\"에서 보입니다" : over ? "글이 비슷한 쪽끼리 흑백으로 겹칩니다. 조금만 밀려도 색이 보입니다" : "달라진 곳은 \"겹쳐 보기\"와 \"차이 보기\"에서 표시합니다",
    [a, b].some((t) => t.warnings?.some((w) => w.includes("단 배치"))) && "다단 배치가 1단으로 바뀐 것은 차이로 세지 않습니다",
    lost && `${lost}곳은 쪽에서 자리를 찾지 못했습니다. "다음 차이"를 누르면 내용을 알려 줍니다`,
  ].filter(Boolean).join(" · ");
}

// The differences on the pages of both documents; how many could not be found there
async function markPages(sides, tabs, { pairs }, run) {
  const changes = pairs.filter((p) => p.type !== "unchanged");
  // On one side only: the other pane shows the last place before it that both have
  let both = null;
  const before = new Map();
  for (const p of pairs) { if (p.type !== "unchanged") before.set(p, both); if (p.a && p.b) both = p; }
  const found = await Promise.all(["a", "b"].map(async (side, n) => {
    if (!changes.length) return [];
    const pages = await sides[n].worker.call("layout", { right: n === 1 });
    return call("locate", { key: tabs[n].key, pages, places: changes.map((p) => p[side] ?? before.get(p)?.[side] ?? "") });
  }));
  if (run !== pagesRun) return 0;
  const sheets = sides.map(({ imgs }) => imgs.map((img) => {
    const sheet = document.createElement("div");
    sheet.className = "sheet";
    img.replaceWith(sheet);
    sheet.append(img);
    return sheet;
  }));
  state.marks = changes.map((p, k) => ["a", "b"].map((side, n) => {
    const { boxes, near, text } = found[n][k], own = !!p[side];
    const els = !own ? [] : boxes.map((b) => {
      const el = document.createElement("span"), img = sides[n].imgs[b.page];
      el.className = `mark ${p.type}`;
      el.title = text;
      const part = (v, whole) => `${(v / whole) * 100}%`;
      Object.assign(el.style, { left: part(b.x, img.width0), top: part(b.y, img.height0), width: part(b.w, img.width0), height: part(b.h, img.height0) });
      sheets[n][b.page].append(el);
      return el;
    });
    const at = boxes[0] ?? near;
    return { els, text, lost: own && !boxes.length, at: at && { sheet: sheets[n][at.page], y: at.y / sides[n].imgs[at.page].height0 } };
  }));
  $("next").disabled = !changes.length;
  return state.marks.filter((m) => m.some((s) => s.lost)).length;
}

function nextMark() {
  state.diffCursor = (state.diffCursor + 1) % state.marks.length;
  document.querySelectorAll(".focus").forEach((el) => el.classList.remove("focus"));
  syncing = true; // each pane goes to its own place
  requestAnimationFrame(() => (syncing = false));
  const now = state.marks[state.diffCursor];
  now.forEach(({ els, at }, n) => {
    els.forEach((el) => el.classList.add("focus"));
    if (at) $(n ? "paneR" : "paneL").scrollTop = at.sheet.offsetTop + at.y * at.sheet.offsetHeight - 80;
  });
  const lost = now.filter((s) => s.lost);
  if (lost.length) toast(`쪽에서 자리를 찾지 못한 차이입니다: ${lost.map((s) => s.text.slice(0, 80)).join(" → ")}`);
}

// Each page of the left document with the one on the right that says the same laid over it; the style sheet colours them
function layOver([l, r], pairs) {
  const pages = pairs.map(([i, j]) => {
    const page = document.createElement("div");
    page.className = "over";
    for (const [side, img] of [["l", l.imgs[i]], ["r", r.imgs[j]]]) if (img) {
      const s = document.createElement("span");
      s.className = side;
      s.append(img);
      page.append(s);
    }
    return page;
  });
  // Say which pages these are where the numbers differ
  $("paneL").replaceChildren(...pages.flatMap((page, k) => {
    const [i, j] = pairs[k];
    if (i === j) return [page];
    const p = document.createElement("p");
    p.className = "pair";
    p.textContent = i === null ? `오른쪽에만 있는 쪽 (${j + 1}쪽)` : j === null ? `왼쪽에만 있는 쪽 (${i + 1}쪽)` : `왼쪽 ${i + 1}쪽 · 오른쪽 ${j + 1}쪽`;
    return [p, page];
  }));
  overlay = { l, r, pages, pairs, at: -1 };
  $("next").disabled = false;
}

// At half size, so that the smoothing of edges does not count
async function looksSame(a, b) {
  if (!a || !b || a.width !== b.width || a.height !== b.height) return false;
  const w = a.width >> 1, h = a.height >> 1;
  const [x, y] = await Promise.all([a, b].map(async (img) => {
    await img.decode();
    const c = new OffscreenCanvas(w, h).getContext("2d", { willReadFrequently: true });
    c.fillStyle = "#fff"; c.fillRect(0, 0, w, h); c.drawImage(img, 0, 0, w, h);
    return c.getImageData(0, 0, w, h).data;
  }));
  let far = 0;
  for (let i = 0; i < x.length; i++) if (Math.abs(x[i] - y[i]) > 60 && ++far > 3) return false;
  return true;
}

// Pages are drawn as the search gets to them
async function nextOver() {
  const { l, r, pages, pairs, at } = overlay, run = pagesRun;
  $("next").disabled = true;
  try {
    for (let n = 1; n <= pages.length; n++) {
      const k = (at + n) % pages.length, [i, j] = pairs[k];
      if (n > 3) busy(true, `모양이 다른 쪽을 찾는 중… ${k + 1}/${pages.length}쪽`);
      await Promise.all([l.draw(i), r.draw(j)]);
      if (run !== pagesRun) return;
      const same = await looksSame(l.imgs[i], r.imgs[j]);
      if (run !== pagesRun) return;
      if (same) continue;
      overlay.at = k;
      $("paneL").scrollTop = (i === j ? pages[k] : pages[k].previousSibling).offsetTop;
      return;
    }
    toast("모양이 다른 쪽이 없습니다");
  } catch (e) {
    if (run === pagesRun) toast(`쪽을 견주지 못했습니다: ${e.message}`);
  } finally {
    busy(false);
    if (run === pagesRun) $("next").disabled = false;
  }
}
for (const view of ["blocks", "pages", "over"]) $(`cmp-${view}`).addEventListener("click", () => { state.compareView = view; showCompare(); });

// flat: the text and pictures only, for when the pages cannot be drawn
async function showCompare(flat = false) {
  releaseUrls();
  const a = $("left").value, b = $("right").value, run = pagesRun, pages = !flat && !!a && !!b, marked = state.compareView === "blocks", over = pages && state.compareView === "over";
  turn("cmp-blocks", marked);
  turn("cmp-pages", !marked && !over);
  turn("cmp-over", over);
  $("next").hidden = !marked && !over;
  $("next").disabled = true;
  $("legend").hidden = !marked;
  $("legendover").hidden = !over;
  $("paneR").hidden = over;
  document.querySelector(".split").classList.toggle("one", over);
  $("cmpnote").hidden = !pages;
  $("cmpnote").textContent = "";
  for (const el of ["paneL", "paneR"]) { $(el).classList.toggle("pages", pages); $(el).scrollTop = 0; }
  state.diff = state.marks = null; state.diffCursor = -1;
  const diffed = a && b ? call("diff", { a, b }) : null;
  if (pages) comparePages(tabByKey(a), tabByKey(b), diffed);
  else {
    renderInto($("paneL"), tabByKey(a));
    renderInto($("paneR"), tabByKey(b));
  }
  $("stats").innerHTML = "";
  if (!a || !b) return;
  try {
    const d = await diffed;
    if (run !== pagesRun) return; // another choice meanwhile
    state.diff = d;
    const s = d.stats;
    $("stats").innerHTML =
      `<span class="chip">같음 ${s.unchanged}</span>` +
      `<span class="chip modified">달라짐 ${s.modified}</span>` +
      `<span class="chip removed">왼쪽만 ${s.removed}</span>` +
      `<span class="chip added">오른쪽만 ${s.added}</span>`;
    if (!pages) for (const p of d.pairs) {
      if (p.type === "unchanged") continue;
      placeIn("paneL", p.a)?.classList.add(p.type);
      placeIn("paneR", p.b)?.classList.add(p.type);
    }
    if (!pages) $("next").disabled = !(s.modified + s.removed + s.added);
  } catch (e) { toast(e.message); }
}

for (const side of ["left", "right"]) $(side).addEventListener("change", () => showCompare());

$("next").addEventListener("click", () => {
  if (state.compareView === "over") return nextOver();
  if (state.marks) return nextMark();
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

// Scroll the two panes together: page by page, or proportionally
function follow(f, t) {
  const from = f.querySelectorAll(":scope > :is(img, .sheet)"), to = t.querySelectorAll(":scope > :is(img, .sheet)");
  if (!f.classList.contains("pages") || !from.length || !to.length) {
    const ratio = f.scrollTop / Math.max(1, f.scrollHeight - f.clientHeight);
    return ratio * (t.scrollHeight - t.clientHeight);
  }
  const i = Math.max(0, [...from].findLastIndex((p) => p.offsetTop <= f.scrollTop)), page = to[Math.min(i, to.length - 1)];
  return page.offsetTop + ((f.scrollTop - from[i].offsetTop) / from[i].offsetHeight) * page.offsetHeight;
}
let syncing = false;
for (const [from, to] of [["paneL", "paneR"], ["paneR", "paneL"]]) {
  $(from).addEventListener("scroll", () => {
    if (syncing) return;
    syncing = true;
    $(to).scrollTop = follow($(from), $(to));
    requestAnimationFrame(() => (syncing = false));
  });
}

// ---- mode switch ---------------------------------------------------------------
function setMode(mode) {
  state.mode = mode;
  turn("mode-single", mode === "single");
  turn("mode-compare", mode === "compare");
  $("single").hidden = mode !== "single";
  $("compare").hidden = mode !== "compare";
  if (!state.doc) return;
  mode === "single" ? showSingle() : showCompare();
}
$("mode-single").addEventListener("click", () => setMode("single"));
$("mode-compare").addEventListener("click", () => setMode("compare"));
