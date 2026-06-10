/* ============================================================
   Starmark app
   ============================================================ */
"use strict";

const $ = (id) => document.getElementById(id);

const App = {
  engine: null,
  fileBuffer: null,
  fileName: "",
  entities: new Map(),     // id -> entity
  nextEntityId: 1,
  view: "preview",
  lastDismissed: null,

  settings: {
    includeAux: true,
    scrub: true,
    ner: false,
    customTerms: [],
  },
};

const CATEGORY_META = {
  person:  { label: "Personal names",    swatch: "var(--hl-person)",  anon: (n) => `Individual ${n}` },
  company: { label: "Companies & firms", swatch: "var(--hl-company)", anon: (n) => `Company ${alpha(n)}` },
  amount:  { label: "Figures & amounts", swatch: "var(--hl-amount)",  anon: (n) => `Amount ${n}` },
  address: { label: "Addresses",         swatch: "var(--hl-address)", anon: (n) => `Address ${n}` },
  contact: { label: "Contacts & IDs",    swatch: "var(--hl-contact)", anon: (n) => `Contact ${n}` },
  manual:  { label: "Manual & custom",   swatch: "var(--hl-manual)",  anon: (n) => `Item ${n}` },
};
const CATEGORY_ORDER = ["person", "company", "amount", "address", "contact", "manual"];

function alpha(n) { // 1→A, 27→AA
  let s = "";
  while (n > 0) { n--; s = String.fromCharCode(65 + (n % 26)) + s; n = Math.floor(n / 26); }
  return s;
}
const esc = (s) => s.replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));

/* ============================================================
   Loading & scanning
   ============================================================ */

async function handleFile(file) {
  if (!file) return;
  if (!/\.docx$/i.test(file.name)) {
    toast("Only .docx files are supported. Save older .doc files as .docx in Word first.");
    return;
  }
  App.fileName = file.name;
  App.fileBuffer = await file.arrayBuffer();
  await rescan();
}

async function rescan() {
  showProgress("Reading document…", 8);
  try {
    App.engine = new DocxEngine();
    await App.engine.load(App.fileBuffer.slice(0), App.fileName, {
      includeAuxParts: App.settings.includeAux,
    });
  } catch (err) {
    hideProgress();
    toast(err.message || "Could not open this file.");
    return;
  }

  showProgress("Detecting confidential information…", 30);
  App.entities = new Map();
  App.nextEntityId = 1;

  const paras = App.engine.paragraphs;
  for (const para of paras) {
    if (!para.text.trim()) continue;
    addMatches(para.id, Detect.scanText(para.text, App.settings.customTerms));
  }

  if (App.settings.ner) {
    try {
      showProgress("Loading local name-detection model…", 40);
      await Detect.loadNER((p) => {
        if (p && p.status === "progress" && p.total) {
          const pct = Math.round((p.loaded / p.total) * 100);
          showProgress(`Downloading model — ${pct}% (one time only)…`, 40 + pct * 0.25);
        }
      });
      for (let i = 0; i < paras.length; i++) {
        const para = paras[i];
        if (para.text.trim()) addMatches(para.id, await Detect.nerScan(para.text));
        if (i % 10 === 0) showProgress("Scanning names…", 65 + (i / paras.length) * 30);
      }
    } catch {
      toast("The local model could not be loaded — continuing with rule-based detection.");
    }
  }

  showProgress("Preparing preview…", 97);
  $("dropzone").hidden = true;
  $("workspace").hidden = false;
  $("toolbarControls").hidden = false;
  $("docName").textContent = App.fileName;
  const words = paras.reduce((n, p) => n + (p.text.match(/[A-Za-z0-9]+|[\u4e00-\u9fff]/g) || []).length, 0);
  $("docStats").textContent = `${paras.length} paragraphs · ~${words.toLocaleString()} words`;
  renderAll();
  hideProgress();
}

/** merge matches for one paragraph into the global entity registry */
function addMatches(paraId, matches) {
  for (const m of matches) {
    const key = m.category + "\u0000" + m.text;
    let ent = [...App.entities.values()].find(e => e.key === key);
    if (!ent) {
      ent = {
        id: App.nextEntityId++, key, text: m.text, category: m.category,
        confidence: m.confidence, active: true, replacement: null, occurrences: [],
      };
      App.entities.set(ent.id, ent);
    }
    if (m.confidence === "high") ent.confidence = "high";
    if (!ent.occurrences.some(o => o.paraId === paraId && o.start === m.start)) {
      ent.occurrences.push({ paraId, start: m.start, end: m.end });
    }
  }
}

function addManualEntity(text) {
  text = text.trim();
  if (!text) return;
  const key = "manual\u0000" + text;
  let ent = [...App.entities.values()].find(e => e.key === key);
  if (ent) { ent.active = true; }
  else {
    ent = {
      id: App.nextEntityId++, key, text, category: "manual",
      confidence: "high", active: true, replacement: null, occurrences: [],
    };
    for (const para of App.engine.paragraphs) {
      let idx = 0;
      while ((idx = para.text.indexOf(text, idx)) !== -1) {
        ent.occurrences.push({ paraId: para.id, start: idx, end: idx + text.length });
        idx += text.length;
      }
    }
    if (!ent.occurrences.length) { toast("That text was not found in the document."); return; }
    App.entities.set(ent.id, ent);
  }
  renderAll();
  toast(`Redacted ${ent.occurrences.length} occurrence${ent.occurrences.length > 1 ? "s" : ""} of “${truncate(text, 40)}”.`);
}

const truncate = (s, n) => s.length > n ? s.slice(0, n - 1) + "…" : s;

/* ============================================================
   Replacement resolution
   ============================================================ */

function buildAnonLabels() {
  const labels = new Map();
  if (!$("anonMode").checked) return labels;
  const counters = {};
  const firstSeen = activeEntities()
    .map(e => ({ e, first: Math.min(...e.occurrences.map(o => o.paraId * 1e6 + o.start)) }))
    .sort((a, b) => a.first - b.first);
  for (const { e } of firstSeen) {
    counters[e.category] = (counters[e.category] || 0) + 1;
    labels.set(e.id, "[" + CATEGORY_META[e.category].anon(counters[e.category]) + "]");
  }
  return labels;
}

function replacementFor(ent, labels) {
  if (ent.replacement) return ent.replacement;
  if (labels.has(ent.id)) return labels.get(ent.id);
  return $("globalReplacement").value || "[***]";
}

const activeEntities = () => [...App.entities.values()].filter(e => e.active);

/** per-paragraph active occurrences, overlap-resolved (manual wins) */
function occurrencesByParagraph() {
  const map = new Map();
  for (const ent of activeEntities()) {
    for (const occ of ent.occurrences) {
      if (!map.has(occ.paraId)) map.set(occ.paraId, []);
      map.get(occ.paraId).push({ ...occ, ent });
    }
  }
  for (const [pid, occs] of map) {
    const sorted = occs.slice().sort((a, b) =>
      (a.ent.category === "manual" ? -1 : 0) - (b.ent.category === "manual" ? -1 : 0) ||
      (b.end - b.start) - (a.end - a.start));
    const kept = [];
    for (const o of sorted) {
      if (!kept.some(k => o.start < k.end && k.start < o.end)) kept.push(o);
    }
    map.set(pid, kept.sort((a, b) => a.start - b.start));
  }
  return map;
}

/* ============================================================
   Rendering
   ============================================================ */

function renderAll() {
  const occMap = occurrencesByParagraph();
  const labels = buildAnonLabels();
  $("previewPage").innerHTML = renderBlocks(App.engine.blocks, occMap, labels, "preview");
  $("finalPage").innerHTML = renderBlocks(App.engine.blocks, occMap, labels, "final");
  renderSidebar();
}

function renderBlocks(blocks, occMap, labels, mode) {
  let html = "";
  for (const b of blocks) {
    if (b.type === "para") html += renderParagraph(b.para, occMap, labels, mode);
    else if (b.type === "table") {
      html += "<table>";
      for (const row of b.rows) {
        html += "<tr>";
        for (const cell of row) html += "<td>" + renderBlocks(cell, occMap, labels, mode) + "</td>";
        html += "</tr>";
      }
      html += "</table>";
    } else if (b.type === "partBreak") {
      html += `<hr class="part-rule"><span class="part-tag">${esc(b.label)}</span>`;
    }
  }
  return html;
}

function renderParagraph(para, occMap, labels, mode) {
  const cls = [];
  if (para.style.heading) cls.push("h" + para.style.heading);
  if (para.style.align) cls.push(para.style.align);
  const occs = occMap.get(para.id) || [];
  let inner = "";
  let pos = 0;
  for (const occ of occs) {
    inner += renderPlain(para, pos, occ.start);
    const entCls = `hl hl-${occ.ent.category}${occ.ent.confidence === "low" ? " lowconf" : ""}`;
    const anchor = `data-ent="${occ.ent.id}" data-anchor="e${occ.ent.id}-${para.id}-${occ.start}"`;
    if (mode === "preview") {
      inner += `<mark class="${entCls}" ${anchor} title="${esc(CATEGORY_META[occ.ent.category].label)} — click to dismiss in sidebar">` +
               renderPlain(para, occ.start, occ.end) + `</mark>`;
    } else {
      inner += `<mark class="${entCls}" ${anchor}>` + esc(replacementFor(occ.ent, labels)) + `</mark>`;
    }
    pos = occ.end;
  }
  inner += renderPlain(para, pos, para.text.length);
  if (!inner) inner = "&nbsp;";
  return `<p${cls.length ? ` class="${cls.join(" ")}"` : ""}>${inner}</p>`;
}

/** render [from,to) of a paragraph with run formatting preserved */
function renderPlain(para, from, to) {
  if (from >= to) return "";
  let html = "";
  for (const run of para.runs) {
    const s = Math.max(from, run.start), e = Math.min(to, run.end);
    if (s >= e) continue;
    const text = esc(para.text.slice(s, e));
    const cls = [run.b && "b", run.i && "i", run.u && "u"].filter(Boolean).join(" ");
    html += cls ? `<span class="${cls}">${text}</span>` : text;
  }
  return html;
}

/* ---------- sidebar ---------- */

function renderSidebar() {
  const groupsEl = $("sidebarGroups");
  const ents = activeEntities();
  $("sidebarCount").textContent = ents.reduce((n, e) => n + e.occurrences.length, 0);
  if (!ents.length) {
    groupsEl.innerHTML = `<p class="sidebar-empty">Nothing flagged yet. Select text on the page to redact it.</p>`;
    return;
  }
  const labels = buildAnonLabels();
  let html = "";
  for (const cat of CATEGORY_ORDER) {
    const list = ents.filter(e => e.category === cat)
      .sort((a, b) => b.occurrences.length - a.occurrences.length || a.text.localeCompare(b.text));
    if (!list.length) continue;
    const meta = CATEGORY_META[cat];
    html += `<div class="group"><div class="group-head">` +
      `<span class="group-swatch" style="background:${meta.swatch}"></span>${meta.label}` +
      `<span class="group-count">${list.length}</span></div>`;
    for (const e of list) {
      const low = e.confidence === "low";
      const rep = replacementFor(e, labels);
      html += `<div class="ent${low ? " lowconf" : ""}" data-ent="${e.id}" tabindex="0" role="button" ` +
        `aria-label="Jump to ${esc(e.text)}">` +
        `<span class="ent-text">${esc(truncate(e.text, 46))}` +
        `<span class="ent-sub">×${e.occurrences.length} <span class="arrow">→</span> ${esc(truncate(rep, 28))}</span></span>` +
        `<button class="ent-btn" data-edit="${e.id}" title="Custom replacement for this item" aria-label="Edit replacement">✎</button>` +
        `<button class="ent-btn x" data-x="${e.id}" title="Don't redact this — keep it in the document" aria-label="Remove redaction">×</button>` +
        `</div>`;
      if (e._editing) {
        html += `<div class="ent-edit-row"><input type="text" data-repinput="${e.id}" ` +
          `value="${esc(e.replacement || "")}" placeholder="${esc(rep)}" spellcheck="false">` +
          `<button class="btn btn-primary btn-sm" data-repsave="${e.id}">Set</button></div>`;
      }
    }
    html += `</div>`;
  }
  groupsEl.innerHTML = html;
}

/* ============================================================
   Export
   ============================================================ */

function openExportModal() {
  const ents = activeEntities();
  const lowUnreviewed = ents.filter(e => e.confidence === "low").length;
  const total = ents.reduce((n, e) => n + e.occurrences.length, 0);
  const eng = App.engine;
  const items = [
    { ok: true, html: `<span class="mono">${total}</span> redaction${total === 1 ? "" : "s"} across <span class="mono">${ents.length}</span> unique item${ents.length === 1 ? "" : "s"} will be applied.` },
    lowUnreviewed
      ? { ok: false, html: `<span class="mono">${lowUnreviewed}</span> low-confidence item${lowUnreviewed === 1 ? "" : "s"} (marked <span style="color:var(--brass)">gold</span>) are still in the list — they will be redacted. Dismiss any false positives first.` }
      : { ok: true, html: `No unreviewed low-confidence items.` },
    App.settings.includeAux
      ? { ok: true, html: `Headers, footers, footnotes and endnotes were scanned.` }
      : { ok: false, html: `Headers, footers and footnotes were <strong>not</strong> scanned (off in Settings).` },
    App.settings.scrub
      ? { ok: true, html: `Metadata scrub is on — author fields cleared` + (eng.hasComments ? ", comments removed" : "") + (eng.hasTrackedChanges ? ", tracked changes accepted" : "") + `.` }
      : { ok: false, html: `Metadata scrub is <strong>off</strong>.` + (eng.hasComments ? " This document contains comments." : "") + (eng.hasTrackedChanges ? " This document contains tracked changes." : "") },
    { ok: true, html: `Redacted text is removed from the file itself — the export never contains it.` },
  ];
  $("checkList").innerHTML = items.map(i =>
    `<li><span class="ck ${i.ok ? "ok" : "warn"}">${i.ok ? "✓" : "!"}</span><span>${i.html}</span></li>`).join("");
  $("exportModal").showModal();
}

async function doExport() {
  $("exportModal").close();
  showProgress("Writing redacted document…", 50);
  try {
    // engine paragraphs reference live XML — reload fresh so repeat exports stay correct
    const engine = new DocxEngine();
    await engine.load(App.fileBuffer.slice(0), App.fileName, { includeAuxParts: App.settings.includeAux });
    const labels = buildAnonLabels();
    const occMap = new Map();
    for (const [pid, occs] of occurrencesByParagraph()) {
      occMap.set(pid, occs.map(o => ({ start: o.start, end: o.end, replacement: replacementFor(o.ent, labels) })));
    }
    const blob = await engine.exportRedacted(occMap, { scrub: App.settings.scrub });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = App.fileName.replace(/\.docx$/i, "") + " (redacted).docx";
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 30000);
    toast("Redacted document downloaded.");
  } catch (err) {
    toast("Export failed: " + (err.message || err));
  }
  hideProgress();
}

/* ============================================================
   UI chrome
   ============================================================ */

function showProgress(text, pct) {
  $("progress").hidden = false;
  $("progressText").textContent = text;
  $("progressFill").style.width = Math.min(100, pct) + "%";
}
function hideProgress() { $("progress").hidden = true; }

let toastTimer = null;
function toast(text, undoFn) {
  $("toastText").textContent = text;
  $("toastUndo").hidden = !undoFn;
  $("toast").hidden = false;
  $("toastUndo").onclick = () => { $("toast").hidden = true; undoFn && undoFn(); };
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { $("toast").hidden = true; }, 6000);
}

function setView(v) {
  App.view = v;
  for (const t of document.querySelectorAll(".tab")) {
    const on = t.dataset.view === v;
    t.classList.toggle("is-active", on);
    t.setAttribute("aria-selected", on);
  }
  $("previewWrap").hidden = v === "final";
  $("finalWrap").hidden = v === "preview";
  $("pages").classList.toggle("is-split", v === "split");
  $("hintBar").textContent = v === "final"
    ? "This is exactly how the exported document will read."
    : "Select any text on the page and press Redact selection to redact every occurrence.";
}

function jumpToEntity(id) {
  const mark = document.querySelector(`#previewPage mark[data-ent="${id}"]`);
  if (!mark) return;
  if (App.view === "final") setView("preview");
  mark.scrollIntoView({ behavior: "smooth", block: "center" });
  mark.classList.add("is-target");
  setTimeout(() => mark.classList.remove("is-target"), 1600);
}

function dismissEntity(id) {
  const ent = App.entities.get(id);
  if (!ent) return;
  ent.active = false;
  ent._editing = false;
  renderAll();
  toast(`“${truncate(ent.text, 36)}” will be kept in the document.`, () => {
    ent.active = true;
    renderAll();
  });
}

/* ============================================================
   Settings persistence
   ============================================================ */

function loadSettings() {
  try {
    const saved = JSON.parse(localStorage.getItem("starmark.settings") || "{}");
    Object.assign(App.settings, saved);
  } catch { /* fresh start */ }
  $("optHeaders").checked = App.settings.includeAux;
  $("optScrub").checked = App.settings.scrub;
  $("optNer").checked = App.settings.ner;
  $("customTerms").value = App.settings.customTerms.join("\n");
}

function saveSettings() {
  App.settings.includeAux = $("optHeaders").checked;
  App.settings.scrub = $("optScrub").checked;
  App.settings.ner = $("optNer").checked;
  App.settings.customTerms = $("customTerms").value
    .split("\n").map(s => s.trim()).filter(Boolean);
  localStorage.setItem("starmark.settings", JSON.stringify(App.settings));
}

/* ============================================================
   Wiring
   ============================================================ */

document.addEventListener("DOMContentLoaded", () => {
  loadSettings();

  // file intake
  const dz = $("dropzoneInner");
  dz.addEventListener("click", () => $("fileInput").click());
  dz.addEventListener("keydown", (e) => { if (e.key === "Enter" || e.key === " ") $("fileInput").click(); });
  $("fileInput").addEventListener("change", (e) => handleFile(e.target.files[0]));
  for (const ev of ["dragover", "dragenter"]) {
    document.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.add("is-drag"); });
  }
  for (const ev of ["dragleave", "drop"]) {
    document.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.remove("is-drag"); });
  }
  document.addEventListener("drop", (e) => {
    const f = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
    if (f) handleFile(f);
  });

  // tabs
  for (const t of document.querySelectorAll(".tab")) {
    t.addEventListener("click", () => setView(t.dataset.view));
  }

  // toolbar
  $("globalReplacement").addEventListener("input", renderAll);
  $("anonMode").addEventListener("change", renderAll);
  $("downloadBtn").addEventListener("click", openExportModal);
  $("exportCancel").addEventListener("click", () => $("exportModal").close());
  $("exportConfirm").addEventListener("click", doExport);

  // settings
  $("settingsBtn").addEventListener("click", () => $("settingsModal").showModal());
  $("settingsCancel").addEventListener("click", () => { $("settingsModal").close(); loadSettings(); });
  $("settingsModal").addEventListener("submit", async (e) => {
    saveSettings();
    if (App.fileBuffer) await rescan();
  });
  $("exportTerms").addEventListener("click", () => {
    const blob = new Blob([$("customTerms").value], { type: "text/plain" });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = "starmark-terms.txt";
    a.click();
  });
  $("importTerms").addEventListener("click", () => $("termsFile").click());
  $("termsFile").addEventListener("change", async (e) => {
    const f = e.target.files[0];
    if (!f) return;
    const txt = await f.text();
    const existing = $("customTerms").value.trim();
    $("customTerms").value = (existing ? existing + "\n" : "") + txt.trim();
  });

  // sidebar interactions (delegated)
  $("sidebarGroups").addEventListener("click", (e) => {
    const x = e.target.closest("[data-x]");
    if (x) { dismissEntity(+x.dataset.x); return; }
    const ed = e.target.closest("[data-edit]");
    if (ed) {
      const ent = App.entities.get(+ed.dataset.edit);
      ent._editing = !ent._editing;
      renderSidebar();
      const input = document.querySelector(`[data-repinput="${ent.id}"]`);
      if (input) input.focus();
      return;
    }
    const save = e.target.closest("[data-repsave]");
    if (save) {
      const ent = App.entities.get(+save.dataset.repsave);
      const input = document.querySelector(`[data-repinput="${ent.id}"]`);
      ent.replacement = input.value.trim() || null;
      ent._editing = false;
      renderAll();
      return;
    }
    const row = e.target.closest(".ent");
    if (row) jumpToEntity(+row.dataset.ent);
  });
  $("sidebarGroups").addEventListener("keydown", (e) => {
    if ((e.key === "Enter" || e.key === " ") && e.target.classList.contains("ent")) {
      e.preventDefault();
      jumpToEntity(+e.target.dataset.ent);
    }
  });

  // preview: click a highlight → scroll its sidebar entry into view
  $("previewPage").addEventListener("click", (e) => {
    const mark = e.target.closest("mark[data-ent]");
    if (!mark) return;
    const row = document.querySelector(`.ent[data-ent="${mark.dataset.ent}"]`);
    if (row) {
      row.scrollIntoView({ behavior: "smooth", block: "center" });
      row.style.borderColor = "var(--violet)";
      setTimeout(() => { row.style.borderColor = ""; }, 1200);
    }
  });

  // text selection → floating redact button
  const floatBtn = $("redactSelectionBtn");
  document.addEventListener("selectionchange", () => {
    const sel = window.getSelection();
    const text = sel ? sel.toString().trim() : "";
    const inPreview = sel && sel.rangeCount &&
      $("previewPage").contains(sel.getRangeAt(0).commonAncestorContainer);
    if (text && text.length >= 1 && text.length <= 300 && inPreview) {
      const rect = sel.getRangeAt(0).getBoundingClientRect();
      floatBtn.style.left = Math.max(10, rect.left) + "px";
      floatBtn.style.top = Math.max(10, rect.top - 44) + "px";
      floatBtn.hidden = false;
      floatBtn.dataset.text = text;
    } else if (!text) {
      floatBtn.hidden = true;
    }
  });
  floatBtn.addEventListener("mousedown", (e) => e.preventDefault()); // keep selection
  floatBtn.addEventListener("click", () => {
    addManualEntity(floatBtn.dataset.text || "");
    floatBtn.hidden = true;
    window.getSelection().removeAllRanges();
  });

  // leave guard
  window.addEventListener("beforeunload", (e) => {
    if (App.fileBuffer) { e.preventDefault(); e.returnValue = ""; }
  });

  // offline support
  if ("serviceWorker" in navigator && location.protocol === "https:") {
    navigator.serviceWorker.register("sw.js").catch(() => {});
  }
});
