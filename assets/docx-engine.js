/* ============================================================
   Starmark docx engine
   Parses .docx in the browser, builds a paragraph/run model,
   and exports a redacted copy by editing only the text nodes
   of the original XML. Everything else is preserved verbatim.
   ============================================================ */
"use strict";

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

class DocxEngine {
  constructor() {
    this.zip = null;
    this.fileName = "";
    this.parts = [];        // [{ path, label, xmlDoc }]
    this.blocks = [];       // rendering order: {type:'para',para} | {type:'table',rows:[[ [para,...] ]]} | {type:'partBreak',label}
    this.paragraphs = [];   // flat list of paragraph objects
    this.hasTrackedChanges = false;
    this.hasComments = false;
  }

  /* ---------- loading ---------- */

  async load(arrayBuffer, fileName, opts = {}) {
    this.fileName = fileName;
    this.zip = await JSZip.loadAsync(arrayBuffer);
    if (!this.zip.file("word/document.xml")) {
      throw new Error("This file does not look like a .docx document.");
    }
    const wanted = [{ path: "word/document.xml", label: "" }];
    if (opts.includeAuxParts !== false) {
      const aux = Object.keys(this.zip.files)
        .filter(p => /^word\/(header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(p))
        .sort();
      for (const p of aux) {
        const base = p.replace(/^word\//, "").replace(/\.xml$/, "");
        const label = base.startsWith("header") ? "Header"
          : base.startsWith("footer") ? "Footer"
          : base === "footnotes" ? "Footnotes" : "Endnotes";
        wanted.push({ path: p, label });
      }
    }

    this.parts = [];
    this.blocks = [];
    this.paragraphs = [];
    this.hasTrackedChanges = false;
    this.hasComments = !!(this.zip.file("word/comments.xml"));

    const parser = new DOMParser();
    for (const w of wanted) {
      const xmlText = await this.zip.file(w.path).async("string");
      if (/<w:(ins|del)\b/.test(xmlText)) this.hasTrackedChanges = true;
      if (/<w:commentReference\b/.test(xmlText)) this.hasComments = true;
      const xmlDoc = parser.parseFromString(xmlText, "application/xml");
      if (xmlDoc.getElementsByTagName("parsererror").length) {
        throw new Error("Could not parse " + w.path + ".");
      }
      this.parts.push({ ...w, xmlDoc });
      if (w.label) this.blocks.push({ type: "partBreak", label: w.label });
      const root = xmlDoc.documentElement;
      const body = root.getElementsByTagNameNS(W_NS, "body")[0] || root;
      this._walkContainer(body, w.path, this.blocks);
    }
    return this;
  }

  _walkContainer(container, partPath, out) {
    for (const child of Array.from(container.children)) {
      const name = child.localName;
      if (name === "p") {
        out.push({ type: "para", para: this._buildParagraph(child, partPath) });
      } else if (name === "tbl") {
        out.push(this._buildTable(child, partPath));
      } else if (name === "sdt") {
        // structured document tag — recurse into its content
        const content = child.getElementsByTagNameNS(W_NS, "sdtContent")[0];
        if (content) this._walkContainer(content, partPath, out);
      } else if (name === "footnote" || name === "endnote") {
        this._walkContainer(child, partPath, out);
      } else if (name === "body" || name === "footnotes" || name === "endnotes" || name === "hdr" || name === "ftr") {
        this._walkContainer(child, partPath, out);
      }
    }
  }

  _buildTable(tblEl, partPath) {
    const rows = [];
    for (const tr of Array.from(tblEl.children).filter(c => c.localName === "tr")) {
      const cells = [];
      for (const tc of Array.from(tr.children).filter(c => c.localName === "tc")) {
        const cellBlocks = [];
        this._walkContainer(tc, partPath, cellBlocks);
        cells.push(cellBlocks);
      }
      rows.push(cells);
    }
    return { type: "table", rows };
  }

  _buildParagraph(pEl, partPath) {
    const para = {
      id: this.paragraphs.length,
      partPath,
      el: pEl,
      runs: [],     // {tEl, text, start, end, b,i,u}
      text: "",
      style: this._paraStyle(pEl),
    };
    let offset = 0;
    const collectRuns = (el) => {
      for (const child of Array.from(el.children)) {
        const n = child.localName;
        if (n === "r") {
          const fmt = this._runFormat(child);
          for (const rc of Array.from(child.children)) {
            if (rc.localName === "t") {
              const text = rc.textContent || "";
              para.runs.push({ tEl: rc, text, start: offset, end: offset + text.length, ...fmt });
              offset += text.length;
            } else if (rc.localName === "tab") {
              para.runs.push({ tEl: null, text: "\t", start: offset, end: offset + 1, ...fmt });
              offset += 1;
            } else if (rc.localName === "br" || rc.localName === "cr") {
              para.runs.push({ tEl: null, text: "\n", start: offset, end: offset + 1, ...fmt });
              offset += 1;
            }
          }
        } else if (n === "hyperlink" || n === "smartTag" || n === "ins" || n === "sdt" || n === "sdtContent" || n === "fldSimple") {
          collectRuns(child);
        }
        // w:del content is intentionally skipped (already-deleted text)
      }
    };
    collectRuns(pEl);
    para.text = para.runs.map(r => r.text).join("");
    this.paragraphs.push(para);
    return para;
  }

  _paraStyle(pEl) {
    const out = { heading: 0, align: "" };
    const pPr = Array.from(pEl.children).find(c => c.localName === "pPr");
    if (!pPr) return out;
    const styleEl = Array.from(pPr.children).find(c => c.localName === "pStyle");
    if (styleEl) {
      const v = (styleEl.getAttributeNS(W_NS, "val") || styleEl.getAttribute("w:val") || "").toLowerCase();
      const m = v.match(/heading(\d)/) || v.match(/^(\d)$/) || (v.includes("标题") ? [null, v.replace(/\D/g, "") || "1"] : null);
      if (m && m[1]) out.heading = Math.min(3, parseInt(m[1], 10) || 0);
      if (v === "title" || v === "标题") out.heading = 1;
    }
    const jc = Array.from(pPr.children).find(c => c.localName === "jc");
    if (jc) {
      const v = jc.getAttributeNS(W_NS, "val") || jc.getAttribute("w:val") || "";
      if (v === "center") out.align = "center";
      if (v === "right" || v === "end") out.align = "right";
    }
    return out;
  }

  _runFormat(rEl) {
    const fmt = { b: false, i: false, u: false };
    const rPr = Array.from(rEl.children).find(c => c.localName === "rPr");
    if (!rPr) return fmt;
    const on = (el) => {
      const v = el.getAttributeNS(W_NS, "val") || el.getAttribute("w:val");
      return v === null || (v !== "0" && v !== "false" && v !== "none");
    };
    for (const c of Array.from(rPr.children)) {
      if (c.localName === "b" && on(c)) fmt.b = true;
      if (c.localName === "i" && on(c)) fmt.i = true;
      if (c.localName === "u" && on(c)) fmt.u = true;
    }
    return fmt;
  }

  /* ---------- export ---------- */

  /**
   * occurrencesByPara: Map<paraId, [{start, end, replacement}]>  (original coordinates)
   * Replaces text run-aware: the replacement is written into the run where the
   * occurrence starts; covered text in subsequent runs is removed. Formatting,
   * styles and all other XML are untouched.
   */
  async exportRedacted(occurrencesByPara, { scrub = true } = {}) {
    const XML_SPACE = "http://www.w3.org/XML/1998/namespace";

    for (const para of this.paragraphs) {
      const occs = (occurrencesByPara.get(para.id) || [])
        .slice()
        .sort((a, b) => a.start - b.start);
      if (!occs.length) continue;

      // non-overlap guard (UI already prevents this; belt and braces)
      const clean = [];
      let lastEnd = -1;
      for (const o of occs) {
        if (o.start >= lastEnd) { clean.push(o); lastEnd = o.end; }
      }

      for (const run of para.runs) {
        if (!run.tEl) continue; // tabs/breaks are never redacted
        let out = "";
        let idx = run.start;
        while (idx < run.end) {
          const occ = clean.find(o => idx >= o.start && idx < o.end);
          if (!occ) {
            out += para.text[idx];
            idx += 1;
          } else {
            if (idx === Math.max(occ.start, run.start) && occ.start >= run.start) {
              // occurrence starts in this run → emit replacement here
              out += occ.replacement;
            } else if (occ.start < run.start && idx === run.start) {
              // occurrence started in an earlier run → nothing emitted here
            }
            idx = Math.min(occ.end, run.end);
          }
        }
        if (out !== run.text) {
          run.tEl.textContent = out;
          run.tEl.setAttributeNS(XML_SPACE, "xml:space", "preserve");
        }
      }
    }

    if (scrub) this._scrub();

    const serializer = new XMLSerializer();
    for (const part of this.parts) {
      this.zip.file(part.path, serializer.serializeToString(part.xmlDoc));
    }
    if (scrub) await this._scrubAuxFiles();

    return this.zip.generateAsync({
      type: "blob",
      mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      compression: "DEFLATE",
    });
  }

  /** In-XML scrub: accept tracked changes, strip comment markers. */
  _scrub() {
    for (const part of this.parts) {
      const doc = part.xmlDoc;
      // accept insertions: unwrap w:ins
      for (const ins of Array.from(doc.getElementsByTagNameNS(W_NS, "ins"))) {
        while (ins.firstChild) ins.parentNode.insertBefore(ins.firstChild, ins);
        ins.parentNode.removeChild(ins);
      }
      // accept deletions: remove w:del entirely
      for (const tag of ["del", "moveFrom"]) {
        for (const el of Array.from(doc.getElementsByTagNameNS(W_NS, tag))) {
          el.parentNode.removeChild(el);
        }
      }
      for (const tag of ["rPrChange", "pPrChange", "sectPrChange", "tblPrChange",
                         "commentRangeStart", "commentRangeEnd", "commentReference"]) {
        for (const el of Array.from(doc.getElementsByTagNameNS(W_NS, tag))) {
          el.parentNode.removeChild(el);
        }
      }
    }
  }

  /** Scrub files outside the parsed parts: author metadata, comment bodies. */
  async _scrubAuxFiles() {
    const core = this.zip.file("docProps/core.xml");
    if (core) {
      let txt = await core.async("string");
      txt = txt
        .replace(/(<dc:creator>)[\s\S]*?(<\/dc:creator>)/, "$1$2")
        .replace(/(<cp:lastModifiedBy>)[\s\S]*?(<\/cp:lastModifiedBy>)/, "$1$2");
      this.zip.file("docProps/core.xml", txt);
    }
    const comments = this.zip.file("word/comments.xml");
    if (comments) {
      this.zip.file("word/comments.xml",
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<w:comments xmlns:w="' + W_NS + '"/>');
    }
    const people = this.zip.file("word/people.xml");
    if (people) {
      this.zip.file("word/people.xml",
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"/>');
    }
  }
}

window.DocxEngine = DocxEngine;
