/* Node test harness for Starmark engine + detection */
"use strict";
const fs = require("fs");
const JSZip = require("jszip");
const { DOMParser, XMLSerializer } = require("@xmldom/xmldom");

// --- browser shims ---
global.window = {};
global.JSZip = JSZip;
global.DOMParser = DOMParser;
global.XMLSerializer = XMLSerializer;

require("./assets/docx-engine.js");
require("./assets/detect.js");
const DocxEngine = global.window.DocxEngine;
const Detect = global.window.Detect;

let pass = 0, fail = 0;
function check(name, cond, extra) {
  if (cond) { pass++; console.log("  ok  " + name); }
  else { fail++; console.log("FAIL  " + name + (extra ? "  → " + extra : "")); }
}

/* ===================== detection tests ===================== */
console.log("\n-- detection --");
const t1 = "The Purchaser, Evergreen Capital Partners Ltd., shall pay US$12,500,000 to Mr. John Smith at 88 Queensway Road, Suite 1203.";
const m1 = Detect.scanText(t1);
const texts1 = m1.map(m => m.text);
check("EN company", texts1.some(t => t.includes("Evergreen Capital Partners")), JSON.stringify(texts1));
check("EN amount", texts1.some(t => t.includes("US$12,500,000")), JSON.stringify(texts1));
check("EN person via honorific", texts1.includes("John Smith"), JSON.stringify(texts1));
check("EN address", texts1.some(t => t.includes("88 Queensway Road")), JSON.stringify(texts1));

const t2 = "甲方：上海恒祥置业有限公司，法定代表人：张伟先生，注册地址为上海市浦东新区世纪大道100号环球金融中心45层，交易对价为人民币伍仟万元整（RMB 50,000,000）。联系电话13812345678。";
const m2 = Detect.scanText(t2);
const texts2 = m2.map(m => m.text);
check("CN company", texts2.some(t => t.includes("上海恒祥置业有限公司")), JSON.stringify(texts2));
check("CN person (cued)", texts2.includes("张伟"), JSON.stringify(texts2));
check("CN address", texts2.some(t => t.includes("世纪大道100号")), JSON.stringify(texts2));
check("CN caps amount", texts2.some(t => t.includes("伍仟万元")), JSON.stringify(texts2));
check("CN numeric amount", texts2.some(t => t.includes("50,000,000")), JSON.stringify(texts2));
check("CN mobile", texts2.includes("13812345678"), JSON.stringify(texts2));

const t3 = "Completion shall occur within 30 days, and the Consideration is 75% of NAV. Email: lillian.zhang@example.com";
const m3 = Detect.scanText(t3);
check("percent", m3.some(m => m.text === "75%"), JSON.stringify(m3.map(x => x.text)));
check("email", m3.some(m => m.text === "lillian.zhang@example.com"));
check("plain '30 days' not flagged", !m3.some(m => m.text.includes("30")));

const t4 = "This Agreement is made by the Company and its Group.";
check("stop-phrases ignored", Detect.scanText(t4).length === 0, JSON.stringify(Detect.scanText(t4)));

const t5 = "Project Aurora documents are held by 北京汇金律师事务所.";
const m5 = Detect.scanText(t5, ["Project Aurora"]);
check("custom term", m5.some(m => m.text === "Project Aurora" && m.category === "manual"));
check("CN law firm", m5.some(m => m.text.includes("律师事务所")));

// overlap resolution: custom term inside larger company should not double-redact
const ov = Detect.resolveOverlaps([
  { start: 0, end: 10, text: "ABC Co Ltd", category: "company", confidence: "high" },
  { start: 0, end: 3, text: "ABC", category: "manual", confidence: "high" },
]);
check("overlap keeps longest", ov.length === 1 && ov[0].end === 10);

/* ===================== docx round-trip ===================== */
console.log("\n-- docx round trip --");

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
function docxFixture() {
  const zip = new JSZip();
  zip.file("[Content_Types].xml",
    `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
    `<Default Extension="xml" ContentType="application/xml"/>` +
    `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`);
  zip.file("_rels/.rels",
    `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`);
  zip.file("docProps/core.xml",
    `<?xml version="1.0"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">` +
    `<dc:creator>Lillian Zhang</dc:creator><cp:lastModifiedBy>Lillian Zhang</cp:lastModifiedBy></cp:coreProperties>`);
  // "Goldman" + " Sachs Group Inc." split across runs; bold run; CN paragraph; header part
  zip.file("word/document.xml",
    `<?xml version="1.0"?><w:document xmlns:w="${W}"><w:body>` +
    `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Seller: Goldman</w:t></w:r>` +
    `<w:r><w:t xml:space="preserve"> Sachs Group Inc. shall receive US$1,000,000.</w:t></w:r></w:p>` +
    `<w:p><w:r><w:t>买方为上海恒祥置业有限公司。</w:t></w:r></w:p>` +
    `<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Contact: Mr. David Chen</w:t></w:r></w:p></w:tc></w:tr></w:tbl>` +
    `</w:body></w:document>`);
  zip.file("word/header1.xml",
    `<?xml version="1.0"?><w:hdr xmlns:w="${W}"><w:p><w:r><w:t>Project Aurora — Strictly Confidential</w:t></w:r></w:p></w:hdr>`);
  return zip.generateAsync({ type: "arraybuffer" });
}

(async () => {
  const buf = await docxFixture();
  const engine = new DocxEngine();
  await engine.load(buf, "fixture.docx", { includeAuxParts: true });

  check("parsed 4 paragraphs", engine.paragraphs.length === 4, String(engine.paragraphs.length));
  const p0 = engine.paragraphs[0];
  check("run-split text joined", p0.text === "Seller: Goldman Sachs Group Inc. shall receive US$1,000,000.", JSON.stringify(p0.text));
  check("bold run captured", p0.runs[0].b === true);
  check("header part included", engine.paragraphs.some(p => p.text.includes("Project Aurora")));

  // detect across paragraphs, build occurrence map like the app does
  const occMap = new Map();
  for (const para of engine.paragraphs) {
    const ms = Detect.scanText(para.text, ["Project Aurora"]);
    if (ms.length) occMap.set(para.id, ms.map(m => ({ start: m.start, end: m.end, replacement: "[***]" })));
  }
  check("company spanning two runs detected",
    (occMap.get(0) || []).some(o => p0.text.slice(o.start, o.end).includes("Goldman Sachs Group Inc")),
    JSON.stringify((occMap.get(0) || []).map(o => p0.text.slice(o.start, o.end))));

  const blob = await engine.exportRedacted(occMap, { scrub: true });
  const outBuf = Buffer.from(await blob.arrayBuffer());
  const outZip = await JSZip.loadAsync(outBuf);
  const outDoc = await outZip.file("word/document.xml").async("string");
  const outHdr = await outZip.file("word/header1.xml").async("string");
  const outCore = await outZip.file("docProps/core.xml").async("string");

  check("entity removed from XML", !outDoc.includes("Goldman") && !outDoc.includes("Sachs"), outDoc.slice(0, 400));
  check("replacement present", outDoc.includes("[***]"));
  check("amount removed", !outDoc.includes("1,000,000"));
  check("CN company removed", !outDoc.includes("上海恒祥置业有限公司"));
  check("person in table removed", !outDoc.includes("David Chen"));
  check("untouched text preserved", outDoc.includes("Seller: ") && outDoc.includes("shall receive"));
  check("bold formatting preserved", outDoc.includes("<w:b/>"));
  check("header term redacted", !outHdr.includes("Project Aurora") && outHdr.includes("[***]"));
  check("header non-confidential text kept", outHdr.includes("Strictly Confidential"));
  check("author metadata scrubbed", !outCore.includes("Lillian Zhang"));

  // re-parse the output to prove it is still a valid docx our own engine can read
  const engine2 = new DocxEngine();
  await engine2.load(outBuf.buffer.slice(outBuf.byteOffset, outBuf.byteOffset + outBuf.byteLength), "out.docx", {});
  check("output re-parses cleanly", engine2.paragraphs[0].text.startsWith("Seller: [***]"), engine2.paragraphs[0].text);

  console.log(`\n${pass} passed, ${fail} failed`);
  process.exit(fail ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
