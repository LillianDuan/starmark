/* ============================================================
   Starmark detection
   Rule-based EN/CN entity detection + optional local NER.
   Input: paragraph text. Output: matches
   { start, end, text, category, confidence }
   categories: person | company | amount | address | contact | manual
   ============================================================ */
"use strict";

const Detect = (() => {

  /* ---------- helpers ---------- */
  const reAll = (re, text, fn) => {
    re.lastIndex = 0;
    let m;
    while ((m = re.exec(text)) !== null) {
      if (m[0].length === 0) { re.lastIndex++; continue; }
      fn(m);
    }
  };
  const mk = (m, category, confidence = "high", groupIdx = 0) => {
    let s = m.index, t = m[0];
    if (groupIdx > 0 && m[groupIdx] != null) {
      s = m.index + m[0].indexOf(m[groupIdx]);
      t = m[groupIdx];
    }
    return { start: s, end: s + t.length, text: t, category, confidence };
  };

  /* ---------- English rules ---------- */

  const CAP = "[A-Z][A-Za-z'’&.\\-]*";
  const CO_SUFFIX =
    "Co\\.?,?\\s?Ltd\\.?|Ltd\\.?|Limited|LLC|L\\.L\\.C\\.|LLP|L\\.P\\.|LP\\b|Inc\\.?|Incorporated|" +
    "Corp\\.?|Corporation|Company|PLC|plc|GmbH|S\\.A\\.|S\\.à\\s?r\\.l\\.|B\\.V\\.|N\\.V\\.|" +
    "Pte\\.?\\s?Ltd\\.?|Pty\\.?\\s?Ltd\\.?|K\\.K\\.|AG|SE|Partners(?:hip)?|Holdings?|Group";
  const reCompanyEN = new RegExp(
    "\\b(" + CAP + "(?:\\s+(?:" + CAP + "|of|and|the|de|for))*?)[,，]?\\s+" +
    "(?:" + CO_SUFFIX + ")(?:[,，]?\\s(?:" + CO_SUFFIX + "))*(?![a-z])",
    "g");

  const reHonorificName = /\b(?:Mr|Ms|Mrs|Miss|Dr|Prof|Professor|Madam|Sir|Hon)\.?\s+((?:[A-Z][A-Za-z'’\-]+)(?:\s+[A-Z][A-Za-z'’\-]+){0,2})/g;
  const reAttnName = /\b(?:Attention|Attn|ATTN|c\/o|For the attention of)\s*[:：]?\s*((?:[A-Z][A-Za-z'’\-]+)(?:\s+[A-Z][A-Za-z'’\-]+){1,3})/g;

  const reAddressEN = new RegExp(
    "\\b\\d{1,5}[A-Za-z]?(?:[-–]\\d{1,5})?\\s+(?:[A-Z][A-Za-z'’.\\-]*\\s+){0,4}" +
    "(Street|St\\.?|Road|Rd\\.?|Avenue|Ave\\.?|Boulevard|Blvd\\.?|Lane|Ln\\.?|Drive|Dr\\.?|Way|Place|Pl\\.?|Square|Court|Crescent|Terrace|Highway|Quay|Wharf|Pier|Embankment)\\b" +
    "(?:[,，]?\\s+(?:Suite|Ste\\.?|Unit|Floor|Fl\\.?|Level|Room|Rm\\.?|Tower|Building|Block)\\s*[\\w\\-]+)*",
    "g");
  const reFloorAddr = /\b(?:Suite|Unit|Room|Rm\.?)\s+[\w-]+,\s+(?:\d{1,3}(?:st|nd|rd|th)?\s+Floor,?\s+)?[A-Z][\w'’ .&-]+(?:Tower|Building|Centre|Center|Plaza|Place|House)\b/g;

  /* ---------- amounts & figures ---------- */

  const reCurrency = new RegExp(
    "(?:US\\$|USD|HK\\$|HKD|S\\$|SGD|RMB|CNY|CNH|EUR|€|GBP|£|JPY|¥|￥|AUD|A\\$|人民币|港币|港元|美元|美金|欧元|英镑|日元|新加坡元)\\s?" +
    "[\\d,，.]*\\d(?:\\.\\d+)?\\s?(?:million|billion|trillion|thousand|mn|bn|tn|m\\b|bn\\b|k\\b|万|亿|萬|億)?(?:\\s?(?:元|圆))?",
    "gi");
  const reCnAmount = /(?:人民币|港币|美元)?[壹贰叁肆伍陆柒捌玖拾佰仟萬万億亿零]{2,}(?:元|圆)(?:[壹贰叁肆伍陆柒捌玖零角分]+)?(?:整)?/g;
  const reCnNumAmount = /[\d,，]+(?:\.\d+)?\s?(?:万元|亿元|萬元|億元|元整|元)/g;
  const rePercent = /\b\d{1,3}(?:\.\d+)?\s?(?:%|％|per\s?cent\.?|percent)/gi;
  const reBigNumber = /(?<![\w.,])\d{1,3}(?:,\d{3}){1,}(?:\.\d+)?(?![\w%])/g;

  /* ---------- contacts & identifiers ---------- */

  const reEmail = /[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/g;
  const rePhone = /(?:(?:\+|00)\d{1,3}[-\s]?)?(?:\(\d{1,4}\)[-\s]?)?\d{3,4}[-\s]\d{3,4}(?:[-\s]\d{3,4})?(?!\d)/g;
  const reCnMobile = /(?<!\d)1[3-9]\d{9}(?!\d)/g;
  const reCnId = /(?<!\d)\d{17}[\dXx](?!\d)/g;
  const rePassport = /\b(?:passport|护照)(?:\s?(?:no\.?|number|号码?))?\s*[:：]?\s*([A-Z]{1,2}\d{6,9})\b/gi;
  const reUSCC = /(?<![\dA-Z])[0-9A-HJ-NPQRTUWXY]{2}\d{6}[0-9A-HJ-NPQRTUWXY]{10}(?![\dA-Z])/g; // PRC unified social credit code

  /* ---------- Chinese rules ---------- */

  const reCompanyCN = /[\u4e00-\u9fffＡ-Ｚa-zA-Z0-9（）()·]{2,28}?(?:股份有限公司|有限责任公司|有限公司|合伙企业（有限合伙）|合伙企业\(有限合伙\)|合伙企业|律师事务所|会计师事务所|事务所|集团有限|集团|银行股份|银行|信托|投资基金|基金会|基金|管理中心|中心|研究院|商行)/g;

  const reAddressCN = /[\u4e00-\u9fff]{2,8}(?:省|市|自治区)?[\u4e00-\u9fff]{0,8}(?:市|区|县|镇|乡|街道)[\u4e00-\u9fff0-9（）()\-—]{0,20}(?:路|街|道|大道|巷)[0-9０-９一二三四五六七八九十]{1,6}号(?:[\u4e00-\u9fff0-9A-Za-z（）()\-—]{0,16}(?:室|楼|层|座|栋|幢|单元|大厦|广场|中心|大楼))*/g;
  const reBuildingCN = /[\u4e00-\u9fff]{2,12}(?:大厦|大楼|广场|中心|国际|商务楼)[0-9０-９]{1,3}(?:层|楼|室|座)/g;

  const CN_SURNAMES = "王李张刘陈杨黄赵吴周徐孙马朱胡郭何林罗高郑梁谢宋唐许韩冯邓曹彭曾肖田董袁潘蒋蔡余杜叶程苏魏吕丁任沈姚卢姜崔钟谭陆汪范金石廖贾夏韦付方白邹孟熊秦邱江尹薛闫段雷侯龙史陶黎贺顾毛郝龚邵万钱严覃武戴莫孔向汤欧阳司马诸葛";
  // surname + 1–2 given chars, immediately followed by a person cue
  const reCnNameCued = new RegExp("([" + CN_SURNAMES + "][\u4e00-\u9fff]{1,2})(?=先生|女士|小姐|律师|博士|教授|总经理|董事长|经理|主任|总监|总裁|同志|医生|老师)", "g");
  // cue + name (e.g. 法定代表人：张伟)
  const reCnNameLed = new RegExp("(?:法定代表人|代表人|联系人|签字人|授权代表|经办人|委托人|受托人|甲方代表|乙方代表|负责人|姓名)\\s*[:：]?\\s*([" + CN_SURNAMES + "][\u4e00-\u9fff]{1,2}?)(?=先生|女士|小姐|律师|[^\u4e00-\u9fff]|$)", "g");
  // bare surname + 1-2 chars — only as LOW confidence, and only 2–3 char tokens bounded by non-han
  const reCnNameBare = new RegExp("(?<![\u4e00-\u9fff])([" + CN_SURNAMES + "][\u4e00-\u9fff]{1,2})(?![\u4e00-\u9fff])", "g");

  /* ---------- false-positive guards ---------- */

  const STOP_PHRASES = new Set([
    "The Company", "Company", "Group", "Holdings", "Limited", "Inc", "Ltd",
    "this Agreement", "Hong Kong", "United States", "New York",
  ]);
  const CN_NAME_STOPWORDS = new Set([
    "公司", "合同", "本协", "协议", "甲方", "乙方", "丙方", "丁方",
    "董事", "经理", "律师", "条款", "附件", "签署", "盖章", "高级",
    "万元", "亿元", "上述", "下述", "金额", "马上", "成功", "方面",
    "石油", "金融", "白色", "黄金", "高度", "周期", "周边", "向上",
  ]);

  /* ---------- main rule scan ---------- */

  function scanText(text, customTerms = []) {
    const out = [];

    // custom terms first — highest priority
    for (const term of customTerms) {
      if (!term) continue;
      let idx = 0;
      while ((idx = text.indexOf(term, idx)) !== -1) {
        out.push({ start: idx, end: idx + term.length, text: term, category: "manual", confidence: "high" });
        idx += term.length;
      }
    }

    reAll(reCompanyEN, text, m => {
      const t = m[0].replace(/^[,，\s]+/, "");
      if (!STOP_PHRASES.has(t)) out.push(mk(m, "company"));
    });
    reAll(reCompanyCN, text, m => out.push(mk(m, "company")));

    reAll(reHonorificName, text, m => out.push(mk(m, "person", "high", 1)));
    reAll(reAttnName, text, m => out.push(mk(m, "person", "high", 1)));
    reAll(reCnNameCued, text, m => out.push(mk(m, "person", "high", 1)));
    reAll(reCnNameLed, text, m => out.push(mk(m, "person", "high", 1)));
    reAll(reCnNameBare, text, m => {
      const t = m[1];
      if (t.length >= 2 && !CN_NAME_STOPWORDS.has(t)) {
        out.push(mk(m, "person", "low", 1));
      }
    });

    reAll(reCurrency, text, m => out.push(mk(m, "amount")));
    reAll(reCnAmount, text, m => out.push(mk(m, "amount")));
    reAll(reCnNumAmount, text, m => out.push(mk(m, "amount")));
    reAll(rePercent, text, m => out.push(mk(m, "amount")));
    reAll(reBigNumber, text, m => out.push(mk(m, "amount", "low")));

    reAll(reAddressEN, text, m => out.push(mk(m, "address")));
    reAll(reFloorAddr, text, m => out.push(mk(m, "address")));
    reAll(reAddressCN, text, m => out.push(mk(m, "address")));
    reAll(reBuildingCN, text, m => out.push(mk(m, "address")));

    reAll(reEmail, text, m => out.push(mk(m, "contact")));
    reAll(reCnMobile, text, m => out.push(mk(m, "contact")));
    reAll(reCnId, text, m => out.push(mk(m, "contact")));
    reAll(reUSCC, text, m => out.push(mk(m, "contact")));
    reAll(rePassport, text, m => out.push(mk(m, "contact", "high", 1)));
    reAll(rePhone, text, m => {
      const digits = m[0].replace(/\D/g, "");
      if (digits.length >= 8 && digits.length <= 15) out.push(mk(m, "contact", "low"));
    });

    return resolveOverlaps(out);
  }

  /** keep longer / higher-priority matches when spans overlap */
  const PRIORITY = { manual: 0, contact: 1, amount: 2, company: 3, address: 4, person: 5 };
  function resolveOverlaps(matches) {
    const sorted = matches.slice().sort((a, b) =>
      (b.end - b.start) - (a.end - a.start) || PRIORITY[a.category] - PRIORITY[b.category]);
    const kept = [];
    for (const m of sorted) {
      if (!kept.some(k => m.start < k.end && k.start < m.end)) kept.push(m);
    }
    return kept.sort((a, b) => a.start - b.start);
  }

  /* ---------- optional local NER (transformers.js) ---------- */

  let nerPipeline = null;
  let nerLoading = null;

  async function loadNER(onProgress) {
    if (nerPipeline) return nerPipeline;
    if (nerLoading) return nerLoading;
    nerLoading = (async () => {
      const { pipeline, env } = await import(
        "https://cdn.jsdelivr.net/npm/@xenova/transformers@2.17.2"
      );
      env.allowLocalModels = false;
      nerPipeline = await pipeline("token-classification", "Xenova/bert-base-NER", {
        progress_callback: onProgress,
      });
      return nerPipeline;
    })();
    return nerLoading;
  }

  /** Run NER over a paragraph; returns matches in the same shape as scanText. */
  async function nerScan(text) {
    if (!nerPipeline || !/[A-Za-z]{3,}/.test(text)) return [];
    let tokens;
    try {
      tokens = await nerPipeline(text, { ignore_labels: ["O"] });
    } catch { return []; }
    // group consecutive B-/I- tokens of the same type
    const groups = [];
    for (const tk of tokens) {
      const label = tk.entity || tk.entity_group || "";
      const type = label.replace(/^[BI]-/, "");
      const isB = label.startsWith("B-");
      const word = (tk.word || "").replace(/^##/, "");
      const cont = !isB && groups.length && groups[groups.length - 1].type === type;
      if (cont) {
        const g = groups[groups.length - 1];
        g.text += (tk.word || "").startsWith("##") ? word : " " + word;
        g.score = Math.min(g.score, tk.score);
      } else {
        groups.push({ type, text: word, score: tk.score });
      }
    }
    const catMap = { PER: "person", ORG: "company", LOC: "address" };
    const out = [];
    let cursor = 0;
    for (const g of groups) {
      const cat = catMap[g.type];
      if (!cat || g.text.length < 2) continue;
      // locate in source text, tolerant of spacing around punctuation
      let idx = text.indexOf(g.text, cursor);
      if (idx === -1) idx = text.indexOf(g.text);
      if (idx === -1) {
        const squashed = g.text.replace(/\s+([.,'’&-])\s*/g, "$1");
        idx = text.indexOf(squashed, cursor);
        if (idx !== -1) g.text = squashed;
      }
      if (idx === -1) continue;
      cursor = idx + g.text.length;
      out.push({
        start: idx, end: idx + g.text.length, text: g.text,
        category: cat, confidence: g.score >= 0.85 ? "high" : "low",
      });
    }
    return out;
  }

  return { scanText, resolveOverlaps, loadNER, nerScan, get nerReady() { return !!nerPipeline; } };
})();

window.Detect = Detect;
