/* global Office, PowerPoint, VthoeurnKhmerTemplates, VthoeurnChartEditor */
(function (global) {
  "use strict";

  const CLEAN_ICONS = ["\u2605", "\u2713", "\u25C6", "\u25CE", "\u279C", "\u2726", "\u2756", "\u25B6"];
  const RX_HEADING_PREFIX = /^(#{1,4}\s+|ជំពូកទី?\s*[០-៩0-9]+[\s:\u17D6.\-]*|ផ្នែកទី?\s*[០-៩0-9]+[\s:\u17D6.\-]*|មាត្រា\s*[០-៩0-9]+[\s:\u17D6.\-]*|CHAPTER\s+\d+[\s:.\-]*|PART\s+\d+[\s:.\-]*|ARTICLE\s+\d+[\s:.\-]*|[IVX]+\.\s+|[០-៩]+\.\s+|[0-9]+[.)]\s+)/i;
  const RX_ARTICLE_LINE = /^(មាត្រា\s*[០-៩0-9]+(?:\s*ថ្មី)?|Article\s*\d+|Section\s*\d+)/i;
  const RX_BULLET_PREFIX = /^([\u2022\u25CF\u25CB\u25AA\u25A0\u2713\u2714\u2605\u25C6\-*+>])\s+/;
  const RX_MD_NOISE = /(\*\*|__|~~|`)/g;
  const RX_NUMBER_METRIC = /(\d+(?:[.,]\d+)?\s*(?:%|\$|USD|KHR|លាន|ពាន់|រយ|ដុល្លារ|ភាគរយ|x|X|K|M|B)|[០-៩]+(?:[.,][០-៩]+)?\s*(?:%|ភាគរយ|លាន|ពាន់|នាក់))/gi;
  const RX_YEAR_OR_QUARTER = /(?:20[1-3][0-9]|19[5-9][0-9]|២០[១-៣][០-៩]|១៩[៥-៩][០-៩]|Q[1-4]|ត្រីមាសទី?\s*[១-៤1-4]|ឆ្នាំ\s*[១២12][០៩09]|ដំណាក់កាលទី?\s*[១-៩1-9]|Phase\s*\d+)/gi;

  function escXml(s) {
    return String(s == null ? "" : s)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  }

  function stripHash(hex, fb) {
    const c = String(hex || fb || "102A54").replace("#", "").trim();
    return /^[0-9A-Fa-f]{6}$/.test(c) ? c.toUpperCase() : String(fb || "102A54").toUpperCase();
  }

  function ptE(pt) { return Math.round(pt * 12700); }
  function ptPosE(pt) { return Math.max(1, Math.round(pt * 12700)); }

  function countKeywords(lower, kws) {
    let score = 0;
    for (let i = 0; i < kws.length; i++) {
      if (lower.indexOf(kws[i]) !== -1) score++;
    }
    return score;
  }

  function buildCustomModernTheme() {
    return {
      id: "custom_modern",
      cat: "custom",
      label: "Custom Modern Executive (រចនាថ្មីទំនើប)",
      dk: "#0F294A",
      dk2: "#164E63",
      lt: "#F8FAFC",
      acc: "#D4A738",
      accSoft: "#F5DD8F",
      acc2: "#0E8A72",
      titleLt: "#0F294A",
      pat: 0,
      pal5: ["0F294A", "0E8A72", "D4A738", "1D4ED8", "6D28D9"]
    };
  }

  function getCatalogThemes() {
    if (global.VthoeurnKhmerTemplates && Array.isArray(global.VthoeurnKhmerTemplates.SLIDE_THEMES) && global.VthoeurnKhmerTemplates.SLIDE_THEMES.length > 0) {
      return global.VthoeurnKhmerTemplates.SLIDE_THEMES;
    }
    return [
      { id: "st_01", cat: "admin", label: "១. ហូលឈាមជ្រូក-មាស (UME Classic)", dk: "#4A141D", dk2: "#330B12", lt: "#FAF6EE", acc: "#C99A2E", accSoft: "#E6C973", acc2: "#1B6B5A", titleLt: "#6B1E2A", pat: 0 },
      { id: "st_16", cat: "econ", label: "១៦. ហូលខៀវរាជវង្ស-មាស (Royal Navy Gold)", dk: "#102A54", dk2: "#091A36", lt: "#F4F7FC", acc: "#D4A024", accSoft: "#F0CA6C", acc2: "#0E7C66", titleLt: "#102A54", pat: 0 },
      { id: "st_31", cat: "acad", label: "៣១. ហូលបៃតងមរកត-មាស (Emerald Gold)", dk: "#0E402D", dk2: "#08271B", lt: "#F3FAF6", acc: "#D4A738", accSoft: "#EED07A", acc2: "#1D4ED8", titleLt: "#0E402D", pat: 0 },
      { id: "st_46", cat: "tech", label: "៤៦. ហូលស្វាយព្រះរាជ-មាស (Imperial Plum Gold)", dk: "#3B164A", dk2: "#240C2E", lt: "#F9F5FC", acc: "#D9A73B", accSoft: "#F2CD78", acc2: "#1F6E4A", titleLt: "#3B164A", pat: 0 },
      { id: "st_61", cat: "royal", label: "៦១. ហូលមាសបុរាណ-សូកូឡា (Temple Gold)", dk: "#4B310B", dk2: "#2E1D06", lt: "#FDF9EE", acc: "#E0AF3E", accSoft: "#F5D27B", acc2: "#8B2635", titleLt: "#4B310B", pat: 3 },
      { id: "st_77", cat: "kbach", label: "៧៧. ក្បាច់ភ្ញីពេជ្រមាស-ឈាមជ្រូក (Kbach Diamond Maroon)", dk: "#4E141E", dk2: "#2F0910", lt: "#FDF9F3", acc: "#D4A438", accSoft: "#F0D27C", acc2: "#102A54", titleLt: "#4E141E", pat: 1, tex: 1 }
    ];
  }

  const CURATED_TEMPLATE_CYCLE = [
    "st_01", "st_16", "st_31", "st_46", "st_61", "st_77",
    "st_06", "st_21", "st_36", "st_51", "st_66", "st_82",
    "st_11", "st_26", "st_41", "st_90"
  ];

  function detectDomainAndTheme(fullText, themeChoice, templateVariant) {
    const choice = String(themeChoice || "auto").trim().toLowerCase();
    const low = String(fullText || "").toLowerCase();

    const sAdmin = countKeywords(low, [
      "រដ្ឋធម្មនុញ្ញ", "មាត្រា", "ច្បាប់", "រដ្ឋបាល", "ក្រសួង", "គោលនយោបាយ", "រដ្ឋាភិបាល", "ព្រះមហាក្សត្រ",
      "រាជបល្ល័ង្ក", "រាជសម្បត្តិ", "នីតិ", "តុលាការ", "សាធារណៈ", "អភិបាលកិច្ច", "ក្រុមប្រឹក្សា", "ប្លាតុង", "ទស្សនវិជ្ជា",
      "law", "legal", "constitution", "government", "policy", "ministry", "public", "administration", "regulation", "plato", "article"
    ]);
    const sEcon = countKeywords(low, [
      "សេដ្ឋកិច្ច", "អាជីវកម្ម", "ទីផ្សារ", "ហិរញ្ញវត្ថុ", "ធនាគារ", "ប្រាក់ចំណូល", "ចំណាយ", "វិនិយោគ",
      "ពាណិជ្ជកម្ម", "អតិថិជន", "គ្រប់គ្រង", "ធុរកិច្ច", "យុទ្ធសាស្ត្រ", "សហគ្រាស",
      "business", "finance", "market", "economy", "bank", "revenue", "profit", "sales", "strategy", "management", "kpi"
    ]);
    const sAcad = countKeywords(low, [
      "ស្រាវជ្រាវ", "សារណា", "សាកលវិទ្យាល័យ", "និស្សិត", "អប់រំ", "វិទ្យាសាស្ត្រ", "សម្មតិកម្ម", "វិធីសាស្ត្រ",
      "លទ្ធផលសិក្សា", "បរិស្ថាន", "សុខាភិបាល", "វេជ្ជសាស្ត្រ", "កសិកម្ម", "ជីវវិទ្យា",
      "thesis", "research", "study", "academic", "education", "university", "science", "hypothesis", "methodology", "health", "medical"
    ]);
    const sTech = countKeywords(low, [
      "បច្ចេកវិទ្យា", "ឌីជីថល", "ប្រព័ន្ធ", "កម្មវិធី", "ទិន្នន័យ", "បញ្ញាសិប្បនិម្មិត", "អ៊ីនធឺណិត", "សុវត្ថិភាព",
      "ស្វ័យប្រវត្តិ", "កុំព្យូទ័រ", "software", "digital", "system", "data", "ai", "cloud", "app", "network", "cyber", "automation", "technology"
    ]);
    const sRoyal = countKeywords(low, [
      "វប្បធម៌", "ប្រពៃណី", "ប្រវត្តិសាស្ត្រ", "អង្គរ", "ប្រាសាទ", "សិល្បៈ", "ទេសចរណ៍", "បេតិកភណ្ឌ", "ព្រះពុទ្ធ", "សាសនា",
      "culture", "heritage", "angkor", "history", "tourism", "art", "tradition", "temple"
    ]);

    let domainKey = "econ";
    let domainKh = "សេដ្ឋកិច្ច & គ្រប់គ្រងអាជីវកម្ម";
    let domainEn = "Economics & Business";
    let bestScore = sEcon;

    if (sAdmin > bestScore) { bestScore = sAdmin; domainKey = "admin"; domainKh = "រដ្ឋបាលសាធារណៈ & ច្បាប់"; domainEn = "Law & Public Administration"; }
    if (sAcad > bestScore) { bestScore = sAcad; domainKey = "acad"; domainKh = "សិក្សា & ស្រាវជ្រាវ"; domainEn = "Academic & Research"; }
    if (sTech > bestScore) { bestScore = sTech; domainKey = "tech"; domainKh = "បច្ចេកវិទ្យា & ឌីជីថល"; domainEn = "Technology & Digital"; }
    if (sRoyal > bestScore) { bestScore = sRoyal; domainKey = "royal"; domainKh = "វប្បធម៌ & បេតិកភណ្ឌ"; domainEn = "Culture & Heritage"; }

    const tv = Math.max(0, parseInt(templateVariant || 0, 10) || 0);
    if (tv > 0) {
      let baseSlot = 1;
      if (domainKey === "admin" || choice === "admin") baseSlot = 0;
      else if (domainKey === "econ" || choice === "econ") baseSlot = 1;
      else if (domainKey === "acad" || choice === "acad") baseSlot = 2;
      else if (domainKey === "tech" || choice === "tech") baseSlot = 3;
      else if (domainKey === "royal" || choice === "royal") baseSlot = 4;
      else if (choice === "kbach") baseSlot = 5;

      const totalSlots = CURATED_TEMPLATE_CYCLE.length + 1;
      const slot = (baseSlot + tv) % totalSlots;
      if (slot === CURATED_TEMPLATE_CYCLE.length) {
        return { domainKey, domainKh, domainEn, isCustom: true, spec: buildCustomModernTheme() };
      }
      const catalog = getCatalogThemes();
      const targetId = CURATED_TEMPLATE_CYCLE[slot];
      const chosen = catalog.find((t) => t.id === targetId) || catalog[slot % catalog.length] || buildCustomModernTheme();
      const dk = stripHash(chosen.dk, "102A54");
      const dk2 = stripHash(chosen.dk2, "091A36");
      const acc = stripHash(chosen.acc, "D4A024");
      const acc2 = stripHash(chosen.acc2 || (chosen.cat === "admin" ? "1B6B5A" : "0E7C66"), "0E7C66");
      const titleLt = stripHash(chosen.titleLt || chosen.dk, "102A54");
      const spec = Object.assign({}, chosen, {
        acc2: "#" + acc2,
        pal5: (chosen.pal5 && chosen.pal5.length >= 4) ? chosen.pal5 : [dk2, dk, acc, acc2, titleLt]
      });
      return { domainKey, domainKh, domainEn, isCustom: false, spec };
    }

    if (choice === "custom") {
      return { domainKey, domainKh, domainEn, isCustom: true, spec: buildCustomModernTheme() };
    }

    const targetCat = (choice && choice !== "auto") ? choice : (bestScore === 0 ? "custom" : domainKey);
    if (targetCat === "custom") {
      return { domainKey, domainKh, domainEn, isCustom: true, spec: buildCustomModernTheme() };
    }

    const prefMap = { admin: "st_01", econ: "st_16", acad: "st_31", tech: "st_46", royal: "st_61", kbach: "st_77" };
    const prefId = prefMap[targetCat] || "st_16";
    const catalog = getCatalogThemes();
    let chosen = catalog.find((t) => t.id === prefId) || catalog.find((t) => t.cat === targetCat) || catalog[0] || buildCustomModernTheme();

    const dk = stripHash(chosen.dk, "102A54");
    const dk2 = stripHash(chosen.dk2, "091A36");
    const acc = stripHash(chosen.acc, "D4A024");
    const acc2 = stripHash(chosen.acc2 || (chosen.cat === "admin" ? "1B6B5A" : "0E7C66"), "0E7C66");
    const titleLt = stripHash(chosen.titleLt || chosen.dk, "102A54");
    const spec = Object.assign({}, chosen, {
      acc2: "#" + acc2,
      pal5: (chosen.pal5 && chosen.pal5.length >= 4) ? chosen.pal5 : [dk2, dk, acc, acc2, titleLt]
    });
    return { domainKey, domainKh, domainEn, isCustom: false, spec };
  }

  function cleanRawLine(s) {
    return String(s || "").replace(RX_MD_NOISE, "").replace(/\t/g, " ").replace(/\s{2,}/g, " ").trim();
  }

  function isLikelyHeading(line, nextLine) {
    if (!line || !line.trim() || line.length > 98) return false;
    if (line.charAt(0) === "#") return true;
    if ((line.endsWith(":") || line.endsWith("៖")) && line.length <= 82) return true;
    if (RX_HEADING_PREFIX.test(line)) {
      if (line.endsWith("។") || line.endsWith(".")) return false;
      if (line.length <= 74) return true;
    }
    const endsSentence = /[។.!?]$/.test(line);
    if (!endsSentence && line.length <= 58 && nextLine && (RX_BULLET_PREFIX.test(nextLine) || nextLine.length > line.length * 1.45)) {
      return true;
    }
    return false;
  }

  function extractCleanTopicHeading(text, idx) {
    let colon = text.indexOf("៖");
    if (colon < 0) colon = text.indexOf(":");
    if (colon > 4 && colon <= 52) return text.slice(0, colon).trim();
    const mAbout = /(?:ស្តីពី|អំពី|regarding|about)\s+([^។.]{6,48})/i.exec(text);
    if (mAbout) return mAbout[1].trim();
    const words = text.split(/\s+/).filter(Boolean);
    if (words.length >= 2) {
      const take = words.slice(0, Math.min(4, words.length)).join(" ").replace(/[។.,;]+$/, "");
      if (take.length >= 6 && take.length <= 48) return take;
    }
    return "ចំណុចសំខាន់ទី " + idx;
  }

  function splitLongProsePreservingAll(text, maxChunkLen) {
    const out = [];
    const parts = text.split(/(?<=[។.!?])\s*/);
    let cur = "";
    for (let i = 0; i < parts.length; i++) {
      const seg = parts[i].trim();
      if (!seg) continue;
      if (cur && (cur.length + seg.length + 1 > maxChunkLen)) {
        out.push(cur.trim());
        cur = "";
      }
      cur = cur ? (cur + " " + seg) : seg;
    }
    if (cur) out.push(cur.trim());
    return out.length ? out : [text];
  }

  function addTextPreservingAll(target, pt, maxLen) {
    if (!pt || !pt.trim()) return;
    if (pt.length <= maxLen) { target.push(pt); return; }
    const chunks = splitLongProsePreservingAll(pt, maxLen - 15);
    for (let c = 0; c < chunks.length; c++) target.push(chunks[c]);
  }

  function parseSectionsSmart(rawText) {
    const cleaned = String(rawText || "").replace(/\r\n/g, "\n").replace(/\r/g, "\n").trim();
    if (!cleaned) {
      return {
        detectedTitle: "បទបង្ហាញប្រធានបទ",
        sections: [{ heading: "សេចក្តីផ្តើម", points: ["សូមបញ្ចូលអត្ថបទ ឬ Copy/Paste ខ្លឹមសារដើម្បីបង្កើតស្លាយស្វ័យប្រវត្តិ។"] }]
      };
    }

    const lines = cleaned.split("\n").map(cleanRawLine).filter(Boolean);
    let detectedTitle = "";
    let startIdx = 0;
    if (lines.length >= 2 && lines[0].length <= 96 && !RX_BULLET_PREFIX.test(lines[0]) && !RX_ARTICLE_LINE.test(lines[0])) {
      const firstIsTitle = lines[0].charAt(0) === "#" || (!RX_HEADING_PREFIX.test(lines[0]) && !/[។.]$/.test(lines[0]));
      if (firstIsTitle && (RX_HEADING_PREFIX.test(lines[1]) || lines[1].charAt(0) === "#" || lines.length >= 4)) {
        detectedTitle = lines[0].replace(/^#+\s*/, "").trim();
        startIdx = 1;
      }
    }

    const sections = [];
    let cur = null;
    for (let i = startIdx; i < lines.length; i++) {
      const ln = lines[i];
      const nextLn = (i + 1 < lines.length) ? lines[i + 1] : "";
      const isBullet = RX_BULLET_PREFIX.test(ln);
      const isArticle = RX_ARTICLE_LINE.test(ln);

      if (isArticle && ln.length > 28 && (ln.indexOf("៖") > 0 || ln.indexOf(":") > 0 || ln.indexOf(" ") > 4)) {
        if (!cur || (cur.heading.indexOf("មាត្រា") === -1 && cur.heading.indexOf("បទប្បញ្ញត្តិ") === -1 && cur.points.length >= 3)) {
          cur = { heading: "ខ្លឹមសារ និងបទប្បញ្ញត្តិតាមមាត្រា", points: [] };
          sections.push(cur);
        }
        addTextPreservingAll(cur.points, ln, 210);
        continue;
      }

      const isHead = !isBullet && isLikelyHeading(ln, nextLn);
      if (isHead) {
        let h = ln.replace(RX_HEADING_PREFIX, "").trim().replace(/[:៖]+$/, "");
        if (!h) h = ln;
        cur = { heading: h, points: [] };
        sections.push(cur);
      } else {
        const pt = isBullet ? ln.replace(RX_BULLET_PREFIX, "").trim() : ln;
        if (!cur) {
          cur = { heading: extractCleanTopicHeading(pt, sections.length + 1), points: [] };
          sections.push(cur);
        }
        addTextPreservingAll(cur.points, pt, 195);
      }
    }

    const nonEmpty = [];
    for (let i = 0; i < sections.length; i++) {
      const s = sections[i];
      if (s.points.length === 0) {
        if (i + 1 < sections.length && sections[i + 1].points.length > 0) {
          sections[i + 1].heading = s.heading + " — " + sections[i + 1].heading;
          continue;
        }
        s.points.push(s.heading);
      }
      nonEmpty.push(s);
    }

    const paginated = [];
    for (let i = 0; i < nonEmpty.length; i++) {
      const s = nonEmpty[i];
      const batches = [];
      let curBatch = [];
      let curChars = 0;
      for (let p = 0; p < s.points.length; p++) {
        const pt = s.points[p];
        if (curBatch.length > 0 && (curBatch.length >= 4 || (curChars + pt.length > 420 && curBatch.length >= 2))) {
          batches.push(curBatch);
          curBatch = [];
          curChars = 0;
        }
        curBatch.push(pt);
        curChars += pt.length;
      }
      if (curBatch.length > 0) batches.push(curBatch);

      for (let b = 0; b < batches.length; b++) {
        const title = batches.length > 1 ? (s.heading + " (ត " + (b + 1) + "/" + batches.length + ")") : s.heading;
        paginated.push({ heading: title, points: batches[b], visual: "icon_cards", visualBadge: "ចំណុចសំខាន់", keyTakeaway: "" });
      }
    }

    if (!detectedTitle && paginated.length > 0) detectedTitle = paginated[0].heading;
    return { detectedTitle, sections: paginated };
  }

  function classifySlideVisual(sec, idx, prev, allowSmart, layoutVariant) {
    if (!allowSmart) return "split_narrative";
    const baseKind = classifySlideVisualBase(sec, idx, prev);
    const lv = Math.max(0, parseInt(layoutVariant || 0, 10) || 0);
    if (lv <= 0) return baseKind;

    const n = sec.points.length;
    const pool = [baseKind];
    const addOpt = (k) => { if (pool.indexOf(k) === -1) pool.push(k); };
    if (n >= 2 && n <= 4) {
      addOpt("icon_cards");
      addOpt("split_narrative");
      addOpt("process_flow");
      addOpt("article_clauses");
      addOpt("comparison_2col");
      if (n >= 3) addOpt("matrix_2x2");
      addOpt("timeline");
      addOpt("kpi_dashboard");
    } else if (n >= 2) {
      addOpt("comparison_2col");
      addOpt("split_narrative");
    } else {
      addOpt("split_narrative");
    }
    let pick = pool[(lv + idx) % pool.length];
    if (prev && pick === prev && pool.length > 1) pick = pool[(lv + idx + 1) % pool.length];
    return pick;
  }

  function classifySlideVisualBase(sec, idx, prev) {
    const all = (sec.heading + " " + sec.points.join(" ")).toLowerCase();
    const n = sec.points.length;

    let artHits = 0;
    for (let i = 0; i < n; i++) if (RX_ARTICLE_LINE.test(sec.points[i])) artHits++;
    if ((artHits >= 2 || (artHits >= 1 && all.indexOf("មាត្រា") !== -1)) && n >= 2 && n <= 4 && prev !== "article_clauses") {
      return "article_clauses";
    }

    const timeHits = (all.match(RX_YEAR_OR_QUARTER) || []).length;
    const timeKw = countKeywords(all, ["កាលវិភាគ", "ផែនការ", "ដំណាក់កាល", "ប្រវត្តិ", "timeline", "roadmap", "milestone", "schedule", "quarter", "ត្រីមាស"]) > 0;
    if (((timeHits >= 2 && timeKw) || timeHits >= 3) && n >= 2 && n <= 4 && prev !== "timeline") {
      return "timeline";
    }

    const metricHits = (all.match(RX_NUMBER_METRIC) || []).length;
    const kpiKw = countKeywords(all, ["លទ្ធផល", "ស្ថិតិ", "កំណើន", "ភាគរយ", "ចំណូល", "kpi", "growth", "metric", "result", "revenue", "rate"]) > 0;
    if ((metricHits >= 2 && n >= 2 && n <= 4) || (metricHits >= 1 && kpiKw && n <= 4)) {
      return "kpi_dashboard";
    }

    const compKw = countKeywords(all, ["ប្រៀបធៀប", "ទល់នឹង", "ភាពខុសគ្នា", "ភាពដូចគ្នា", "គុណសម្បត្តិ", "គុណវិបត្តិ", "បញ្ហា", "ដំណោះស្រាយ", "មុន", "ក្រោយ", "vs", "compare", "contrast", "pros", "cons", "problem", "solution"]) >= 1;
    if (compKw && n >= 2 && prev !== "comparison_2col") {
      return "comparison_2col";
    }

    const procKw = countKeywords(all, ["ជំហាន", "ដំណើរការ", "វិធីសាស្ត្រ", "លំហូរ", "របៀប", "អនុវត្ត", "step", "process", "workflow", "method", "procedure", "pipeline", "stage"]) > 0;
    if (procKw && n >= 2 && n <= 4 && prev !== "process_flow") {
      return "process_flow";
    }

    const matKw = countKeywords(all, ["swot", "ចំណុចខ្លាំង", "ចំណុចខ្សោយ", "ឱកាស", "ការគំរាមកំហែង", "សសរស្តម្ភ", "matrix", "pillar"]) > 0;
    if ((matKw || n === 4) && n >= 3 && n <= 4 && prev !== "matrix_2x2") {
      return "matrix_2x2";
    }

    const avgChars = n > 0 ? sec.points.reduce((s, p) => s + p.length, 0) / n : 0;
    if (avgChars > 115) return "split_narrative";
    if (n >= 2 && n <= 3 && prev !== "icon_cards") return "icon_cards";

    const cycle = ["split_narrative", "icon_cards", "matrix_2x2"];
    let pick = cycle[idx % cycle.length];
    if (prev && pick === prev) pick = cycle[(idx + 1) % cycle.length];
    if (pick === "matrix_2x2" && n < 3) pick = "split_narrative";
    return pick;
  }

  function badgeForVisual(v) {
    switch (v) {
      case "article_clauses": return "មាត្រាច្បាប់";
      case "process_flow": return "ដំណើរការ";
      case "timeline": return "កាលវិភាគ";
      case "kpi_dashboard": return "ទិន្នន័យ KPI";
      case "comparison_2col": return "ប្រៀបធៀប";
      case "matrix_2x2": return "ម៉ាទ្រីស 2×2";
      case "icon_cards": return "ចំណុចសំខាន់";
      default: return "ខ្លឹមសារស្នូល";
    }
  }

  function buildSlideTakeaway(sec) {
    if (!sec || !sec.points.length) return "";
    if (sec.visual === "comparison_2col") return "សំយោគ៖ ការប្រៀបធៀបចំណុចទាំងពីរជួយបង្ហាញភាពខុសគ្នា និងតុល្យភាពនៃខ្លឹមសារស្នូល។";
    if (sec.visual === "article_clauses") return "ខ្លឹមសារស្នូល៖ គោលការណ៍គតិយុត្ត និងបទប្បញ្ញត្តិសំខាន់ៗដែលបានកំណត់ក្នុងមាត្រាខាងលើ។";
    if (sec.visual === "process_flow") return "លទ្ធផលរំពឹងទុក៖ ការអនុវត្តតាមលំដាប់ជំហានទាំង " + sec.points.length + " ធានាបានប្រសិទ្ធភាព និងភាពច្បាស់លាស់។";
    return "";
  }

  function analyzeAndPlan(opts) {
    const o = opts || {};
    const parsed = parseSectionsSmart(o.rawText || "");
    const title = (o.title || "").trim() || parsed.detectedTitle || "បទបង្ហាញប្រធានបទ";
    const fullText = title + " " + (o.subtitle || "") + " " + (o.rawText || "");
    const layoutVariant = Math.max(0, parseInt(o.layoutVariant || 0, 10) || 0);
    const templateVariant = Math.max(0, parseInt(o.templateVariant || 0, 10) || 0);
    const det = detectDomainAndTheme(fullText, o.themeChoice || "auto", templateVariant);
    const allowSmart = o.smartDiagrams !== false;

    let prev = null;
    for (let i = 0; i < parsed.sections.length; i++) {
      const v = classifySlideVisual(parsed.sections[i], i, prev, allowSmart, layoutVariant);
      parsed.sections[i].visual = v;
      parsed.sections[i].visualBadge = badgeForVisual(v);
      parsed.sections[i].keyTakeaway = buildSlideTakeaway(parsed.sections[i]);
      prev = v;
    }

    const incCov = o.includeCover !== false;
    const incAg = o.includeAgenda !== false && parsed.sections.length >= 2;
    const incSum = o.includeSummary !== false;
    const total = parsed.sections.length + (incCov ? 1 : 0) + (incAg ? 1 : 0) + (incSum ? 1 : 0);

    return {
      presentationTitle: title,
      subtitle: (o.subtitle || "").trim() || ("កិច្ចការស្រាវជ្រាវ៖ " + det.domainKh),
      domainKey: det.domainKey,
      domainLabelKh: det.domainKh,
      domainLabelEn: det.domainEn,
      matchedTemplateId: det.spec.id,
      isCustomDesign: det.isCustom,
      themeSpec: det.spec,
      sections: parsed.sections,
      estimatedTotalSlides: total,
      layoutVariant,
      templateVariant
    };
  }

  // ==================== LOGO PARSER (DUAL LOGOS — LEFT & RIGHT) ====================

  function decodeBase64ToBytes(b64) {
    if (typeof Buffer !== "undefined") return new Uint8Array(Buffer.from(b64, "base64"));
    const bin = atob(b64);
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  }

  function sniffImageDimensions(bytes, ext) {
    if (!bytes || bytes.length < 24) return { w: 1, h: 1 };
    if (ext === "png" && bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4E && bytes[3] === 0x47) {
      const w = ((bytes[16] << 24) | (bytes[17] << 16) | (bytes[18] << 8) | bytes[19]) >>> 0;
      const h = ((bytes[20] << 24) | (bytes[21] << 16) | (bytes[22] << 8) | bytes[23]) >>> 0;
      if (w > 0 && h > 0) return { w, h };
    }
    if (ext === "jpg" && bytes[0] === 0xFF && bytes[1] === 0xD8) {
      let off = 2;
      while (off + 9 < bytes.length) {
        if (bytes[off] !== 0xFF) { off++; continue; }
        const marker = bytes[off + 1];
        if (marker === 0xC0 || marker === 0xC1 || marker === 0xC2) {
          const h = (bytes[off + 5] << 8) | bytes[off + 6];
          const w = (bytes[off + 7] << 8) | bytes[off + 8];
          if (w > 0 && h > 0) return { w, h };
          break;
        }
        const segLen = (bytes[off + 2] << 8) | bytes[off + 3];
        if (segLen < 2) break;
        off += 2 + segLen;
      }
    }
    return { w: 1, h: 1 };
  }

  function parseOneLogo(dataUrl, wHint, hHint) {
    const raw = String(dataUrl || "").trim();
    if (!raw) return null;
    const m = /^data:image\/(png|jpeg|jpg);base64,([A-Za-z0-9+/=\s]+)$/i.exec(raw);
    if (!m) return null;
    const ext = m[1].toLowerCase() === "png" ? "png" : "jpg";
    const bytes = decodeBase64ToBytes(m[2].replace(/\s+/g, ""));
    if (!bytes || bytes.length < 32) return null;
    const dims = (wHint > 0 && hHint > 0) ? { w: Number(wHint), h: Number(hHint) } : sniffImageDimensions(bytes, ext);
    return { ext, bytes, width: dims.w, height: dims.h };
  }

  // ==================== DRAWINGML HELPERS ====================

  function splitPointTitleBody(pt) {
    const s = String(pt || "");
    let sep = s.indexOf("៖");
    if (sep < 0) sep = s.indexOf(":");
    if (sep > 2 && sep <= 48 && sep < s.length - 2) return { head: s.slice(0, sep).trim(), body: s.slice(sep + 1).trim() };
    let dash = s.indexOf(" — ");
    if (dash < 0) dash = s.indexOf(" - ");
    if (dash > 2 && dash <= 44 && dash < s.length - 4) return { head: s.slice(0, dash).trim(), body: s.slice(dash + 3).trim() };
    return { head: "", body: s };
  }

  function autoFitBodySize(txt, maxSz, minSz, softChars) {
    if (!txt) return maxSz;
    const len = txt.length;
    if (len <= softChars) return maxSz;
    let sz = maxSz * (0.55 + 0.45 * (softChars / len));
    if (sz < minSz) sz = minSz;
    if (sz > maxSz) sz = maxSz;
    return Math.round(sz * 10) / 10;
  }

  function pShapeXml(id, name, prst, x, y, w, h, fillHex, alphaPct, lineHex, linePt, roundAdj) {
    const fillXml = fillHex
      ? `<a:solidFill><a:srgbClr val="${stripHash(fillHex)}">${(alphaPct > 0 && alphaPct < 100) ? `<a:alpha val="${Math.round(alphaPct * 1000)}"/>` : ""}</a:srgbClr></a:solidFill>`
      : `<a:noFill/>`;
    const lnXml = (lineHex && linePt > 0)
      ? `<a:ln w="${ptPosE(linePt)}"><a:solidFill><a:srgbClr val="${stripHash(lineHex)}"/></a:solidFill></a:ln>`
      : `<a:ln><a:noFill/></a:ln>`;
    const avLst = (prst === "roundRect" && typeof roundAdj === "number")
      ? `<a:avLst><a:gd name="adj" fmla="val ${Math.round(roundAdj * 100000)}"/></a:avLst>`
      : `<a:avLst/>`;
    return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${escXml(name)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${ptE(x)}" y="${ptE(y)}"/><a:ext cx="${ptPosE(w)}" cy="${ptPosE(h)}"/></a:xfrm><a:prstGeom prst="${prst}">${avLst}</a:prstGeom>${fillXml}${lnXml}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="km-KH" noProof="1" err="0"/></a:p></p:txBody></p:sp>`;
  }

  function pTextBoxXml(id, name, x, y, w, h, text, font, szPt, colorHex, align, bold, vAnchor, spcAftPt) {
    const col = stripHash(colorHex, "1E293B");
    const sz = Math.max(700, Math.round(szPt * 100));
    const anchor = vAnchor === "ctr" ? "ctr" : (vAnchor === "b" ? "b" : "t");
    const spcAft = Math.round((spcAftPt != null ? spcAftPt : 2) * 100);
    const lines = String(text == null ? "" : text).replace(/\r\n/g, "\n").replace(/\r/g, "\n").split("\n");
    const pXml = lines.map((ln) => {
      if (!ln) return `<a:p><a:pPr algn="${align || "l"}"><a:spcAft><a:spcPts val="${spcAft}"/></a:spcAft></a:pPr><a:endParaRPr lang="km-KH" sz="${sz}" noProof="1" err="0"/></a:p>`;
      return `<a:p><a:pPr algn="${align || "l"}"><a:spcAft><a:spcPts val="${spcAft}"/></a:spcAft></a:pPr><a:r><a:rPr lang="km-KH" sz="${sz}"${bold ? ' b="1"' : ''} noProof="1" err="0"><a:solidFill><a:srgbClr val="${col}"/></a:solidFill><a:latin typeface="${escXml(font)}"/><a:ea typeface="${escXml(font)}"/><a:cs typeface="${escXml(font)}"/></a:rPr><a:t>${escXml(ln)}</a:t></a:r></a:p>`;
    }).join("");
    return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${escXml(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${ptE(x)}" y="${ptE(y)}"/><a:ext cx="${ptPosE(w)}" cy="${ptPosE(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr wrap="square" anchor="${anchor}" lIns="50800" tIns="38100" rIns="50800" bIns="38100"><a:noAutofit/></a:bodyPr><a:lstStyle/>${pXml}</p:txBody></p:sp>`;
  }

  function pDualColorBoxXml(id, name, x, y, w, h, lblPart, valPart, font, szPt, lblHex, valHex) {
    const sz = Math.max(800, Math.round(szPt * 100));
    const r1 = `<a:r><a:rPr lang="km-KH" sz="${sz}" noProof="1" err="0"><a:solidFill><a:srgbClr val="${stripHash(lblHex, "FFFFFF")}"/></a:solidFill><a:latin typeface="${escXml(font)}"/><a:ea typeface="${escXml(font)}"/><a:cs typeface="${escXml(font)}"/></a:rPr><a:t>${escXml(lblPart || "")}</a:t></a:r>`;
    const r2 = `<a:r><a:rPr lang="km-KH" sz="${sz}" b="1" noProof="1" err="0"><a:solidFill><a:srgbClr val="${stripHash(valHex, "D4A738")}"/></a:solidFill><a:latin typeface="${escXml(font)}"/><a:ea typeface="${escXml(font)}"/><a:cs typeface="${escXml(font)}"/></a:rPr><a:t>${escXml(valPart || "")}</a:t></a:r>`;
    return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${escXml(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${ptE(x)}" y="${ptE(y)}"/><a:ext cx="${ptPosE(w)}" cy="${ptPosE(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr wrap="square" anchor="ctr" lIns="50800" tIns="38100" rIns="50800" bIns="38100"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:pPr algn="l"/>${r1}${r2}</a:p></p:txBody></p:sp>`;
  }

  function pIconCircleXml(id, name, cx, cy, diam, bgHex, txtHex, glyph) {
    const sz = Math.max(800, Math.round(diam * 0.45 * 100));
    return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${escXml(name)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${ptE(cx)}" y="${ptE(cy)}"/><a:ext cx="${ptPosE(diam)}" cy="${ptPosE(diam)}"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${stripHash(bgHex)}"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr wrap="none" anchor="ctr" lIns="0" tIns="0" rIns="0" bIns="0"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="${sz}" b="1" noProof="1" err="0"><a:solidFill><a:srgbClr val="${stripHash(txtHex, "FFFFFF")}"/></a:solidFill><a:latin typeface="Segoe UI Symbol"/><a:cs typeface="Segoe UI Symbol"/></a:rPr><a:t>${escXml(glyph)}</a:t></a:r></a:p></p:txBody></p:sp>`;
  }

  function pLogoInBadgeXml(nextId, badgeName, picName, rId, logo, bx, by, diam, ringHex, fbGlyph, fbHex) {
    let sh = pShapeXml(nextId(), badgeName, "ellipse", bx, by, diam, diam, "FFFFFF", 100, ringHex, 2.2);
    if (logo && rId) {
      const maxW = diam - 16, maxH = diam - 16;
      const ratio = Math.min(maxW / Math.max(1, logo.width), maxH / Math.max(1, logo.height));
      const imgW = logo.width * ratio, imgH = logo.height * ratio;
      const px = bx + 8 + (maxW - imgW) / 2, py = by + 8 + (maxH - imgH) / 2;
      sh += `<p:pic><p:nvPicPr><p:cNvPr id="${nextId()}" name="${escXml(picName)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="${ptE(px)}" y="${ptE(py)}"/><a:ext cx="${ptPosE(imgW)}" cy="${ptPosE(imgH)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
    } else if (fbGlyph) {
      sh += pTextBoxXml(nextId(), picName, bx + 6, by + 6, diam - 12, diam - 12, fbGlyph, "Segoe UI Symbol", diam * 0.44, fbHex, "ctr", true, "ctr", 0);
    }
    return sh;
  }

  function toKhmerDigits(num) {
    const kh = ["០", "១", "២", "៣", "៤", "៥", "៦", "៧", "៨", "៩"];
    return String(num).replace(/[0-9]/g, (d) => kh[Number(d)]);
  }

  // ==================== SMART SEMANTIC IMAGE-TO-SLIDE MATCHING (V38) ====================
  const IMAGE_SEMANTIC_BUCKETS = [
    { key: "finance", kws: ["chart", "graph", "kpi", "finance", "money", "budget", "revenue", "profit", "sales", "growth", "stat", "data", "table", "economy", "bank", "tax", "សេដ្ឋកិច្ច", "ហិរញ្ញវត្ថុ", "ថវិកា", "ប្រាក់", "ចំណូល", "ស្ថិតិ", "តួលេខ", "ក្រាហ្វិក", "ទីផ្សារ", "ធនាគារ"] },
    { key: "education", kws: ["school", "univ", "university", "college", "student", "class", "study", "book", "library", "grad", "thesis", "learn", "teacher", "prof", "campus", "សាលា", "សាកលវិទ្យាល័យ", "និស្សិត", "សិស្ស", "សិក្សា", "អប់រំ", "សៀវភៅ", "សារណា", "បង្រៀន", "ស្រាវជ្រាវ"] },
    { key: "tech", kws: ["tech", "ai", "digital", "computer", "laptop", "code", "app", "mobile", "cloud", "server", "network", "system", "cyber", "software", "robot", "បច្ចេកវិទ្យា", "ឌីជីថល", "កុំព្យូទ័រ", "ប្រព័ន្ធ", "ទូរស័ព្ទ", "កម្មវិធី", "អ៊ីនធឺណិត"] },
    { key: "law", kws: ["law", "legal", "court", "gov", "ministry", "admin", "policy", "constitution", "article", "justice", "public", "state", "parliament", "ច្បាប់", "រដ្ឋបាល", "រដ្ឋធម្មនុញ្ញ", "មាត្រា", "ក្រសួង", "សាធារណៈ", "គោលនយោបាយ", "យុត្តិធម៌", "តុលាការ"] },
    { key: "team", kws: ["team", "people", "staff", "meeting", "group", "hr", "leader", "manager", "collab", "workshop", "conference", "member", "ក្រុម", "បុគ្គលិក", "ប្រជុំ", "ធនធានមនុស្ស", "ដឹកនាំ", "សហការ", "អ្នកដឹកនាំ", "សិក្ខាសាលា"] },
    { key: "process", kws: ["process", "flow", "workflow", "step", "diagram", "roadmap", "plan", "strategy", "cycle", "method", "model", "framework", "ដំណើរការ", "ជំហាន", "ផែនការ", "យុទ្ធសាស្ត្រ", "វិធីសាស្ត្រ", "គំរូ", "លំហូរ"] },
    { key: "health", kws: ["health", "med", "hospital", "doctor", "nurse", "clinic", "patient", "care", "bio", "pharma", "សុខាភិបាល", "មន្ទីរពេទ្យ", "ពេទ្យ", "សុខភាព", "ជំងឺ", "ព្យាបាល"] },
    { key: "nature", kws: ["agri", "farm", "green", "eco", "env", "nature", "climate", "water", "forest", "energy", "solar", "កសិកម្ម", "បរិស្ថាន", "ធម្មជាតិ", "ទឹក", "ព្រៃឈើ", "ថាមពល"] },
    { key: "building", kws: ["office", "building", "city", "hotel", "architecture", "project", "site", "infra", "road", "bridge", "អគារ", "ការិយាល័យ", "ទីក្រុង", "ហេដ្ឋារចនាសម្ព័ន្ធ", "គម្រោង"] },
    { key: "summary", kws: ["result", "conclusion", "summary", "future", "vision", "goal", "target", "award", "success", "trophy", "លទ្ធផល", "សន្និដ្ឋាន", "សមិទ្ធផល", "គោលដៅ", "ចក្ខុវិស័យ", "ជោគជ័យ"] }
  ];

  function tokenizeBilingual(txt) {
    return String(txt || "")
      .toLowerCase()
      .replace(/[_\-\./\\,:;!?()[\]{}"'«»។៕៖]+/g, " ")
      .split(/\s+/)
      .filter((w) => w.length >= 2);
  }

  function isGenericFilename(name) {
    const base = String(name || "").replace(/\.[^.]+$/, "").trim();
    if (!base) return true;
    return /^(img|image|pic|picture|photo|dsc|pxl|screenshot|screen|capture|slide|unnamed|media|file)[\s_\-0-9]*$/i.test(base) || /^[0-9_\-\s]+$/.test(base);
  }

  function buildSmartImageCaption(img, sec) {
    if (img && String(img.caption || "").trim()) {
      return String(img.caption).trim();
    }
    const cleanFile = img && img.name && !isGenericFilename(img.name)
      ? String(img.name).replace(/\.[^.]+$/, "").replace(/[_\-]+/g, " ").trim()
      : "";
    const topic = sec && sec.heading ? String(sec.heading).replace(/^(ជំពូកទី[\u17E0-\u17E90-9]+\s*[:៖\-]?\s*|[\u17E0-\u17E90-9]+[\.\)]\s*)/, "").trim() : "";
    if (cleanFile && topic) {
      const shortT = topic.length > 34 ? topic.slice(0, 32) + "..." : topic;
      return `រូបភាព៖ ${cleanFile} (${shortT})`;
    }
    if (cleanFile) return `រូបភាពបង្ហាញ៖ ${cleanFile}`;
    if (topic) {
      const shortT = topic.length > 44 ? topic.slice(0, 42) + "..." : topic;
      return `រូបភាពបង្ហាញពី៖ ${shortT}`;
    }
    return "រូបភាពបញ្ជាក់ខ្លឹមសារស្លាយ";
  }

  function scoreImageForSection(img, sec) {
    const imgText = `${img.caption || ""} ${img.keywords || ""} ${isGenericFilename(img.name) ? "" : (img.name || "").replace(/\.[^.]+$/, "")}`.toLowerCase();
    if (!imgText.trim()) return 0;
    const secText = `${sec.heading || ""} ${(sec.points || []).join(" ")}`.toLowerCase();
    const imgTokens = tokenizeBilingual(imgText);
    const secSet = new Set(tokenizeBilingual(secText));
    let score = 0;
    for (const tk of imgTokens) {
      if (secSet.has(tk)) score += 6;
      else if (tk.length >= 3 && secText.includes(tk)) score += 4;
    }
    for (const b of IMAGE_SEMANTIC_BUCKETS) {
      const imgHit = b.kws.some((kw) => imgText.includes(kw));
      if (!imgHit) continue;
      let secHits = 0;
      for (const kw of b.kws) {
        if (secText.includes(kw)) secHits++;
      }
      if (secHits > 0) score += 5 + Math.min(6, secHits * 2);
    }
    return score;
  }

  function matchContentImagesToSlides(sections, rawImages) {
    const result = new Map();
    if (!Array.isArray(rawImages) || rawImages.length === 0 || !sections.length) return result;

    const parsedImgs = [];
    for (let i = 0; i < rawImages.length; i++) {
      const ri = rawImages[i];
      if (!ri || !ri.dataUrl) continue;
      const p = parseOneLogo(ri.dataUrl, ri.width, ri.height);
      if (!p) continue;
      parsedImgs.push({
        idx: i,
        bytes: p.bytes,
        ext: p.ext,
        width: p.width,
        height: p.height,
        name: ri.name || ("image_" + (i + 1) + "." + p.ext),
        caption: ri.caption || "",
        keywords: ri.keywords || "",
        slideIndex: (typeof ri.slideIndex === "number" && ri.slideIndex >= 0) ? ri.slideIndex : -1,
        mediaName: `content_img_${i + 1}.${p.ext}`
      });
    }
    if (!parsedImgs.length) return result;

    const usedSlides = new Set();
    const usedImgs = new Set();

    for (const img of parsedImgs) {
      if (img.slideIndex >= 0 && img.slideIndex < sections.length && !usedSlides.has(img.slideIndex)) {
        img.finalCaption = buildSmartImageCaption(img, sections[img.slideIndex]);
        result.set(img.slideIndex, img);
        usedSlides.add(img.slideIndex);
        usedImgs.add(img.idx);
      }
    }

    const pairs = [];
    for (const img of parsedImgs) {
      if (usedImgs.has(img.idx)) continue;
      for (let si = 0; si < sections.length; si++) {
        if (usedSlides.has(si)) continue;
        const sc = scoreImageForSection(img, sections[si]);
        if (sc >= 4) pairs.push({ img, si, sc });
      }
    }
    pairs.sort((a, b) => b.sc - a.sc);
    for (const pr of pairs) {
      if (usedImgs.has(pr.img.idx) || usedSlides.has(pr.si)) continue;
      pr.img.finalCaption = buildSmartImageCaption(pr.img, sections[pr.si]);
      result.set(pr.si, pr.img);
      usedSlides.add(pr.si);
      usedImgs.add(pr.img.idx);
    }

    const remImgs = parsedImgs.filter((im) => !usedImgs.has(im.idx));
    const freeSlides = [];
    for (let si = 0; si < sections.length; si++) {
      if (!usedSlides.has(si)) freeSlides.push(si);
    }
    if (remImgs.length > 0 && freeSlides.length > 0) {
      const step = freeSlides.length / remImgs.length;
      for (let k = 0; k < remImgs.length && k < freeSlides.length; k++) {
        const si = freeSlides[Math.min(freeSlides.length - 1, Math.floor(k * step))];
        if (usedSlides.has(si)) continue;
        remImgs[k].finalCaption = buildSmartImageCaption(remImgs[k], sections[si]);
        result.set(si, remImgs[k]);
        usedSlides.add(si);
      }
    }

    return result;
  }

  function pFramedImageCardXml(nextId, baseName, rId, imgObj, x, y, w, h, dkHex, accHex, whiteHex, borderHex, bodyHex, bodyFont, bodySz) {
    let sh = "";
    const capH = 44;
    const frameH = Math.max(100, h - capH - 8);

    sh += pShapeXml(nextId(), baseName + "_ACC", "roundRect", x + 7, y + 7, w - 4, frameH, accHex, 30, accHex, 1.2, 0.05);
    sh += pShapeXml(nextId(), baseName + "_MAT", "roundRect", x, y, w - 6, frameH, whiteHex, 100, borderHex, 1.3, 0.05);
    sh += pShapeXml(nextId(), baseName + "_TOP", "rect", x + 14, y, w - 34, 4, accHex, 100, null, 0);

    const pad = 10;
    const ix = x + pad, iy = y + pad + 2, iw = w - 6 - pad * 2, ih = frameH - pad * 2 - 4;

    if (rId && imgObj) {
      let fw = iw, fh = ih;
      const ratio = (imgObj.width || 4) / Math.max(1, imgObj.height || 3);
      if (iw / ih > ratio) { fw = ih * ratio; fh = ih; } else { fw = iw; fh = iw / ratio; }
      const px = ix + (iw - fw) / 2;
      const py = iy + (ih - fh) / 2;
      sh += pShapeXml(nextId(), baseName + "_WIN", "roundRect", ix, iy, iw, ih, "F1F5F9", 100, borderHex, 0.6, 0.03);
      sh += `<p:pic><p:nvPicPr><p:cNvPr id="${nextId()}" name="${escXml(baseName + "_PIC")}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>` +
        `<p:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
        `<p:spPr><a:xfrm><a:off x="${ptPosE(px)}" y="${ptPosE(py)}"/><a:ext cx="${ptE(fw)}" cy="${ptE(fh)}"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 3000"/></a:avLst></a:prstGeom><a:ln w="9525"><a:solidFill><a:srgbClr val="${accHex}"/></a:solidFill></a:ln></p:spPr></p:pic>`;
    } else {
      sh += pShapeXml(nextId(), baseName + "_SLOT", "roundRect", ix, iy, iw, ih, dkHex, 7, accHex, 1.4, 0.04);
      sh += pIconCircleXml(nextId(), baseName + "_ICO", ix + (iw - 52) / 2, iy + ih * 0.28, 52, dkHex, whiteHex, "\u25A3");
      sh += pTextBoxXml(nextId(), baseName + "_HINT", ix + 14, iy + ih * 0.28 + 60, iw - 28, 44, "ទីតាំងដាក់រូបភាពបញ្ជាក់ខ្លឹមសារ\n(ចុចបញ្ចូលរូបភាពក្នុង PowerPoint)", bodyFont, Math.max(9.5, bodySz - 1), dkHex, "ctr", true, "ctr", 2);
    }

    const cy = y + frameH + 8;
    const capTxt = (imgObj && imgObj.finalCaption) ? imgObj.finalCaption : "រូបភាពបញ្ជាក់ខ្លឹមសារស្លាយ";
    sh += pShapeXml(nextId(), baseName + "_CAPBG", "roundRect", x, cy, w - 6, capH, whiteHex, 96, borderHex, 1, 0.14);
    sh += pShapeXml(nextId(), baseName + "_CAPBAR", "rect", x, cy + 7, 5, capH - 14, accHex, 100, null, 0);
    sh += pTextBoxXml(nextId(), baseName + "_CAPTX", x + 12, cy + 4, w - 24, capH - 8, capTxt, bodyFont, Math.max(9.5, Math.min(bodySz, 11)), bodyHex, "l", false, "ctr", 0);
    return sh;
  }

  // ==================== FULL DECK PPTX BUILDER (EXACT IMAGE 1 COVER + SEMANTIC LAYOUTS + V38 IMAGES & CUSTOM CHROME) ====================

  function buildAutoSlideDeckPptxBase64(opts) {
    const o = opts || {};
    const plan = analyzeAndPlan(o);
    const spec = plan.themeSpec;
    const logoL = parseOneLogo(o.logoDataUrl, o.logoWidth, o.logoHeight);
    const logoR = parseOneLogo(o.logoRightDataUrl, o.logoRightWidth, o.logoRightHeight);
    const W = 960, H = 540;
    const headFont = (o.headingFont || "").trim() || "Khmer OS Muol Light";
    const bodyFont = (o.bodyFont || "").trim() || "Khmer OS Siemreap";
    const headBaseSz = Math.max(10, Math.min(28, Number(o.headingSize) || 12));
    const bodyBaseSz = Math.max(9, Math.min(20, Number(o.bodySize) || 11));
    const showHeaderLogo = o.showHeaderLogo !== false;
    const showPageNumbers = o.showPageNumbers !== false;
    const pageNumStyle = String(o.pageNumStyle || "khmer").toLowerCase();
    const showAutoImageFrames = o.showAutoImageFrames === true;

    const matchedImageMap = matchContentImagesToSlides(plan.sections, o.contentImages || []);
    const extraMediaEntries = [];
    const addedMediaNames = new Set();

    const dk = stripHash(spec.dk, "4A141D");
    const dk2 = stripHash(spec.dk2, "330B12");
    const lt = stripHash(spec.lt, "FAF6EE");
    const acc = stripHash(spec.acc, "C99A2E");
    const accSoft = stripHash(spec.accSoft, "F2D99B");
    const acc2 = stripHash(spec.acc2 || "1B6B5A", "1B6B5A");
    const titleLt = stripHash(spec.titleLt || spec.dk, "4A141D");
    const bodyHex = "1E293B";
    const whiteHex = "FFFFFF";
    const mutedHex = "64748B";
    const borderHex = "D8E2EE";
    const tintHex = "F8FAFC";
    const pal = (spec.pal5 && spec.pal5.length >= 4) ? spec.pal5.map((c) => stripHash(c)) : [dk2, dk, acc, acc2, titleLt];

    let covJpg = null, cntJpg = null;
    if (!plan.isCustomDesign && typeof document !== "undefined" && global.VthoeurnKhmerTemplates && typeof global.VthoeurnKhmerTemplates.renderSlideBgJpegBytes === "function") {
      try {
        covJpg = global.VthoeurnKhmerTemplates.renderSlideBgJpegBytes(spec, true);
        cntJpg = global.VthoeurnKhmerTemplates.renderSlideBgJpegBytes(spec, false);
      } catch (e) { covJpg = null; cntJpg = null; }
    }
    const useBgImages = !!(covJpg && cntJpg);

    const grpSpPrXml = `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`;
    const slides = [];
    const layoutSummaryList = [];
    let pageNum = 0;
    const totalEstimatedPages = plan.estimatedTotalSlides;

    function pushSlide(shapesXml, isDarkBg, useLogoL, useLogoR, extraImg) {
      const bgXml = useBgImages
        ? `<p:bg><p:bgPr><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>`
        : `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="${isDarkBg ? dk : lt}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`;

      let rels = `  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>\n`;
      if (useBgImages) rels += `  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${isDarkBg ? "cover_hol.jpg" : "content_hol.jpg"}"/>\n`;
      if (useLogoL && logoL) rels += `  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/user_logo_l.${logoL.ext}"/>\n`;
      if (useLogoR && logoR) rels += `  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/user_logo_r.${logoR.ext}"/>\n`;
      if (extraImg && extraImg.mediaName) {
        rels += `  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${extraImg.mediaName}"/>\n`;
        if (!addedMediaNames.has(extraImg.mediaName)) {
          addedMediaNames.add(extraImg.mediaName);
          extraMediaEntries.push({ name: `ppt/media/${extraImg.mediaName}`, data: extraImg.bytes });
        }
      }

      slides.push({
        xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" showMasterSp="0">
  <p:cSld>
    ${bgXml}
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>${grpSpPrXml}
      ${shapesXml}
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>`,
        rels: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
${rels}</Relationships>`
      });
    }

    const layoutStyleMode = (plan.layoutVariant || 0) % 3;

    function formatSlidePageNum(cur, tot) {
      if (pageNumStyle === "arabic") return `${cur} / ${tot}`;
      return `${toKhmerDigits(cur)} / ${toKhmerDigits(tot)}`;
    }

    function drawHeaderFooterChrome(nextId, title, badgeTxt, curPage) {
      let sh = "";
      const hasHdrText = !!((o.customHeaderLeft || "").trim() || (o.customHeaderRight || "").trim());
      const useL = showHeaderLogo && !!logoL;
      const useR = showHeaderLogo && !!logoR;
      const logoReserve = (useL ? 56 : 0) + (useR ? 54 : 0);
      const hdrTitleSz = Math.max(headBaseSz, autoFitBodySize(title, Math.max(headBaseSz + 4, 15.5), headBaseSz, 46));

      if (layoutStyleMode === 1) {
        sh += pShapeXml(nextId(), "AS_HDR_BAR", "rect", 0, 0, W, 68, whiteHex, 96, null, 0);
        sh += pShapeXml(nextId(), "AS_HDR_PIL", "rect", 0, 0, 10, 68, dk, 100, null, 0);
        sh += pShapeXml(nextId(), "AS_HDR_ACC", "rect", 0, 67, W, 2.5, acc, 100, null, 0);
        sh += pShapeXml(nextId(), "AS_BADGE", "roundRect", 26, 18, 114, 30, dk, 100, null, 0, 0.45);
        sh += pTextBoxXml(nextId(), "AS_BADGE_T", 26, 18, 114, 30, badgeTxt, bodyFont, Math.min(bodyBaseSz, 10), accSoft, "ctr", true, "ctr", 0);
        const maxTitleW = W - 170 - logoReserve;
        if (hasHdrText) {
          const topStrip = [(o.customHeaderLeft || "").trim(), (o.customHeaderRight || "").trim()].filter(Boolean).join("  •  ");
          sh += pTextBoxXml(nextId(), "AS_HDR_SUB", 152, 6, maxTitleW, 16, topStrip, bodyFont, Math.max(8.5, bodyBaseSz - 2), mutedHex, "l", false, "ctr", 0);
          sh += pTextBoxXml(nextId(), "AS_TITLE", 152, 22, maxTitleW, 40, title, headFont, hdrTitleSz, titleLt, "l", false, "ctr", 0);
        } else {
          sh += pTextBoxXml(nextId(), "AS_TITLE", 152, 11, maxTitleW, 46, title, headFont, hdrTitleSz, titleLt, "l", false, "ctr", 0);
        }
      } else {
        sh += pShapeXml(nextId(), "AS_HDR_BAR", "rect", 0, 0, W, 66, dk, 98, null, 0);
        sh += pShapeXml(nextId(), "AS_HDR_ACC", "rect", 0, 66, W, 3.5, acc, 100, null, 0);
        if (layoutStyleMode === 2) {
          sh += pShapeXml(nextId(), "AS_HDR_TOP", "rect", 0, 0, W, 4, acc, 100, null, 0);
        }
        sh += pShapeXml(nextId(), "AS_BADGE", "roundRect", 28, 17, 114, 30, acc, 100, null, 0, 0.45);
        sh += pTextBoxXml(nextId(), "AS_BADGE_T", 28, 17, 114, 30, badgeTxt, bodyFont, Math.min(bodyBaseSz, 10), dk, "ctr", true, "ctr", 0);
        const maxTitleW = W - 172 - logoReserve;
        if (hasHdrText) {
          const topStrip = [(o.customHeaderLeft || "").trim(), (o.customHeaderRight || "").trim()].filter(Boolean).join("  •  ");
          sh += pTextBoxXml(nextId(), "AS_HDR_SUB", 154, 6, maxTitleW, 16, topStrip, bodyFont, Math.max(8.5, bodyBaseSz - 2), accSoft, "l", false, "ctr", 0);
          sh += pTextBoxXml(nextId(), "AS_TITLE", 154, 21, maxTitleW, 40, title, headFont, hdrTitleSz, whiteHex, "l", false, "ctr", 0);
        } else {
          sh += pTextBoxXml(nextId(), "AS_TITLE", 154, 10, maxTitleW, 46, title, headFont, hdrTitleSz, whiteHex, "l", false, "ctr", 0);
        }
      }

      if (useL && useR) {
        sh += pLogoInBadgeXml(nextId, "AS_ML_BG", "AS_MINI_LOGO_L", "rId3", logoL, W - 114, 10, 44, acc, "", dk);
        sh += pLogoInBadgeXml(nextId, "AS_MR_BG", "AS_MINI_LOGO_R", "rId4", logoR, W - 62, 10, 44, acc, "", dk);
      } else if (useL) {
        sh += pLogoInBadgeXml(nextId, "AS_ML_BG", "AS_MINI_LOGO", "rId3", logoL, W - 66, 9, 48, acc, "", dk);
      } else if (useR) {
        sh += pLogoInBadgeXml(nextId, "AS_MR_BG", "AS_MINI_LOGO_R", "rId4", logoR, W - 66, 9, 48, acc, "", dk);
      }

      sh += pShapeXml(nextId(), "AS_FTR_LN", "rect", 32, H - 28, W - 64, 1, borderHex, 100, null, 0);
      const customFtr = (o.customFooterText || "").trim();
      const defaultFtr = ((o.organization || "").trim() || plan.presentationTitle) + ((o.presenter || "").trim() ? ("  •  " + o.presenter.trim()) : ("  •  " + plan.presentationTitle));
      let ftrTxt = customFtr || defaultFtr;
      if (ftrTxt.length > 84) ftrTxt = ftrTxt.slice(0, 82) + "...";
      sh += pTextBoxXml(nextId(), "AS_FTR_L", 32, H - 25, W - 160, 20, ftrTxt, bodyFont, Math.max(9, Math.min(bodyBaseSz, 11) - 1), mutedHex, "l", false, "ctr", 0);
      if (showPageNumbers) {
        sh += pTextBoxXml(nextId(), "AS_FTR_PG", W - 114, H - 25, 82, 20, formatSlidePageNum(curPage, totalEstimatedPages), bodyFont, Math.max(9.5, Math.min(bodyBaseSz, 11)), titleLt, "r", true, "ctr", 0);
      }
      return sh;
    }

    // ==================== 1. EXECUTIVE DUAL-LOGO COVER SLIDE (EXACT IMAGE 1 STANDARD + ADAPTIVE COLOR!) ====================
    if (o.includeCover !== false) {
      pageNum++;
      let sid = 2;
      const nextId = () => sid++;
      let sh = "";

      if (layoutStyleMode === 0) {
        // Classic Executive Right Arc
        sh += pShapeXml(nextId(), "AS_COV_ARC", "ellipse", W * 0.66, -95, 450, 450, whiteHex, 7, null, 0);
      } else if (layoutStyleMode === 1) {
        // Royal Gold Outer Frame + Balanced Orbs
        sh += pShapeXml(nextId(), "AS_COV_FRM", "roundRect", 16, 14, W - 32, H - 28, whiteHex, 4, acc, 1.5, 0.03);
        sh += pShapeXml(nextId(), "AS_COV_ORB1", "ellipse", -110, H - 230, 340, 340, acc, 12, null, 0);
        sh += pShapeXml(nextId(), "AS_COV_ORB2", "ellipse", W - 230, -120, 340, 340, whiteHex, 8, null, 0);
      } else {
        // Executive Double Gold Bars + Center Right Glow
        sh += pShapeXml(nextId(), "AS_COV_TOPB", "rect", 0, 0, W, 8, acc, 100, null, 0);
        sh += pShapeXml(nextId(), "AS_COV_BOTB", "rect", 0, H - 8, W, 8, acc, 100, null, 0);
        sh += pShapeXml(nextId(), "AS_COV_ORB3", "ellipse", W * 0.52, -140, 520, 520, acc, 10, null, 0);
      }

      // Left & Right Circular Logo Badges
      sh += pLogoInBadgeXml(nextId, "AS_COV_BL", "AS_COV_LOGO_L", logoL ? "rId3" : null, logoL, 46, 26, 124, acc, logoL ? "" : "\u2605", dk);
      if (logoR) {
        sh += pLogoInBadgeXml(nextId, "AS_COV_BR", "AS_COV_LOGO_R", "rId4", logoR, W - 170, 26, 124, acc, "", acc);
      } else if (logoL) {
        sh += pLogoInBadgeXml(nextId, "AS_COV_BR", "AS_COV_LOGO_R", null, null, W - 170, 26, 124, acc, "\u2726", acc);
      }

      // Top Center Organization KH + EN
      const orgKh = (o.organization || "").trim() || "សាកលវិទ្យាល័យគ្រប់គ្រង និងសេដ្ឋកិច្ច";
      const orgEn = ((o.organizationEn || "").trim() || "UNIVERSITY OF MANAGEMENT AND ECONOMICS").toUpperCase();
      sh += pTextBoxXml(nextId(), "AS_COV_ORG_KH", 184, 34, W - 368, 48, orgKh, headFont, autoFitBodySize(orgKh, 22, 15.5, 38), whiteHex, "ctr", false, "ctr", 0);
      sh += pTextBoxXml(nextId(), "AS_COV_ORG_EN", 184, 84, W - 368, 30, orgEn, "Segoe UI", autoFitBodySize(orgEn, 13.5, 10, 46), acc, "ctr", true, "ctr", 0);

      // Center Gold Divider + Subtitle + Main Title
      sh += pShapeXml(nextId(), "AS_COV_DIV", "rect", (W - 360) / 2, 186, 360, 2, acc, 100, null, 0);
      sh += pTextBoxXml(nextId(), "AS_COV_SUB", 74, 198, W - 148, 44, plan.subtitle, headFont, autoFitBodySize(plan.subtitle, 16.5, 12.5, 52), acc, "ctr", false, "ctr", 0);
      sh += pTextBoxXml(nextId(), "AS_COV_TITLE", 56, 248, W - 112, 84, plan.presentationTitle, headFont, autoFitBodySize(plan.presentationTitle, 25, 17, 48), whiteHex, "ctr", false, "ctr", 0);

      // Bottom Translucent Rounded Info Box with Gold Border
      sh += pShapeXml(nextId(), "AS_COV_MBOX", "roundRect", 54, 356, W - 108, 134, whiteHex, 10, acc, 1.2, 0.08);
      const presVal = (o.presenter || "").trim() || "ក្រុមនិស្សិតស្រាវជ្រាវ";
      const degVal = (o.degree || "").trim() || ("ឆ្នាំសិក្សា " + ((o.dateText || "").trim() || String(new Date().getFullYear())));
      const profVal = (o.professor || "").trim() || plan.domainLabelKh;
      const majVal = (o.major || "").trim() || plan.domainLabelEn;
      const rightPfx = (o.professor || "").trim() ? "បង្រៀនដោយ៖ " : "វិស័យសិក្សា៖ ";

      sh += pDualColorBoxXml(nextId(), "AS_COV_L1", 84, 376, 365, 42, "និស្សិត៖ ", presVal, headFont, 15, whiteHex, acc);
      sh += pTextBoxXml(nextId(), "AS_COV_L2", 84, 422, 365, 42, degVal, bodyFont, 14.5, whiteHex, "l", false, "ctr", 0);
      sh += pDualColorBoxXml(nextId(), "AS_COV_R1", 464, 376, 415, 42, rightPfx, profVal, headFont, 15, whiteHex, acc);
      sh += pTextBoxXml(nextId(), "AS_COV_R2", 464, 422, 415, 42, majVal, bodyFont, 14.5, whiteHex, "l", false, "ctr", 0);

      pushSlide(sh, true, !!logoL, !!logoR);
    }

    // ==================== 2. AGENDA SLIDE ====================
    if (o.includeAgenda !== false && plan.sections.length >= 2) {
      pageNum++;
      let sid = 2;
      const nextId = () => sid++;
      let sh = drawHeaderFooterChrome(nextId, "មាតិកាបទបង្ហាញ (Agenda)", "មាតិកា", pageNum);

      const showN = Math.min(8, plan.sections.length);
      const cols = showN <= 4 ? 1 : 2;
      const rows = Math.ceil(showN / cols);
      const areaX = 48, areaY = 92, areaW = W - 96, areaH = H - 144;
      const gapX = 22, gapY = 14;
      const cardW = (areaW - (cols - 1) * gapX) / cols;
      const cardH = Math.min(78, (areaH - (rows - 1) * gapY) / rows);
      const totalH = rows * cardH + (rows - 1) * gapY;
      const startY = areaY + (areaH - totalH) / 2;

      for (let i = 0; i < showN; i++) {
        const col = cols === 1 ? 0 : Math.floor(i / rows);
        const row = cols === 1 ? i : (i % rows);
        const cx = areaX + col * (cardW + gapX);
        const cy = startY + row * (cardH + gapY);
        const cHex = pal[i % pal.length];
        const badgeW = cols === 1 ? 104 : 84;

        sh += pShapeXml(nextId(), "AS_AG_C" + i, "roundRect", cx, cy, cardW, cardH, whiteHex, 100, borderHex, 1, 0.14);
        sh += pShapeXml(nextId(), "AS_AG_L" + i, "rect", cx, cy + 8, 6, cardH - 16, cHex, 100, null, 0);
        sh += pIconCircleXml(nextId(), "AS_AG_N" + i, cx + 18, cy + (cardH - 36) / 2, 36, cHex, whiteHex, String(i + 1).padStart(2, "0"));
        sh += pTextBoxXml(nextId(), "AS_AG_T" + i, cx + 64, cy + 6, cardW - 76 - badgeW - 12, cardH - 12, plan.sections[i].heading, bodyFont, autoFitBodySize(plan.sections[i].heading, 13.5, 10.5, 44), titleLt, "l", true, "ctr", 0);
        sh += pShapeXml(nextId(), "AS_AG_B" + i, "roundRect", cx + cardW - badgeW - 14, cy + (cardH - 24) / 2, badgeW, 24, cHex, 14, cHex, 0.8, 0.45);
        sh += pTextBoxXml(nextId(), "AS_AG_BT" + i, cx + cardW - badgeW - 14, cy + (cardH - 24) / 2, badgeW, 24, plan.sections[i].visualBadge, bodyFont, 8.8, cHex, "ctr", true, "ctr", 0);
      }

      pushSlide(sh, false, showHeaderLogo && !!logoL, showHeaderLogo && !!logoR);
    }

    // ==================== 3. EXECUTIVE VISUAL CONTENT SLIDES (SMART IMAGES + 8 SEMANTIC LAYOUTS) ====================
    for (let si = 0; si < plan.sections.length; si++) {
      const sec = plan.sections[si];
      pageNum++;
      let sid = 2;
      const nextId = () => sid++;
      const matchedImg = matchedImageMap.get(si) || null;
      const renderPhotoSlot = !!matchedImg || (showAutoImageFrames && (si % 2 === 0 || sec.visual === "split_feature"));
      const activeBadge = matchedImg ? "រូបភាព & ខ្លឹមសារ" : sec.visualBadge;
      layoutSummaryList.push(activeBadge);
      let sh = drawHeaderFooterChrome(nextId, sec.heading, activeBadge, pageNum);

      const x0 = 38, y0 = 88, aW = W - 76, aH = H - 134;
      const n = sec.points.length;

      if (renderPhotoSlot) {
        const imgOnLeft = (layoutStyleMode === 2 && si % 2 === 1);
        const photoW = Math.round(aW * 0.41);
        const gapW = 20;
        const textW = aW - photoW - gapW;
        const textX = imgOnLeft ? (x0 + photoW + gapW) : x0;
        const photoX = imgOnLeft ? x0 : (x0 + textW + gapW);

        const showPts = Math.max(1, n);
        const stripGap = 10;
        const stripH = Math.min(118, (aH - 8 - (showPts - 1) * stripGap) / showPts);
        const totalStripsH = showPts * stripH + Math.max(0, showPts - 1) * stripGap;
        const startSY = y0 + 4 + ((aH - 8) - totalStripsH) / 2;
        const icons = ["\u2726", "\u25C6", "\u2605", "\u27A4", "\u25B8", "\u2713"];

        for (let i = 0; i < showPts; i++) {
          const sy = startSY + i * (stripH + stripGap);
          const cHex = pal[i % pal.length];
          const ptTxt = sec.points[i] || sec.heading;
          const sp = splitPointTitleBody(ptTxt);
          sh += pShapeXml(nextId(), "AS_IM_C" + i, "roundRect", textX, sy, textW, stripH, whiteHex, 100, borderHex, 1.1, 0.1);
          sh += pShapeXml(nextId(), "AS_IM_L" + i, "rect", textX, sy + 7, 6, stripH - 14, cHex, 100, null, 0);
          sh += pIconCircleXml(nextId(), "AS_IM_I" + i, textX + 14, sy + (stripH - 30) / 2, 30, cHex, whiteHex, icons[i % icons.length]);
          if (sp.head) {
            sh += pTextBoxXml(nextId(), "AS_IM_H" + i, textX + 52, sy + 5, textW - 62, 22, sp.head, headFont, Math.min(headBaseSz, autoFitBodySize(sp.head, headBaseSz, 10, 36)), cHex, "l", false, "ctr", 0);
            sh += pTextBoxXml(nextId(), "AS_IM_B" + i, textX + 52, sy + 27, textW - 62, stripH - 31, sp.body, bodyFont, Math.min(bodyBaseSz, autoFitBodySize(sp.body, bodyBaseSz, 9.5, 130)), bodyHex, "l", false, "t", 1);
          } else {
            sh += pTextBoxXml(nextId(), "AS_IM_B" + i, textX + 52, sy + 5, textW - 62, stripH - 10, ptTxt, bodyFont, Math.min(bodyBaseSz, autoFitBodySize(ptTxt, bodyBaseSz, 9.5, 145)), bodyHex, "l", false, "ctr", 1);
          }
        }

        const slotObj = matchedImg || { finalCaption: buildSmartImageCaption(null, sec) };
        sh += pFramedImageCardXml(nextId, "AS_IMG_" + si, matchedImg ? "rId5" : null, slotObj, photoX, y0 + 2, photoW, aH - 6, dk, acc, whiteHex, borderHex, bodyHex, bodyFont, bodyBaseSz);
      } else if (sec.visual === "article_clauses" && n >= 2) {
        const hasTake = !!sec.keyTakeaway;
        const footH = hasTake ? 46 : 0;
        const usableH = aH - footH - (hasTake ? 12 : 0);
        const gap = 12;
        const cardH = (usableH - (n - 1) * gap) / n;

        for (let i = 0; i < n; i++) {
          const cy = y0 + i * (cardH + gap);
          const cHex = pal[i % pal.length];
          sh += pShapeXml(nextId(), "AS_AR_C" + i, "roundRect", x0, cy, aW, cardH, whiteHex, 100, borderHex, 1.1, 0.08);
          sh += pShapeXml(nextId(), "AS_AR_L" + i, "rect", x0, cy + 6, 7, cardH - 12, cHex, 100, null, 0);

          let sp = splitPointTitleBody(sec.points[i]);
          let ph = sp.head, pb = sp.body;
          if (!ph) {
            const ma = RX_ARTICLE_LINE.exec(sec.points[i]);
            if (ma) { ph = ma[0].trim(); pb = sec.points[i].slice(ma[0].length).replace(/^[:៖\s\-]+/, ""); }
            else { ph = "ចំណុចទី " + (i + 1); pb = sec.points[i]; }
          }
          sh += pShapeXml(nextId(), "AS_AR_P" + i, "roundRect", x0 + 18, cy + (cardH - 34) / 2, 136, 34, cHex, 100, null, 0, 0.25);
          sh += pTextBoxXml(nextId(), "AS_AR_H" + i, x0 + 22, cy + (cardH - 34) / 2, 128, 34, ph, headFont, autoFitBodySize(ph, 12, 9.5, 18), whiteHex, "ctr", false, "ctr", 0);
          sh += pTextBoxXml(nextId(), "AS_AR_B" + i, x0 + 168, cy + 6, aW - 182, cardH - 12, pb, bodyFont, autoFitBodySize(pb, 12.8, 9.8, 165), bodyHex, "l", false, "ctr", 2);
        }
        if (hasTake) {
          const fy = y0 + usableH + 12;
          sh += pShapeXml(nextId(), "AS_AR_FT", "roundRect", x0, fy, aW, footH, dk, 94, acc, 1.2, 0.18);
          sh += pTextBoxXml(nextId(), "AS_AR_FTT", x0 + 18, fy + 4, aW - 36, footH - 8, sec.keyTakeaway, bodyFont, 11.5, accSoft, "ctr", true, "ctr", 0);
        }
      } else if (sec.visual === "process_flow" && n >= 2) {
        const cnt = Math.min(4, n);
        const arrowW = 24;
        const cardW = (aW - (cnt - 1) * (arrowW + 8)) / cnt;
        const footH = 48;
        const cardH = Math.min(260, aH - footH - 34);
        const cy = y0 + 14;

        for (let i = 0; i < cnt; i++) {
          const cx = x0 + i * (cardW + arrowW + 8);
          const cHex = pal[i % pal.length];
          sh += pShapeXml(nextId(), "AS_PF_C" + i, "roundRect", cx, cy + 22, cardW, cardH - 22, whiteHex, 100, borderHex, 1.2, 0.08);
          sh += pShapeXml(nextId(), "AS_PF_T" + i, "rect", cx + 8, cy + 22, cardW - 16, 6, cHex, 100, null, 0);
          sh += pIconCircleXml(nextId(), "AS_PF_N" + i, cx + (cardW - 44) / 2, cy, 44, cHex, whiteHex, String(i + 1));

          const sp = splitPointTitleBody(sec.points[i]);
          if (sp.head) {
            sh += pTextBoxXml(nextId(), "AS_PF_H" + i, cx + 10, cy + 52, cardW - 20, 40, sp.head, headFont, autoFitBodySize(sp.head, 12.5, 10, 24), cHex, "ctr", false, "ctr", 0);
            sh += pShapeXml(nextId(), "AS_PF_LN" + i, "rect", cx + cardW * 0.25, cy + 94, cardW * 0.5, 2, acc, 100, null, 0);
            sh += pTextBoxXml(nextId(), "AS_PF_B" + i, cx + 12, cy + 102, cardW - 24, cardH - 114, sp.body, bodyFont, autoFitBodySize(sp.body, 12, 9.5, 115), bodyHex, "l", false, "t", 2);
          } else {
            sh += pTextBoxXml(nextId(), "AS_PF_B" + i, cx + 12, cy + 58, cardW - 24, cardH - 70, sec.points[i], bodyFont, autoFitBodySize(sec.points[i], 12.5, 9.5, 125), bodyHex, "ctr", false, "ctr", 2);
          }
          if (i < cnt - 1) sh += pShapeXml(nextId(), "AS_PF_A" + i, "rightArrow", cx + cardW + 4, cy + cardH / 2 - 4, arrowW, 20, acc, 100, null, 0);
        }
        const fy = cy + cardH + 18;
        sh += pShapeXml(nextId(), "AS_PF_FT", "roundRect", x0, fy, aW, footH, dk, 94, acc, 1.2, 0.18);
        sh += pTextBoxXml(nextId(), "AS_PF_FTT", x0 + 20, fy + 4, aW - 40, footH - 8, sec.keyTakeaway, bodyFont, 11.8, accSoft, "ctr", true, "ctr", 0);
      } else if (sec.visual === "timeline" && n >= 2) {
        const cnt = Math.min(4, n);
        const midY = y0 + aH / 2;
        sh += pShapeXml(nextId(), "AS_TL_RAIL", "rect", x0 + 20, midY - 3, aW - 40, 6, dk, 100, null, 0);
        const stepW = aW / cnt;

        for (let i = 0; i < cnt; i++) {
          const centerX = x0 + stepW * i + stepW / 2;
          const cHex = pal[i % pal.length];
          const isTop = (i % 2 === 0);
          sh += pShapeXml(nextId(), "AS_TL_ST" + i, "rect", centerX - 1.5, isTop ? (midY - 30) : (midY + 14), 3, 18, cHex, 100, null, 0);
          sh += pIconCircleXml(nextId(), "AS_TL_DOT" + i, centerX - 19, midY - 19, 38, cHex, whiteHex, String(i + 1));
          const cardW = Math.min(230, stepW + 34), cardH = 148;
          const cx = Math.max(x0, Math.min(x0 + aW - cardW, centerX - cardW / 2));
          const cy = isTop ? (midY - 30 - cardH) : (midY + 30);

          sh += pShapeXml(nextId(), "AS_TL_C" + i, "roundRect", cx, cy, cardW, cardH, whiteHex, 100, cHex, 1.4, 0.08);
          sh += pShapeXml(nextId(), "AS_TL_B" + i, "rect", cx + 4, isTop ? (cy + cardH - 5) : cy, cardW - 8, 5, cHex, 100, null, 0);
          const innerTop = isTop ? (cy + 10) : (cy + 14), innerH = cardH - 24;
          const sp = splitPointTitleBody(sec.points[i]);
          if (sp.head) {
            sh += pTextBoxXml(nextId(), "AS_TL_H" + i, cx + 10, innerTop, cardW - 20, 36, sp.head, headFont, autoFitBodySize(sp.head, 11.5, 9.5, 24), cHex, "l", false, "t", 1);
            sh += pTextBoxXml(nextId(), "AS_TL_T" + i, cx + 10, innerTop + 36, cardW - 20, innerH - 36, sp.body, bodyFont, autoFitBodySize(sp.body, 11.5, 9.2, 95), bodyHex, "l", false, "t", 1);
          } else {
            sh += pTextBoxXml(nextId(), "AS_TL_T" + i, cx + 10, innerTop, cardW - 20, innerH, sec.points[i], bodyFont, autoFitBodySize(sec.points[i], 11.8, 9.2, 115), bodyHex, "l", false, "ctr", 1);
          }
        }
      } else if (sec.visual === "kpi_dashboard" && n >= 2) {
        const kpiCnt = Math.min(4, n);
        const gap = 16, tileW = (aW - (kpiCnt - 1) * gap) / kpiCnt, tileH = 148;
        for (let i = 0; i < kpiCnt; i++) {
          const cx = x0 + i * (tileW + gap);
          const cHex = pal[i % pal.length];
          const m = sec.points[i].match(RX_NUMBER_METRIC);
          const bigNum = (m && m[0]) ? m[0].trim() : ("0" + (i + 1));

          sh += pShapeXml(nextId(), "AS_KPI_T" + i, "roundRect", cx, y0 + 6, tileW, tileH, cHex, 100, null, 0, 0.1);
          sh += pTextBoxXml(nextId(), "AS_KPI_N" + i, cx + 10, y0 + 18, tileW - 20, 52, bigNum, "Segoe UI", autoFitBodySize(bigNum, 28, 18, 8), whiteHex, "ctr", true, "ctr", 0);
          sh += pShapeXml(nextId(), "AS_KPI_L" + i, "rect", cx + tileW * 0.25, y0 + 76, tileW * 0.5, 2.5, acc, 100, null, 0);
          const sp = splitPointTitleBody(sec.points[i]);
          const shortLbl = sp.head || (sec.points[i].length > 48 ? sec.points[i].slice(0, 46) + "..." : sec.points[i]);
          sh += pTextBoxXml(nextId(), "AS_KPI_S" + i, cx + 10, y0 + 84, tileW - 20, 54, shortLbl, bodyFont, 11, "F1F5F9", "ctr", false, "ctr", 0);
        }
        const detY = y0 + tileH + 20, detH = aH - tileH - 26;
        sh += pShapeXml(nextId(), "AS_KPI_DET", "roundRect", x0, detY, aW, detH, whiteHex, 100, borderHex, 1.1, 0.06);
        sh += pShapeXml(nextId(), "AS_KPI_DL", "rect", x0, detY + 12, 6, detH - 24, acc, 100, null, 0);
        const detTxt = sec.points.map((pt) => "▸  " + pt).join("\n");
        sh += pTextBoxXml(nextId(), "AS_KPI_DT", x0 + 20, detY + 12, aW - 36, detH - 24, detTxt, bodyFont, autoFitBodySize(detTxt, 12.2, 9.8, 260), bodyHex, "l", false, "ctr", 3);
      } else if (sec.visual === "comparison_2col" && n >= 2) {
        const mid = Math.floor((n + 1) / 2);
        const gap = 36, colW = (aW - gap) / 2, footH = 44, panelH = aH - footH - 18;
        const hdrCols = [dk, acc2];
        const hdrIcons = ["\u25C6", "\u2713"];

        for (let c = 0; c < 2; c++) {
          const cx = x0 + c * (colW + gap);
          const startP = c === 0 ? 0 : mid, endP = c === 0 ? mid : n;
          sh += pShapeXml(nextId(), "AS_CP_P" + c, "roundRect", cx, y0 + 4, colW, panelH, whiteHex, 100, borderHex, 1.2, 0.05);
          sh += pShapeXml(nextId(), "AS_CP_H" + c, "rect", cx, y0 + 4, colW, 46, hdrCols[c], 100, null, 0);
          sh += pIconCircleXml(nextId(), "AS_CP_I" + c, cx + 14, y0 + 12, 30, whiteHex, hdrCols[c], hdrIcons[c]);
          let colTitle = c === 0 ? "ទស្សនៈ / ផ្នែកទី ១" : "ទស្សនៈ / ផ្នែកទី ២";
          if (startP < endP) {
            const sp = splitPointTitleBody(sec.points[startP]);
            if (sp.head) colTitle = sp.head;
          }
          sh += pTextBoxXml(nextId(), "AS_CP_HT" + c, cx + 52, y0 + 10, colW - 64, 34, colTitle, headFont, autoFitBodySize(colTitle, 13.5, 10.5, 28), whiteHex, "l", false, "ctr", 0);

          const itemCount = Math.max(1, endP - startP);
          const subAreaY = y0 + 62, subAreaH = panelH - 72, subGap = 10;
          const subH = Math.min(115, (subAreaH - (itemCount - 1) * subGap) / itemCount);
          for (let k = startP; k < endP; k++) {
            const ki = k - startP, sy = subAreaY + ki * (subH + subGap);
            const sp = splitPointTitleBody(sec.points[k]);
            const displayTxt = (sp.head && sp.head === colTitle) ? sp.body : sec.points[k];
            sh += pShapeXml(nextId(), "AS_CP_S" + c + "_" + ki, "roundRect", cx + 14, sy, colW - 28, subH, tintHex, 100, borderHex, 0.8, 0.08);
            sh += pShapeXml(nextId(), "AS_CP_SL" + c + "_" + ki, "rect", cx + 14, sy + 8, 4, subH - 16, hdrCols[c], 100, null, 0);
            sh += pTextBoxXml(nextId(), "AS_CP_B" + c + "_" + ki, cx + 26, sy + 6, colW - 46, subH - 12, displayTxt, bodyFont, autoFitBodySize(displayTxt, 12.5, 9.8, 130), bodyHex, "l", false, "ctr", 2);
          }
        }
        sh += pIconCircleXml(nextId(), "AS_CP_VS", x0 + colW + (gap - 38) / 2, y0 + 4 + panelH / 2 - 19, 38, acc, dk, "VS");
        const fy = y0 + panelH + 16;
        sh += pShapeXml(nextId(), "AS_CP_FT", "roundRect", x0, fy, aW, footH, dk, 94, acc, 1.2, 0.18);
        sh += pTextBoxXml(nextId(), "AS_CP_FTT", x0 + 20, fy + 4, aW - 40, footH - 8, sec.keyTakeaway, bodyFont, 11.5, accSoft, "ctr", true, "ctr", 0);
      } else if (sec.visual === "matrix_2x2" && n >= 3) {
        const gapX = 20, gapY = 16, cw = (aW - gapX) / 2, ch = (aH - gapY - 8) / 2;
        const cnt = Math.min(4, n);
        for (let i = 0; i < cnt; i++) {
          const cx = x0 + (i % 2) * (cw + gapX), cy = y0 + 4 + Math.floor(i / 2) * (ch + gapY);
          const cHex = pal[i % pal.length];
          sh += pShapeXml(nextId(), "AS_MX_C" + i, "roundRect", cx, cy, cw, ch, whiteHex, 100, borderHex, 1.1, 0.08);
          sh += pShapeXml(nextId(), "AS_MX_B" + i, "rect", cx, cy + 12, 7, ch - 24, cHex, 100, null, 0);
          sh += pIconCircleXml(nextId(), "AS_MX_I" + i, cx + 20, cy + 16, 36, cHex, whiteHex, CLEAN_ICONS[i % CLEAN_ICONS.length]);
          const sp = splitPointTitleBody(sec.points[i]);
          if (sp.head) {
            sh += pTextBoxXml(nextId(), "AS_MX_H" + i, cx + 66, cy + 14, cw - 80, 36, sp.head, headFont, autoFitBodySize(sp.head, 13, 10.5, 32), cHex, "l", false, "ctr", 0);
            sh += pTextBoxXml(nextId(), "AS_MX_T" + i, cx + 22, cy + 58, cw - 36, ch - 68, sp.body, bodyFont, autoFitBodySize(sp.body, 12.2, 9.5, 145), bodyHex, "l", false, "t", 2);
          } else {
            sh += pTextBoxXml(nextId(), "AS_MX_T" + i, cx + 66, cy + 14, cw - 80, ch - 26, sec.points[i], bodyFont, autoFitBodySize(sec.points[i], 12.5, 9.8, 145), bodyHex, "l", false, "ctr", 2);
          }
        }
        sh += pShapeXml(nextId(), "AS_MX_HUB", "diamond", x0 + cw + (gapX - 28) / 2, y0 + 4 + ch + (gapY - 28) / 2, 28, 28, acc, 100, whiteHex, 2);
      } else if (sec.visual === "icon_cards" && n >= 2 && n <= 4) {
        const gap = 16, cw = (aW - (n - 1) * gap) / n, ch = Math.min(330, aH - 28), cy = y0 + (aH - ch) / 2;
        for (let i = 0; i < n; i++) {
          const cx = x0 + i * (cw + gap), cHex = pal[i % pal.length];
          sh += pShapeXml(nextId(), "AS_IC_C" + i, "roundRect", cx, cy, cw, ch, whiteHex, 100, borderHex, 1.2, 0.06);
          sh += pShapeXml(nextId(), "AS_IC_TOP" + i, "rect", cx, cy, cw, 10, cHex, 100, null, 0);
          sh += pIconCircleXml(nextId(), "AS_IC_ICO" + i, cx + (cw - 50) / 2, cy + 26, 50, cHex, whiteHex, CLEAN_ICONS[i % CLEAN_ICONS.length]);
          const sp = splitPointTitleBody(sec.points[i]);
          if (sp.head) {
            sh += pTextBoxXml(nextId(), "AS_IC_H" + i, cx + 14, cy + 88, cw - 28, 44, sp.head, headFont, autoFitBodySize(sp.head, 13.5, 10.5, 28), cHex, "ctr", false, "ctr", 0);
            sh += pShapeXml(nextId(), "AS_IC_LN" + i, "rect", cx + cw * 0.3, cy + 136, cw * 0.4, 2, acc, 100, null, 0);
            sh += pTextBoxXml(nextId(), "AS_IC_B" + i, cx + 14, cy + 146, cw - 28, ch - 160, sp.body, bodyFont, autoFitBodySize(sp.body, 12.5, 9.8, 155), bodyHex, "l", false, "t", 2);
          } else {
            sh += pTextBoxXml(nextId(), "AS_IC_B" + i, cx + 14, cy + 92, cw - 28, ch - 108, sec.points[i], bodyFont, autoFitBodySize(sec.points[i], 13, 10, 170), bodyHex, "l", false, "ctr", 2);
          }
        }
      } else {
        const leftW = aW * 0.31, rightX = x0 + leftW + 18, rightW = aW - leftW - 18;
        sh += pShapeXml(nextId(), "AS_SP_L", "roundRect", x0, y0 + 6, leftW, aH - 12, dk, 100, acc, 1.5, 0.06);
        sh += pTextBoxXml(nextId(), "AS_SP_NUM", x0 + 18, y0 + 22, leftW - 36, 54, String(si + 1).padStart(2, "0"), "Segoe UI", 36, acc, "ctr", true, "ctr", 0);
        sh += pShapeXml(nextId(), "AS_SP_LD", "rect", x0 + leftW * 0.25, y0 + 82, leftW * 0.5, 3, acc, 100, null, 0);
        sh += pTextBoxXml(nextId(), "AS_SP_LT", x0 + 16, y0 + 98, leftW - 32, 145, sec.heading, headFont, autoFitBodySize(sec.heading, 15.5, 12, 38), whiteHex, "ctr", false, "ctr", 2);
        sh += pTextBoxXml(nextId(), "AS_SP_LS", x0 + 16, y0 + 260, leftW - 32, 100, plan.domainLabelKh + "\n• " + n + " ចំណុចសំខាន់ •", bodyFont, 11.5, accSoft, "ctr", false, "t", 2);

        const stripGap = 12;
        const stripH = Math.min(126, (aH - 12 - (n - 1) * stripGap) / Math.max(1, n));
        const totalStripsH = n * stripH + Math.max(0, n - 1) * stripGap;
        const startSY = y0 + 6 + ((aH - 12) - totalStripsH) / 2;
        for (let i = 0; i < n; i++) {
          const sy = startSY + i * (stripH + stripGap), cHex = pal[i % pal.length];
          sh += pShapeXml(nextId(), "AS_SP_R" + i, "roundRect", rightX, sy, rightW, stripH, whiteHex, 100, borderHex, 1.1, 0.1);
          sh += pShapeXml(nextId(), "AS_SP_RL" + i, "rect", rightX, sy + 8, 6, stripH - 16, cHex, 100, null, 0);
          sh += pIconCircleXml(nextId(), "AS_SP_RN" + i, rightX + 16, sy + (stripH - 32) / 2, 32, cHex, whiteHex, String(i + 1));
          sh += pTextBoxXml(nextId(), "AS_SP_RT" + i, rightX + 58, sy + 6, rightW - 70, stripH - 12, sec.points[i], bodyFont, autoFitBodySize(sec.points[i], Math.max(bodyBaseSz, 11), 9.5, 155), bodyHex, "l", false, "ctr", 1);
        }
      }

      pushSlide(sh, false, showHeaderLogo && !!logoL, showHeaderLogo && !!logoR, matchedImg);
    }

    // ==================== 4. SUMMARY & THANK YOU SLIDE ====================
    if (o.includeSummary !== false) {
      pageNum++;
      let sid = 2;
      const nextId = () => sid++;
      let sh = "";
      sh += pShapeXml(nextId(), "AS_THX_ARC", "ellipse", W * 0.66, -95, 450, 450, whiteHex, 7, null, 0);
      sh += pShapeXml(nextId(), "AS_THX_G", "roundRect", 82, 76, W - 164, H - 152, whiteHex, 8, acc, 1.5, 0.06);
      if (logoL) {
        sh += pLogoInBadgeXml(nextId, "AS_THX_BG", "AS_THX_LOGO", "rId3", logoL, (W - 96) / 2, 96, 96, acc, "", dk);
      }
      const ty = logoL ? 206 : 158;
      sh += pTextBoxXml(nextId(), "AS_THX_H", 100, ty, W - 200, 72, "សូមអរគុណ! • Thank You", headFont, 31, whiteHex, "ctr", false, "ctr", 0);
      sh += pShapeXml(nextId(), "AS_THX_LN", "rect", (W - 220) / 2, ty + 78, 220, 3, acc, 100, null, 0);
      let subThx = "សំណួរ និងពិភាក្សា (Q & A)";
      if ((o.presenter || "").trim()) subThx += "\nនិស្សិត៖ " + o.presenter.trim();
      if ((o.organization || "").trim()) subThx += ((o.presenter || "").trim() ? "  •  " : "\n") + o.organization.trim();
      sh += pTextBoxXml(nextId(), "AS_THX_S", 110, ty + 94, W - 220, 110, subThx, bodyFont, 14.5, accSoft, "ctr", false, "t", 4);

      pushSlide(sh, true, !!logoL, false);
    }

    // ==================== PACKAGE AS VALID OOXML .PPTX ARCHIVE ====================
    const pageCount = slides.length;
    let slideOverrides = "", slideIdLst = "", slideRelsXml = "";
    for (let i = 1; i <= pageCount; i++) {
      slideOverrides += `  <Override PartName="/ppt/slides/slide${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>\n`;
      slideIdLst += `<p:sldId id="${255 + i}" r:id="rId${1 + i}"/>`;
      slideRelsXml += `  <Relationship Id="rId${1 + i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i}.xml"/>\n`;
    }

    const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="jpg" ContentType="image/jpeg"/>
  <Default Extension="jpeg" ContentType="image/jpeg"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="gif" ContentType="image/gif"/>
  <Default Extension="webp" ContentType="image/webp"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
${slideOverrides}  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
</Types>`;

    const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`;

    const presXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst>${slideIdLst}</p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000" type="screen16x9"/>
  <p:notesSz cx="6858000" cy="9144000"/>
  <p:defaultTextStyle><a:defPPr/></p:defaultTextStyle>
</p:presentation>`;

    const presRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
${slideRelsXml}</Relationships>`;

    const layout1Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" showMasterSp="0">
  <p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>${grpSpPrXml}</p:spTree></p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>`;

    const layout1Rels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>`;

    const masterXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgPr><a:solidFill><a:srgbClr val="${lt}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>
    <p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>${grpSpPrXml}</p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
  <p:txStyles><p:titleStyle><a:defPPr/></p:titleStyle><p:bodyStyle><a:defPPr/></p:bodyStyle><p:otherStyle><a:defPPr/></p:otherStyle></p:txStyles>
</p:sldMaster>`;

    const masterRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>`;

    const themeXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="ECThoeurnAutoSlide">
  <a:themeElements>
    <a:clrScheme name="ECThoeurnAutoSlide">
      <a:dk1><a:srgbClr val="1E293B"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="${titleLt}"/></a:dk2><a:lt2><a:srgbClr val="${lt}"/></a:lt2>
      <a:accent1><a:srgbClr val="${dk}"/></a:accent1><a:accent2><a:srgbClr val="${acc}"/></a:accent2>
      <a:accent3><a:srgbClr val="${acc2}"/></a:accent3><a:accent4><a:srgbClr val="${dk2}"/></a:accent4>
      <a:accent5><a:srgbClr val="743EB8"/></a:accent5><a:accent6><a:srgbClr val="D97706"/></a:accent6>
      <a:hlink><a:srgbClr val="1E6CD4"/></a:hlink><a:folHlink><a:srgbClr val="743EB8"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="ECThoeurnAutoSlide">
      <a:majorFont><a:latin typeface="Times New Roman"/><a:ea typeface=""/><a:cs typeface="${escXml(headFont)}"/></a:majorFont>
      <a:minorFont><a:latin typeface="Times New Roman"/><a:ea typeface=""/><a:cs typeface="${escXml(bodyFont)}"/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="ECThoeurnAutoSlide"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>
  </a:themeElements>
</a:theme>`;

    const entries = [
      { name: "[Content_Types].xml", data: contentTypes },
      { name: "_rels/.rels", data: rootRels },
      { name: "ppt/presentation.xml", data: presXml },
      { name: "ppt/_rels/presentation.xml.rels", data: presRels }
    ];
    for (let i = 1; i <= pageCount; i++) {
      entries.push({ name: `ppt/slides/slide${i}.xml`, data: slides[i - 1].xml });
      entries.push({ name: `ppt/slides/_rels/slide${i}.xml.rels`, data: slides[i - 1].rels });
    }
    entries.push(
      { name: "ppt/slideLayouts/slideLayout1.xml", data: layout1Xml },
      { name: "ppt/slideLayouts/_rels/slideLayout1.xml.rels", data: layout1Rels },
      { name: "ppt/slideMasters/slideMaster1.xml", data: masterXml },
      { name: "ppt/slideMasters/_rels/slideMaster1.xml.rels", data: masterRels },
      { name: "ppt/theme/theme1.xml", data: themeXml }
    );
    if (useBgImages) {
      entries.push({ name: "ppt/media/cover_hol.jpg", data: covJpg });
      entries.push({ name: "ppt/media/content_hol.jpg", data: cntJpg });
    }
    if (logoL) entries.push({ name: `ppt/media/user_logo_l.${logoL.ext}`, data: logoL.bytes });
    if (logoR) entries.push({ name: `ppt/media/user_logo_r.${logoR.ext}`, data: logoR.bytes });
    for (let mi = 0; mi < extraMediaEntries.length; mi++) {
      entries.push(extraMediaEntries[mi]);
    }

    const zipBytes = (global.VthoeurnChartEditor && global.VthoeurnChartEditor.buildZipBytes)
      ? global.VthoeurnChartEditor.buildZipBytes(entries)
      : buildStoreZipFallback(entries);
    const b64 = (global.VthoeurnChartEditor && global.VthoeurnChartEditor.bytesToBase64)
      ? global.VthoeurnChartEditor.bytesToBase64(zipBytes)
      : bytesToBase64Fallback(zipBytes);

    return {
      base64: b64,
      totalSlides: pageCount,
      contentSlides: plan.sections.length,
      matchedImagesCount: matchedImageMap.size,
      domainLabelKh: plan.domainLabelKh,
      matchedTemplateLabel: plan.themeSpec.label,
      isCustomDesign: plan.isCustomDesign,
      layoutSummary: layoutSummaryList.join(", "),
      layoutVariant: plan.layoutVariant,
      templateVariant: plan.templateVariant
    };
  }

  // ==================== SLIDE REDESIGN ENGINE: PARSE EXISTING .PPTX (V38) ====================

  async function inflateRawBytesAsync(compBytes) {
    if (typeof DecompressionStream !== "undefined") {
      const ds = new DecompressionStream("deflate-raw");
      const writer = ds.writable.getWriter();
      writer.write(compBytes);
      writer.close();
      const reader = ds.readable.getReader();
      const chunks = [];
      let total = 0;
      while (true) {
        const res = await reader.read();
        if (res.done) break;
        chunks.push(res.value);
        total += res.value.length;
      }
      const out = new Uint8Array(total);
      let pos = 0;
      for (const c of chunks) { out.set(c, pos); pos += c.length; }
      return out;
    }
    throw new Error("Browser does not support DecompressionStream for .pptx unzip");
  }

  async function unzipPptxBytesAsync(zipBytes) {
    if (global.VthoeurnDocxBridge && typeof global.VthoeurnDocxBridge.unzipBytesAsync === "function") {
      return await global.VthoeurnDocxBridge.unzipBytesAsync(zipBytes);
    }
    const u8 = zipBytes instanceof Uint8Array ? zipBytes : new Uint8Array(zipBytes);
    const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    let eocdPos = -1;
    for (let i = u8.length - 22; i >= Math.max(0, u8.length - 65558); i--) {
      if (dv.getUint32(i, true) === 0x06054b50) { eocdPos = i; break; }
    }
    if (eocdPos < 0) throw new Error("ឯកសារ .pptx មិនត្រឹមត្រូវ (Invalid ZIP)");
    const cdCount = dv.getUint16(eocdPos + 10, true);
    let cdPos = dv.getUint32(eocdPos + 16, true);
    const dec = new TextDecoder("utf-8");
    const files = new Map();
    for (let i = 0; i < cdCount; i++) {
      if (dv.getUint32(cdPos, true) !== 0x02014b50) break;
      const method = dv.getUint16(cdPos + 10, true);
      const compSz = dv.getUint32(cdPos + 20, true);
      const nameLen = dv.getUint16(cdPos + 28, true);
      const extraLen = dv.getUint16(cdPos + 30, true);
      const commLen = dv.getUint16(cdPos + 32, true);
      const lhOff = dv.getUint32(cdPos + 42, true);
      const name = dec.decode(u8.subarray(cdPos + 46, cdPos + 46 + nameLen));
      cdPos += 46 + nameLen + extraLen + commLen;
      if (name.endsWith("/")) continue;
      const lNameLen = dv.getUint16(lhOff + 26, true);
      const lExtraLen = dv.getUint16(lhOff + 28, true);
      const dataStart = lhOff + 30 + lNameLen + lExtraLen;
      const compData = u8.subarray(dataStart, dataStart + compSz);
      if (method === 0) files.set(name, new Uint8Array(compData));
      else if (method === 8) files.set(name, await inflateRawBytesAsync(compData));
    }
    return files;
  }

  async function parsePptxToRedesignDataAsync(pptxBytes) {
    const files = await unzipPptxBytesAsync(pptxBytes);
    const dec = new TextDecoder("utf-8");
    const parser = new DOMParser();

    let slidePaths = [];
    const presXmlBytes = files.get("ppt/presentation.xml");
    const presRelBytes = files.get("ppt/_rels/presentation.xml.rels");
    if (presXmlBytes && presRelBytes) {
      const presDoc = parser.parseFromString(dec.decode(presXmlBytes), "application/xml");
      const relDoc = parser.parseFromString(dec.decode(presRelBytes), "application/xml");
      const relMap = Object.create(null);
      const rels = Array.from(relDoc.getElementsByTagName("*")).filter((n) => n.localName === "Relationship");
      for (const r of rels) {
        const id = r.getAttribute("Id");
        const tgt = r.getAttribute("Target") || "";
        if (id && tgt) relMap[id] = tgt.startsWith("ppt/") ? tgt : ("ppt/" + tgt.replace(/^\/+/, ""));
      }
      const sldIds = Array.from(presDoc.getElementsByTagName("*")).filter((n) => n.localName === "sldId");
      for (const s of sldIds) {
        const rid = s.getAttribute("r:id") || s.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id");
        if (rid && relMap[rid] && files.has(relMap[rid])) slidePaths.push(relMap[rid]);
      }
    }
    if (!slidePaths.length) {
      slidePaths = Array.from(files.keys())
        .filter((k) => /^ppt\/slides\/slide\d+\.xml$/i.test(k))
        .sort((a, b) => parseInt(a.match(/\d+/)[0], 10) - parseInt(b.match(/\d+/)[0], 10));
    }
    if (!slidePaths.length) throw new Error("រកមិនឃើញស្លាយក្នុងឯកសារ .pptx នេះទេ!");

    const mediaUsageCount = Object.create(null);
    const slideImageCandidates = [];
    for (let si = 0; si < slidePaths.length; si++) {
      const sp = slidePaths[si];
      const base = sp.split("/").pop();
      const relPath = `ppt/slides/_rels/${base}.rels`;
      const sRelBytes = files.get(relPath);
      const rMap = Object.create(null);
      if (sRelBytes) {
        const rDoc = parser.parseFromString(dec.decode(sRelBytes), "application/xml");
        for (const r of Array.from(rDoc.getElementsByTagName("*")).filter((n) => n.localName === "Relationship")) {
          const id = r.getAttribute("Id");
          const tgt = r.getAttribute("Target") || "";
          if (id && /media\//i.test(tgt)) {
            const norm = "ppt/" + tgt.replace(/^\.\.\//, "").replace(/^\/+/, "");
            rMap[id] = norm;
          }
        }
      }
      const sDoc = parser.parseFromString(dec.decode(files.get(sp)), "application/xml");
      const pics = Array.from(sDoc.getElementsByTagName("*")).filter((n) => n.localName === "pic");
      const foundOnSlide = [];
      for (const pic of pics) {
        const blip = Array.from(pic.getElementsByTagName("*")).find((n) => n.localName === "blip");
        if (!blip) continue;
        const rid = blip.getAttribute("r:embed") || blip.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "embed");
        const mPath = rid ? rMap[rid] : "";
        if (mPath && files.has(mPath) && /\.(png|jpe?g|gif|webp)$/i.test(mPath)) {
          mediaUsageCount[mPath] = (mediaUsageCount[mPath] || 0) + 1;
          foundOnSlide.push(mPath);
        }
      }
      slideImageCandidates.push(foundOnSlide);
    }

    const slidesOut = [];
    const extractedImages = [];
    let deckTitle = "";
    let deckSubtitle = "";
    const textBlocks = [];

    for (let si = 0; si < slidePaths.length; si++) {
      const sDoc = parser.parseFromString(dec.decode(files.get(slidePaths[si])), "application/xml");
      const shapes = Array.from(sDoc.getElementsByTagName("*")).filter((n) => n.localName === "sp" || n.localName === "graphicFrame");
      let title = "";
      const bodyLines = [];

      for (const sh of shapes) {
        const cNvPr = Array.from(sh.getElementsByTagName("*")).find((n) => n.localName === "cNvPr");
        const shName = cNvPr ? String(cNvPr.getAttribute("name") || "") : "";
        if (/^(AS_FTR_|AS_HDR_SUB|AS_BADGE|AS_ML_|AS_MR_|AS_IMG_\d+_(?:HINT|ICO))/.test(shName)) continue;

        const ph = Array.from(sh.getElementsByTagName("*")).find((n) => n.localName === "ph");
        const phType = ph ? String(ph.getAttribute("type") || "").toLowerCase() : "";
        if (phType === "sldnum" || phType === "ftr" || phType === "dt") continue;

        const paras = Array.from(sh.getElementsByTagName("*")).filter((n) => n.localName === "p");
        for (const p of paras) {
          const ts = Array.from(p.getElementsByTagName("*")).filter((n) => n.localName === "t");
          const line = ts.map((t) => t.textContent || "").join("").replace(/\s+/g, " ").trim();
          if (!line) continue;
          if (/^[\u17E0-\u17E90-9]{1,3}(\s*\/\s*[\u17E0-\u17E90-9]{1,3})?$/.test(line)) continue;
          if (/^[\u2605\u2713\u25C6\u25CE\u279C\u2726\u2756\u25B6\u25A3\u27A4\u25B8]$/.test(line)) continue;
          if (!title && (phType === "title" || phType === "ctrtitle" || shName === "AS_TITLE" || shName === "AS_COV_TITLE" || (line.length <= 95 && bodyLines.length === 0))) {
            title = line;
          } else {
            bodyLines.push(line);
          }
        }
      }

      if (!title && bodyLines.length > 0) title = bodyLines.shift();
      if (!title && !bodyLines.length) continue;

      if (si === 0 && slidesOut.length === 0) {
        deckTitle = title;
        if (bodyLines.length > 0 && bodyLines.length <= 3) {
          deckSubtitle = bodyLines[0];
          if (slidePaths.length > 1) continue;
        }
      }

      const contentSlideIdx = slidesOut.length;
      slidesOut.push({ title, points: bodyLines });
      textBlocks.push(`${contentSlideIdx + 1}. ${title}\n` + bodyLines.map((b) => `- ${b}`).join("\n"));

      const cands = slideImageCandidates[si] || [];
      let bestPath = "";
      let bestSz = 0;
      for (const mp of cands) {
        if (/(?:cover_hol|content_hol|user_logo_l|user_logo_r)\./i.test(mp)) continue;
        const bytes = files.get(mp);
        if (!bytes || bytes.length < 500) continue;
        if (slidePaths.length >= 3 && (mediaUsageCount[mp] || 0) >= Math.ceil(slidePaths.length * 0.6)) continue;
        if (bytes.length > bestSz) { bestSz = bytes.length; bestPath = mp; }
      }
      if (bestPath) {
        const bytes = files.get(bestPath);
        const ext = bestPath.split(".").pop().toLowerCase();
        const mime = ext === "png" ? "image/png" : (ext === "gif" ? "image/gif" : "image/jpeg");
        const dims = sniffImageDimensions(bytes, ext);
        const b64 = (global.VthoeurnChartEditor && global.VthoeurnChartEditor.bytesToBase64)
          ? global.VthoeurnChartEditor.bytesToBase64(bytes)
          : bytesToBase64Fallback(bytes);
        extractedImages.push({
          name: bestPath.split("/").pop(),
          dataUrl: `data:${mime};base64,${b64}`,
          width: dims.w,
          height: dims.h,
          caption: `រូបភាពបង្ហាញពី៖ ${title.slice(0, 42)}`,
          slideIndex: contentSlideIdx
        });
      }
    }

    if (!slidesOut.length && deckTitle) {
      slidesOut.push({ title: deckTitle, points: [deckSubtitle || deckTitle] });
      textBlocks.push(`1. ${deckTitle}\n- ${deckSubtitle || deckTitle}`);
    }

    return {
      title: deckTitle || (slidesOut[0] ? slidesOut[0].title : "បទបង្ហាញ Redesign"),
      subtitle: deckSubtitle,
      rawText: textBlocks.join("\n\n"),
      slideCount: slidesOut.length,
      extractedImages,
      slides: slidesOut
    };
  }

  function buildStoreZipFallback(entries) {
    const enc = typeof TextEncoder !== "undefined" ? new TextEncoder() : null;
    const toBytes = (d) => {
      if (d instanceof Uint8Array) return d;
      if (typeof Buffer !== "undefined") return new Uint8Array(Buffer.from(String(d), "utf8"));
      return enc.encode(String(d));
    };
    const crcTable = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      crcTable[n] = c >>> 0;
    }
    const crc32 = (b) => {
      let c = 0xFFFFFFFF;
      for (let i = 0; i < b.length; i++) c = crcTable[(c ^ b[i]) & 0xFF] ^ (c >>> 8);
      return (c ^ 0xFFFFFFFF) >>> 0;
    };
    const localParts = [], centralParts = [];
    let offset = 0;
    for (let i = 0; i < entries.length; i++) {
      const nameBytes = toBytes(entries[i].name);
      const dataBytes = toBytes(entries[i].data);
      const crc = crc32(dataBytes);
      const lh = new Uint8Array(30 + nameBytes.length);
      const ldv = new DataView(lh.buffer);
      ldv.setUint32(0, 0x04034b50, true); ldv.setUint16(4, 20, true); ldv.setUint16(6, 0x0800, true);
      ldv.setUint32(14, crc, true); ldv.setUint32(18, dataBytes.length, true); ldv.setUint32(22, dataBytes.length, true);
      ldv.setUint16(26, nameBytes.length, true);
      lh.set(nameBytes, 30);
      localParts.push(lh, dataBytes);

      const ch = new Uint8Array(46 + nameBytes.length);
      const cdv = new DataView(ch.buffer);
      cdv.setUint32(0, 0x02014b50, true); cdv.setUint16(4, 20, true); cdv.setUint16(6, 20, true); cdv.setUint16(8, 0x0800, true);
      cdv.setUint32(16, crc, true); cdv.setUint32(20, dataBytes.length, true); cdv.setUint32(24, dataBytes.length, true);
      cdv.setUint16(28, nameBytes.length, true); cdv.setUint32(42, offset, true);
      ch.set(nameBytes, 46);
      centralParts.push(ch);
      offset += lh.length + dataBytes.length;
    }
    const cdSize = centralParts.reduce((s, a) => s + a.length, 0);
    const eocd = new Uint8Array(22);
    const edv = new DataView(eocd.buffer);
    edv.setUint32(0, 0x06054b50, true); edv.setUint16(8, entries.length, true); edv.setUint16(10, entries.length, true);
    edv.setUint32(12, cdSize, true); edv.setUint32(16, offset, true);
    const out = new Uint8Array(offset + cdSize + 22);
    let pos = 0;
    for (const p of localParts) { out.set(p, pos); pos += p.length; }
    for (const p of centralParts) { out.set(p, pos); pos += p.length; }
    out.set(eocd, pos);
    return out;
  }

  function bytesToBase64Fallback(bytes) {
    if (typeof Buffer !== "undefined") return Buffer.from(bytes).toString("base64");
    let bin = "";
    for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    return btoa(bin);
  }

  const STORAGE_KEY = "vthoeurn_last_autoslide_v32";
  let lastOptsCache = null;

  function saveLastAutoSlideOpts(o) {
    if (!o || !String(o.rawText || "").trim()) return;
    lastOptsCache = Object.assign({}, o);
    try {
      if (typeof localStorage !== "undefined") {
        localStorage.setItem(STORAGE_KEY, JSON.stringify(lastOptsCache));
      }
    } catch (e) {
      // If logos exceed localStorage quota, still persist all text/settings cleanly!
      try {
        const slim = Object.assign({}, lastOptsCache, { logoDataUrl: "", logoRightDataUrl: "" });
        if (typeof localStorage !== "undefined") localStorage.setItem(STORAGE_KEY, JSON.stringify(slim));
      } catch (e2) { /* ignore */ }
    }
  }

  function loadLastAutoSlideOpts() {
    if (lastOptsCache && String(lastOptsCache.rawText || "").trim()) return Object.assign({}, lastOptsCache);
    try {
      if (typeof localStorage !== "undefined") {
        const raw = localStorage.getItem(STORAGE_KEY);
        if (raw) {
          const parsed = JSON.parse(raw);
          if (parsed && String(parsed.rawText || "").trim()) {
            lastOptsCache = parsed;
            return Object.assign({}, parsed);
          }
        }
      }
    } catch (e) { /* ignore */ }
    return null;
  }

  async function generateAutoSlidesMac(opts) {
    if (typeof PowerPoint === "undefined" || typeof PowerPoint.run !== "function") {
      throw new Error("មុខងារបង្កើតស្លាយស្វ័យប្រវត្តិ ប្រើបានតែក្នុង Microsoft PowerPoint ប៉ុណ្ណោះ!");
    }
    const o = Object.assign({}, opts || {});
    if (!String(o.rawText || "").trim()) {
      throw new Error("សូម Copy/Paste ឬទម្លាក់អត្ថបទចូលប្រអប់ខ្លឹមសារជាមុនសិន!");
    }
    saveLastAutoSlideOpts(o);

    const previewPlan = analyzeAndPlan(o);
    if (previewPlan.themeSpec && previewPlan.themeSpec.tex > 0 && global.VthoeurnKbachTextures && global.VthoeurnKbachTextures.ensureTextureLoaded) {
      try { await global.VthoeurnKbachTextures.ensureTextureLoaded(previewPlan.themeSpec.tex); } catch (e) { /* ignore */ }
    }

    const built = buildAutoSlideDeckPptxBase64(o);

    if (o.clearExisting) {
      try {
        await PowerPoint.run(async (context) => {
          const sls = context.presentation.slides;
          sls.load("items");
          await context.sync();
          for (let i = sls.items.length - 1; i >= 0; i--) {
            try { sls.items[i].delete(); } catch (e) { /* ignore */ }
          }
          await context.sync();
        });
      } catch (e) { /* ignore */ }
    }

    if (global.VthoeurnKhmerTemplates && typeof global.VthoeurnKhmerTemplates.insertPptxBase64Safe === "function") {
      await global.VthoeurnKhmerTemplates.insertPptxBase64Safe(built.base64);
    } else {
      await PowerPoint.run(async (context) => {
        context.presentation.insertSlidesFromBase64(built.base64);
        await context.sync();
      });
    }

    return `បានបង្កើត & រចនាស្លាយស្វ័យប្រវត្តិ ${built.totalSlides} ស្លាយ! (Layout #${built.layoutVariant} • Tpl #${built.templateVariant} • ${built.matchedTemplateLabel} • ${built.layoutSummary})`;
  }

  async function updateLastAutoSlidesMac(cycleTemplate) {
    const last = loadLastAutoSlideOpts();
    if (!last || !String(last.rawText || "").trim()) {
      throw new Error("សូមបង្កើតស្លាយស្វ័យប្រវត្តិម្តងជាមុនសិន រួចអាចចុច Update បានរហូត!");
    }
    if (cycleTemplate) last.templateVariant = (parseInt(last.templateVariant || 0, 10) || 0) + 1;
    else last.layoutVariant = (parseInt(last.layoutVariant || 0, 10) || 0) + 1;
    last.clearExisting = true;
    saveLastAutoSlideOpts(last);
    return await generateAutoSlidesMac(last);
  }

  const api = {
    analyzeAndPlan,
    buildAutoSlideDeckPptxBase64,
    generateAutoSlidesMac,
    updateLastAutoSlidesMac,
    saveLastAutoSlideOpts,
    loadLastAutoSlideOpts,
    parsePptxToRedesignDataAsync,
    matchContentImagesToSlides,
    toKhmerDigits
  };
  global.VthoeurnAutoSlideMac = api;
  if (typeof module !== "undefined" && module.exports) module.exports = api;
})(typeof window !== "undefined" ? window : globalThis);
