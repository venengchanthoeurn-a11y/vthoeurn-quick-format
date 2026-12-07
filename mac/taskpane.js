/* global Office, Word, VthoeurnOoxml, VthoeurnMath, VthoeurnIcons, VthoeurnVisualCatalog, VthoeurnPptMac */
(function () {
  "use strict";

  const CURRENT_MAC_VERSION = 17;
  const VERSION_JSON_URL = "https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format/version.json";
  let currentHost = null;

  function t(kh, en) {
    return window.VthoeurnMacI18n ? window.VthoeurnMacI18n.t(kh, en) : kh;
  }

  function isPowerPoint() {
    return currentHost === Office.HostType.PowerPoint || (typeof Office !== "undefined" && Office.context && Office.context.host === Office.HostType.PowerPoint);
  }

  function setStatus(msg, type) {
    const el = document.getElementById("statusBar");
    if (!el) return;
    el.textContent = msg;
    el.className = "status-bar" + (type ? " " + type : "");
  }

  async function checkMacAutoUpdate(manual) {
    try {
      const resp = await fetch(VERSION_JSON_URL + "?t=" + Date.now(), { cache: "no-store" });
      if (!resp.ok) throw new Error("HTTP " + resp.status);
      const data = await resp.json();
      const remoteVer = parseInt(data.version, 10) || 0;
      if (remoteVer > CURRENT_MAC_VERSION) {
        const key = "vthoeurn_reloaded_v" + remoteVer;
        if (manual || !sessionStorage.getItem(key)) {
          sessionStorage.setItem(key, "1");
          setStatus(t("កំពុងទាញយកកំណែថ្មី v" + remoteVer + "...", "Updating to v" + remoteVer + "..."), "ok");
          const url = new URL(window.location.href);
          url.searchParams.set("v", String(remoteVer));
          url.searchParams.set("t", String(Date.now()));
          window.location.replace(url.toString());
          return;
        }
      } else if (manual) {
        const url = new URL(window.location.href);
        url.searchParams.set("t", String(Date.now()));
        window.location.replace(url.toString());
      }
    } catch (e) {
      if (manual) {
        window.location.reload();
      }
    }
  }

  function initIconsAndEvents() {
    if (window.VthoeurnIcons) {
      window.VthoeurnIcons.decorateAll();
    }
    if (window.VthoeurnVisualCatalog) {
      window.VthoeurnVisualCatalog.renderVisualCatalogUI((tplKey, customWaText) => {
        insertTemplate(tplKey, customWaText);
      });
    }
    renderKhmerTemplatesUI();
    if (window.VthoeurnMacI18n) {
      window.VthoeurnMacI18n.setLang(window.VthoeurnMacI18n.getLang());
      if (window.VthoeurnVisualCatalog && window.VthoeurnVisualCatalog.refreshVisualCatalogLabels) {
        window.VthoeurnVisualCatalog.refreshVisualCatalogLabels();
      }
    }
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", initIconsAndEvents);
  } else {
    initIconsAndEvents();
  }

  Office.onReady(function (info) {
    currentHost = info.host;
    initIconsAndEvents();
    if (info.host === Office.HostType.Word) {
      setStatus(t("បានភ្ជាប់ជាមួយ Microsoft Word រួចរាល់ (v" + CURRENT_MAC_VERSION + ")", "Connected to Microsoft Word (v" + CURRENT_MAC_VERSION + ")"), "ok");
    } else if (info.host === Office.HostType.PowerPoint) {
      setStatus(t("បានភ្ជាប់ជាមួយ Microsoft PowerPoint រួចរាល់ (v" + CURRENT_MAC_VERSION + ")", "Connected to Microsoft PowerPoint (v" + CURRENT_MAC_VERSION + ")"), "ok");
    } else {
      setStatus(t("រួចរាល់សម្រាប់ Word & PowerPoint (v" + CURRENT_MAC_VERSION + ")", "Ready for Word & PowerPoint (v" + CURRENT_MAC_VERSION + ")"), "ok");
    }
    bindEvents();
    checkMacAutoUpdate(false);
  });

  let eventsBound = false;
  function bindEvents() {
    if (eventsBound) return;
    eventsBound = true;

    const reloadBtn = document.getElementById("btnMacReload");
    if (reloadBtn) {
      reloadBtn.addEventListener("click", () => checkMacAutoUpdate(true));
    }

    document.querySelectorAll(".lang-pill").forEach(btn => {
      btn.addEventListener("click", () => {
        const lang = btn.getAttribute("data-lang") || "kh";
        if (window.VthoeurnMacI18n) {
          window.VthoeurnMacI18n.setLang(lang);
        }
        if (window.VthoeurnVisualCatalog && window.VthoeurnVisualCatalog.refreshVisualCatalogLabels) {
          window.VthoeurnVisualCatalog.refreshVisualCatalogLabels();
        }
        setStatus(t("បានប្តូរភាសា (v" + CURRENT_MAC_VERSION + ")", "Language updated (v" + CURRENT_MAC_VERSION + ")"), "ok");
      });
    });

    document.querySelectorAll("[data-action]").forEach(btn => {
      btn.addEventListener("click", () => handleAction(btn.getAttribute("data-action")));
    });
    document.querySelectorAll("[data-tpl]").forEach(btn => {
      btn.addEventListener("click", () => insertTemplate(btn.getAttribute("data-tpl")));
    });

    const applyPtBtn = document.getElementById("applyCustomPt");
    if (applyPtBtn) {
      applyPtBtn.addEventListener("click", async () => {
        const val = parseFloat(document.getElementById("customPtInput").value);
        if (isNaN(val)) {
          setStatus("សូមបញ្ចូលតម្លៃ pt ជាលេខត្រឹមត្រូវ", "error");
          return;
        }
        try {
          if (isPowerPoint()) {
            const msg = await VthoeurnPptMac.runCharSpacing(0, val);
            setStatus(msg, "ok");
          } else {
            await runCharSpacing(0, Math.round(val * 20));
          }
        } catch (err) {
          setStatus("កំហុស៖ " + (err && err.message ? err.message : String(err)), "error");
        }
        document.getElementById("customPtBox").classList.add("hidden");
      });
    }

    const applyPasteBtn = document.getElementById("applyPasteFallback");
    if (applyPasteBtn) {
      applyPasteBtn.addEventListener("click", async () => {
        const txt = document.getElementById("pasteFallbackInput").value;
        if (!txt.trim()) {
          setStatus("សូម Paste អត្ថបទចូលប្រអប់ជាមុនសិន", "error");
          return;
        }
        await insertCleanMergedText(txt);
        document.getElementById("pasteFallbackInput").value = "";
        document.getElementById("pasteFallbackBox").classList.add("hidden");
      });
    }
    const cancelPasteBtn = document.getElementById("cancelPasteFallback");
    if (cancelPasteBtn) {
      cancelPasteBtn.addEventListener("click", () => {
        document.getElementById("pasteFallbackBox").classList.add("hidden");
      });
    }

    const applyFsSel = document.getElementById("applyFontSyncSel");
    const applyFsDoc = document.getElementById("applyFontSyncDoc");
    if (applyFsSel) applyFsSel.addEventListener("click", () => runKhmerEnFontSync(false));
    if (applyFsDoc) applyFsDoc.addEventListener("click", () => runKhmerEnFontSync(true));
  }

  async function getTargetRange(context, fullDocument) {
    if (fullDocument) return context.document.body.getRange();
    const sel = context.document.getSelection();
    sel.load("isEmpty");
    await context.sync();
    if (sel.isEmpty) {
      return sel.paragraphs.getFirst().getRange();
    }
    return sel;
  }

  async function runCharSpacing(deltaTwips, absTwips) {
    await Word.run(async (context) => {
      const target = await getTargetRange(context, false);
      const oxmlRes = target.getOoxml();
      await context.sync();
      const updated = VthoeurnOoxml.adjustCharSpacingInOoxml(oxmlRes.value, deltaTwips, absTwips);
      target.insertOoxml(updated, Word.InsertLocation.replace);
      await context.sync();
      setStatus("បានកែគម្លាតតួអក្សរជោគជ័យ", "ok");
    });
  }

  async function runParagraphSpacing(beforeDelta, afterDelta, reset) {
    await Word.run(async (context) => {
      const target = await getTargetRange(context, false);
      const paras = target.paragraphs;
      paras.load("items");
      await context.sync();
      for (const p of paras.items) p.load("spaceBefore,spaceAfter");
      await context.sync();
      for (const p of paras.items) {
        if (reset) {
          p.spaceBefore = 0;
          p.spaceAfter = 0;
        } else {
          if (beforeDelta !== 0) p.spaceBefore = Math.max(0, (p.spaceBefore || 0) + beforeDelta);
          if (afterDelta !== 0) p.spaceAfter = Math.max(0, (p.spaceAfter || 0) + afterDelta);
        }
      }
      await context.sync();
      setStatus("បានកែគម្លាតកថាខណ្ឌជោគជ័យ", "ok");
    });
  }

  async function runLineSpacing(multiplier) {
    await Word.run(async (context) => {
      const target = await getTargetRange(context, false);
      const paras = target.paragraphs;
      paras.load("items");
      await context.sync();
      for (const p of paras.items) p.lineSpacing = 12 * multiplier;
      await context.sync();
      setStatus("បានកំណត់គម្លាតបន្ទាត់ " + multiplier + " រួចរាល់", "ok");
    });
  }

  async function runAlignLeft() {
    await Word.run(async (context) => {
      const target = await getTargetRange(context, false);
      const paras = target.paragraphs;
      paras.load("items");
      await context.sync();
      for (const p of paras.items) p.alignment = Word.Alignment.left;
      await context.sync();
      setStatus("បានតម្រឹមខាងឆ្វេងរួចរាល់", "ok");
    });
  }

  async function runOoxmlTransform(fullDocument, transformFn, successMsg) {
    await Word.run(async (context) => {
      const target = await getTargetRange(context, fullDocument);
      const oxmlRes = target.getOoxml();
      await context.sync();
      const updated = transformFn(oxmlRes.value);
      target.insertOoxml(updated, Word.InsertLocation.replace);
      await context.sync();
      setStatus(successMsg, "ok");
    });
  }

  async function insertCleanMergedText(rawText) {
    if (isPowerPoint()) {
      const msg = await VthoeurnPptMac.insertCleanMergedText(rawText);
      setStatus(msg, "ok");
      return;
    }
    const merged = VthoeurnOoxml.mergePdfBrokenLinesText(rawText, true);
    await Word.run(async (context) => {
      const sel = context.document.getSelection();
      const inserted = sel.insertText(merged, Word.InsertLocation.replace);
      const oxmlRes = inserted.getOoxml();
      await context.sync();
      const cleaned = VthoeurnOoxml.cleanAIOoxml(oxmlRes.value);
      const synced = VthoeurnOoxml.syncKhmerEnglishFontsInOoxml(cleaned, {
        khFont: "Khmer OS Siemreap",
        khSize: 11,
        enFont: "Times New Roman",
        enSize: 12,
        lineOpt: "keep"
      });
      inserted.insertOoxml(synced, Word.InsertLocation.replace);
      await context.sync();
      setStatus("បាន Paste ស្អាត (ជួសជុលដៃជើងខ្មែរ) និងតម្រឹមសងខាងរួចរាល់!", "ok");
    });
  }

  async function runSmartPaste() {
    if (navigator.clipboard && typeof navigator.clipboard.readText === "function") {
      try {
        const text = await navigator.clipboard.readText();
        if (text && text.trim()) {
          await insertCleanMergedText(text);
          return;
        }
      } catch (e) {
        // Clipboard permission blocked in WebView; show clean inline paste box
      }
    }
    const box = document.getElementById("pasteFallbackBox");
    box.classList.remove("hidden");
    const ta = document.getElementById("pasteFallbackInput");
    ta.focus();
    setStatus("សូមចុច Cmd+V ក្នុងប្រអប់ខាងក្រោម រួចចុច «បញ្ចូលស្អាត»");
  }

  async function runMergePdfLines() {
    await Word.run(async (context) => {
      const target = await getTargetRange(context, false);
      const oxmlRes = target.getOoxml();
      await context.sync();
      const res = VthoeurnOoxml.mergeBrokenPdfLinesInOoxml(oxmlRes.value);
      target.insertOoxml(res.oxml, Word.InsertLocation.replace);
      await context.sync();
      setStatus("បានតភ្ជាប់បន្ទាត់ដាច់ចំនួន " + res.mergedCount + " កន្លែងរួចរាល់", "ok");
    });
  }

  async function runMathConvert(fullDocument) {
    await Word.run(async (context) => {
      const target = await getTargetRange(context, fullDocument);
      const oxmlRes = target.getOoxml();
      await context.sync();
      const res = VthoeurnOoxml.convertMathInOoxml(oxmlRes.value);
      if (res.count === 0) {
        setStatus("រកមិនឃើញកូដរូបមន្ត LaTeX ($...$, \\frac...) ទេ");
        return;
      }
      target.insertOoxml(res.oxml, Word.InsertLocation.replace);
      await context.sync();
      setStatus("បានបម្លែងរូបមន្តគណិតចំនួន " + res.count + " ទៅជា Word Equation", "ok");
    });
  }

  async function scanAndCollectHeadings(context) {
    const paras = context.document.body.paragraphs;
    paras.load("items");
    await context.sync();

    const total = paras.items.length;
    const candidates = [];
    const CHUNK = 400;

    // Step 1: Fast chunked scalar load (text + style only) so 500-1000 pages (~25,000 paras) never freezes
    for (let i = 0; i < total; i += CHUNK) {
      const batch = paras.items.slice(i, i + CHUNK);
      for (const p of batch) {
        try { p.load("text,style"); } catch (e) { p.load("text"); }
      }
      await context.sync();

      for (const p of batch) {
        const clean = (p.text || "").replace(/[\u200B\uFEFF\u00A0\r\n]/g, "").trim();
        if (!clean || clean === "មាតិកា" || clean.toLowerCase() === "table of contents") continue;

        let styleLvl = 0;
        const st = String(p.style || "");
        const sm = st.match(/(?:Heading|ចំណងជើង)\s*([1-4])/i);
        if (sm) styleLvl = parseInt(sm[1], 10);

        const detectedLvl = styleLvl > 0 ? styleLvl : VthoeurnOoxml.detectKhmerHeadingLevel(clean, false);
        if (detectedLvl >= 1 && detectedLvl <= 4) {
          candidates.push({ p, clean, level: detectedLvl, fromStyle: styleLvl > 0 });
        }
      }
      if (total > CHUNK) {
        setStatus(t("កំពុងស្កេនមាតិកា... (" + Math.min(i + CHUNK, total) + "/" + total + ")", "Scanning headings... (" + Math.min(i + CHUNK, total) + "/" + total + ")"));
      }
    }

    // Step 2: Only inspect/update OOXML outlineLvl on matched headings (e.g. ~100 instead of 25,000!)
    const headings = [];
    const OOXML_BATCH = 25;
    for (let i = 0; i < candidates.length; i += OOXML_BATCH) {
      const sub = candidates.slice(i, i + OOXML_BATCH);
      for (const c of sub) {
        if (!c.fromStyle) {
          c.oxRes = c.p.getRange().getOoxml();
        }
      }
      await context.sync();

      let needWrite = false;
      for (const c of sub) {
        if (!c.fromStyle && c.oxRes) {
          const oxml = c.oxRes.value;
          const m = oxml.match(/<w:outlineLvl\s+w:val="(\d)"/);
          const curLvl = m ? parseInt(m[1], 10) + 1 : 0;
          if (curLvl < 1 || curLvl > 4) {
            const updated = VthoeurnOoxml.setOutlineLevelInOoxml(oxml, c.level);
            c.p.getRange().insertOoxml(updated, Word.InsertLocation.replace);
            needWrite = true;
          } else {
            c.level = curLvl;
          }
        }
        headings.push({ level: c.level, text: c.clean });
      }
      if (needWrite) await context.sync();
    }

    return headings;
  }

  async function runAutoToc() {
    await Word.run(async (context) => {
      setStatus("កំពុងស្វែងរកចំណុចក្បាល់ៗ និងបង្កើតមាតិកា...");
      const headings = await scanAndCollectHeadings(context);
      const tocOoxml = VthoeurnOoxml.buildTocInsertOoxml(headings);

      const existing = context.document.contentControls.getByTag("VTHOEURN_TOC");
      existing.load("items");
      await context.sync();

      if (existing.items.length > 0) {
        existing.items[0].getRange().insertOoxml(tocOoxml, Word.InsertLocation.replace);
      } else {
        const sel = context.document.getSelection();
        const r = sel.getRange(Word.RangeLocation.start);
        r.insertOoxml(tocOoxml, Word.InsertLocation.before);
      }
      await context.sync();
      setStatus("បានបង្កើត/Update មាតិកា (" + headings.length + " ចំណុច) រួចរាល់", "ok");
    });
  }

  async function runSetHeadingLevel(level1Based) {
    await Word.run(async (context) => {
      const target = await getTargetRange(context, false);
      const oxRes = target.getOoxml();
      await context.sync();
      const updated = VthoeurnOoxml.setOutlineLevelInOoxml(oxRes.value, level1Based);
      target.insertOoxml(updated, Word.InsertLocation.replace);
      await context.sync();

      const existing = context.document.contentControls.getByTag("VTHOEURN_TOC");
      existing.load("items");
      await context.sync();
      if (existing.items.length > 0) {
        const headings = await scanAndCollectHeadings(context);
        const tocOoxml = VthoeurnOoxml.buildTocInsertOoxml(headings);
        existing.items[0].getRange().insertOoxml(tocOoxml, Word.InsertLocation.replace);
        await context.sync();
      }
      setStatus(level1Based <= 4 ? "បានបន្ថែមចូលមាតិកា កម្រិត " + level1Based + " និង Update រួចរាល់" : "បានដកចេញពីមាតិកា", "ok");
    });
  }

  async function runUpdateToc() {
    await Word.run(async (context) => {
      const headings = await scanAndCollectHeadings(context);
      const existing = context.document.contentControls.getByTag("VTHOEURN_TOC");
      existing.load("items");
      await context.sync();
      if (existing.items.length === 0) {
        setStatus("មិនទាន់មានមាតិកាទេ សូមចុច «បង្កើតមាតិកាស្វ័យប្រវត្តិ»", "error");
        return;
      }
      const tocOoxml = VthoeurnOoxml.buildTocInsertOoxml(headings);
      existing.items[0].getRange().insertOoxml(tocOoxml, Word.InsertLocation.replace);
      await context.sync();
      setStatus("បាន Update មាតិកា (" + headings.length + " ចំណុច) រួចរាល់", "ok");
    });
  }

  async function runApplyHeadingStyles() {
    await Word.run(async (context) => {
      const paras = context.document.body.paragraphs;
      paras.load("items");
      await context.sync();

      const styleMap = ["", "Heading 1", "Heading 2", "Heading 3", "Heading 4"];
      const CHUNK = 400;
      const total = paras.items.length;
      let count = 0;

      for (let i = 0; i < total; i += CHUNK) {
        const batch = paras.items.slice(i, i + CHUNK);
        for (const p of batch) p.load("text");
        await context.sync();

        let appliedInChunk = false;
        for (const p of batch) {
          const clean = (p.text || "").replace(/[\u200B\uFEFF\u00A0\r\n]/g, "").trim();
          if (!clean || clean === "មាតិកា") continue;
          const lvl = VthoeurnOoxml.detectKhmerHeadingLevel(clean, false);
          if (lvl >= 1 && lvl <= 4) {
            p.style = styleMap[lvl];
            count++;
            appliedInChunk = true;
          }
        }
        if (appliedInChunk) await context.sync();
      }
      setStatus(t("បានបម្លែងចំណងជើងចំនួន " + count + " ទៅជា Heading 1–4 Styles", "Converted " + count + " headings to Heading 1–4 Styles"), "ok");
    });
  }

  async function runFixListIndent() {
    await Word.run(async (context) => {
      const target = await getTargetRange(context, false);
      const oxRes = target.getOoxml();
      await context.sync();
      const res = VthoeurnOoxml.fixListIndentInOoxml(oxRes.value);
      target.insertOoxml(res.oxml, Word.InsertLocation.replace);
      await context.sync();
      setStatus("បានតម្រឹម Indent លេខរៀងចំនួន " + res.count + " បន្ទាត់រួចរាល់", "ok");
    });
  }

  async function runListRestart1() {
    await Word.run(async (context) => {
      const sel = context.document.getSelection();
      const p = sel.paragraphs.getFirst();
      if (typeof p.startNewList === "function") {
        p.startNewList();
        await context.sync();
        setStatus("បានចាប់ផ្តើមលេខរៀងពី 1 វិញរួចរាល់!", "ok");
      } else {
        setStatus("កំណែ Word នេះមិនទាន់គាំទ្រ startNewList ទេ (សូមប្រើ Right-Click > Restart at 1)", "error");
      }
    });
  }

  // ==================== PAGE NUMBERS & SECTIONS ====================

  function tryUnlinkFooter(hf) {
    try {
      if (hf && "linkToPrevious" in hf) {
        hf.linkToPrevious = false;
      }
    } catch (e) { /* ignored if older WordApi */ }
  }

  async function getCurrentSectionIndex(context, sections) {
    const sel = context.document.getSelection();
    const selRange = sel.getRange(Word.RangeLocation.start);
    let idx = 0;
    for (let i = 0; i < sections.items.length; i++) {
      const secRange = sections.items[i].body.getRange();
      const cmpStart = selRange.compareLocationWith(secRange);
      cmpStart.load("value");
      sections.items[i]._cmp = cmpStart;
    }
    await context.sync();
    for (let i = 0; i < sections.items.length; i++) {
      const v = sections.items[i]._cmp.value;
      if (v === Word.LocationRelation.inside || v === Word.LocationRelation.equal || v === Word.LocationRelation.containsStart) {
        idx = i;
        break;
      }
    }
    return idx;
  }

  async function runSetSectionPageNumbers(fmt) {
    await Word.run(async (context) => {
      const sections = context.document.sections;
      sections.load("items");
      await context.sync();
      const idx = await getCurrentSectionIndex(context, sections);
      const sec = sections.items[idx];
      const nextSec = idx + 1 < sections.items.length ? sections.items[idx + 1] : null;
      if (nextSec) tryUnlinkFooter(nextSec.getFooter(Word.HeaderFooterType.primary));
      const footer = sec.getFooter(Word.HeaderFooterType.primary);
      tryUnlinkFooter(footer);

      if (fmt === "none") {
        footer.clear();
        await context.sync();
        setStatus("បានលុបលេខទំព័រក្នុង Section ទី " + (idx + 1) + " រួចរាល់", "ok");
      } else {
        footer.insertOoxml(VthoeurnOoxml.buildPageNumberFooterOoxml(fmt), Word.InsertLocation.replace);
        await context.sync();
        setStatus("បានកំណត់លេខទំព័រ (" + (fmt === "lowerRoman" ? "i, ii, iii" : "1, 2, 3") + ") ក្នុង Section ទី " + (idx + 1), "ok");
      }
    });
  }

  async function runSetupThreePartPageNumbers() {
    await Word.run(async (context) => {
      const sections = context.document.sections;
      sections.load("items");
      await context.sync();

      if (sections.items.length < 3) {
        const bodyStart = context.document.body.getRange(Word.RangeLocation.start);
        const needed = 3 - sections.items.length;
        for (let k = 0; k < needed; k++) {
          bodyStart.insertBreak(Word.BreakType.sectionNext, Word.InsertLocation.before);
        }
        await context.sync();
        sections.load("items");
        await context.sync();
      }

      for (let i = 1; i < sections.items.length; i++) {
        tryUnlinkFooter(sections.items[i].getFooter(Word.HeaderFooterType.primary));
      }
      sections.items[0].getFooter(Word.HeaderFooterType.primary).clear();
      sections.items[1].getFooter(Word.HeaderFooterType.primary).insertOoxml(VthoeurnOoxml.buildPageNumberFooterOoxml("lowerRoman"), Word.InsertLocation.replace);
      sections.items[2].getFooter(Word.HeaderFooterType.primary).insertOoxml(VthoeurnOoxml.buildPageNumberFooterOoxml("decimal"), Word.InsertLocation.replace);
      await context.sync();
      setStatus("បានរៀបចំលេខទំព័រ ៣ ផ្នែក (គម្រប | i, ii | 1, 2) រួចរាល់!", "ok");
    });
  }

  async function runInsertSectionBreak() {
    await Word.run(async (context) => {
      const sel = context.document.getSelection();
      const r = sel.getRange(Word.RangeLocation.start);
      r.insertBreak(Word.BreakType.sectionNext, Word.InsertLocation.before);
      await context.sync();
      const sections = context.document.sections;
      sections.load("items");
      await context.sync();
      for (let i = 1; i < sections.items.length; i++) {
        tryUnlinkFooter(sections.items[i].getFooter(Word.HeaderFooterType.primary));
        tryUnlinkFooter(sections.items[i].getHeader(Word.HeaderFooterType.primary));
      }
      await context.sync();
      setStatus("បានបំបែក Section ថ្មី និងផ្តាច់ Link to Previous រួចរាល់!", "ok");
    });
  }

  async function runUnlinkAllSections() {
    await Word.run(async (context) => {
      const sections = context.document.sections;
      sections.load("items");
      await context.sync();
      for (let i = 1; i < sections.items.length; i++) {
        tryUnlinkFooter(sections.items[i].getFooter(Word.HeaderFooterType.primary));
        tryUnlinkFooter(sections.items[i].getHeader(Word.HeaderFooterType.primary));
      }
      await context.sync();
      setStatus("បានផ្តាច់ Link to Previous គ្រប់ Section ទាំង " + sections.items.length + " រួចរាល់", "ok");
    });
  }

  async function runMakePageLandscape() {
    await Word.run(async (context) => {
      const sel = context.document.getSelection();
      sel.load("isEmpty");
      await context.sync();
      const oxRes = sel.getOoxml();
      await context.sync();
      const updated = VthoeurnOoxml.wrapContentAsLandscapeOoxml(oxRes.value, sel.isEmpty);
      sel.insertOoxml(updated, Word.InsertLocation.replace);
      await context.sync();
      setStatus("បានបង្កើតទំព័រផ្តេក (Landscape) ដាច់ដោយឡែករួចរាល់!", "ok");
    });
  }

  // ==================== IMAGES & TABLES ====================

  async function runImageFix(mode, fullDoc, label) {
    await Word.run(async (context) => {
      const target = await getTargetRange(context, fullDoc);
      const oxRes = target.getOoxml();
      await context.sync();
      const res = VthoeurnOoxml.fixImagesInOoxml(oxRes.value, mode);
      if (res.count === 0 && !fullDoc) {
        setStatus("សូមជ្រើសរើសរូបភាពជាមុនសិន (ឬប្រើជួសជុលទាំងឯកសារ)");
        return;
      }
      target.insertOoxml(res.oxml, Word.InsertLocation.replace);
      await context.sync();
      setStatus(label + " (" + res.count + " រូបភាព)", "ok");
    });
  }

  async function runTableFix(mode, fullDoc, label) {
    await Word.run(async (context) => {
      const target = fullDoc ? context.document.body.getRange() : context.document.getSelection();
      const oxRes = target.getOoxml();
      await context.sync();
      const res = VthoeurnOoxml.fixTablesInOoxml(oxRes.value, mode);
      if (res.count === 0) {
        setStatus("រកមិនឃើញតារាងទេ (សូមដាក់ Cursor ឬ Select តារាងជាមុន)", "error");
        return;
      }
      target.insertOoxml(res.oxml, Word.InsertLocation.replace);
      await context.sync();
      setStatus(label + " (" + res.count + " តារាង)", "ok");
    });
  }

  // ==================== FONT SYNC, COMPRESS IMAGES & OPTIMIZE ====================

  async function runKhmerEnFontSync(fullDoc) {
    const opts = {
      khFont: document.getElementById("fsKhFont").value,
      khSize: parseFloat(document.getElementById("fsKhSize").value) || 11,
      enFont: document.getElementById("fsEnFont").value,
      enSize: parseFloat(document.getElementById("fsEnSize").value) || 12,
      lineOpt: document.getElementById("fsLineOpt").value
    };
    try {
      if (isPowerPoint()) {
        const msg = await VthoeurnPptMac.runFontSync(opts, fullDoc);
        setStatus(msg, "ok");
        return;
      }
      await Word.run(async (context) => {
        const target = await getTargetRange(context, fullDoc);
        const oxRes = target.getOoxml();
        await context.sync();
        const updated = VthoeurnOoxml.syncKhmerEnglishFontsInOoxml(oxRes.value, opts);
        target.insertOoxml(updated, Word.InsertLocation.replace);
        await context.sync();
        setStatus("បានផ្គូផ្គង Font ខ្មែរ (" + opts.khSize + "pt) + EN (" + opts.enSize + "pt) រួចរាល់!", "ok");
      });
    } catch (err) {
      setStatus("កំហុស៖ " + (err && err.message ? err.message : String(err)), "error");
    }
  }

  async function runCompressImages() {
    setStatus("កំពុងបង្រួមទំហំរូបភាពក្នុងឯកសារ...");
    await Word.run(async (context) => {
      const body = context.document.body.getRange();
      const oxRes = body.getOoxml();
      await context.sync();
      const res = await VthoeurnOoxml.compressImagesInOoxml(oxRes.value);
      if (res.compressedCount > 0) {
        body.insertOoxml(res.oxml, Word.InsertLocation.replace);
        await context.sync();
      }
      const savedMb = (res.savedBytes / (1024 * 1024)).toFixed(2);
      setStatus("បង្រួមរូបភាពបាន " + res.compressedCount + " (សន្សំ " + savedMb + " MB)", "ok");
    });
  }

  async function runOptimizeDoc() {
    setStatus("កំពុងបង្កើនល្បឿនឯកសារ...");
    await Word.run(async (context) => {
      const body = context.document.body.getRange();
      const oxRes = body.getOoxml();
      await context.sync();
      const updated = VthoeurnOoxml.optimizeDocInOoxml(oxRes.value);
      body.insertOoxml(updated, Word.InsertLocation.replace);
      await context.sync();
      setStatus("បានបិទ Spell Check លើអក្សរខ្មែរ និងសម្អាតឯកសាររួចរាល់!", "ok");
    });
  }

  async function insertTemplate(tplKey, customWaText) {
    try {
      const spec = window.VthoeurnVisualCatalog && window.VthoeurnVisualCatalog.BY_ID[tplKey];
      if (spec && spec.kind === "chart" && window.VthoeurnChartEditor) {
        window.VthoeurnChartEditor.openChartDataModal(spec, isPowerPoint(), {
          onInsertWord: async (s, data) => {
            try {
              await VthoeurnVisualCatalog.insertVisualInWord(s.id, customWaText, data);
              setStatus(t("បានបញ្ចូល Chart និងទិន្នន័យ Excel ជោគជ័យ!", "Inserted Chart with Excel data!"), "ok");
            } catch (e) {
              setStatus(t("កំហុស៖ ", "Error: ") + (e && e.message ? e.message : String(e)), "error");
            }
          },
          onInsertPptNativeSlide: async (s, data) => {
            try {
              await VthoeurnVisualCatalog.insertVisualInPowerPoint(s.id, customWaText, data, "nativeSlide");
              setStatus(t("បានបញ្ចូល Slide ក្រាហ្វិក Excel ដើមជោគជ័យ!", "Inserted editable native Chart Slide!"), "ok");
            } catch (e) {
              setStatus(t("កំហុស៖ ", "Error: ") + (e && e.message ? e.message : String(e)), "error");
            }
          },
          onInsertPptCurrentSlide: async (s, data) => {
            try {
              await VthoeurnVisualCatalog.insertVisualInPowerPoint(s.id, customWaText, data, "currentSlide");
              setStatus(t("បានបញ្ចូល Chart លើ Slide បច្ចុប្បន្នជោគជ័យ!", "Inserted Chart on current slide!"), "ok");
            } catch (e) {
              setStatus(t("កំហុស៖ ", "Error: ") + (e && e.message ? e.message : String(e)), "error");
            }
          }
        });
        return;
      }

      if (isPowerPoint()) {
        await VthoeurnVisualCatalog.insertVisualInPowerPoint(tplKey, customWaText);
      } else {
        await VthoeurnVisualCatalog.insertVisualInWord(tplKey, customWaText);
      }
      setStatus(t("បានបញ្ចូលក្រាហ្វិកជោគជ័យ", "Inserted visual successfully"), "ok");
    } catch (err) {
      setStatus(t("កំហុស៖ ", "Error: ") + (err && err.message ? err.message : String(err)), "error");
    }
  }

  function renderKhmerTemplatesUI() {
    const mount = document.getElementById("khmerTemplatesMount");
    if (!mount || !window.VthoeurnKhmerTemplates) return;
    const kt = window.VthoeurnKhmerTemplates;
    const isPpt = isPowerPoint();
    const isWord = currentHost === Office.HostType.Word;

    let html = "";
    if (isPpt || !isWord) {
      const slideCats = [
        ["admin", t("១. គំរូ Slide រដ្ឋបាល & ច្បាប់ (+15)", "1. Slide Themes: Admin & Law (+15)")],
        ["econ", t("២. គំរូ Slide សេដ្ឋកិច្ច & អាជីវកម្ម (+15)", "2. Slide Themes: Econ & Business (+15)")],
        ["acad", t("៣. គំរូ Slide សិក្សា & ស្រាវជ្រាវ (+15)", "3. Slide Themes: Academic & Research (+15)")],
        ["tech", t("៤. គំរូ Slide បច្ចេកវិទ្យា & ទំនើប (+15)", "4. Slide Themes: Tech & Modern (+15)")],
        ["royal", t("៥. គំរូ Slide ហូលប្រពៃណី & ពិសេស (+15)", "5. Slide Themes: Royal Heritage (+15)")]
      ];
      slideCats.forEach(([catKey, catLabel], ci) => {
        const items = kt.SLIDE_THEMES.filter(s => s.cat === catKey);
        html += `<div class="sub-group${ci > 0 ? " vis-collapsed" : ""}">
          <div class="vis-acc-hdr"><span class="vis-grp-title">${catLabel}</span><span class="vis-chev">▾</span></div>
          <div class="btn-grid-2">`;
        items.forEach(s => {
          html += `<button class="btn vis-item" data-slide-tpl="${s.id}"><span class="vis-dot" style="background:linear-gradient(135deg,${s.dk},${s.acc})"></span><span class="vis-lbl">${s.label}</span></button>`;
        });
        html += `</div></div>`;
      });
    }
    if (isWord || !isPpt) {
      html += `<div class="sub-group">
        <div class="vis-acc-hdr"><span class="vis-grp-title">${t("គម្រប Coverbook សាលា ៣០ ម៉ូដ (មានអក្សរគំរូស្រាប់)", "30 School Coverbooks (Sample Text)")}</span><span class="vis-chev">▾</span></div>
        <div class="btn-grid-2">`;
      kt.COVER_BOOKS.forEach(c => {
        const bg = (c.ly === 1) ? c.paper : c.prim;
        html += `<button class="btn vis-item" data-cover-tpl="${c.id}"><span class="vis-dot" style="background:${bg};border:2px solid ${c.acc}"></span><span class="vis-lbl">${c.label}</span></button>`;
      });
      html += `</div></div>`;
    }
    mount.innerHTML = html;

    mount.querySelectorAll("[data-slide-tpl]").forEach(btn => {
      btn.addEventListener("click", async () => {
        const id = btn.getAttribute("data-slide-tpl");
        try {
          setStatus(t("កំពុងបង្កើតគំរូ Slide ហូលខ្មែរ...", "Applying Khmer Hol Slide Template..."));
          const msg = await kt.insertSlideThemeMac(id);
          setStatus(msg, "ok");
        } catch (err) {
          setStatus(t("កំហុស៖ ", "Error: ") + (err && err.message ? err.message : String(err)), "error");
        }
      });
    });

    mount.querySelectorAll("[data-cover-tpl]").forEach(btn => {
      btn.addEventListener("click", async () => {
        const id = btn.getAttribute("data-cover-tpl");
        try {
          setStatus(t("កំពុងបង្កើតគម្រប Coverbook...", "Inserting School Coverbook..."));
          const msg = await kt.insertCoverBookMac(id);
          setStatus(msg, "ok");
        } catch (err) {
          setStatus(t("កំហុស៖ ", "Error: ") + (err && err.message ? err.message : String(err)), "error");
        }
      });
    });
  }

  function openQuickChartsPicker() {
    const chartGroup = document.querySelector('.sub-group[data-vis-kind="chart"]');
    if (chartGroup) {
      const grid = chartGroup.querySelector("[class*='btn-grid']");
      const chev = chartGroup.querySelector(".vis-chev");
      if (grid) grid.classList.remove("hidden");
      if (chev) chev.textContent = "▾";
      chartGroup.scrollIntoView({ behavior: "smooth", block: "center" });
    }
    if (window.VthoeurnVisualCatalog) {
      const defChart = window.VthoeurnVisualCatalog.BY_ID["ch_colClassic"]
        || window.VthoeurnVisualCatalog.ITEMS.find(it => it.kind === "chart");
      if (defChart) insertTemplate(defChart.id, "");
    }
  }

  async function handleAction(action) {
    try {
      if (isPowerPoint()) {
        let msg = null;
        switch (action) {
          case "char-0.1": msg = await VthoeurnPptMac.runCharSpacing(-0.1, null); break;
          case "char+0.1": msg = await VthoeurnPptMac.runCharSpacing(0.1, null); break;
          case "char-0.2": msg = await VthoeurnPptMac.runCharSpacing(-0.2, null); break;
          case "char+0.2": msg = await VthoeurnPptMac.runCharSpacing(0.2, null); break;
          case "char-0.5": msg = await VthoeurnPptMac.runCharSpacing(-0.5, null); break;
          case "char+0.5": msg = await VthoeurnPptMac.runCharSpacing(0.5, null); break;
          case "char0": msg = await VthoeurnPptMac.runCharSpacing(0, 0); break;
          case "charCustom": document.getElementById("customPtBox").classList.toggle("hidden"); return;

          case "justify": msg = await VthoeurnPptMac.runAlignOrJustify("justify"); break;
          case "alignLeft": msg = await VthoeurnPptMac.runAlignOrJustify("alignLeft"); break;
          case "fixLineBreaks": msg = await VthoeurnPptMac.runAlignOrJustify("fixLineBreaks"); break;
          case "fixSpaces": msg = await VthoeurnPptMac.runAlignOrJustify("fixSpaces"); break;
          case "paraReset": msg = await VthoeurnPptMac.runParagraphSpacing(0, 0, true); break;
          case "paraBefore+6": msg = await VthoeurnPptMac.runParagraphSpacing(6, 0, false); break;
          case "paraBefore-6": msg = await VthoeurnPptMac.runParagraphSpacing(-6, 0, false); break;
          case "paraAfter+6": msg = await VthoeurnPptMac.runParagraphSpacing(0, 6, false); break;
          case "paraAfter-6": msg = await VthoeurnPptMac.runParagraphSpacing(0, -6, false); break;

          case "line1.0": msg = await VthoeurnPptMac.runLineSpacing(1.0); break;
          case "line1.15": msg = await VthoeurnPptMac.runLineSpacing(1.15); break;
          case "line1.25": msg = await VthoeurnPptMac.runLineSpacing(1.25); break;
          case "line1.5": msg = await VthoeurnPptMac.runLineSpacing(1.5); break;
          case "line2.0": msg = await VthoeurnPptMac.runLineSpacing(2.0); break;

          case "cleanAISel": msg = await VthoeurnPptMac.runCleanAI(false); break;
          case "cleanAIDoc": msg = await VthoeurnPptMac.runCleanAI(true); break;
          case "smartPaste": await runSmartPaste(); return;
          case "mergePdfLines": msg = await VthoeurnPptMac.runMergePdfLines(); break;

          case "mathSel": msg = await VthoeurnPptMac.runMathConvert(false); break;
          case "mathDoc": msg = await VthoeurnPptMac.runMathConvert(true); break;

          case "tocAuto": msg = await VthoeurnPptMac.runAgendaOrToc(false); break;
          case "tocUpdate": msg = await VthoeurnPptMac.runAgendaOrToc(true); break;
          case "tocL1": msg = await VthoeurnPptMac.runHeadingLevel(1); break;
          case "tocL2": msg = await VthoeurnPptMac.runHeadingLevel(2); break;
          case "tocL3": msg = await VthoeurnPptMac.runHeadingLevel(3); break;
          case "tocL4": msg = await VthoeurnPptMac.runHeadingLevel(4); break;
          case "tocRemove": msg = await VthoeurnPptMac.runHeadingLevel(10); break;
          case "applyHeadingStyles": msg = await VthoeurnPptMac.runHeadingLevel(1); break;
          case "fixListIndent": msg = await VthoeurnPptMac.runListHelper("indent"); break;
          case "listRestart1": msg = await VthoeurnPptMac.runListHelper("restart"); break;

          case "pageSetup3Parts": msg = await VthoeurnPptMac.runSlideNumbers("decimal"); break;
          case "pageNumRoman": msg = await VthoeurnPptMac.runSlideNumbers("lowerRoman"); break;
          case "pageNumArabic": msg = await VthoeurnPptMac.runSlideNumbers("decimal"); break;
          case "pageNumRemove": msg = await VthoeurnPptMac.runSlideNumbers("none"); break;
          case "insertSectionNext": msg = await VthoeurnPptMac.runInsertSectionSlide(); break;
          case "unlinkSections": msg = await VthoeurnPptMac.runInsertSectionSlide(); break;
          case "makePageLandscape": msg = await VthoeurnPptMac.runInsertSectionSlide(); break;

          case "imgInLine": msg = await VthoeurnPptMac.runFixImages("inline", false); break;
          case "imgTopBottom": msg = await VthoeurnPptMac.runFixImages("topBottom", false); break;
          case "imgSquare": msg = await VthoeurnPptMac.runFixImages("square", false); break;
          case "imgFitPage": msg = await VthoeurnPptMac.runFixImages("fitPage", false); break;
          case "imgFixAllDoc": msg = await VthoeurnPptMac.runFixImages("fixAll", true); break;

          case "tableFixCurrent": msg = await VthoeurnPptMac.runFixTables("fix1", false); break;
          case "tableFixAll": msg = await VthoeurnPptMac.runFixTables("fix1", true); break;
          case "tableHeader2Rows": msg = await VthoeurnPptMac.runFixTables("fix2", false); break;
          case "tableFitWindow": msg = await VthoeurnPptMac.runFixTables("fitWindow", false); break;

          case "toggleFontSync": document.getElementById("fontSyncBox").classList.toggle("hidden"); return;
          case "qCharts": openQuickChartsPicker(); return;
          case "compressImages": msg = "លើ Mac PowerPoint៖ File → Compress Pictures ដើម្បីបង្រួមទំហំរូបភាព"; break;
          case "optimizeDoc": msg = await VthoeurnPptMac.runOptimize(); break;
          case "macPortabilityGuide": msg = "លើ Mac PowerPoint៖ Preferences → Save (Embed fonts) ឬ File → Export → PDF"; break;
        }
        if (msg) setStatus(msg, "ok");
        return;
      }

      switch (action) {
        case "char-0.1": await runCharSpacing(-2, null); break;
        case "char+0.1": await runCharSpacing(2, null); break;
        case "char-0.2": await runCharSpacing(-4, null); break;
        case "char+0.2": await runCharSpacing(4, null); break;
        case "char-0.5": await runCharSpacing(-10, null); break;
        case "char+0.5": await runCharSpacing(10, null); break;
        case "char0": await runCharSpacing(0, 0); break;
        case "charCustom": document.getElementById("customPtBox").classList.toggle("hidden"); break;

        case "justify": await runOoxmlTransform(false, VthoeurnOoxml.justifyKhmerOoxml, "បានតម្រឹមសងខាង និងកាត់ពាក្យខ្មែរស្អាត!"); break;
        case "alignLeft": await runAlignLeft(); break;
        case "fixLineBreaks": await runOoxmlTransform(false, VthoeurnOoxml.justifyKhmerOoxml, "បានកែ Shift+Enter រួចរាល់"); break;
        case "fixSpaces": await runOoxmlTransform(false, VthoeurnOoxml.justifyKhmerOoxml, "បានសម្អាតដកឃ្លាលើសរួចរាល់"); break;
        case "paraReset": await runParagraphSpacing(0, 0, true); break;
        case "paraBefore+6": await runParagraphSpacing(6, 0, false); break;
        case "paraBefore-6": await runParagraphSpacing(-6, 0, false); break;
        case "paraAfter+6": await runParagraphSpacing(0, 6, false); break;
        case "paraAfter-6": await runParagraphSpacing(0, -6, false); break;

        case "line1.0": await runLineSpacing(1.0); break;
        case "line1.15": await runLineSpacing(1.15); break;
        case "line1.25": await runLineSpacing(1.25); break;
        case "line1.5": await runLineSpacing(1.5); break;
        case "line2.0": await runLineSpacing(2.0); break;

        case "cleanAISel": await runOoxmlTransform(false, VthoeurnOoxml.cleanAIOoxml, "បានលុប Format AI និងរក្សាពណ៌/Shapes រួចរាល់!"); break;
        case "cleanAIDoc": await runOoxmlTransform(true, VthoeurnOoxml.cleanAIOoxml, "បានសម្អាត Format AI ទូទាំងឯកសាររួចរាល់!"); break;
        case "smartPaste": await runSmartPaste(); break;
        case "mergePdfLines": await runMergePdfLines(); break;

        case "mathSel": await runMathConvert(false); break;
        case "mathDoc": await runMathConvert(true); break;

        case "tocAuto": await runAutoToc(); break;
        case "tocL1": await runSetHeadingLevel(1); break;
        case "tocL2": await runSetHeadingLevel(2); break;
        case "tocL3": await runSetHeadingLevel(3); break;
        case "tocL4": await runSetHeadingLevel(4); break;
        case "tocRemove": await runSetHeadingLevel(10); break;
        case "tocUpdate": await runUpdateToc(); break;
        case "applyHeadingStyles": await runApplyHeadingStyles(); break;
        case "fixListIndent": await runFixListIndent(); break;
        case "listRestart1": await runListRestart1(); break;

        case "pageSetup3Parts": await runSetupThreePartPageNumbers(); break;
        case "pageNumRoman": await runSetSectionPageNumbers("lowerRoman"); break;
        case "pageNumArabic": await runSetSectionPageNumbers("decimal"); break;
        case "pageNumRemove": await runSetSectionPageNumbers("none"); break;
        case "insertSectionNext": await runInsertSectionBreak(); break;
        case "unlinkSections": await runUnlinkAllSections(); break;
        case "makePageLandscape": await runMakePageLandscape(); break;

        case "imgInLine": await runImageFix("inline", false, "បានចាក់សោរូបភាព In Line"); break;
        case "imgTopBottom": await runImageFix("topBottom", false, "បានកំណត់ Top & Bottom + Lock"); break;
        case "imgSquare": await runImageFix("square", false, "បានកំណត់ Square + Lock"); break;
        case "imgFitPage": await runImageFix("fitPage", false, "បានសម្រួលទំហំសមទំព័រ"); break;
        case "imgFixAllDoc": await runImageFix("fixAll", true, "បានជួសជុលរូបភាពទាំងឯកសារ"); break;

        case "tableFixCurrent": await runTableFix("fix1", false, "បានកំណត់ Repeat Header & កុំឱ្យដាច់ជួរ"); break;
        case "tableFixAll": await runTableFix("fix1", true, "បានជួសជុលតារាងទាំងអស់"); break;
        case "tableHeader2Rows": await runTableFix("fix2", false, "បានដាក់ក្បាលតារាង ២ ជួរ"); break;
        case "tableFitWindow": await runTableFix("fitWindow", false, "បានតម្រឹមតារាងសមទំព័រ 100%"); break;

        case "toggleFontSync": document.getElementById("fontSyncBox").classList.toggle("hidden"); break;
        case "qCharts": openQuickChartsPicker(); break;
        case "compressImages": await runCompressImages(); break;
        case "optimizeDoc": await runOptimizeDoc(); break;
        case "macPortabilityGuide":
          setStatus("លើ Mac៖ Word → Preferences → Save (Embed fonts) ឬ File → Save As → PDF", "ok");
          break;
      }
    } catch (err) {
      setStatus("កំហុស៖ " + (err && err.message ? err.message : String(err)), "error");
    }
  }
})();



