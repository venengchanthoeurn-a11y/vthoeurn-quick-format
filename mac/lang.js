/* global window, localStorage */
(function (global) {
  "use strict";

  const STORAGE_KEY = "vthoeurn_mac_lang";
  let currentLang = "kh";
  try {
    const saved = localStorage.getItem(STORAGE_KEY);
    if (saved === "en" || saved === "both" || saved === "kh") currentLang = saved;
  } catch (e) { /* ignore */ }

  const DICT = {
    // Header & Quick Essentials
    subtitle: { kh: "MacBook & Word/PowerPoint Edition (v17)", en: "MacBook & Word/PowerPoint Edition (v17)" },
    btnMacReload: { kh: "↻ Update", en: "↻ Update" },
    statusReady: { kh: "រួចរាល់សម្រាប់ប្រើប្រាស់ (v17)", en: "Ready to use (v17)" },

    secEssentials: { kh: "⚡ មុខងារសំខាន់បំផុត (ចុចផ្ទាល់ 1-Click)", en: "⚡ Quick Essentials (1-Click)" },
    qJustify: { kh: "តម្រឹមសងខាងស្អាត", en: "Smart Justify" },
    qCleanAI: { kh: "លុប Format AI", en: "Clean AI Format" },
    qSmartPaste: { kh: "Paste ស្អាត (Web/PDF)", en: "Smart Paste" },
    qTocAuto: { kh: "មាតិកាស្វ័យប្រវត្តិ", en: "Auto TOC / Agenda" },
    qCharts: { kh: "Chart ស្អាតៗ (+Excel)", en: "Charts (+Excel Data)" },
    qFontSync: { kh: "Font ខ្មែរ + EN", en: "Khmer + EN Font" },
    qMathAI: { kh: "គណិត AI (Math)", en: "Math AI" },

    // Sections
    secChar: { kh: "១. គម្លាតតួអក្សរ (Char Spacing)", en: "1. Character Spacing" },
    secPara: { kh: "២. គម្លាតកថាខណ្ឌ & តម្រឹមសងខាង", en: "2. Paragraph & Smart Justify" },
    secLine: { kh: "៣. គម្លាតបន្ទាត់ (Line Spacing)", en: "3. Line Spacing" },
    secClean: { kh: "៤. សម្អាត Format AI & Paste ស្អាត", en: "4. Clean AI Format & Smart Paste" },
    secMath: { kh: "៥. គណិតវិទ្យា & វិទ្យាសាស្ត្រ (Math AI)", en: "5. Math & Science Equations" },
    secToc: { kh: "៦. មាតិកា & លេខរៀង (TOC & List)", en: "6. Auto TOC & Multilevel Lists" },
    secPage: { kh: "៧. ទំព័រ & Section Breaks", en: "7. Page Numbers & Sections" },
    secImgTbl: { kh: "៨. រូបភាព & តារាង (Images & Tables)", en: "8. Images & Tables" },
    subImg: { kh: "រូបភាព (ការពារកុំឱ្យលោត)", en: "Images (Prevent Jumping)" },
    subTbl: { kh: "តារាងវែងឆ្លងទំព័រ", en: "Multi-page Tables" },
    secKhmer: { kh: "៩. ខ្មែរ & ឯកសារធំ (Font & Speed)", en: "9. Khmer Font & Large Doc Speed" },
    secVisual: { kh: "១០. រចនា & ក្រាហ្វិក (Visual Pro — 212 ម៉ូដ)", en: "10. Visual Design & Charts (212)" },
    secKhmerTpl: { kh: "១១. គំរូ Slide ហូលខ្មែរ (75) & Coverbook សាលា (30)", en: "11. Khmer Hol Slides (75) & Coverbooks (30)" },

    // Buttons
    "char-0.1": { kh: "បង្រួម -0.1 pt", en: "Tighten -0.1 pt" },
    "char+0.1": { kh: "ពង្រីក +0.1 pt", en: "Expand +0.1 pt" },
    "char-0.2": { kh: "បង្រួម -0.2 pt", en: "Tighten -0.2 pt" },
    "char+0.2": { kh: "ពង្រីក +0.2 pt", en: "Expand +0.2 pt" },
    "char-0.5": { kh: "បង្រួម -0.5 pt", en: "Tighten -0.5 pt" },
    "char+0.5": { kh: "ពង្រីក +0.5 pt", en: "Expand +0.5 pt" },
    char0: { kh: "គម្លាតធម្មតា 0 pt", en: "Reset 0 pt" },
    charCustom: { kh: "បញ្ចូលលេខ pt", en: "Custom pt..." },
    applyCustomPt: { kh: "យល់ព្រម", en: "Apply" },

    justify: { kh: "តម្រឹមសងខាងស្អាត (Smart Justify)", en: "Smart Justify (Even Spacing)" },
    alignLeft: { kh: "តម្រឹមឆ្វេង", en: "Align Left" },
    fixLineBreaks: { kh: "កែ Shift+Enter", en: "Fix Shift+Enter" },
    fixSpaces: { kh: "លុបដកឃ្លាលើស", en: "Fix Extra Spaces" },
    paraReset: { kh: "លុបគម្លាត 0 pt", en: "Reset Space 0 pt" },
    "paraBefore+6": { kh: "ខាងលើ +6 pt", en: "Before +6 pt" },
    "paraBefore-6": { kh: "ខាងលើ -6 pt", en: "Before -6 pt" },
    "paraAfter+6": { kh: "ខាងក្រោម +6 pt", en: "After +6 pt" },
    "paraAfter-6": { kh: "ខាងក្រោម -6 pt", en: "After -6 pt" },

    cleanAISel: { kh: "លុប Format AI (Select)", en: "Clean AI (Selection)" },
    cleanAIDoc: { kh: "សម្អាតទាំងឯកសារ", en: "Clean All Document" },
    smartPaste: { kh: "Paste ស្អាត (Web/PDF)", en: "Smart Paste (Web/PDF)" },
    mergePdfLines: { kh: "តភ្ជាប់បន្ទាត់ដាច់ (PDF)", en: "Merge Broken Lines (PDF)" },
    applyPasteFallback: { kh: "បញ្ចូលស្អាត", en: "Insert Clean" },
    cancelPasteFallback: { kh: "បិទ", en: "Close" },

    mathSel: { kh: "បម្លែងរូបមន្តគណិត (Select)", en: "Convert Math (Selection)" },
    mathDoc: { kh: "បម្លែងរូបមន្តទាំងឯកសារ", en: "Convert Math (All Doc)" },

    tocAuto: { kh: "បង្កើតមាតិកាស្វ័យប្រវត្តិ", en: "Auto Generate TOC" },
    tocL1: { kh: "+ កម្រិត ១ (ជំពូក)", en: "+ Level 1 (Chapter)" },
    tocL2: { kh: "+ កម្រិត ២ (២-១ / ២.១)", en: "+ Level 2 (1.1)" },
    tocL3: { kh: "+ កម្រិត ៣ (២.១.១)", en: "+ Level 3 (1.1.1)" },
    tocL4: { kh: "+ កម្រិត ៤ (២.១.១.១)", en: "+ Level 4 (1.1.1.1)" },
    tocRemove: { kh: "ដកចេញពីមាតិកា", en: "Remove from TOC" },
    tocUpdate: { kh: "Update មាតិកា", en: "Update TOC" },
    applyHeadingStyles: { kh: "បម្លែងក្បាល់ៗទៅ Heading Styles", en: "Auto Heading Styles" },
    fixListIndent: { kh: "ជួសជុល Indent លេខរៀង", en: "Fix List Indent" },
    listRestart1: { kh: "ចាប់ផ្តើមលេខរៀងពី 1 វិញ (Restart)", en: "Restart List at 1" },

    pageSetup3Parts: { kh: "ទម្រង់ ៣ ផ្នែក (គម្រប | i, ii | 1, 2)", en: "3-Part Page Setup (Cover | i, ii | 1, 2)" },
    pageNumRoman: { kh: "ផ្នែកនេះ៖ លេខរ៉ូម៉ាំង (i, ii)", en: "This Section: Roman (i, ii)" },
    pageNumArabic: { kh: "ផ្នែកនេះ៖ លេខធម្មតា (1, 2)", en: "This Section: Arabic (1, 2)" },
    pageNumRemove: { kh: "លុបលេខទំព័រផ្នែកនេះ (គម្រប)", en: "Remove Page Number (Cover)" },
    insertSectionNext: { kh: "បំបែក Section (ផ្តាច់ Link)", en: "Insert Unlinked Section" },
    unlinkSections: { kh: "ផ្តាច់ Link គ្រប់ Section", en: "Unlink All Sections" },
    makePageLandscape: { kh: "ទំព័រផ្តេកតែ ១ ទំព័រ (Landscape)", en: "Single Landscape Page" },

    imgInLine: { kh: "ជាប់បន្ទាត់ (In Line)", en: "In Line (Lock)" },
    imgTopBottom: { kh: "អក្សរលើ-ក្រោម (Top/Bot)", en: "Top & Bottom" },
    imgSquare: { kh: "អក្សររុំជុំវិញ (Square)", en: "Square Wrap" },
    imgFitPage: { kh: "សមទំព័រ (Fit Page)", en: "Fit to Page" },
    imgFixAllDoc: { kh: "ជួសជុលរូបភាពទាំងឯកសារ (In Line + Fit)", en: "Fix All Images (In Line + Fit)" },
    tableFixCurrent: { kh: "ជួសជុលតារាងនេះ (Header)", en: "Fix Current Table (Header)" },
    tableFixAll: { kh: "ជួសជុលតារាងទាំងឯកសារ", en: "Fix All Tables" },
    tableHeader2Rows: { kh: "ក្បាលតារាង ២ ជួរ", en: "Repeat 2 Header Rows" },
    tableFitWindow: { kh: "តម្រឹមសមទំព័រ (100%)", en: "AutoFit Window (100%)" },

    toggleFontSync: { kh: "ផ្គូផ្គង Font ខ្មែរ + អង់គ្លេស & គម្លាតបន្ទាត់ថេរ", en: "Sync Khmer + EN Font & Fixed Line Spacing" },
    compressImages: { kh: "បង្រួមទំហំរូបភាព (Compress)", en: "Compress Images" },
    optimizeDoc: { kh: "បង្កើនល្បឿនឯកសារយឺត", en: "Optimize Large Doc Speed" },
    macPortabilityGuide: { kh: "របៀប Embed Font & Export PDF លើ MacBook", en: "Embed Fonts & Export PDF Guide" },
    lblFsKh: { kh: "Font ខ្មែរ:", en: "Khmer Font:" },
    lblFsEn: { kh: "Font EN:", en: "EN Font:" },
    lblFsLine: { kh: "បន្ទាត់ថេរ:", en: "Line Space:" },
    applyFontSyncSel: { kh: "អនុវត្តលើ Selection", en: "Apply to Selection" },
    applyFontSyncDoc: { kh: "ទូទាំងឯកសារ", en: "Entire Document" },

    // Chart Modal
    chartModalTitle: { kh: "តារាងទិន្នន័យ Excel (កែលេខ & ចំណងជើងក្រាហ្វិក)", en: "Chart Data Table (Excel Sheet Editor)" },
    chartTitleLbl: { kh: "ចំណងជើងក្រាហ្វិក៖", en: "Chart Title:" },
    chartAddRow: { kh: "+ បន្ថែមជួរដេក", en: "+ Add Row" },
    chartAddCol: { kh: "+ បន្ថែមជួរឈរ", en: "+ Add Series" },
    chartInsertBtn: { kh: "បញ្ចូលក្រាហ្វិក (Insert Chart)", en: "Insert Chart" },
    chartInsertSlideBtn: { kh: "បញ្ចូល Slide ក្រាហ្វិក Excel ដើម", en: "Insert Editable Native Chart Slide" },
    chartInsertCurSlideBtn: { kh: "បញ្ចូលលើ Slide បច្ចុប្បន្ន", en: "Insert on Current Slide" },
    chartDownloadXlsx: { kh: "ទាញយក Excel (.xlsx)", en: "Download .xlsx" },
    chartCancelBtn: { kh: "បិទ", en: "Close" }
  };

  function getLang() {
    return currentLang;
  }

  function setLang(lang) {
    if (lang !== "kh" && lang !== "en" && lang !== "both") lang = "kh";
    currentLang = lang;
    try { localStorage.setItem(STORAGE_KEY, lang); } catch (e) { /* ignore */ }
    applyDomTranslations();
    document.querySelectorAll(".lang-pill").forEach(btn => {
      btn.classList.toggle("active", btn.getAttribute("data-lang") === lang);
    });
  }

  function t(kh, en) {
    if (currentLang === "en") return en || kh;
    if (currentLang === "both") {
      if (!en || kh === en) return kh;
      return kh + " / " + en;
    }
    return kh;
  }

  function tKey(key) {
    const entry = DICT[key];
    if (!entry) return null;
    return t(entry.kh, entry.en);
  }

  function formatMixedLabel(mixed) {
    if (!mixed) return "";
    if (currentLang === "both") return mixed;
    if (currentLang === "en") {
      const m = mixed.match(/^([^\s]+\s+)?.*?\(([A-Za-z0-9\s+\-/&%.,:\u2013]+)\)\s*$/);
      if (m) {
        const prefix = (m[1] || "").replace(/[\u17E0-\u17E9]/g, ch => String(ch.charCodeAt(0) - 0x17E0));
        return (prefix + m[2]).trim();
      }
      const ascii = mixed.replace(/[\u1780-\u17FF]+/g, " ").replace(/\s{2,}/g, " ").trim();
      return ascii.length >= 2 ? ascii.replace(/[\u17E0-\u17E9]/g, ch => String(ch.charCodeAt(0) - 0x17E0)) : mixed;
    }
    const mKh = mixed.match(/^(.*[\u1780-\u17FF].*?)\s+\([A-Za-z0-9\s+\-/&%.,:\u2013]+\)\s*$/);
    return mKh ? mKh[1].trim() : mixed;
  }

  function applyDomTranslations() {
    document.querySelectorAll("[data-i18n]").forEach(el => {
      const key = el.getAttribute("data-i18n");
      const val = tKey(key);
      if (!val) return;
      const ico = el.querySelector(".btn-ico");
      if (ico) {
        // Preserve SVG icon at start, replace text node after it
        Array.from(el.childNodes).forEach(n => {
          if (n.nodeType === 3) el.removeChild(n);
        });
        el.appendChild(document.createTextNode(val));
      } else {
        el.textContent = val;
      }
    });

    const phSearch = document.getElementById("visualSearchInput");
    if (phSearch) phSearch.placeholder = t("🔍 ស្វែងរកគំរូក្រាហ្វិក (SWOT, Funnel, Pie)...", "🔍 Search templates (SWOT, Funnel, Pie)...");
    const phWa = document.getElementById("wordArtCustomText");
    if (phWa) phWa.placeholder = t("✏️ អក្សរ WordArt (ទុកទទេដើម្បីប្រើលំនាំដើម)...", "✏️ Custom WordArt text (optional)...");
    const phPaste = document.getElementById("pasteFallbackInput");
    if (phPaste) phPaste.placeholder = t("Paste (Cmd+V) អត្ថបទពី Web ឬ PDF នៅទីនេះ រួចចុច «បញ្ចូលស្អាត»...", "Paste (Cmd+V) Web/PDF text here, then click Insert Clean...");
  }

  global.VthoeurnMacI18n = {
    getLang,
    setLang,
    t,
    tKey,
    formatMixedLabel,
    applyDomTranslations
  };
})(window);


