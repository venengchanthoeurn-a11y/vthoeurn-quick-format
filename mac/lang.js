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
    // Header & Tabs
    brandName: { kh: "អ.ច.ធឿន", en: "E.C.THOEURN" },
    subtitle: { kh: "E.C.THOEURN-Q-FORMAT • MacBook V1.2.1", en: "E.C.THOEURN-Q-FORMAT • MacBook V1.2.1" },
    btnMacReload: { kh: "↻", en: "↻" },
    statusReady: { kh: "រួចរាល់សម្រាប់ប្រើប្រាស់ V1.2.1", en: "Ready to use V1.2.1" },

    tabHome: { kh: "សំខាន់", en: "Home" },
    tabTools: { kh: "ទម្រង់", en: "Tools" },
    tabVisual: { kh: "ក្រាហ្វិក", en: "Visual" },
    tabCoverbook: { kh: "Coverbook", en: "Coverbook" },
    tabSlides: { kh: "គំរូ Slide", en: "Slides" },

    // Quick Essentials
    secEssentials: { kh: "⚡ មុខងារសំខាន់ 1-Click", en: "⚡ Quick Essentials (1-Click)" },
    qJustify: { kh: "តម្រឹមសងខាងស្អាត", en: "Smart Justify" },
    qCleanAI: { kh: "លុប Format AI", en: "Clean AI Format" },
    qSmartPaste: { kh: "Paste ស្អាត (Web/PDF)", en: "Smart Paste" },
    qTocAuto: { kh: "មាតិកាស្វ័យប្រវត្តិ", en: "Auto TOC / Agenda" },
    qFormatThesis: { kh: "Format Thesis (រៀបចំសារណាស្វ័យប្រវត្តិ)", en: "Format Thesis (Auto Academic)" },
    qAutoSlideGen: { kh: "បង្កើតស្លាយស្វ័យប្រវត្តិ (Auto Slide Design)", en: "Auto Slide Design (Text → Slides)" },
    qCoverbook: { kh: "គម្រប Coverbook សាលា (77 ម៉ូដ)", en: "School Coverbooks (77 Templates)" },
    qMailMerge: { kh: "Mail Merge & 100 ម៉ូដ (បណ្ណសរសើរ • សញ្ញាបត្រ • កាត • លិខិតអញ្ជើញ)", en: "Mail Merge & 100 Templates (Cert • Diploma • Card • Invite)" },
    qDedupSpaces: { kh: "លុបដកឃ្លាស្ទួន (គ្រប់តារាង/Shape)", en: "Remove Double Spaces (All)" },
    qSlideThemes: { kh: "គំរូ Slide ហូល & ក្បាច់ខ្មែរ (100 ម៉ូដ)", en: "Khmer Hol & Kbach Slides (100)" },
    qCharts: { kh: "Chart (+Excel)", en: "Charts (+Excel)" },
    qFootnotes: { kh: "Footnotes, Endnotes & Copy All ⌘+A", en: "Footnotes, Endnotes & Copy All ⌘+A" },
    qFontSync: { kh: "ផ្គូផ្គង Font ខ្មែរ + EN", en: "Sync Khmer + EN Font" },
    qMathAI: { kh: "គណិត AI", en: "Math AI" },

    // Sections
    secChar: { kh: "គម្លាតតួអក្សរ (Char Spacing)", en: "Character Spacing" },
    secPara: { kh: "កថាខណ្ឌ & តម្រឹមសងខាង", en: "Paragraph & Smart Justify" },
    secLine: { kh: "គម្លាតបន្ទាត់ (Line Spacing)", en: "Line Spacing" },
    secClean: { kh: "សម្អាត AI & Paste ស្អាត", en: "Clean AI & Smart Paste" },
    secMath: { kh: "គណិតវិទ្យា & វិទ្យាសាស្ត្រ (Math AI)", en: "Math & Science Equations" },
    secToc: { kh: "មាតិកា & លេខរៀង (TOC / List)", en: "TOC / Agenda & Lists" },
    secFootnotes: { kh: "Footnotes, Endnotes & APA / IEEE", en: "Footnotes, Endnotes & APA / IEEE" },
    fnAutoConvert: { kh: "បម្លែង AI/Web → Footnotes", en: "Convert AI/Web → Footnotes" },
    fnFixStandard: { kh: "ជួសជុល & តម្រឹម Footnotes ស្ដង់ដារ", en: "Fix & Standardize Footnotes" },
    fnRenumber: { kh: "រៀបលេខរៀង 1, 2, 3...", en: "Renumber 1, 2, 3..." },
    fnEndnotesToFootnotes: { kh: "Endnotes → Footnotes", en: "Endnotes → Footnotes" },
    fnCopyAll: { kh: "Copy ទាំងអស់ + Footnotes ⌘+A", en: "Copy All + Footnotes ⌘+A" },
    fnPasteKeep: { kh: "Paste រក្សា & បម្លែង Footnotes", en: "Paste & Keep/Convert Footnotes" },
    fnStyleApa: { kh: "ស្តង់ដារ APA 7th", en: "APA 7th Standard" },
    fnStyleIeee: { kh: "ស្តង់ដារ IEEE [1]", en: "IEEE [1] Standard" },
    fnDeleteOpen: { kh: "លុប Footnotes Select / ទាំងអស់ / តាមទំព័រ...", en: "Delete Footnotes Select / All / Page..." },
    fnDelSel: { kh: "លុបត្រង់ដែលបាន Select", en: "Delete in Selection" },
    fnDelAll: { kh: "លុប Footnotes ទាំងអស់", en: "Delete ALL Footnotes" },
    fnDelPage: { kh: "លុបតាមលេខទំព័រ (ឧ. 2 ឬ 2-4 ឬ 1, 3)", en: "Delete by Page (e.g. 2 or 2-4 or 1, 3)" },
    fnDelNum: { kh: "លុបតាមលេខ Footnote (ឧ. 1, 3-5)", en: "Delete by Footnote # (e.g. 1, 3-5)" },
    secPage: { kh: "ទំព័រ & Section Breaks", en: "Page / Slide Numbers & Sections" },
    secImgTbl: { kh: "រូបភាព & តារាង (Images & Tables)", en: "Images & Tables" },
    subImg: { kh: "រូបភាព", en: "Images" },
    subTbl: { kh: "តារាង", en: "Tables" },
    secKhmer: { kh: "Font ខ្មែរ + EN & ល្បឿនឯកសារ", en: "Khmer + EN Font & Performance" },
    secVisual: { kh: "រចនា & ក្រាហ្វិក (Visual Pro — 212)", en: "Visual Design Pro (212)" },
    secCoverbooksOnly: { kh: "គម្រប Coverbook សាលា (77 ម៉ូដ)", en: "School Coverbooks (77 Templates)" },
    secSlideThemesOnly: { kh: "គំរូ Slide ហូល & ក្បាច់ខ្មែរ (100 ម៉ូដ)", en: "Khmer Hol & Kbach Slides (100)" },

    // Buttons
    "char-0.1": { kh: "បង្រួម -0.1 pt", en: "Tighten -0.1 pt" },
    "char+0.1": { kh: "ពង្រីក +0.1 pt", en: "Expand +0.1 pt" },
    "char-0.2": { kh: "បង្រួម -0.2 pt", en: "Tighten -0.2 pt" },
    "char+0.2": { kh: "ពង្រីក +0.2 pt", en: "Expand +0.2 pt" },
    "char-0.5": { kh: "បង្រួម -0.5 pt", en: "Tighten -0.5 pt" },
    "char+0.5": { kh: "ពង្រីក +0.5 pt", en: "Expand +0.5 pt" },
    char0: { kh: "ធម្មតា 0 pt", en: "Reset 0 pt" },
    charCustom: { kh: "បញ្ចូលលេខ pt", en: "Custom pt..." },
    applyCustomPt: { kh: "យល់ព្រម", en: "Apply" },

    justify: { kh: "តម្រឹមសងខាងស្អាត (Smart Justify)", en: "Smart Justify (Even Spacing)" },
    alignLeft: { kh: "តម្រឹមឆ្វេង", en: "Align Left" },
    fixLineBreaks: { kh: "កែ Shift+Enter", en: "Fix Shift+Enter" },
    fixSpaces: { kh: "លុបដកឃ្លាស្ទួន", en: "Remove Double Spaces" },
    paraReset: { kh: "គម្លាត 0 pt", en: "Reset Space 0 pt" },
    "paraBefore+6": { kh: "ខាងលើ +6 pt", en: "Before +6 pt" },
    "paraBefore-6": { kh: "ខាងលើ -6 pt", en: "Before -6 pt" },
    "paraAfter+6": { kh: "ខាងក្រោម +6 pt", en: "After +6 pt" },
    "paraAfter-6": { kh: "ខាងក្រោម -6 pt", en: "After -6 pt" },

    cleanAISel: { kh: "លុប Format AI (Select)", en: "Clean AI (Selection)" },
    cleanAIDoc: { kh: "សម្អាតទាំងឯកសារ", en: "Clean All" },
    smartPaste: { kh: "Paste ស្អាត (Web/PDF)", en: "Smart Paste (Web/PDF)" },
    mergePdfLines: { kh: "តភ្ជាប់បន្ទាត់ដាច់ (PDF)", en: "Merge PDF Lines" },
    applyPasteFallback: { kh: "បញ្ចូលស្អាត", en: "Insert Clean" },
    cancelPasteFallback: { kh: "បិទ", en: "Close" },

    mathSel: { kh: "បម្លែងរូបមន្ត (Select)", en: "Convert Math (Selection)" },
    mathDoc: { kh: "បម្លែងទាំងឯកសារ", en: "Convert Math (All)" },

    tocAuto: { kh: "បង្កើតមាតិកាស្វ័យប្រវត្តិ", en: "Auto Generate TOC / Agenda" },
    tocL1: { kh: "+ កម្រិត ១ (ជំពូក)", en: "+ Level 1 (Title)" },
    tocL2: { kh: "+ កម្រិត ២ (២.១)", en: "+ Level 2 (1.1)" },
    tocL3: { kh: "+ កម្រិត ៣ (២.១.១)", en: "+ Level 3 (1.1.1)" },
    tocL4: { kh: "+ កម្រិត ៤ (២.១.១.១)", en: "+ Level 4 (1.1.1.1)" },
    tocRemove: { kh: "ដកចេញពីមាតិកា", en: "Remove / Body Text" },
    tocUpdate: { kh: "Update មាតិកា", en: "Update TOC / Agenda" },
    applyHeadingStyles: { kh: "បម្លែង Heading Styles", en: "Auto Heading Styles" },
    fixListIndent: { kh: "ជួសជុល Indent លេខរៀង", en: "Fix List Indent" },
    listRestart1: { kh: "ចាប់ផ្តើមលេខពី 1 វិញ", en: "Restart List at 1" },

    pageSetup3Parts: { kh: "ទម្រង់ ៣ ផ្នែក (គម្រប | i, ii | 1, 2)", en: "3-Part Setup (Cover | i, ii | 1, 2)" },
    pageNumKhmer: { kh: "លេខខ្មែរ (១, ២, ៣)", en: "Khmer (១, ២, ៣)" },
    pageNumRoman: { kh: "លេខរ៉ូម៉ាំង (i, ii, iii)", en: "Roman (i, ii, iii)" },
    pageNumArabic: { kh: "លេខធម្មតា (1, 2, 3)", en: "Arabic (1, 2, 3)" },
    pageNumRemove: { kh: "លុបលេខទំព័រ (គម្រប)", en: "Remove Number (Cover)" },
    insertSectionNext: { kh: "បំបែក Section ថ្មី", en: "Insert Section" },
    unlinkSections: { kh: "ផ្តាច់ Link គ្រប់ Section", en: "Unlink All Sections" },
    makePageLandscape: { kh: "ទំព័រផ្តេក ១ ទំព័រ", en: "Single Landscape Page" },

    imgInLine: { kh: "ជាប់បន្ទាត់ (In Line)", en: "In Line (Lock)" },
    imgTopBottom: { kh: "អក្សរលើ-ក្រោម", en: "Top & Bottom" },
    imgSquare: { kh: "រុំជុំវិញ / ឆ្វេង", en: "Square / Left Fit" },
    imgFitPage: { kh: "សមទំព័រ (Fit)", en: "Fit to Page / Slide" },
    imgFixAllDoc: { kh: "ជួសជុលរូបភាពទាំងអស់", en: "Fix All Images" },
    tableFixCurrent: { kh: "ជួសជុលតារាងនេះ", en: "Fix Current Table" },
    tableFixAll: { kh: "ជួសជុលតារាងទាំងអស់", en: "Fix All Tables" },
    tableHeader2Rows: { kh: "ក្បាលតារាង ២ ជួរ", en: "2 Header Rows" },
    tableFitWindow: { kh: "តម្រឹមសមទំព័រ 100%", en: "AutoFit 100%" },

    compressImages: { kh: "បង្រួមរូបភាព", en: "Compress Images" },
    optimizeDoc: { kh: "បង្កើនល្បឿនឯកសារ", en: "Optimize Speed" },
    macPortabilityGuide: { kh: "របៀប Embed Font & Export PDF", en: "Embed Fonts & Export PDF Guide" },
    lblFsKh: { kh: "Font ខ្មែរ & ទំហំ (pt)", en: "Khmer Font & Size (pt)" },
    lblFsEn: { kh: "Font អង់គ្លេស & ទំហំ (pt)", en: "English Font & Size (pt)" },
    lblFsLine: { kh: "គម្លាតបន្ទាត់ថេរ", en: "Fixed Line Spacing" },
    applyFontSyncSel: { kh: "អនុវត្តលើ Selection", en: "Apply Selection" },
    applyFontSyncDoc: { kh: "ទូទាំងឯកសារ", en: "Apply All" },

    // Chart Modal
    chartModalTitle: { kh: "តារាងទិន្នន័យ Excel (កែលេខ & ចំណងជើងក្រាហ្វិក)", en: "Chart Data Table (Excel Sheet Editor)" },
    chartTitleLbl: { kh: "ចំណងជើងក្រាហ្វិក៖", en: "Chart Title:" },
    chartAddRow: { kh: "+ បន្ថែមជួរដេក", en: "+ Add Row" },
    chartAddCol: { kh: "+ បន្ថែមជួរឈរ", en: "+ Add Series" },
    chartInsertBtn: { kh: "បញ្ចូលក្រាហ្វិក (Insert Chart)", en: "Insert Chart" },
    chartInsertSlideBtn: { kh: "បញ្ចូល Slide ក្រាហ្វិក Excel ដើម", en: "Insert Native Chart Slide" },
    chartInsertCurSlideBtn: { kh: "បញ្ចូលលើ Slide បច្ចុប្បន្ន", en: "Insert on Current Slide" },
    chartDownloadXlsx: { kh: "ទាញយក .xlsx", en: "Download .xlsx" },
    chartCancelBtn: { kh: "បិទ", en: "Close" },

    // Format Thesis Modal
    thesisModalTitle: { kh: "🎓 Format Thesis — រៀបចំសារណាស្វ័យប្រវត្តិ", en: "🎓 Format Thesis — Auto Formatter" },
    thesisTopLeftLbl: { kh: "Header លើឆ្វេង (Top Left):", en: "Header Top Left:" },
    thesisTopRightLbl: { kh: "Header លើស្តាំ (Top Right):", en: "Header Top Right:" },
    thesisBotLeftLbl: { kh: "Footer ក្រោមឆ្វេង:", en: "Footer Bottom Left:" },
    thesisBotRightLbl: { kh: "Footer ក្រោមស្តាំ:", en: "Footer Bottom Right:" },
    thesisPageNumLbl: { kh: "លេខទំព័រខ្លឹមសារ (Khmer OS Siemreap 9pt):", en: "Body Page Number Style (9pt):" },
    thesisApplyBtn: { kh: "⚡ Format Thesis ស្វ័យប្រវត្តិ (Apply All)", en: "⚡ Format Thesis (Apply All)" },
    thesisCancelBtn: { kh: "បិទ", en: "Close" }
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
        Array.from(el.childNodes).forEach(n => {
          if (n.nodeType === 3) el.removeChild(n);
        });
        el.appendChild(document.createTextNode(val));
      } else {
        el.textContent = val;
      }
    });

    const phSearch = document.getElementById("visualSearchInput");
    if (phSearch) phSearch.placeholder = t("🔍 ស្វែងរកក្រាហ្វិក (SWOT, Funnel, Pie)...", "🔍 Search visuals (SWOT, Funnel, Pie)...");
    const phWa = document.getElementById("wordArtCustomText");
    if (phWa) phWa.placeholder = t("✏️ អក្សរ WordArt (ទុកទទេប្រើលំនាំដើម)...", "✏️ Custom WordArt text (optional)...");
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









