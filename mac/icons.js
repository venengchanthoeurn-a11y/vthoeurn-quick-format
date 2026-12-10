(function (global) {
  "use strict";

  const C = {
    navy: "#183e76",
    blue: "#1e6cd4",
    sky: "#3898ec",
    gold: "#da9414",
    amber: "#f5a623",
    green: "#228b3a",
    teal: "#0e888a",
    purple: "#743eb8",
    crimson: "#c62c30",
    slate: "#485568",
    white: "#ffffff",
    lightBlue: "#e8f1fd",
    lightGreen: "#eafaf0",
    lightRed: "#fef2f2",
    lightGold: "#fff7e6",
    lightPurple: "#f3ecff"
  };

  function svgWrap(inner) {
    return `<svg class="btn-ico" viewBox="0 0 24 24" width="16" height="16" fill="none" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">${inner}</svg>`;
  }

  function pill(bg, txt, fg = "#fff", fontSize = 8) {
    return svgWrap(
      `<rect x="1.5" y="2.5" width="21" height="19" rx="5" fill="${bg}"/>` +
      `<text x="12" y="15" text-anchor="middle" font-family="-apple-system,Segoe UI,sans-serif" font-weight="700" font-size="${fontSize}" fill="${fg}">${txt}</text>`
    );
  }

  function pageBadge(border, badgeBg, badgeTxt) {
    return svgWrap(
      `<rect x="4" y="1.5" width="16" height="21" rx="2.5" fill="#fff" stroke="${border}" stroke-width="1.5"/>` +
      `<line x1="7" y1="6.5" x2="17" y2="6.5" stroke="${C.slate}" stroke-width="1.4" stroke-linecap="round"/>` +
      `<line x1="7" y1="10" x2="17" y2="10" stroke="${C.slate}" stroke-width="1.4" stroke-linecap="round"/>` +
      `<rect x="5.5" y="13" width="13" height="7.5" rx="2" fill="${badgeBg}"/>` +
      `<text x="12" y="19" text-anchor="middle" font-family="-apple-system,Segoe UI,sans-serif" font-weight="700" font-size="6.8" fill="#fff">${badgeTxt}</text>`
    );
  }

  const ICONS = {
    // Sections
    secChar: pill(C.blue, "‹A›", "#fff", 8.5),
    secPara: svgWrap(`<rect x="2" y="2" width="20" height="20" rx="5" fill="${C.lightBlue}" stroke="${C.blue}" stroke-width="1.4"/><line x1="6" y1="7" x2="18" y2="7" stroke="${C.navy}" stroke-width="1.8" stroke-linecap="round"/><line x1="6" y1="12" x2="18" y2="12" stroke="${C.navy}" stroke-width="1.8" stroke-linecap="round"/><line x1="6" y1="17" x2="14" y2="17" stroke="${C.blue}" stroke-width="1.8" stroke-linecap="round"/>`),
    secLine: svgWrap(`<rect x="2" y="2" width="20" height="20" rx="5" fill="${C.lightBlue}" stroke="${C.blue}" stroke-width="1.4"/><path d="M6 6v12M4.5 7.5L6 5.5l1.5 2M4.5 16.5L6 18.5l1.5-2" stroke="${C.blue}" stroke-width="1.5" stroke-linecap="round"/><line x1="10" y1="7.5" x2="18" y2="7.5" stroke="${C.navy}" stroke-width="1.7" stroke-linecap="round"/><line x1="10" y1="12" x2="18" y2="12" stroke="${C.navy}" stroke-width="1.7" stroke-linecap="round"/><line x1="10" y1="16.5" x2="18" y2="16.5" stroke="${C.navy}" stroke-width="1.7" stroke-linecap="round"/>`),
    secClean: pill(C.purple, "AI✦", "#fde047", 8),
    secMath: pill("#3730a3", "∑√", "#fde047", 8.5),
    secToc: pageBadge(C.navy, C.blue, "TOC"),
    secPage: pageBadge(C.teal, C.teal, "#1"),
    secImgTbl: svgWrap(`<rect x="2" y="2" width="20" height="20" rx="5" fill="${C.lightGreen}" stroke="${C.green}" stroke-width="1.4"/><rect x="4.5" y="4.5" width="9" height="8" rx="1.5" fill="${C.sky}"/><rect x="10.5" y="11" width="9" height="8.5" rx="1.5" fill="#fff" stroke="${C.navy}" stroke-width="1.2"/><rect x="10.5" y="11" width="9" height="3" fill="${C.navy}"/>`),
    secKhmer: pill(C.navy, "កA", "#fde047", 8.5),
    secVisual: svgWrap(`<rect x="2" y="2" width="20" height="20" rx="5" fill="#f1f5f9" stroke="${C.slate}" stroke-width="1.3"/><rect x="4" y="5" width="7" height="5.5" rx="1.2" fill="${C.navy}"/><rect x="13" y="5" width="7" height="5.5" rx="1.2" fill="${C.amber}"/><rect x="4" y="13.5" width="7" height="5.5" rx="1.2" fill="${C.teal}"/><rect x="13" y="13.5" width="7" height="5.5" rx="1.2" fill="${C.green}"/>`),

    // Char spacing
    "char-0.1": pill(C.crimson, "-.1"),
    "char+0.1": pill(C.green, "+.1"),
    "char-0.2": pill(C.crimson, "-.2"),
    "char+0.2": pill(C.green, "+.2"),
    "char-0.5": pill(C.crimson, "-.5"),
    "char+0.5": pill(C.green, "+.5"),
    char0: pill(C.slate, "0pt"),
    charCustom: pill(C.blue, "±pt"),

    // Paragraph & Justify
    justify: svgWrap(`<rect x="2" y="2" width="20" height="20" rx="5" fill="${C.navy}"/><line x1="5.5" y1="7" x2="18.5" y2="7" stroke="#fff" stroke-width="1.7" stroke-linecap="round"/><line x1="5.5" y1="11.5" x2="18.5" y2="11.5" stroke="#fff" stroke-width="1.7" stroke-linecap="round"/><line x1="5.5" y1="16" x2="18.5" y2="16" stroke="#fff" stroke-width="1.7" stroke-linecap="round"/><circle cx="18" cy="18" r="5" fill="${C.green}"/><path d="M15.8 18l1.5 1.5 3-3" stroke="#fff" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>`),
    alignLeft: svgWrap(`<rect x="2" y="2" width="20" height="20" rx="5" fill="${C.lightBlue}" stroke="${C.blue}" stroke-width="1.3"/><line x1="5.5" y1="7.5" x2="18.5" y2="7.5" stroke="${C.navy}" stroke-width="1.7" stroke-linecap="round"/><line x1="5.5" y1="12" x2="13.5" y2="12" stroke="${C.blue}" stroke-width="1.7" stroke-linecap="round"/><line x1="5.5" y1="16.5" x2="17" y2="16.5" stroke="${C.navy}" stroke-width="1.7" stroke-linecap="round"/>`),
    fixLineBreaks: pill(C.gold, "↵", "#fff", 11),
    fixSpaces: pill(C.teal, "••", "#fff", 10),
    paraReset: pill(C.slate, "0", "#fff", 9.5),
    "paraBefore+6": pill(C.green, "↑+6", "#fff", 7.2),
    "paraBefore-6": pill(C.crimson, "↑-6", "#fff", 7.2),
    "paraAfter+6": pill(C.green, "↓+6", "#fff", 7.2),
    "paraAfter-6": pill(C.crimson, "↓-6", "#fff", 7.2),

    // Line spacing
    "line1.0": pill(C.navy, "1.0", "#fff", 7.5),
    "line1.15": pill(C.blue, "1.15", "#fff", 6.8),
    "line1.25": pill(C.blue, "1.25", "#fff", 6.8),
    "line1.5": pill(C.teal, "1.5", "#fff", 7.5),
    "line2.0": pill(C.purple, "2.0", "#fff", 7.5),

    // Clean AI & Paste
    cleanAISel: pill(C.purple, "AI✦", "#fde047", 8),
    cleanAIDoc: pageBadge(C.purple, C.purple, "ALL"),
    smartPaste: svgWrap(`<rect x="4" y="4" width="14" height="17" rx="2.5" fill="${C.gold}"/><rect x="6.5" y="7" width="9" height="11.5" rx="1" fill="#fff"/><rect x="8" y="2" width="6" height="3.5" rx="1" fill="${C.navy}"/><circle cx="17.5" cy="17.5" r="5" fill="${C.green}"/><path d="M15.3 17.5l1.5 1.5 3-3" stroke="#fff" stroke-width="1.5" stroke-linecap="round"/>`),
    mergePdfLines: pageBadge(C.crimson, C.crimson, "PDF"),

    // Math
    mathSel: pill("#3730a3", "∑√", "#fde047", 8.5),
    mathDoc: pageBadge("#3730a3", "#3730a3", "∑"),

    // TOC & List
    tocAuto: pageBadge(C.navy, C.blue, "TOC"),
    tocL1: pill(C.navy, "H1", "#fff", 8.5),
    tocL2: pill(C.blue, "H2", "#fff", 8.5),
    tocL3: pill(C.teal, "H3", "#fff", 8.5),
    tocL4: pill(C.purple, "H4", "#fff", 8.5),
    tocRemove: pill(C.crimson, "×H", "#fff", 8),
    tocUpdate: svgWrap(`<rect x="3" y="2" width="15" height="19" rx="2" fill="#fff" stroke="${C.green}" stroke-width="1.4"/><line x1="6" y1="7" x2="14" y2="7" stroke="${C.slate}" stroke-width="1.4"/><line x1="6" y1="11" x2="13" y2="11" stroke="${C.slate}" stroke-width="1.4"/><circle cx="17" cy="17" r="5" fill="${C.green}"/><text x="17" y="19.5" text-anchor="middle" font-size="8" font-weight="700" fill="#fff">↻</text>`),
    applyHeadingStyles: pill(C.purple, "H✦", "#fde047", 8.5),
    listSetupHeading: pill(C.navy, "1.1", "#fff", 8),
    fixListIndent: pill(C.green, "↦", "#fff", 10),
    listRestart1: pill(C.gold, "↻1", "#fff", 8.2),

    // Page Numbers & Sections
    formatThesis: pill("#7c1d2e", "សារណា", "#fde047", 6.2),
    pageSetup3Parts: pageBadge(C.blue, C.navy, "i|1"),
    pageNumKhmer: pageBadge(C.teal, C.teal, "១២៣"),
    pageNumRoman: pageBadge(C.purple, C.purple, "i,ii"),
    pageNumArabic: pageBadge(C.blue, C.blue, "1,2"),
    pageNumRemove: pageBadge(C.crimson, C.crimson, "×#"),
    insertSectionNext: svgWrap(`<rect x="4" y="2" width="16" height="20" rx="2.5" fill="#fff" stroke="${C.teal}" stroke-width="1.5"/><line x1="7" y1="7" x2="17" y2="7" stroke="${C.navy}" stroke-width="1.4"/><line x1="3" y1="12" x2="21" y2="12" stroke="${C.crimson}" stroke-width="1.6" stroke-dasharray="2.5 2"/><line x1="7" y1="17" x2="17" y2="17" stroke="${C.teal}" stroke-width="1.4"/>`),
    unlinkSections: pill(C.gold, "⛓‍💥", "#fff", 9),
    makePageLandscape: svgWrap(`<rect x="2" y="5" width="20" height="14" rx="2.5" fill="${C.lightBlue}" stroke="${C.teal}" stroke-width="1.5"/><line x1="5.5" y1="9.5" x2="18.5" y2="9.5" stroke="${C.navy}" stroke-width="1.4"/><line x1="5.5" y1="13" x2="18.5" y2="13" stroke="${C.teal}" stroke-width="1.4"/><line x1="5.5" y1="16" x2="14" y2="16" stroke="${C.teal}" stroke-width="1.4"/>`),

    // Images & Tables
    imgInLine: svgWrap(`<rect x="2" y="2" width="20" height="20" rx="4" fill="${C.lightBlue}" stroke="${C.blue}" stroke-width="1.3"/><line x1="4.5" y1="5.5" x2="19.5" y2="5.5" stroke="${C.slate}" stroke-width="1.3"/><rect x="5.5" y="7.5" width="13" height="9" rx="1.5" fill="${C.sky}"/><path d="M6.5 16l4-5 3.5 3.5 2-2 2.5 3.5z" fill="${C.green}"/><line x1="4.5" y1="18.5" x2="19.5" y2="18.5" stroke="${C.slate}" stroke-width="1.3"/>`),
    imgTopBottom: svgWrap(`<rect x="4" y="2" width="16" height="20" rx="2" fill="#fff" stroke="${C.blue}" stroke-width="1.3"/><line x1="6.5" y1="5.5" x2="17.5" y2="5.5" stroke="${C.slate}" stroke-width="1.3"/><rect x="6.5" y="8" width="11" height="8" rx="1.2" fill="${C.sky}"/><line x1="6.5" y1="18.5" x2="17.5" y2="18.5" stroke="${C.slate}" stroke-width="1.3"/>`),
    imgSquare: svgWrap(`<rect x="4" y="2" width="16" height="20" rx="2" fill="#fff" stroke="${C.blue}" stroke-width="1.3"/><rect x="6" y="7.5" width="7" height="8.5" rx="1.2" fill="${C.sky}"/><line x1="6" y1="5.5" x2="18" y2="5.5" stroke="${C.slate}" stroke-width="1.3"/><line x1="14.5" y1="9" x2="18" y2="9" stroke="${C.slate}" stroke-width="1.3"/><line x1="14.5" y1="12" x2="18" y2="12" stroke="${C.slate}" stroke-width="1.3"/><line x1="14.5" y1="15" x2="18" y2="15" stroke="${C.slate}" stroke-width="1.3"/><line x1="6" y1="18.5" x2="18" y2="18.5" stroke="${C.slate}" stroke-width="1.3"/>`),
    imgFitPage: pill(C.green, "⤢", "#fff", 11),
    imgFixAllDoc: pill(C.blue, "🖼✓", "#fff", 8.5),
    tableFixCurrent: svgWrap(`<rect x="2.5" y="3" width="19" height="18" rx="2" fill="#fff" stroke="${C.navy}" stroke-width="1.4"/><rect x="2.5" y="3" width="19" height="5" rx="1" fill="${C.navy}"/><line x1="2.5" y1="12.5" x2="21.5" y2="12.5" stroke="${C.slate}" stroke-width="1.1"/><line x1="2.5" y1="16.5" x2="21.5" y2="16.5" stroke="${C.slate}" stroke-width="1.1"/><line x1="9.5" y1="8" x2="9.5" y2="21" stroke="${C.slate}" stroke-width="1.1"/><line x1="15.5" y1="8" x2="15.5" y2="21" stroke="${C.slate}" stroke-width="1.1"/>`),
    tableFixAll: pageBadge(C.navy, C.green, "TBL"),
    tableHeader2Rows: svgWrap(`<rect x="2.5" y="3" width="19" height="18" rx="2" fill="#fff" stroke="${C.navy}" stroke-width="1.4"/><rect x="2.5" y="3" width="19" height="9" rx="1" fill="${C.blue}"/><line x1="2.5" y1="7.5" x2="21.5" y2="7.5" stroke="#fff" stroke-width="1"/><line x1="2.5" y1="16.5" x2="21.5" y2="16.5" stroke="${C.slate}" stroke-width="1.1"/><line x1="12" y1="3" x2="12" y2="21" stroke="${C.slate}" stroke-width="1.1"/>`),
    tableFitWindow: pill(C.blue, "↔TBL", "#fff", 6.8),

    // Khmer Font Sync & Performance
    khmerEnFontSync: pill(C.navy, "កA", "#fde047", 8.5),
    compressImages: pill(C.sky, "KB↓", "#fff", 7.8),
    optimizeDoc: pill(C.green, "⚡", "#fde047", 11),
    macPortabilityGuide: pageBadge(C.crimson, C.crimson, "PDF"),

    // Visual Pro templates
    btnDiagFlow4: svgWrap(`<rect x="2" y="2" width="20" height="20" rx="4" fill="#f1f5f9"/><rect x="3.5" y="4.5" width="7.5" height="6" rx="1.2" fill="${C.navy}"/><rect x="13" y="4.5" width="7.5" height="6" rx="1.2" fill="${C.amber}"/><rect x="3.5" y="13.5" width="7.5" height="6" rx="1.2" fill="${C.teal}"/><rect x="13" y="13.5" width="7.5" height="6" rx="1.2" fill="${C.green}"/>`),
    btnDiagDecision: svgWrap(`<polygon points="12,3 20,11 12,19 4,11" fill="${C.blue}"/><rect x="2" y="16.5" width="6.5" height="5" rx="1" fill="${C.crimson}"/><rect x="15.5" y="16.5" width="6.5" height="5" rx="1" fill="${C.green}"/>`),
    btnDiagTimeline: svgWrap(`<line x1="2.5" y1="12" x2="21.5" y2="12" stroke="${C.gold}" stroke-width="2.2" stroke-linecap="round"/><circle cx="5.5" cy="12" r="3" fill="${C.navy}"/><circle cx="12" cy="12" r="3" fill="${C.blue}"/><circle cx="18.5" cy="12" r="3" fill="${C.green}"/>`),
    btnDiagCompare: svgWrap(`<rect x="2.5" y="3.5" width="8.5" height="17" rx="2" fill="${C.lightGreen}" stroke="${C.green}" stroke-width="1.3"/><rect x="13" y="3.5" width="8.5" height="17" rx="2" fill="${C.lightGold}" stroke="${C.gold}" stroke-width="1.3"/>`),
    btnSmartOrg: svgWrap(`<rect x="8" y="3" width="8" height="5.5" rx="1.2" fill="${C.navy}"/><path d="M12 8.5v3.5M5.5 12h13M5.5 12v3M18.5 12v3" stroke="${C.slate}" stroke-width="1.3"/><rect x="2" y="15" width="7" height="5.5" rx="1.2" fill="${C.blue}"/><rect x="15" y="15" width="7" height="5.5" rx="1.2" fill="${C.teal}"/>`),
    btnSmartCycle: svgWrap(`<path d="M16.5 6.5A6.5 6.5 0 0 1 18 14" stroke="${C.blue}" stroke-width="2.4" stroke-linecap="round"/><path d="M7.5 17.5A6.5 6.5 0 0 1 6 10" stroke="${C.green}" stroke-width="2.4" stroke-linecap="round"/>`),
    btnSmartPyramid: svgWrap(`<polygon points="12,3 16,9 8,9" fill="${C.navy}"/><polygon points="7.5,10.5 16.5,10.5 18.5,15 5.5,15" fill="${C.blue}"/><polygon points="5,16.5 19,16.5 21,21 3,21" fill="${C.teal}"/>`),

    btnChartColumn: svgWrap(`<rect x="2" y="2" width="20" height="20" rx="4" fill="#fff" stroke="${C.slate}" stroke-width="1.2"/><rect x="5" y="11" width="3.5" height="8" rx="0.8" fill="${C.navy}"/><rect x="10.2" y="6" width="3.5" height="13" rx="0.8" fill="${C.amber}"/><rect x="15.5" y="8.5" width="3.5" height="10.5" rx="0.8" fill="${C.green}"/>`),
    btnChartBar: svgWrap(`<rect x="2" y="2" width="20" height="20" rx="4" fill="#fff" stroke="${C.slate}" stroke-width="1.2"/><rect x="5" y="5" width="10" height="3.5" rx="0.8" fill="${C.navy}"/><rect x="5" y="10.2" width="14" height="3.5" rx="0.8" fill="${C.amber}"/><rect x="5" y="15.5" width="11.5" height="3.5" rx="0.8" fill="${C.green}"/>`),
    btnChartLine: svgWrap(`<rect x="2" y="2" width="20" height="20" rx="4" fill="#fff" stroke="${C.slate}" stroke-width="1.2"/><polyline points="4.5,17 9.5,11.5 14,13.5 19,6.5" stroke="${C.blue}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/><circle cx="19" cy="6.5" r="2" fill="${C.amber}"/>`),
    btnChartDonut: svgWrap(`<circle cx="12" cy="12" r="7.5" stroke="${C.navy}" stroke-width="4.2"/><path d="M12 4.5a7.5 7.5 0 0 1 7.3 9.2" stroke="${C.amber}" stroke-width="4.2"/><path d="M19.3 13.7a7.5 7.5 0 0 1-11.5 4.2" stroke="${C.green}" stroke-width="4.2"/>`),
    btnChartPie: svgWrap(`<circle cx="12" cy="12" r="9" fill="${C.navy}"/><path d="M12 12L12 3A9 9 0 0 1 20.5 15Z" fill="${C.amber}"/><path d="M12 12L20.5 15A9 9 0 0 1 7 19.5Z" fill="${C.green}"/>`),
    btnChartRadar: svgWrap(`<polygon points="12,3 20.5,9 17.5,19.5 6.5,19.5 3.5,9" stroke="${C.slate}" stroke-width="1.2" fill="#fff"/><polygon points="12,5.5 18,10 15.5,17.5 8.5,17 6.5,10" fill="rgba(30,108,212,0.45)"/>`),

    btnShapeBanner: svgWrap(`<rect x="2" y="5" width="20" height="14" rx="3" fill="${C.navy}"/><rect x="2" y="5" width="3.8" height="14" rx="1.2" fill="${C.amber}"/><line x1="8" y1="10" x2="19" y2="10" stroke="#fff" stroke-width="1.6" stroke-linecap="round"/><line x1="8" y1="14" x2="16" y2="14" stroke="#cbd5e1" stroke-width="1.4" stroke-linecap="round"/>`),
    btnShapeInfoCard: svgWrap(`<rect x="2" y="4.5" width="20" height="15" rx="3" fill="${C.lightBlue}"/><rect x="2" y="4.5" width="3.8" height="15" rx="1.2" fill="${C.blue}"/><line x1="8" y1="9.5" x2="19" y2="9.5" stroke="${C.navy}" stroke-width="1.6" stroke-linecap="round"/><line x1="8" y1="14" x2="17" y2="14" stroke="${C.blue}" stroke-width="1.4" stroke-linecap="round"/>`),
    btnShapeWarnCard: svgWrap(`<rect x="2" y="4.5" width="20" height="15" rx="3" fill="${C.lightGold}"/><rect x="2" y="4.5" width="3.8" height="15" rx="1.2" fill="${C.amber}"/><line x1="8" y1="9.5" x2="19" y2="9.5" stroke="${C.gold}" stroke-width="1.6" stroke-linecap="round"/><line x1="8" y1="14" x2="17" y2="14" stroke="${C.amber}" stroke-width="1.4" stroke-linecap="round"/>`),
    btnShapeSuccessCard: svgWrap(`<rect x="2" y="4.5" width="20" height="15" rx="3" fill="${C.lightGreen}"/><rect x="2" y="4.5" width="3.8" height="15" rx="1.2" fill="${C.green}"/><line x1="8" y1="9.5" x2="19" y2="9.5" stroke="${C.green}" stroke-width="1.6" stroke-linecap="round"/><line x1="8" y1="14" x2="17" y2="14" stroke="${C.teal}" stroke-width="1.4" stroke-linecap="round"/>`),
    btnShapeQuote: pill(C.slate, "“ ”", "#fff", 9.5),
    btnShapeBadge: svgWrap(`<rect x="2" y="6.5" width="20" height="11" rx="5.5" fill="#ea580c"/><line x1="6.5" y1="12" x2="17.5" y2="12" stroke="#fff" stroke-width="1.8" stroke-linecap="round"/>`),

    btnIconCheck: pill(C.green, "✓", "#fff", 11),
    btnIconStar: pill(C.amber, "★", "#fff", 10.5),
    btnIconInfo: pill(C.blue, "i", "#fff", 11),
    btnIconWarn: pill(C.crimson, "!", "#fff", 11),
    btnIconArrow: pill(C.teal, "➜", "#fff", 10),
    btnIconIdea: pill(C.purple, "✦", "#fff", 10.5),
    btnIconTarget: pill("#d12b2b", "◎", "#fff", 10.5),
    btnIconDiamond: pill(C.navy, "◆", "#fff", 10),

    btnWaRoyal: pill(C.navy, "W", "#fde047", 11),
    btnWaOcean: pill(C.blue, "W", "#fff", 11),
    btnWaEmerald: pill(C.green, "W", "#fff", 11),
    btnWaCrimson: pill(C.crimson, "W", "#fde047", 11),
    btnWaArch: svgWrap(`<rect x="2" y="2" width="20" height="20" rx="5" fill="#f1f5f9" stroke="${C.navy}" stroke-width="1.3"/><path d="M5 13a7.5 6 0 0 1 14 0" stroke="${C.amber}" stroke-width="2.2" stroke-linecap="round"/><text x="12" y="18" text-anchor="middle" font-size="8.5" font-weight="700" fill="${C.navy}">A</text>`)
  };

  function decorateAll() {
    document.querySelectorAll("[data-icon]").forEach(el => {
      if (el.querySelector(".btn-ico")) return;
      const key = el.getAttribute("data-icon");
      const svg = ICONS[key] || pill(C.navy, "V", "#fff", 10);
      el.insertAdjacentHTML("afterbegin", svg);
    });
  }

  global.VthoeurnIcons = { decorateAll, ICONS };
})(window);
