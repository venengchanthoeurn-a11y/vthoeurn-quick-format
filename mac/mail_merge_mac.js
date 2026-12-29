/* global window, document, localStorage, DOMParser, XMLSerializer, VthoeurnKbachTextures, VthoeurnKhmerTools */
(function (global) {
  "use strict";

  const KH_DIGITS = ["០", "១", "២", "៣", "៤", "៥", "៦", "៧", "៨", "៩"];
  const KH_MONTHS = [
    "មករា", "កុម្ភៈ", "មីនា", "មេសា", "ឧសភា", "មិថុនា",
    "កក្កដា", "សីហា", "កញ្ញា", "តុលា", "វិច្ឆិកា", "ធ្នូ"
  ];
  const FONT_MUOL = '"Khmer OS Muol Light", "Khmer OS Muol", "KhmerOSmuollight", "Moul", serif';
  const FONT_BODY = '"Khmer OS Siemreap", "KhmerOSsiemreap", "Khmer OS Battambang", "Kantumruy Pro", sans-serif';

  // Authentic Cambodia Standard Card & Paper Print Sizes (Exact cm -> EMU = 360,000 EMU/cm)
  const CAMBODIA_SIZES = [
    { id: "a4_land", label: "A4 ផ្តេក — បណ្ណសរសើរ/សញ្ញាបត្រ (29.7 × 21 cm — 1/A4)", widthCm: 28.0, heightCm: 19.8, cols: 1, rows: 1, pageLand: true, pxW: 1400, pxH: 990 },
    { id: "a5_land", label: "A5 ផ្តេក — បណ្ណសរសើរខ្នាតតូច (21 × 14.8 cm — 2/A4)", widthCm: 19.5, heightCm: 13.7, cols: 1, rows: 2, pageLand: false, pxW: 1200, pxH: 846 },
    { id: "kh_card_9x13", label: "កាតកម្មវិធីស្តង់ដារកម្ពុជា (9 × 13 cm — 4 កាត/A4)", widthCm: 9.0, heightCm: 13.0, cols: 2, rows: 2, pageLand: false, pxW: 900, pxH: 1300 },
    { id: "a6_card", label: "កាតពាក់ក A6 កម្ពុជា (10.5 × 14.8 cm — 4 កាត/A4)", widthCm: 9.8, heightCm: 13.8, cols: 2, rows: 2, pageLand: false, pxW: 920, pxH: 1296 },
    { id: "pvc_id_port", label: "កាត PVC ID បញ្ឈរ CR80 (5.4 × 8.56 cm — 9 កាត/A4)", widthCm: 5.4, heightCm: 8.56, cols: 3, rows: 3, pageLand: false, pxW: 760, pxH: 1204 },
    { id: "pvc_id_land", label: "កាត PVC ID ផ្តេក CR80 (8.56 × 5.4 cm — 8 កាត/A4)", widthCm: 8.56, heightCm: 5.4, cols: 2, rows: 4, pageLand: false, pxW: 1204, pxH: 760 },
    { id: "a5_port", label: "លិខិតអញ្ជើញ / ធៀប A5 (14.8 × 21 cm — 2/A4)", widthCm: 13.8, heightCm: 19.6, cols: 2, rows: 1, pageLand: true, pxW: 880, pxH: 1248 },
    { id: "a4_port", label: "A4 បញ្ឈរ — លិខិតផ្លូវការ (21 × 29.7 cm — 1/A4)", widthCm: 19.6, heightCm: 27.8, cols: 1, rows: 1, pageLand: false, pxW: 990, pxH: 1400 }
  ];

  function getSizeSpec(sizeId, tpl) {
    const legacyMap = { "1up": (tpl && tpl.orientation === "landscape") ? "a4_land" : "a4_port", "4up": "kh_card_9x13", "8up": "pvc_id_land" };
    const id = legacyMap[sizeId] || sizeId;
    const hit = CAMBODIA_SIZES.find((s) => s.id === id);
    if (hit) return hit;
    return CAMBODIA_SIZES.find((s) => s.id === defaultSizeForCategory(tpl && tpl.category, tpl && tpl.orientation)) || CAMBODIA_SIZES[0];
  }

  function defaultSizeForCategory(cat, orient) {
    if (cat === "card") return orient === "landscape" ? "pvc_id_land" : "kh_card_9x13";
    if (cat === "invite") return "a5_port";
    return "a4_land";
  }

  // Always use a DOM-attached hidden canvas so macOS WKWebView resolves local Khmer OS Muol Light / Siemreap fonts 100% identically to Live Preview!
  function getDomWorkCanvas(w, h) {
    let c = typeof document !== "undefined" ? document.getElementById("__vthoeurnWorkCanvas") : null;
    if (!c && typeof document !== "undefined" && document.body) {
      c = document.createElement("canvas");
      c.id = "__vthoeurnWorkCanvas";
      c.style.cssText = 'position:fixed;left:-9999px;top:-9999px;opacity:0;pointer-events:none;font-family:"Khmer OS Muol Light","Khmer OS Siemreap",serif;';
      document.body.appendChild(c);
    }
    if (!c) c = document.createElement("canvas");
    c.width = w;
    c.height = h;
    return c;
  }

  function buildTodayKhmerDateLines(dateObj, location, isCardStyle) {
    const dt = (dateObj instanceof Date && !isNaN(dateObj.getTime())) ? dateObj : new Date();
    const loc = (location && String(location).trim()) ? String(location).trim() : "ភ្នំពេញ";
    const sDay2 = toKhmerDigits(pad2(dt.getDate()));
    const sMon = KH_MONTHS[dt.getMonth()];
    const sYr = toKhmerDigits(dt.getFullYear());
    if (global.VthoeurnKhmerTools && typeof global.VthoeurnKhmerTools.convertSolarToKhmer === "function") {
      try {
        const info = global.VthoeurnKhmerTools.convertSolarToKhmer(dt, loc, "twoLines");
        if (info && info.shortLunar) {
          return {
            dateLine1: info.shortLunar,
            dateLine2: isCardStyle
              ? ("ត្រូវនឹងថ្ងៃទី" + sDay2 + " ខែ" + sMon + " ឆ្នាំ" + sYr)
              : (loc + " ថ្ងៃទី" + sDay2 + " ខែ" + sMon + " ឆ្នាំ" + sYr)
          };
        }
      } catch (e) {}
    }
    return {
      dateLine1: "ថ្ងៃទី" + sDay2 + " ខែ" + sMon + " ឆ្នាំ" + sYr,
      dateLine2: isCardStyle
        ? ("ត្រូវនឹងថ្ងៃទី" + sDay2 + " ខែ" + sMon + " ឆ្នាំ" + sYr)
        : (loc + " ថ្ងៃទី" + sDay2 + " ខែ" + sMon + " ឆ្នាំ" + sYr)
    };
  }

  function toKhmerDigits(str) {
    return String(str == null ? "" : str).replace(/[0-9]/g, (d) => KH_DIGITS[d.charCodeAt(0) - 48]);
  }

  function toArabicDigits(str) {
    return String(str == null ? "" : str).replace(/[\u17E0-\u17E9]/g, (c) => String(c.charCodeAt(0) - 0x17E0));
  }

  function pad2(n) {
    return n < 10 ? "0" + n : String(n);
  }

  // ==================== 100 KHMER TEMPLATES CATALOG ====================
  // 1-30: Certificates (បណ្ណសរសើរ) — starting with all 6 reference styles + 24 original Khmer & executive variations
  // 31-55: Diplomas & Completion Certificates (សញ្ញាបត្រ & វិញ្ញាបនបត្រ)
  // 56-80: Event / Committee / Student / Staff ID Cards (កាតសម្គាល់ & កាតកម្មវិធី) — starting with Saffron-Orange Khmer Arch Card
  // 81-100: Official Invitations & Ceremony Cards (លិខិតអញ្ជើញ & ធៀបបុណ្យ)
  function build100Templates() {
    const list = [];
    const add = (id, cat, nameKh, nameEn, orient, frame, primary, secondary, accent, titleClr, bg, medal, tex, wm) => {
      list.push({
        id,
        num: list.length + 1,
        category: cat,
        nameKh,
        nameEn,
        orientation: orient,
        frameStyle: frame, // 0:kbachOrnate, 1:classicDouble, 2:khmerArchCard, 3:modernRibbon, 4:lotusFiligree, 5:angkorCrest, 6:execDarkGold, 7:royalScroll
        primary,
        secondary,
        accent,
        titleColor: titleClr,
        bg,
        medal, // "goldA", "silver2", "gold1", "seal", "lotus", "none"
        tex,
        watermark: wm // "emblem", "sealRed", "lotus", "crest", "none"
      });
    };

    // --- CATEGORY 1: 30 បណ្ណសរសើរ (CERTIFICATES) ---
    const certDefs = [
      ["ស៊ុមក្បាច់ខៀវរាជ្យ (គំរូទី១)", "Royal Blue Kbach (Style 1)", 0, "#1E4C8A", "#2E6DB4", "#C89B2E", "#A31C24", "#FDFEFE", "goldA", 1, "emblem"],
      ["ស៊ុមក្បាច់មាសប្រណីត (គំរូទី២)", "Imperial Gold Kbach (Style 2)", 0, "#C78B36", "#E0A84E", "#8B5A1B", "#9A6118", "#FFFDF8", "silver2", 2, "emblem"],
      ["ស៊ុមក្បាច់បៃតងមរកត (គំរូទី៣)", "Emerald Green Kbach (Style 3)", 0, "#1F7A4C", "#319964", "#D4A024", "#991B1B", "#FBFEFC", "goldA", 3, "emblem"],
      ["ស៊ុមទ្វេជាន់ស្តង់ដារ ខៀវ-មាស (គំរូទី៤)", "Classic Navy-Gold Frame (Style 4)", 1, "#1B2E59", "#C99A2E", "#D4AF37", "#9E6D18", "#FFFFFF", "goldA", 0, "emblem"],
      ["ស៊ុមក្បាច់ខៀវបុរាណ-ក្រហម (គំរូទី៥)", "Heritage Blue Kbach (Style 5)", 0, "#245494", "#4979B8", "#C89B2E", "#991B1B", "#FCFDFF", "goldA", 4, "emblem"],
      ["ស៊ុមក្បាច់ក្រហមឈាមជ្រូក (គំរូទី៦)", "Royal Crimson Kbach (Style 6)", 0, "#9E2A3B", "#C24658", "#C99A2E", "#1A3365", "#FFFCFD", "gold1", 5, "emblem"],
      ["ស៊ុមក្បាច់ស្វាយរាជវង្ស", "Royal Purple Kbach", 0, "#5B2182", "#7E3BB0", "#D4AF37", "#5B2182", "#FDFBFF", "goldA", 6, "emblem"],
      ["ស៊ុមក្បាច់បៃតងសមុទ្រ-មាស", "Teal Angkor Gold", 5, "#0F5E63", "#1A8289", "#D4A438", "#0F5E63", "#F9FEFE", "goldA", 7, "crest"],
      ["ស៊ុមពុទ្ធសាសនា លឿងទុំ-មាស", "Buddhist Saffron Honor", 7, "#B8530E", "#E07A22", "#D4AF37", "#8B2500", "#FFFBF3", "lotus", 8, "lotus"],
      ["ស៊ុមសាកលវិទ្យាល័យ ខៀវចាស់", "University Navy Honors", 1, "#102A54", "#1D4482", "#C9972C", "#102A54", "#FCFDFE", "seal", 0, "crest"],
      ["ស៊ុមក្រសួងអប់រំ ផ្លូវការ", "Ministry Official Award", 0, "#1D3E78", "#2B5AA8", "#C99A2E", "#A11B22", "#FFFFFF", "goldA", 1, "emblem"],
      ["ស៊ុមទំនើប រ៉ូបង់មាស-ខៀវ", "Modern Navy Gold Ribbon", 3, "#13294B", "#254E8C", "#D9A436", "#13294B", "#FFFFFF", "goldA", 0, "emblem"],
      ["ស៊ុមប្រណីត ខ្មៅ-ទឹកមាស", "Executive Obsidian Gold", 6, "#1E293B", "#334155", "#E5B84B", "#F3CC6A", "#0F172A", "goldA", 0, "crest"],
      ["ស៊ុមផ្កាឈូករ៉ូស-មាស", "Rose Gold Lotus", 4, "#9D3256", "#C25177", "#D4A346", "#881337", "#FFFBFD", "lotus", 2, "lotus"],
      ["ស៊ុមត្បូងថ្មបៃតង-មាស", "Jade Heritage Certificate", 4, "#15634A", "#228B69", "#D4AF37", "#14532D", "#FAFEFC", "gold1", 3, "lotus"],
      ["ស៊ុមសំរិទ្ធបុរាណអង្គរ", "Bronze Angkor Classic", 5, "#6E3B1E", "#96542E", "#D69E36", "#5C2D14", "#FDF9F3", "seal", 4, "crest"],
      ["ស៊ុមខៀវផ្ទៃមេឃ សិស្សពូកែ", "Sky Blue Top Student", 3, "#0369A1", "#0EA5E9", "#D97706", "#0C4A6E", "#F8FCFF", "goldA", 0, "emblem"],
      ["ស៊ុមចំណាត់ថ្នាក់លេខ១ មាស", "First Place Gold Laurel", 0, "#9A6700", "#CA8A04", "#991B1B", "#854D0E", "#FFFDF4", "gold1", 5, "emblem"],
      ["ស៊ុមគ្រូបង្រៀនឆ្នើម ខៀវ-មាស", "Teacher Excellence Frame", 1, "#1E3A8A", "#3B82F6", "#CA8A04", "#1E3A8A", "#FFFFFF", "seal", 0, "emblem"],
      ["ស៊ុមសប្បុរសធម៌ & សង្គម", "Humanitarian Appreciation", 4, "#0F766E", "#14B8A6", "#D97706", "#115E59", "#F7FEFD", "lotus", 6, "lotus"],
      ["ស៊ុមជើងឯកកីឡា ក្រហម-មាស", "Sports Champion Award", 3, "#B91C1C", "#DC2626", "#EAB308", "#991B1B", "#FFFAFA", "gold1", 0, "crest"],
      ["សង្ឃបណ្ណសរសើរ ក្បាច់មាស", "Monastic Merit Certificate", 7, "#9A3412", "#C2410C", "#D4AF37", "#7C2D12", "#FFFBF2", "lotus", 7, "sealRed"],
      ["ស៊ុមបុគ្គលិកឆ្នើម សាជីវកម្ម", "Corporate Star Employee", 3, "#1E293B", "#475569", "#C99A2E", "#0F172A", "#FFFFFF", "seal", 0, "crest"],
      ["ស៊ុមបច្ចេកវិទ្យា & នវានុវត្តន៍", "Tech & Innovation Award", 3, "#1D4ED8", "#38BDF8", "#0F172A", "#1E3A8A", "#F8FAFC", "goldA", 0, "crest"],
      ["ស៊ុមសិល្បៈ & វប្បធម៌ខ្មែរ", "Khmer Arts & Culture", 5, "#7C1D2E", "#A82A42", "#D4AF37", "#7C1D2E", "#FDF8F4", "lotus", 8, "lotus"],
      ["ស៊ុមវិទ្យាសាស្ត្រអូឡាំព្យាដ", "Science Olympiad Honor", 1, "#0E4F7A", "#1D7AB8", "#E0A42B", "#0E4F7A", "#FAFDFF", "gold1", 0, "emblem"],
      ["ស៊ុមភាពជាអ្នកដឹកនាំឆ្នើម", "Leadership Distinction", 5, "#2E1A47", "#4F2F78", "#D4AF37", "#2E1A47", "#FCF9FF", "seal", 1, "crest"],
      ["ស៊ុមអ្នកស្ម័គ្រចិត្តឆ្នើម", "Volunteer Recognition", 4, "#15803D", "#22C55E", "#CA8A04", "#166534", "#FAFFF9", "goldA", 2, "lotus"],
      ["ស៊ុមប្រឡងជាប់និទ្ទេស A", "Grade A Academic Excellence", 0, "#1E40AF", "#2563EB", "#D4AF37", "#B91C1C", "#FFFFFF", "goldA", 3, "emblem"],
      ["ស៊ុមមហាកិត្តិយស ទឹកមាស", "Grand Royal Honor Scroll", 7, "#6B1220", "#9E1F34", "#D4AF37", "#6B1220", "#FFFDF7", "seal", 4, "emblem"]
    ];
    certDefs.forEach((d, i) => add("mm_" + String(i + 1).padStart(3, "0"), "cert", d[0], d[1], "landscape", d[2], d[3], d[4], d[5], d[6], d[7], d[8], d[9], d[10]));

    // --- CATEGORY 2: 25 សញ្ញាបត្រ & វិញ្ញាបនបត្រ (DIPLOMAS) ---
    const dipDefs = [
      ["សញ្ញាបត្របរិញ្ញាបត្រ ខៀវរាជ្យ", "Bachelor Diploma Royal Navy", 5, "#142B59", "#244A8F", "#C99A2E", "#142B59", "#FCFBF7", "seal", 1, "crest"],
      ["សញ្ញាបត្របរិញ្ញាបត្រជាន់ខ្ពស់ មាស", "Master Degree Gold Foil", 0, "#7C4D12", "#A86C20", "#D4AF37", "#6E420E", "#FFFDF5", "seal", 2, "crest"],
      ["សញ្ញាបត្របណ្ឌិត ក្រហមរាជវង្ស", "Doctorate Crimson Academic", 7, "#6A1021", "#911C32", "#D4AF37", "#6A1021", "#FEFBF5", "seal", 3, "crest"],
      ["វិញ្ញាបនបត្របញ្ជាក់ការសិក្សា បៃតង", "Course Completion Emerald", 1, "#14532D", "#1E7843", "#C99A2E", "#14532D", "#FFFFFF", "goldA", 0, "emblem"],
      ["សញ្ញាបត្រក្រដាសបុរាណ (Parchment)", "Classic Parchment Diploma", 7, "#4A2C16", "#784926", "#C8952D", "#4A2C16", "#FBF5E6", "seal", 4, "crest"],
      ["សញ្ញាបត្រទ្វេភាសា ខ្មែរ-អង់គ្លេស", "Bilingual KH-EN Diploma", 1, "#1B365D", "#315C96", "#C99A2E", "#1B365D", "#FFFFFF", "seal", 0, "emblem"],
      ["វិញ្ញាបនបត្របណ្តុះបណ្តាលវិជ្ជាជីវៈ", "Vocational Training Cert", 0, "#0F5E63", "#198087", "#D4A024", "#0F5E63", "#FAFDFE", "goldA", 5, "emblem"],
      ["វិញ្ញាបនបត្រព័ត៌មានវិទ្យា (IT)", "IT & Digital Certificate", 3, "#1E3A8A", "#0284C7", "#F59E0B", "#0F172A", "#F8FAFC", "seal", 0, "crest"],
      ["វិញ្ញាបនបត្រភាសាអង់គ្លេស", "English Language Diploma", 1, "#1D4ED8", "#3B82F6", "#D97706", "#1E3A8A", "#FFFFFF", "goldA", 0, "emblem"],
      ["វិញ្ញាបនបត្រគណនេយ្យ & ហិរញ្ញវត្ថុ", "Accounting & Finance Cert", 1, "#134E4A", "#0F766E", "#CA8A04", "#134E4A", "#FAFEFD", "seal", 0, "crest"],
      ["វិញ្ញាបនបត្រវិទ្យាសាស្ត្រសុខាភិបាល", "Medical & Health Diploma", 4, "#0E7490", "#06B6D4", "#C99A2E", "#155E75", "#F9FEFF", "seal", 6, "emblem"],
      ["ពុទ្ធិកសញ្ញាបត្រ ក្បាច់អង្គរ", "Buddhist Studies Diploma", 7, "#9A3412", "#D97706", "#C99A2E", "#7C2D12", "#FFFBF0", "lotus", 7, "sealRed"],
      ["សញ្ញាបត្រមធ្យមសិក្សាទុតិយភូមិ", "High School Graduation", 0, "#1E4C8A", "#326BB5", "#C99A2E", "#991B1B", "#FFFFFF", "goldA", 1, "emblem"],
      ["សញ្ញាបត្របឋមសិក្សា ផ្កាឈូក", "Primary Completion Cert", 4, "#2563EB", "#60A5FA", "#EAB308", "#1E40AF", "#FCFDFF", "gold1", 2, "lotus"],
      ["វិញ្ញាបនបត្រអាជ្ញាប័ណ្ណវិជ្ជាជីវៈ", "Professional License Cert", 5, "#1F2937", "#4B5563", "#D4AF37", "#111827", "#FFFFFF", "seal", 8, "crest"],
      ["វិញ្ញាបនបត្រសិក្ខាសាលា & វគ្គខ្លី", "Workshop & Seminar Cert", 3, "#4338CA", "#6366F1", "#F59E0B", "#312E81", "#FAFBFF", "seal", 0, "emblem"],
      ["សញ្ញាបត្រវិទ្យាស្ថានដឹកនាំ", "Leadership Academy Grad", 6, "#18243A", "#2C4269", "#E5B84B", "#F2CE6D", "#101828", "seal", 0, "crest"],
      ["សញ្ញាបត្រ MBA ប្រណីត", "Executive MBA Diploma", 5, "#4C1D24", "#7A2E39", "#D4AF37", "#4C1D24", "#FFFDF9", "seal", 3, "crest"],
      ["វិញ្ញាបនបត្រកិត្តិយស Honor Roll", "Academic Honor Roll", 0, "#1D407A", "#2E5FA8", "#D4AF37", "#1D407A", "#FFFFFF", "goldA", 4, "emblem"],
      ["វិញ្ញាបនបត្របញ្ជាក់ពិន្ទុផ្លូវការ", "Official Transcript Cert", 1, "#334155", "#64748B", "#C99A2E", "#0F172A", "#FFFFFF", "seal", 0, "emblem"],
      ["សញ្ញាបត្រស្តង់ដារក្រសួង", "Ministry Seal Diploma", 5, "#1E3A8A", "#1D4ED8", "#C89B2E", "#991B1B", "#FFFDF9", "seal", 5, "emblem"],
      ["សញ្ញាបត្រមរតកអង្គរ ក្បាច់មាស", "Angkor Heritage Diploma", 0, "#854D0E", "#B45309", "#D4AF37", "#713F12", "#FFFDF5", "seal", 6, "crest"],
      ["វិញ្ញាបនបត្របណ្តុះបណ្តាលគ្រូ", "Teacher Training Diploma", 4, "#065F46", "#059669", "#D4AF37", "#064E3B", "#FAFFFD", "goldA", 7, "emblem"],
      ["វិញ្ញាបនបត្រជំនាញវិស្វកម្ម", "Engineering & Arch Cert", 3, "#0F172A", "#1E40AF", "#D97706", "#0F172A", "#F8FAFC", "seal", 0, "crest"],
      ["សញ្ញាបត្រឆ្នើម លំដាប់អន្តរជាតិ", "International Distinction", 1, "#3B0764", "#6B21A8", "#D4AF37", "#3B0764", "#FEFCFF", "seal", 8, "crest"]
    ];
    dipDefs.forEach((d, i) => add("mm_" + String(31 + i).padStart(3, "0"), "diploma", d[0], d[1], "landscape", d[2], d[3], d[4], d[5], d[6], d[7], d[8], d[9], d[10]));

    // --- CATEGORY 3: 25 កាតសម្គាល់ & កាតកម្មវិធី (CARDS & BADGES) ---
    const cardDefs = [
      ["កាតគណៈកម្មការ ស៊ុមទឹកក្រូចកោង (គំរូទី៧)", "Saffron Khmer Arch Committee Card", 2, "#EA6A1A", "#0F1D4A", "#166534", "#1D358A", "#FFFFFF", "none", 0, "sealRed"],
      ["កាតកម្មវិធី ស៊ុមខៀវរាជ្យកោង", "Royal Blue Khmer Arch Badge", 2, "#1E40AF", "#0F172A", "#D97706", "#1E3A8A", "#FFFFFF", "none", 0, "emblem"],
      ["កាត VIP ក្រហមរាជវង្ស-មាស", "Royal Crimson VIP Pass", 2, "#991B1B", "#450A0A", "#D4AF37", "#7F1D1D", "#FFFDF9", "none", 0, "sealRed"],
      ["កាតបុគ្គលិក ស៊ុមបៃតងមរកតកោង", "Emerald Staff Arch Badge", 2, "#15803D", "#064E3B", "#CA8A04", "#14532D", "#FFFFFF", "none", 0, "emblem"],
      ["កាតភ្ញៀវកិត្តិយស ទឹកមាសកោង", "Gold Guest of Honor Card", 2, "#CA8A04", "#451A03", "#991B1B", "#78350F", "#FFFDF6", "none", 0, "lotus"],
      ["កាតមហាសន្និបាតសង្ឃ ទឹកក្រូច-ក្រហម", "Sangha Conference Card", 2, "#D95D14", "#7C2D12", "#166534", "#1E3A8A", "#FFFDF8", "none", 0, "sealRed"],
      ["កាតសិស្សសាលា (ខៀវ-ស)", "Student ID Card Blue", 3, "#1D4ED8", "#1E3A8A", "#F59E0B", "#1E3A8A", "#FFFFFF", "none", 0, "emblem"],
      ["កាតសាស្ត្រាចារ្យ & គ្រូបង្រៀន", "Faculty & Teacher ID Card", 1, "#0F4C81", "#1B365D", "#C99A2E", "#0F4C81", "#FFFFFF", "none", 0, "crest"],
      ["កាតបុគ្គលិកក្រុមហ៊ុន (បញ្ឈរ)", "Corporate Staff ID Portrait", 3, "#0F172A", "#1E293B", "#0EA5E9", "#0F172A", "#FFFFFF", "none", 0, "none"],
      ["កាតបុគ្គលិកក្រុមហ៊ុន (ផ្តេក)", "Corporate Staff ID Landscape", 3, "#13294B", "#2563EB", "#D4AF37", "#13294B", "#FFFFFF", "none", 0, "crest"],
      ["កាតអ្នកសារព័ត៌មាន (PRESS)", "Press & Media Pass", 3, "#B91C1C", "#111827", "#F59E0B", "#991B1B", "#FFFFFF", "none", 0, "none"],
      ["កាតអ្នកស្ម័គ្រចិត្ត (VOLUNTEER)", "Volunteer Event Badge", 2, "#0D9488", "#115E59", "#D97706", "#0F766E", "#FFFFFF", "none", 0, "lotus"],
      ["កាតគណៈកម្មការរៀបចំកម្មវិធី", "Organizer Committee Pass", 2, "#6D28D9", "#3B0764", "#D4AF37", "#4C1D95", "#FFFFFF", "none", 0, "emblem"],
      ["កាតវាគ្មិនកិត្តិយស (SPEAKER)", "Keynote Speaker Badge", 6, "#1E293B", "#0F172A", "#E5B84B", "#F5D06A", "#0F172A", "none", 0, "crest"],
      ["បណ្ណសម្គាល់បេក្ខជនប្រឡង", "Exam Candidate Pass", 1, "#1E40AF", "#1E3A8A", "#991B1B", "#1E3A8A", "#FFFFFF", "none", 0, "emblem"],
      ["កាតសមាជិកបណ្ណាល័យ", "Library Member Card", 4, "#15803D", "#166534", "#CA8A04", "#14532D", "#FAFFFC", "none", 0, "lotus"],
      ["កាតសមាជិកសមាគម", "Association Member Badge", 5, "#1E3A8A", "#0F172A", "#D4AF37", "#1E3A8A", "#FFFFFF", "none", 1, "crest"],
      ["កាតសន្តិសុខ & សណ្តាប់ធ្នាប់", "Security & Protocol Pass", 3, "#111827", "#374151", "#DC2626", "#111827", "#F9FAFB", "none", 0, "none"],
      ["កាតគណៈកម្មការពិធីមង្គលការ", "Wedding Committee Card", 4, "#BE185D", "#831843", "#D4AF37", "#9D174D", "#FFF9FC", "none", 2, "lotus"],
      ["កាតពិធីបុណ្យសប្បុរសធម៌", "Charity Gala Committee", 2, "#C2410C", "#7C2D12", "#CA8A04", "#9A3412", "#FFFDF7", "none", 0, "lotus"],
      ["កាតពិព័រណ៍ & សន្និសីទ (EXPO)", "Expo & Summit Pass", 3, "#0369A1", "#0C4A6E", "#10B981", "#0C4A6E", "#FFFFFF", "none", 0, "none"],
      ["កាតសិក្ខាកាមវគ្គបណ្តុះបណ្តាល", "Workshop Participant Card", 3, "#047857", "#065F46", "#F59E0B", "#065F46", "#FFFFFF", "none", 0, "emblem"],
      ["កាតគណៈសង្ឃ ស៊ុមក្បាច់មាស-ក្រហម", "Monastic Gold-Red Frame Card", 0, "#B45309", "#991B1B", "#D4AF37", "#7C2D12", "#FFFDF5", "none", 7, "sealRed"],
      ["កាតទំនើប Minimalist ស្អាត", "Modern Minimalist ID", 1, "#334155", "#0F172A", "#2563EB", "#0F172A", "#FFFFFF", "none", 0, "none"],
      ["កាតឆ្លាតវៃ QR Ready", "Smart QR Conference Card", 3, "#4F46E5", "#1E1B4B", "#06B6D4", "#312E81", "#FFFFFF", "none", 0, "crest"]
    ];
    cardDefs.forEach((d, i) => add("mm_" + String(56 + i).padStart(3, "0"), "card", d[0], d[1], i === 9 ? "landscape" : "portrait", d[2], d[3], d[4], d[5], d[6], d[7], d[8], d[9], d[10]));

    // --- CATEGORY 4: 20 លិខិតអញ្ជើញ & ធៀបបុណ្យ (INVITATIONS) ---
    const invDefs = [
      ["លិខិតអញ្ជើញផ្លូវការ ក្រសួង/ស្ថាប័ន", "Official Ministry Invitation", 0, "#1E4C8A", "#142B59", "#C99A2E", "#1E3A8A", "#FFFFFF", "none", 1, "emblem"],
      ["លិខិតអញ្ជើញកិច្ចប្រជុំ & សន្និសីទ", "Conference & Meeting Invite", 1, "#1B365D", "#334155", "#C99A2E", "#1B365D", "#FFFFFF", "none", 0, "crest"],
      ["លិខិតអញ្ជើញពិធីចែកសញ្ញាបត្រ", "Graduation Ceremony Invite", 5, "#1E3A8A", "#2563EB", "#D4AF37", "#1E3A8A", "#FCFDFF", "none", 2, "crest"],
      ["ធៀបអញ្ជើញបុណ្យកឋិនទាន ទឹកមាស", "Kathina Buddhist Ceremony", 7, "#B45309", "#D97706", "#C99A2E", "#991B1B", "#FFFBF0", "lotus", 7, "lotus"],
      ["ធៀបបុណ្យផ្កាប្រាក់សាមគ្គី", "Merit Donation Ceremony", 0, "#C2410C", "#EA580C", "#D4AF37", "#7C2D12", "#FFFDF6", "lotus", 8, "lotus"],
      ["ធៀបបុណ្យឆ្លង & បុណ្យខួប ក្បាច់ខ្មែរ", "Traditional Khmer Blessing", 4, "#854D0E", "#CA8A04", "#991B1B", "#713F12", "#FFFDF5", "lotus", 3, "lotus"],
      ["លិខិតអញ្ជើញពិធីសម្ពោធ Grand Opening", "Grand Opening VIP Invite", 6, "#1E293B", "#0F172A", "#E5B84B", "#F3CC6A", "#0F172A", "none", 0, "crest"],
      ["លិខិតអញ្ជើញពិធីជប់លៀង Gala Dinner", "Gala Dinner Luxury Invite", 6, "#3B0A1A", "#5C1229", "#E5B84B", "#F5D06A", "#1C070E", "none", 0, "lotus"],
      ["លិខិតអញ្ជើញ ខៀវរាជ្យបុរាណ", "Royal Blue Classic Invite", 0, "#1D407A", "#2E5FA8", "#D4AF37", "#1D407A", "#FFFFFF", "none", 4, "emblem"],
      ["លិខិតអញ្ជើញ ទឹកមាសប្រណីត", "Gold Foil Royal Invite", 7, "#9A6700", "#C89B2E", "#713F12", "#78350F", "#FFFDF6", "none", 5, "crest"],
      ["លិខិតអញ្ជើញ បៃតងសួនច្បារ", "Emerald Garden Invitation", 4, "#15803D", "#166534", "#D4AF37", "#14532D", "#FAFFFC", "none", 6, "lotus"],
      ["លិខិតអញ្ជើញ ក្រហមប្រពៃណី", "Crimson Heritage Invite", 0, "#991B1B", "#B91C1C", "#D4AF37", "#7F1D1D", "#FFFBFB", "none", 1, "emblem"],
      ["លិខិតអញ្ជើញ ទំនើប Minimalist", "Modern Clean Invitation", 3, "#0F172A", "#2563EB", "#D97706", "#0F172A", "#FFFFFF", "none", 0, "none"],
      ["លិខិតអញ្ជើញសិក្ខាសាលា & បណ្តុះបណ្តាល", "Workshop & Training Invite", 3, "#0E7490", "#0891B2", "#F59E0B", "#155E75", "#F8FEFF", "none", 0, "emblem"],
      ["លិខិតអញ្ជើញមហាសន្និបាតប្រចាំឆ្នាំ", "Annual General Meeting", 1, "#1E3A8A", "#1E40AF", "#CA8A04", "#1E3A8A", "#FFFFFF", "none", 0, "crest"],
      ["លិខិតអញ្ជើញពិធីប្រគល់ពានរង្វាន់", "Award Ceremony Invitation", 5, "#4C1D95", "#6D28D9", "#EAB308", "#3B0764", "#FDFBFF", "none", 2, "crest"],
      ["លិខិតអញ្ជើញពិធីរៃអង្គាសសប្បុរសធម៌", "Charity Fundraising Invite", 4, "#0F766E", "#14B8A6", "#D97706", "#115E59", "#F7FEFD", "none", 3, "lotus"],
      ["លិខិតអញ្ជើញពិធីការពារសារណា", "Thesis Defense Invitation", 1, "#142B59", "#1D4ED8", "#C99A2E", "#142B59", "#FFFFFF", "none", 0, "emblem"],
      ["លិខិតថ្លែងអំណរគុណផ្លូវការ", "Official Thank-You Letter", 0, "#1E4C8A", "#2B6CB0", "#D4AF37", "#991B1B", "#FFFFFF", "none", 4, "emblem"],
      ["លិខិតអបអរសាទរ កិត្តិយស", "Official Congratulation Card", 7, "#881337", "#BE123C", "#D4AF37", "#881337", "#FFFBFD", "lotus", 5, "lotus"]
    ];
    invDefs.forEach((d, i) => add("mm_" + String(81 + i).padStart(3, "0"), "invite", d[0], d[1], "portrait", d[2], d[3], d[4], d[5], d[6], d[7], d[8], d[9], d[10]));

    return list;
  }

  const TEMPLATES = build100Templates();

  function getCategoryDefaults(cat) {
    const dToday = buildTodayKhmerDateLines(new Date(), "ភ្នំពេញ", cat === "card");
    if (cat === "cert") {
      return {
        motto1: "ព្រះរាជាណាចក្រកម្ពុជា",
        motto2: "ជាតិ សាសនា ព្រះមហាក្សត្រ",
        title: "បណ្ណសរសើរ",
        subtitle: "នាយកវិទ្យាល័យគំរូកម្ពុជា",
        body: "សូមអបអរសាទរសិស្ស «ឈ្មោះ» ភេទ «ភេទ» ថ្នាក់ទី «ថ្នាក់» ថ្ងៃខែឆ្នាំកំណើត «ថ្ងៃកំណើត» ដែលទទួលបាននិទ្ទេស «និទ្ទេស» ចំណាត់ថ្នាក់លេខ «ចំណាត់ថ្នាក់» មធ្យមភាគ «មធ្យមភាគ» ប្រចាំខែ «ខែ» ឆ្នាំសិក្សា «ឆ្នាំសិក្សា»។",
        dateLine1: dToday.dateLine1,
        dateLine2: dToday.dateLine2,
        signerRole: "នាយកសាលា",
        signerName: "វណ្ណ សំណាង",
        badgeField: "«និទ្ទេស»"
      };
    }
    if (cat === "diploma") {
      return {
        motto1: "ព្រះរាជាណាចក្រកម្ពុជា",
        motto2: "ជាតិ សាសនា ព្រះមហាក្សត្រ",
        title: "វិញ្ញាបនបត្របញ្ជាក់ការសិក្សា",
        subtitle: "សាកលវិទ្យាល័យគំរូកម្ពុជា",
        body: "សូមបញ្ជាក់ថា «ឈ្មោះ» ភេទ «ភេទ» ថ្ងៃខែឆ្នាំកំណើត «ថ្ងៃកំណើត» បានបញ្ចប់ការសិក្សាដោយជោគជ័យលើជំនាញ «ជំនាញ» ដោយទទួលបាននិទ្ទេស «និទ្ទេស» មធ្យមភាគ «មធ្យមភាគ» លេខកូដ «លេខកូដ»។",
        dateLine1: dToday.dateLine1,
        dateLine2: dToday.dateLine2,
        signerRole: "សាកលវិទ្យាធិការ",
        signerName: "បណ្ឌិត ឧទាហរណ៍",
        badgeField: "«និទ្ទេស»"
      };
    }
    if (cat === "card") {
      return {
        motto1: "ព្រះរាជាណាចក្រកម្ពុជា",
        motto2: "ជាតិ សាសនា ព្រះមហាក្សត្រ",
        title: "កម្មវិធីសិក្ខាសាលាថ្នាក់ជាតិ\nស្តីពីការអភិវឌ្ឍសមត្ថភាពឌីជីថល\nនិងនវានុវត្តន៍អប់រំ ប្រចាំឆ្នាំ\nរាជធានីភ្នំពេញ",
        subtitle: "«អង្គភាព»",
        body: "«ឈ្មោះ»",
        roleLine: "«តួនាទី»",
        dateLine1: dToday.dateLine1,
        dateLine2: dToday.dateLine2,
        signerRole: "",
        signerName: "",
        badgeField: ""
      };
    }
    return {
      motto1: "ព្រះរាជាណាចក្រកម្ពុជា",
      motto2: "ជាតិ សាសនា ព្រះមហាក្សត្រ",
      title: "លិខិតអញ្ជើញ",
      subtitle: "សូមគោរពអញ្ជើញ",
      body: "គោរពអញ្ជើញ «ឈ្មោះ» តួនាទី «តួនាទី» អង្គភាព «អង្គភាព» ចូលរួមក្នុងកម្មវិធី «កម្មវិធី» ដែលនឹងប្រព្រឹត្តទៅនៅថ្ងៃទី «ថ្ងៃខែ» ម៉ោង «ម៉ោង» នៅ «ទីតាំង»។ វិភាគទាន/ថវិកា៖ «ប្រាក់»។",
      dateLine1: dToday.dateLine1,
      dateLine2: dToday.dateLine2,
      signerRole: "គណៈកម្មការរៀបចំកម្មវិធី",
      signerName: "ប្រធានគណៈកម្មការ",
      badgeField: ""
    };
  }

  function getTodayIsoString() {
    const d = new Date();
    return d.getFullYear() + "-" + pad2(d.getMonth() + 1) + "-" + pad2(d.getDate());
  }

  function isIssueDateCol(colName) {
    const s = String(colName || "").trim();
    if (!s || /កំណើត|dob|birth/i.test(s)) return false;
    return /ថ្ងៃខែ|ថ្ងៃទី|ថ្ងៃចេញ|ថ្ងៃធ្វើ|date|issue/i.test(s);
  }

  function extractRowIssueDate(rowObj) {
    if (!rowObj || !rowObj.values) return null;
    const keys = Object.keys(rowObj.values);
    for (let i = 0; i < keys.length; i++) {
      if (isIssueDateCol(keys[i])) {
        const dt = parseIsoOrFlexibleDate(rowObj.values[keys[i]]);
        if (dt) return new Date(dt.y, dt.m - 1, dt.d);
      }
    }
    return null;
  }

  function getSampleDataset(cat) {
    const todayIso = getTodayIsoString();
    if (cat === "card") {
      return {
        headers: ["ឈ្មោះ", "តួនាទី", "អង្គភាព", "លេខកូដ", "ថ្ងៃខែ"],
        colTypes: { "ថ្ងៃខែ": "date" },
        rows: [
          { values: { "ឈ្មោះ": "លោក កែវ វិបុល", "តួនាទី": "ប្រធាន", "អង្គភាព": "គណៈកម្មការរៀបចំកម្មវិធី និងភស្តុភារ", "លេខកូដ": "ID-001", "ថ្ងៃខែ": todayIso }, meta: { "ថ្ងៃខែ": { t: "date", raw: todayIso } } },
          { values: { "ឈ្មោះ": "លោកស្រី លឹម សុភា", "តួនាទី": "អនុប្រធាន", "អង្គភាព": "គណៈកម្មការពិធីការ និងទទួលភ្ញៀវ", "លេខកូដ": "ID-002", "ថ្ងៃខែ": todayIso }, meta: { "ថ្ងៃខែ": { t: "date", raw: todayIso } } },
          { values: { "ឈ្មោះ": "កញ្ញា ពេជ្រ ម៉ាលី", "តួនាទី": "សមាជិក", "អង្គភាព": "គណៈកម្មការព័ត៌មាន និងសោតទស្សន៍", "លេខកូដ": "ID-003", "ថ្ងៃខែ": todayIso }, meta: { "ថ្ងៃខែ": { t: "date", raw: todayIso } } }
        ]
      };
    }
    if (cat === "invite") {
      return {
        headers: ["ឈ្មោះ", "តួនាទី", "អង្គភាព", "កម្មវិធី", "ថ្ងៃខែ", "ម៉ោង", "ទីតាំង", "ប្រាក់"],
        colTypes: { "ថ្ងៃខែ": "date", "ប្រាក់": "num" },
        rows: [
          { values: { "ឈ្មោះ": "លោក កែវ វិបុល", "តួនាទី": "ប្រធាននាយកដ្ឋាន", "អង្គភាព": "វិទ្យាស្ថានបណ្តុះបណ្តាលគំរូ", "កម្មវិធី": "ពិធីប្រគល់សញ្ញាបត្រ និងបណ្ណសរសើរ", "ថ្ងៃខែ": todayIso, "ម៉ោង": "០៨:០០ ព្រឹក", "ទីតាំង": "សាលប្រជុំធំ រាជធានីភ្នំពេញ", "ប្រាក់": "1250.5" }, meta: { "ថ្ងៃខែ": { t: "date", raw: todayIso }, "ប្រាក់": { t: "num", raw: "1250.5", fmt: "$#,##0.00" } } },
          { values: { "ឈ្មោះ": "លោកស្រី លឹម សុភា", "តួនាទី": "នាយិកាសាលា", "អង្គភាព": "វិទ្យាល័យគំរូកម្ពុជា", "កម្មវិធី": "ពិធីប្រគល់សញ្ញាបត្រ និងបណ្ណសរសើរ", "ថ្ងៃខែ": todayIso, "ម៉ោង": "០៨:០០ ព្រឹក", "ទីតាំង": "សាលប្រជុំធំ រាជធានីភ្នំពេញ", "ប្រាក់": "450000" }, meta: { "ថ្ងៃខែ": { t: "date", raw: todayIso }, "ប្រាក់": { t: "num", raw: "450000", fmt: "#,##0 ៛" } } }
        ]
      };
    }
    return {
      headers: ["ឈ្មោះ", "ភេទ", "ថ្នាក់", "ថ្ងៃកំណើត", "និទ្ទេស", "ចំណាត់ថ្នាក់", "មធ្យមភាគ", "ខែ", "ឆ្នាំសិក្សា", "ជំនាញ", "លេខកូដ", "ថ្ងៃខែ"],
      colTypes: { "ថ្ងៃកំណើត": "date", "ថ្ងៃខែ": "date", "មធ្យមភាគ": "num" },
      rows: [
        { values: { "ឈ្មោះ": "គង់ សុវណ្ណ", "ភេទ": "ប្រុស", "ថ្នាក់": "7A", "ថ្ងៃកំណើត": "2014-01-10", "និទ្ទេស": "A", "ចំណាត់ថ្នាក់": "១", "មធ្យមភាគ": "48.43", "ខែ": "ធ្នូ ២០២៦", "ឆ្នាំសិក្សា": "២០២៦-២០២៧", "ជំនាញ": "ព័ត៌មានវិទ្យា", "លេខកូដ": "CERT-001", "ថ្ងៃខែ": todayIso }, meta: { "ថ្ងៃកំណើត": { t: "date", raw: "2014-01-10" }, "ថ្ងៃខែ": { t: "date", raw: todayIso }, "មធ្យមភាគ": { t: "num", raw: "48.43", fmt: "0.00" } } },
        { values: { "ឈ្មោះ": "ញ៉ែម រតនា", "ភេទ": "ស្រី", "ថ្នាក់": "7A", "ថ្ងៃកំណើត": "2013-02-11", "និទ្ទេស": "A", "ចំណាត់ថ្នាក់": "២", "មធ្យមភាគ": "48.00", "ខែ": "ធ្នូ ២០២៦", "ឆ្នាំសិក្សា": "២០២៦-២០២៧", "ជំនាញ": "គ្រប់គ្រងពាណិជ្ជកម្ម", "លេខកូដ": "CERT-002", "ថ្ងៃខែ": todayIso }, meta: { "ថ្ងៃកំណើត": { t: "date", raw: "2013-02-11" }, "ថ្ងៃខែ": { t: "date", raw: todayIso }, "មធ្យមភាគ": { t: "num", raw: "48", fmt: "0.00" } } },
        { values: { "ឈ្មោះ": "ទៀង ពិសី", "ភេទ": "ស្រី", "ថ្នាក់": "7A", "ថ្ងៃកំណើត": "2012-03-12", "និទ្ទេស": "A", "ចំណាត់ថ្នាក់": "៣", "មធ្យមភាគ": "47.85", "ខែ": "ធ្នូ ២០២៦", "ឆ្នាំសិក្សា": "២០២៦-២០២៧", "ជំនាញ": "គណនេយ្យ", "លេខកូដ": "CERT-003", "ថ្ងៃខែ": todayIso }, meta: { "ថ្ងៃកំណើត": { t: "date", raw: "2012-03-12" }, "ថ្ងៃខែ": { t: "date", raw: todayIso }, "មធ្យមភាគ": { t: "num", raw: "47.85", fmt: "0.00" } } },
        { values: { "ឈ្មោះ": "ជា វិសាល", "ភេទ": "ប្រុស", "ថ្នាក់": "7B", "ថ្ងៃកំណើត": "2012-02-16", "និទ្ទេស": "A", "ចំណាត់ថ្នាក់": "១", "មធ្យមភាគ": "46.27", "ខែ": "វិច្ឆិកា ២០២៦", "ឆ្នាំសិក្សា": "២០២៦-២០២៧", "ជំនាញ": "ភាសាអង់គ្លេស", "លេខកូដ": "CERT-004", "ថ្ងៃខែ": todayIso }, meta: { "ថ្ងៃកំណើត": { t: "date", raw: "2012-02-16" }, "ថ្ងៃខែ": { t: "date", raw: todayIso }, "មធ្យមភាគ": { t: "num", raw: "46.27", fmt: "0.00" } } }
      ]
    };
  }

  // ==================== SMART EXCEL DATE & CURRENCY FORMATTER ====================
  function parseIsoOrFlexibleDate(val) {
    const s = toArabicDigits(String(val || "").trim());
    if (!s) return null;
    // YYYY-MM-DD
    let m = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/);
    if (m) return { y: parseInt(m[1], 10), m: parseInt(m[2], 10), d: parseInt(m[3], 10) };
    // DD/MM/YYYY or DD-MM-YYYY
    m = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/);
    if (m) {
      let a = parseInt(m[1], 10), b = parseInt(m[2], 10), y = parseInt(m[3], 10);
      if (b > 12 && a <= 12) return { y, m: a, d: b };
      return { y, m: b, d: a };
    }
    return null;
  }

  function formatSmartCellValue(rawVal, cellMeta, colName, opts) {
    const o = opts || {};
    const valStr = String(rawVal == null ? "" : rawVal).trim();
    if (!valStr) return "";
    const meta = cellMeta || {};
    const dateMode = o.dateMode || "ddmmyyyy_kh";
    const numMode = o.numMode || "auto_clean";
    const isDateCol = meta.t === "date" || /ថ្ងៃ|កំណើត|date|dob|birth/i.test(colName || "");
    const isNumCol = meta.t === "num";

    if (isDateCol) {
      const dt = parseIsoOrFlexibleDate(valStr);
      if (dt && dt.m >= 1 && dt.m <= 12 && dt.d >= 1 && dt.d <= 31) {
        if (dateMode === "ddmmyyyy") return pad2(dt.d) + "/" + pad2(dt.m) + "/" + dt.y;
        if (dateMode === "ddmmyyyy_kh") return toKhmerDigits(pad2(dt.d) + "/" + pad2(dt.m) + "/" + dt.y);
        if (dateMode === "khmer_long") return "ថ្ងៃទី" + toKhmerDigits(pad2(dt.d)) + " ខែ" + KH_MONTHS[dt.m - 1] + " ឆ្នាំ" + toKhmerDigits(dt.y);
        if (dateMode === "khmer_lunar" && global.VthoeurnKhmerTools && global.VthoeurnKhmerTools.convertSolarToKhmer) {
          try {
            const res = global.VthoeurnKhmerTools.convertSolarToKhmer(new Date(dt.y, dt.m - 1, dt.d), "", "singleLine");
            if (res && res.text) return res.text;
          } catch (e) {}
        }
        return pad2(dt.d) + "/" + pad2(dt.m) + "/" + dt.y;
      }
    }

    if (isNumCol || (/^[+-]?\d+(?:\.\d+)?$/.test(toArabicDigits(valStr)) && numMode !== "auto_clean")) {
      const numRaw = parseFloat(toArabicDigits(String(meta.raw != null && meta.raw !== "" ? meta.raw : valStr)).replace(/[$,៛\s,]/g, ""));
      if (!isNaN(numRaw)) {
        const clean = Math.round(numRaw * 1e9) / 1e9;
        const isCurrencyCol = /ប្រាក់|លុយ|តម្លៃ|salary|price|amount|fee|usd|khr|cost|total/i.test(colName || "") || /[$៛]/.test(meta.fmt || "");
        if (numMode === "usd" && isCurrencyCol) {
          return "$" + clean.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
        }
        if (numMode === "khr" && isCurrencyCol) {
          return Math.round(clean).toLocaleString("en-US") + " ៛";
        }
        if (numMode === "fixed2") {
          return clean.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
        }
        if (numMode === "khmer_digits") {
          return toKhmerDigits(valStr);
        }
        // auto_clean: already formatted by Excel parser without float noise
        if (o.khmerNumbers) return toKhmerDigits(valStr);
        return valStr;
      }
    }

    return o.khmerNumbers ? toKhmerDigits(valStr) : valStr;
  }

  function resolvePlaceholders(templateText, rowObj, opts) {
    const txt = String(templateText || "");
    if (!rowObj) return txt;
    const vals = rowObj.values || rowObj;
    const meta = rowObj.meta || {};
    const lowerMap = Object.create(null);
    Object.keys(vals).forEach((k) => { lowerMap[k.trim().toLowerCase()] = k; });

    return txt.replace(/(?:«([^»]+)»|\{\{([^}]+)\}\}|<<([^>]+)>>)/g, (match, g1, g2, g3) => {
      const key = (g1 || g2 || g3 || "").trim();
      const realKey = (key in vals) ? key : lowerMap[key.toLowerCase()];
      if (!realKey) return match;
      return formatSmartCellValue(vals[realKey], meta[realKey], realKey, opts);
    });
  }

  // ==================== CSV / TSV / CLIPBOARD PARSER ====================
  function parseDelimitedText(text) {
    const raw = String(text || "").replace(/^\uFEFF/, "").replace(/\r\n/g, "\n").replace(/\r/g, "\n").trim();
    if (!raw) return { ok: false, error: "ទិន្នន័យទទេ (Empty data)" };
    const firstLine = raw.split("\n")[0];
    const delim = (firstLine.split("\t").length >= firstLine.split(",").length && firstLine.indexOf("\t") !== -1) ? "\t" : ",";

    const rowsRaw = [];
    let cur = [];
    let cell = "";
    let inQ = false;
    for (let i = 0; i < raw.length; i++) {
      const ch = raw[i];
      if (inQ) {
        if (ch === '"' && raw[i + 1] === '"') { cell += '"'; i++; }
        else if (ch === '"') { inQ = false; }
        else { cell += ch; }
      } else {
        if (ch === '"') { inQ = true; }
        else if (ch === delim) { cur.push(cell); cell = ""; }
        else if (ch === "\n") { cur.push(cell); rowsRaw.push(cur); cur = []; cell = ""; }
        else { cell += ch; }
      }
    }
    cur.push(cell);
    rowsRaw.push(cur);

    if (rowsRaw.length < 2) return { ok: false, error: "ត្រូវការយ៉ាងតិច ១ ជួរក្បាលតារាង និង ១ ជួរទិន្នន័យ" };
    const headers = rowsRaw[0].map((h, i) => (String(h || "").trim() || ("Col" + (i + 1))));
    const colTypes = {};
    const rows = [];
    for (let r = 1; r < rowsRaw.length; r++) {
      const arr = rowsRaw[r];
      if (!arr.some((x) => String(x || "").trim().length > 0)) continue;
      const values = {};
      const meta = {};
      for (let c = 0; c < headers.length; c++) {
        const hk = headers[c];
        const v = String(arr[c] != null ? arr[c] : "").trim();
        let t = "text";
        if (parseIsoOrFlexibleDate(v)) t = "date";
        else if (/^[$]?\s*[+-]?\d[\d,]*(?:\.\d+)?\s*[៛%]?$/.test(toArabicDigits(v))) t = "num";
        values[hk] = v;
        meta[hk] = { raw: v, t, fmt: "" };
        if (t !== "text" && !colTypes[hk]) colTypes[hk] = t;
      }
      rows.push({ values, meta });
    }
    return { ok: true, headers, colTypes, rows, rowCount: rows.length };
  }

  async function parseExcelFileSmart(file) {
    const name = String(file && file.name || "").toLowerCase();
    if (name.endsWith(".csv") || name.endsWith(".tsv") || name.endsWith(".txt")) {
      const txt = await file.text();
      return parseDelimitedText(txt);
    }
    const buf = await file.arrayBuffer();
    // Try fast local Mac Python server /api/parse-xlsx FIRST (handles all DEFLATE/compressed .xlsx + styles.xml + 1904 dates!)
    const isLocal = (window.location.hostname === "localhost" || window.location.hostname === "127.0.0.1");
    const apiBase = isLocal ? "" : "https://localhost:47821";
    try {
      const ctrl = typeof AbortController !== "undefined" ? new AbortController() : null;
      const timer = ctrl ? setTimeout(() => ctrl.abort(), 6000) : null;
      const resp = await fetch(apiBase + "/api/parse-xlsx?t=" + Date.now(), {
        method: "POST",
        headers: { "Content-Type": "application/octet-stream" },
        body: buf,
        signal: ctrl ? ctrl.signal : undefined
      });
      if (timer) clearTimeout(timer);
      if (resp && resp.ok) {
        const j = await resp.json();
        if (j && j.ok) return j;
      }
    } catch (e) { /* fall through to pure-JS DecompressionStream XLSX parser */ }

    // Pure-JS Zero-Dependency Browser XLSX Parser (uses Web Streams DecompressionStream('deflate-raw') — works 100% offline in Safari/WKWebView!)
    return await parseXlsxInBrowserPureJs(new Uint8Array(buf));
  }

  async function unzipEntriesBrowser(u8) {
    const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    // Find End of Central Directory (0x06054b50)
    let eocd = -1;
    for (let i = u8.length - 22; i >= Math.max(0, u8.length - 65557); i--) {
      if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error("Invalid XLSX ZIP archive");
    const cdSize = dv.getUint32(eocd + 12, true);
    const cdOff = dv.getUint32(eocd + 16, true);
    const entries = Object.create(null);
    const dec = new TextDecoder("utf-8");
    let pos = cdOff;
    const end = cdOff + cdSize;
    while (pos < end) {
      if (dv.getUint32(pos, true) !== 0x02014b50) break;
      const compMethod = dv.getUint16(pos + 10, true);
      const compSize = dv.getUint32(pos + 20, true);
      const nameLen = dv.getUint16(pos + 28, true);
      const extraLen = dv.getUint16(pos + 30, true);
      const commentLen = dv.getUint16(pos + 32, true);
      const lfhOff = dv.getUint32(pos + 42, true);
      const fname = dec.decode(u8.subarray(pos + 46, pos + 46 + nameLen));
      pos += 46 + nameLen + extraLen + commentLen;
      if (fname.endsWith("/")) continue;
      const lNameLen = dv.getUint16(lfhOff + 26, true);
      const lExtraLen = dv.getUint16(lfhOff + 28, true);
      const dataStart = lfhOff + 30 + lNameLen + lExtraLen;
      const compBytes = u8.subarray(dataStart, dataStart + compSize);
      if (compMethod === 0) {
        entries[fname] = compBytes;
      } else if (compMethod === 8 && typeof DecompressionStream !== "undefined") {
        const ds = new DecompressionStream("deflate-raw");
        const w = ds.writable.getWriter();
        w.write(compBytes);
        w.close();
        const outBuf = await new Response(ds.readable).arrayBuffer();
        entries[fname] = new Uint8Array(outBuf);
      }
    }
    return entries;
  }

  async function parseXlsxInBrowserPureJs(u8) {
    const entries = await unzipEntriesBrowser(u8);
    const dec = new TextDecoder("utf-8");
    const parser = new DOMParser();
    const is1904 = entries["xl/workbook.xml"] && /date1904="(?:1|true)"/i.test(dec.decode(entries["xl/workbook.xml"]));

    const shared = [];
    if (entries["xl/sharedStrings.xml"]) {
      const ssDoc = parser.parseFromString(dec.decode(entries["xl/sharedStrings.xml"]), "application/xml");
      const sis = ssDoc.getElementsByTagName("si");
      for (let i = 0; i < sis.length; i++) shared.push(sis[i].textContent || "");
    }

    const BUILTIN_DATE_IDS = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 45, 46, 47, 50, 51, 52, 53, 54, 55, 56, 57, 58]);
    const customFmts = { 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%", 14: "dd/mm/yyyy", 44: "$#,##0.00" };
    const xfFmtIds = [];
    if (entries["xl/styles.xml"]) {
      const stDoc = parser.parseFromString(dec.decode(entries["xl/styles.xml"]), "application/xml");
      const nfEls = stDoc.getElementsByTagName("numFmt");
      for (let i = 0; i < nfEls.length; i++) {
        customFmts[parseInt(nfEls[i].getAttribute("numFmtId") || "0", 10)] = nfEls[i].getAttribute("formatCode") || "";
      }
      const xfsParent = stDoc.getElementsByTagName("cellXfs")[0];
      if (xfsParent) {
        const xfs = xfsParent.getElementsByTagName("xf");
        for (let i = 0; i < xfs.length; i++) xfFmtIds.push(parseInt(xfs[i].getAttribute("numFmtId") || "0", 10));
      }
    }

    const sheetKey = entries["xl/worksheets/sheet1.xml"]
      ? "xl/worksheets/sheet1.xml"
      : Object.keys(entries).find((k) => /^xl\/worksheets\/sheet\d+\.xml$/i.test(k));
    if (!sheetKey) return { ok: false, error: "រកមិនឃើញ Sheet ក្នុងឯកសារ Excel ទេ" };

    const shDoc = parser.parseFromString(dec.decode(entries[sheetKey]), "application/xml");
    const rowEls = shDoc.getElementsByTagName("row");
    const grid = [];
    let maxCols = 0;

    const colFromRef = (ref) => {
      const m = String(ref || "").match(/^([A-Z]+)/i);
      if (!m) return 0;
      let idx = 0;
      const letters = m[1].toUpperCase();
      for (let i = 0; i < letters.length; i++) idx = idx * 26 + (letters.charCodeAt(i) - 64);
      return idx - 1;
    };

    for (let r = 0; r < rowEls.length; r++) {
      const cEls = rowEls[r].getElementsByTagName("c");
      const rMap = {};
      for (let c = 0; c < cEls.length; c++) {
        const el = cEls[c];
        const ci = colFromRef(el.getAttribute("r"));
        const ctype = el.getAttribute("t") || "";
        const sIdx = parseInt(el.getAttribute("s") || "-1", 10);
        const fmtId = (sIdx >= 0 && sIdx < xfFmtIds.length) ? xfFmtIds[sIdx] : 0;
        const fmtCode = customFmts[fmtId] || "";
        let v = "", t = "text", rawNum = "";

        if (ctype === "inlineStr") {
          v = el.textContent || "";
        } else {
          const vEl = el.getElementsByTagName("v")[0];
          const raw = vEl ? (vEl.textContent || "") : "";
          if (ctype === "s") {
            v = shared[parseInt(raw, 10)] || "";
          } else if (ctype === "b") {
            v = raw === "1" ? "TRUE" : "FALSE";
          } else if (ctype === "str" || ctype === "e") {
            v = raw;
          } else if (raw !== "") {
            const strippedFmt = fmtCode.replace(/"[^"]*"|\[[^\]]*\]|\\./g, "").toLowerCase();
            const isDate = BUILTIN_DATE_IDS.has(fmtId) || /[yd]/.test(strippedFmt) || (strippedFmt.includes("m") && !/[#0]/.test(strippedFmt));
            if (isDate) {
              t = "date";
              const baseMs = is1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30);
              const d = new Date(baseMs + Math.floor(parseFloat(raw)) * 86400000);
              v = d.getUTCFullYear() + "-" + pad2(d.getUTCMonth() + 1) + "-" + pad2(d.getUTCDate());
            } else {
              t = "num";
              rawNum = raw;
              const fClean = Math.round(parseFloat(raw) * 1e9) / 1e9;
              if (fmtCode.includes("$")) v = "$" + fClean.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
              else if (fmtCode.includes("៛")) v = Math.round(fClean).toLocaleString("en-US") + " ៛";
              else if (/\.00/.test(fmtCode)) v = fClean.toFixed(2);
              else v = String(fClean);
            }
          }
        }
        rMap[ci] = { v, raw: rawNum || v, t, fmt: fmtCode };
        if (ci + 1 > maxCols) maxCols = ci + 1;
      }
      if (Object.keys(rMap).length > 0) grid.push(rMap);
    }

    if (grid.length < 1) return { ok: false, error: "Excel ទទេ (Empty)" };
    const headers = [];
    for (let ci = 0; ci < maxCols; ci++) headers.push((grid[0][ci] && grid[0][ci].v.trim()) || ("Col" + (ci + 1)));
    const colTypes = {};
    const rows = [];
    for (let r = 1; r < grid.length; r++) {
      const values = {}, meta = {};
      let any = false;
      for (let ci = 0; ci < maxCols; ci++) {
        const hk = headers[ci];
        const cell = grid[r][ci] || { v: "", raw: "", t: "text", fmt: "" };
        values[hk] = cell.v;
        meta[hk] = { raw: cell.raw, t: cell.t, fmt: cell.fmt };
        if (cell.v.trim()) any = true;
        if (cell.t !== "text" && !colTypes[hk]) colTypes[hk] = cell.t;
      }
      if (any) rows.push({ values, meta });
    }
    return { ok: true, headers, colTypes, rows, rowCount: rows.length };
  }

  // ==================== HIDPI KHMER ART CANVAS RENDERER ====================
  const _imgCache = Object.create(null);
  function loadCachedImage(src) {
    if (!src) return Promise.resolve(null);
    if (_imgCache[src]) return _imgCache[src];
    _imgCache[src] = new Promise((resolve) => {
      const img = new Image();
      img.onload = () => resolve(img);
      img.onerror = () => resolve(null);
      img.src = src;
    });
    return _imgCache[src];
  }

  function wrapKhmerLines(ctx, text, maxW) {
    const out = [];
    const paras = String(text || "").split(/\r?\n/);
    for (const para of paras) {
      const words = para.split(/(?<= )|(?= )/);
      let line = "";
      for (const w of words) {
        const test = line + w;
        if (ctx.measureText(test).width > maxW && line.trim()) {
          out.push(line.trim());
          line = w.replace(/^ +/, "");
        } else {
          line = test;
        }
      }
      if (line.trim() || paras.length > 1) out.push(line.trim());
    }
    return out;
  }

  function drawKhmerCornerOrnament(ctx, x, y, size, color, accent, flipX, flipY) {
    ctx.save();
    ctx.translate(x, y);
    ctx.scale(flipX ? -1 : 1, flipY ? -1 : 1);
    ctx.strokeStyle = color;
    ctx.fillStyle = color;
    ctx.lineWidth = Math.max(2, size * 0.045);

    // Traditional Khmer Phnhi Tes scroll motif in corner
    ctx.beginPath();
    ctx.moveTo(0, size * 0.92);
    ctx.bezierCurveTo(size * 0.08, size * 0.35, size * 0.35, size * 0.08, size * 0.92, 0);
    ctx.stroke();

    ctx.beginPath();
    ctx.moveTo(size * 0.14, size * 0.72);
    ctx.bezierCurveTo(size * 0.18, size * 0.36, size * 0.36, size * 0.18, size * 0.72, size * 0.14);
    ctx.stroke();

    // Inner curl petal
    ctx.strokeStyle = accent;
    ctx.lineWidth = Math.max(1.6, size * 0.032);
    ctx.beginPath();
    ctx.arc(size * 0.28, size * 0.28, size * 0.14, 0, Math.PI * 1.65);
    ctx.stroke();

    // Corner lotus diamond
    ctx.fillStyle = accent;
    ctx.beginPath();
    ctx.moveTo(size * 0.12, size * 0.04);
    ctx.lineTo(size * 0.20, size * 0.12);
    ctx.lineTo(size * 0.12, size * 0.20);
    ctx.lineTo(size * 0.04, size * 0.12);
    ctx.closePath();
    ctx.fill();
    ctx.restore();
  }

  function drawOrnateKbachBorder(ctx, W, H, tpl) {
    const pad = Math.round(Math.min(W, H) * 0.035);
    const band = Math.round(Math.min(W, H) * 0.048);

    // Outer double border
    ctx.strokeStyle = tpl.primary;
    ctx.lineWidth = Math.max(3, W * 0.003);
    ctx.strokeRect(pad, pad, W - pad * 2, H - pad * 2);

    ctx.strokeStyle = tpl.secondary;
    ctx.lineWidth = Math.max(1.5, W * 0.0015);
    ctx.strokeRect(pad + band, pad + band, W - (pad + band) * 2, H - (pad + band) * 2);

    // Intricate repeating Khmer wave filigree along all 4 sides
    ctx.save();
    ctx.strokeStyle = tpl.primary;
    ctx.lineWidth = Math.max(1.8, W * 0.0018);
    const step = Math.max(18, Math.round(band * 0.65));
    const drawBandWaves = (x1, y1, x2, y2, horiz) => {
      const len = horiz ? (x2 - x1) : (y2 - y1);
      const count = Math.max(4, Math.floor(len / step));
      const actualStep = len / count;
      for (let i = 0; i < count; i++) {
        ctx.save();
        if (horiz) {
          ctx.translate(x1 + i * actualStep, y1);
        } else {
          ctx.translate(x1, y1 + i * actualStep);
          ctx.rotate(Math.PI / 2);
        }
        const sw = actualStep;
        const sh = band;
        // Scallop scroll arc
        ctx.beginPath();
        ctx.moveTo(0, sh * 0.5);
        ctx.bezierCurveTo(sw * 0.25, sh * 0.08, sw * 0.75, sh * 0.92, sw, sh * 0.5);
        ctx.stroke();
        ctx.beginPath();
        ctx.moveTo(0, sh * 0.5);
        ctx.bezierCurveTo(sw * 0.25, sh * 0.92, sw * 0.75, sh * 0.08, sw, sh * 0.5);
        ctx.stroke();
        // Central diamond bead
        ctx.fillStyle = tpl.accent;
        ctx.beginPath();
        ctx.arc(sw * 0.5, sh * 0.5, Math.max(2, sh * 0.09), 0, Math.PI * 2);
        ctx.fill();
        ctx.restore();
      }
    };
    drawBandWaves(pad + band, pad, W - pad - band, pad, true);
    drawBandWaves(pad + band, H - pad - band, W - pad - band, H - pad - band, true);
    drawBandWaves(pad + band, pad + band, pad + band, H - pad - band, false);
    drawBandWaves(W - pad, pad + band, W - pad, H - pad - band, false);
    ctx.restore();

    // 4 ornate corner flourishes
    const cs = band * 1.45;
    drawKhmerCornerOrnament(ctx, pad, pad, cs, tpl.primary, tpl.accent, false, false);
    drawKhmerCornerOrnament(ctx, W - pad, pad, cs, tpl.primary, tpl.accent, true, false);
    drawKhmerCornerOrnament(ctx, pad, H - pad, cs, tpl.primary, tpl.accent, false, true);
    drawKhmerCornerOrnament(ctx, W - pad, H - pad, cs, tpl.primary, tpl.accent, true, true);
  }

  function drawKhmerArchCardFrame(ctx, W, H, tpl) {
    // Exact faithful vector recreation of Image 4: Saffron/Primary outer border + Navy inner pointed bottom Khmer arch!
    ctx.fillStyle = tpl.primary;
    ctx.fillRect(0, 0, W, H);

    const mx = W * 0.068;
    const mt = H * 0.036;
    const mb = H * 0.095;
    const archTipY = H * 0.965;
    const archStartY = H - mb;

    ctx.save();
    ctx.beginPath();
    ctx.moveTo(mx, mt);
    ctx.lineTo(W - mx, mt);
    ctx.lineTo(W - mx, archStartY - H * 0.035);
    // Right Khmer ogee curve to pointed bottom center
    ctx.bezierCurveTo(W - mx, archStartY + H * 0.015, W * 0.72, archStartY + H * 0.005, W * 0.5, archTipY);
    // Left Khmer ogee curve back up
    ctx.bezierCurveTo(W * 0.28, archStartY + H * 0.005, mx, archStartY + H * 0.015, mx, archStartY - H * 0.035);
    ctx.closePath();
    ctx.fillStyle = tpl.bg || "#FFFFFF";
    ctx.fill();
    ctx.lineWidth = Math.max(5, W * 0.014);
    ctx.strokeStyle = tpl.secondary;
    ctx.stroke();
    ctx.restore();
  }

  function drawWatermark(ctx, W, H, tpl, customLogoImg) {
    ctx.save();
    const cx = W * 0.5;
    const cy = H * 0.50;
    const r = Math.min(W, H) * 0.24;
    if (customLogoImg) {
      ctx.globalAlpha = 0.14;
      ctx.drawImage(customLogoImg, cx - r, cy - r, r * 2, r * 2);
      ctx.restore();
      return;
    }
    if (tpl.watermark === "none") { ctx.restore(); return; }

    const wmClr = tpl.watermark === "sealRed" ? "#DC2626" : tpl.primary;
    ctx.globalAlpha = tpl.watermark === "sealRed" ? 0.22 : 0.09;
    ctx.strokeStyle = wmClr;
    ctx.fillStyle = wmClr;

    // Outer scalloped official Khmer seal ring
    ctx.lineWidth = Math.max(3, r * 0.028);
    ctx.beginPath();
    ctx.arc(cx, cy, r, 0, Math.PI * 2);
    ctx.stroke();

    ctx.lineWidth = Math.max(1.5, r * 0.015);
    ctx.beginPath();
    ctx.arc(cx, cy, r * 0.84, 0, Math.PI * 2);
    ctx.stroke();

    // Decorative lotus petals around the ring
    const petals = 24;
    for (let i = 0; i < petals; i++) {
      const ang = (i / petals) * Math.PI * 2;
      const x1 = cx + Math.cos(ang) * r * 0.85;
      const y1 = cy + Math.sin(ang) * r * 0.85;
      const x2 = cx + Math.cos(ang) * r * 0.99;
      const y2 = cy + Math.sin(ang) * r * 0.99;
      ctx.beginPath();
      ctx.moveTo(x1, y1);
      ctx.lineTo(x2, y2);
      ctx.stroke();
    }

    // Center lotus / Angkor spire silhouette
    ctx.beginPath();
    ctx.moveTo(cx, cy - r * 0.52);
    ctx.bezierCurveTo(cx + r * 0.24, cy - r * 0.12, cx + r * 0.30, cy + r * 0.20, cx, cy + r * 0.42);
    ctx.bezierCurveTo(cx - r * 0.30, cy + r * 0.20, cx - r * 0.24, cy - r * 0.12, cx, cy - r * 0.52);
    ctx.stroke();

    ctx.beginPath();
    ctx.arc(cx, cy, r * 0.58, 0, Math.PI * 2);
    ctx.stroke();
    ctx.restore();
  }

  function drawMedalBadge(ctx, x, y, r, style, textVal) {
    if (!style || style === "none") return;
    ctx.save();
    // Ribbon tails
    const ribColor = style === "silver2" ? "#9A3412" : (style === "gold1" ? "#1E3A8A" : "#991B1B");
    ctx.fillStyle = ribColor;
    ctx.beginPath();
    ctx.moveTo(x - r * 0.48, y + r * 0.55);
    ctx.lineTo(x - r * 0.62, y + r * 1.75);
    ctx.lineTo(x - r * 0.25, y + r * 1.45);
    ctx.lineTo(x - r * 0.02, y + r * 1.75);
    ctx.lineTo(x - r * 0.02, y + r * 0.65);
    ctx.closePath();
    ctx.fill();

    ctx.fillStyle = style === "gold1" ? "#B91C1C" : "#B45309";
    ctx.beginPath();
    ctx.moveTo(x + r * 0.02, y + r * 0.65);
    ctx.lineTo(x + r * 0.02, y + r * 1.75);
    ctx.lineTo(x + r * 0.25, y + r * 1.45);
    ctx.lineTo(x + r * 0.62, y + r * 1.75);
    ctx.lineTo(x + r * 0.48, y + r * 0.55);
    ctx.closePath();
    ctx.fill();

    // Scalloped starburst seal
    const spikes = 22;
    const grad = ctx.createRadialGradient(x - r * 0.25, y - r * 0.25, r * 0.1, x, y, r);
    if (style === "silver2") {
      grad.addColorStop(0, "#F8FAFC");
      grad.addColorStop(0.55, "#CBD5E1");
      grad.addColorStop(1, "#64748B");
    } else {
      grad.addColorStop(0, "#FEF3C7");
      grad.addColorStop(0.5, "#EAB308");
      grad.addColorStop(1, "#92400E");
    }
    ctx.fillStyle = grad;
    ctx.beginPath();
    for (let i = 0; i < spikes * 2; i++) {
      const ang = (i * Math.PI) / spikes;
      const rad = i % 2 === 0 ? r : r * 0.85;
      const px = x + Math.cos(ang) * rad;
      const py = y + Math.sin(ang) * rad;
      if (i === 0) ctx.moveTo(px, py); else ctx.lineTo(px, py);
    }
    ctx.closePath();
    ctx.fill();
    ctx.strokeStyle = style === "silver2" ? "#475569" : "#78350F";
    ctx.lineWidth = Math.max(1.5, r * 0.04);
    ctx.stroke();

    // Inner bright disc
    ctx.beginPath();
    ctx.arc(x, y, r * 0.68, 0, Math.PI * 2);
    ctx.fillStyle = style === "silver2" ? "#F1F5F9" : "#FFFBEB";
    ctx.fill();
    ctx.stroke();

    // Center badge text (e.g. A, ១, ២)
    const label = String(textVal || (style === "silver2" ? "២" : style === "gold1" ? "១" : "A")).slice(0, 3);
    ctx.fillStyle = style === "silver2" ? "#1E293B" : "#78350F";
    ctx.font = "bold " + Math.round(r * 0.72) + "px " + FONT_MUOL;
    ctx.textAlign = "center";
    ctx.textBaseline = "middle";
    ctx.fillText(label, x, y + r * 0.04);
    ctx.restore();
  }

  function drawKhmerDivider(ctx, cx, y, width, color) {
    ctx.save();
    ctx.strokeStyle = color;
    ctx.fillStyle = color;
    ctx.lineWidth = Math.max(1.5, width * 0.008);
    ctx.beginPath();
    ctx.moveTo(cx - width * 0.5, y);
    ctx.lineTo(cx - width * 0.12, y);
    ctx.moveTo(cx + width * 0.12, y);
    ctx.lineTo(cx + width * 0.5, y);
    ctx.stroke();
    // Center diamond + side dots
    ctx.beginPath();
    ctx.moveTo(cx, y - 6);
    ctx.lineTo(cx + 10, y);
    ctx.lineTo(cx, y + 6);
    ctx.lineTo(cx - 10, y);
    ctx.closePath();
    ctx.fill();
    ctx.beginPath();
    ctx.arc(cx - 18, y, 2.5, 0, Math.PI * 2);
    ctx.arc(cx + 18, y, 2.5, 0, Math.PI * 2);
    ctx.fill();
    ctx.restore();
  }

  async function renderTemplateToCanvas(canvas, tpl, contentCfg, rowObj, fmtOpts, extraAssets) {
    const isLand = tpl.orientation === "landscape";
    const W = canvas.width || (isLand ? 1400 : 900);
    const H = canvas.height || (isLand ? 990 : 1280);
    if (canvas.width !== W) canvas.width = W;
    if (canvas.height !== H) canvas.height = H;
    const ctx = canvas.getContext("2d");
    const isDark = tpl.frameStyle === 6;
    const fgMain = isDark ? "#F8FAFC" : "#111827";
    const fgMuted = isDark ? "#CBD5E1" : "#374151";

    ctx.clearRect(0, 0, W, H);
    ctx.fillStyle = tpl.bg || "#FFFFFF";
    ctx.fillRect(0, 0, W, H);

    const logoImg = extraAssets && extraAssets.logoDataUrl ? await loadCachedImage(extraAssets.logoDataUrl) : null;
    const stampImg = extraAssets && extraAssets.stampDataUrl ? await loadCachedImage(extraAssets.stampDataUrl) : null;

    // 1. Frame layer
    if (tpl.frameStyle === 2) {
      drawKhmerArchCardFrame(ctx, W, H, tpl);
    } else if (tpl.frameStyle === 1) {
      const p = Math.round(Math.min(W, H) * 0.04);
      ctx.strokeStyle = tpl.primary;
      ctx.lineWidth = Math.max(5, W * 0.005);
      ctx.strokeRect(p, p, W - p * 2, H - p * 2);
      ctx.strokeStyle = tpl.accent;
      ctx.lineWidth = Math.max(2, W * 0.002);
      ctx.strokeRect(p + 12, p + 12, W - (p + 12) * 2, H - (p + 12) * 2);
    } else if (tpl.frameStyle === 3) {
      // Modern Geometric Corner Ribbons
      const p = Math.round(Math.min(W, H) * 0.04);
      ctx.fillStyle = tpl.primary;
      ctx.beginPath(); ctx.moveTo(0, 0); ctx.lineTo(W * 0.22, 0); ctx.lineTo(0, H * 0.22); ctx.closePath(); ctx.fill();
      ctx.beginPath(); ctx.moveTo(W, H); ctx.lineTo(W * 0.78, H); ctx.lineTo(W, H * 0.78); ctx.closePath(); ctx.fill();
      ctx.fillStyle = tpl.accent;
      ctx.beginPath(); ctx.moveTo(W * 0.22, 0); ctx.lineTo(W * 0.25, 0); ctx.lineTo(0, H * 0.25); ctx.lineTo(0, H * 0.22); ctx.closePath(); ctx.fill();
      ctx.strokeStyle = tpl.secondary;
      ctx.lineWidth = 3;
      ctx.strokeRect(p, p, W - p * 2, H - p * 2);
    } else if (tpl.frameStyle === 6) {
      // Executive Dark-Gold Foil Frame
      const grad = ctx.createLinearGradient(0, 0, W, H);
      grad.addColorStop(0, tpl.bg);
      grad.addColorStop(1, tpl.primary);
      ctx.fillStyle = grad;
      ctx.fillRect(0, 0, W, H);
      const p = Math.round(Math.min(W, H) * 0.045);
      ctx.strokeStyle = tpl.accent;
      ctx.lineWidth = 4;
      ctx.strokeRect(p, p, W - p * 2, H - p * 2);
      ctx.lineWidth = 1.5;
      ctx.strokeRect(p + 12, p + 12, W - (p + 12) * 2, H - (p + 12) * 2);
      drawKhmerCornerOrnament(ctx, p, p, 85, tpl.accent, "#FFFFFF", false, false);
      drawKhmerCornerOrnament(ctx, W - p, p, 85, tpl.accent, "#FFFFFF", true, false);
      drawKhmerCornerOrnament(ctx, p, H - p, 85, tpl.accent, "#FFFFFF", false, true);
      drawKhmerCornerOrnament(ctx, W - p, H - p, 85, tpl.accent, "#FFFFFF", true, true);
    } else {
      // Ornate Khmer Kbach / Lotus / Angkor / Scroll frame (matches Image 3 certificates!)
      drawOrnateKbachBorder(ctx, W, H, tpl);
    }

    // 2. Watermark
    drawWatermark(ctx, W, H, tpl, logoImg);

    // Resolve all fields for this row
    const R = (s) => resolvePlaceholders(s, rowObj, fmtOpts);
    const motto1 = R(contentCfg.motto1);
    const motto2 = R(contentCfg.motto2);
    const title = R(contentCfg.title);
    const subtitle = R(contentCfg.subtitle);
    const body = R(contentCfg.body);
    const roleLine = R(contentCfg.roleLine || "");
    let dateLine1 = R(contentCfg.dateLine1 || "");
    let dateLine2 = R(contentCfg.dateLine2 || "");
    if (!fmtOpts || fmtOpts.autoSyncRowDate !== false) {
      const rDt = extractRowIssueDate(rowObj);
      if (rDt) {
        const pair = buildTodayKhmerDateLines(rDt, (fmtOpts && fmtOpts.dateLocation) || "ភ្នំពេញ", tpl.category === "card");
        dateLine1 = pair.dateLine1;
        dateLine2 = pair.dateLine2;
      }
    }
    const signerRole = R(contentCfg.signerRole || "");
    const signerName = R(contentCfg.signerName || "");
    const badgeVal = R(contentCfg.badgeField || "");

    const fontScale = Math.max(0.50, Math.min(1.60, ((fmtOpts && fmtOpts.fontScalePct) || 100) / 100));
    const lineScale = Math.max(0.70, Math.min(1.60, ((fmtOpts && fmtOpts.lineSpacingPct) || 100) / 100));
    const mTop = Math.max(-0.10, Math.min(0.20, ((fmtOpts && fmtOpts.marginTopPct) || 0) / 100));
    const mBot = Math.max(-0.10, Math.min(0.20, ((fmtOpts && fmtOpts.marginBottomPct) || 0) / 100));
    const mLeft = Math.max(-0.05, Math.min(0.20, ((fmtOpts && fmtOpts.marginLeftPct) || 0) / 100));
    const mRight = Math.max(-0.05, Math.min(0.20, ((fmtOpts && fmtOpts.marginRightPct) || 0) / 100));

    const safeTop = H * mTop;
    const safeH = Math.max(H * 0.45, H * (1 - mTop - mBot));
    const baseSide = tpl.category === "card" ? (tpl.frameStyle === 2 ? 0.11 : 0.09) : 0.10;
    const safeLeft = W * Math.max(0.03, baseSide + mLeft);
    const safeRight = W * Math.max(0.03, baseSide + mRight);
    const safeW = Math.max(W * 0.45, W - safeLeft - safeRight);
    const safeCx = safeLeft + safeW * 0.5;

    ctx.textAlign = "center";
    ctx.textBaseline = "middle";

    function drawFittedCanvasLines(textVal, fontFamily, weight, maxPx, minPx, cx, topY, boxW, boxH, maxLines) {
      const s = String(textVal || "").trim();
      if (!s) return;
      const targetMax = Math.max(10, Math.round(maxPx * fontScale));
      const lo = Math.max(9, Math.round(minPx * Math.min(1, fontScale)));
      let sz = targetMax;
      let chosenLines = [s];
      while (sz >= lo) {
        ctx.font = (weight ? (weight + " ") : "") + sz + "px " + fontFamily;
        const lns = wrapKhmerLines(ctx, s, boxW);
        const lineH = sz * 1.44 * lineScale;
        const maxW = lns.reduce((m, ln) => Math.max(m, ctx.measureText(ln).width), 0);
        if (lns.length <= maxLines && lns.length * lineH <= boxH * 1.06 && maxW <= boxW * 1.02) {
          chosenLines = lns;
          break;
        }
        sz -= Math.max(1, Math.round((targetMax - lo) * 0.09));
        chosenLines = lns.slice(0, maxLines);
      }
      const finalSz = Math.max(lo, sz);
      ctx.font = (weight ? (weight + " ") : "") + finalSz + "px " + fontFamily;
      const lineH = finalSz * 1.42 * lineScale;
      const totalH = chosenLines.length * lineH;
      let y = topY + (boxH - totalH) * 0.5 + lineH * 0.5;
      for (const ln of chosenLines) {
        ctx.fillText(ln, cx, y);
        y += lineH;
      }
    }

    // 3. Layout by Category (User-adjustable Font Scale, Line Spacing & Top/Bottom/Left/Right Margins!)
    if (tpl.category === "card") {
      // Strictly non-overlapping vertical bands + auto-fit Khmer font scaling (Portrait 9x13, A6, PVC & Landscape PVC!)
      const minD = Math.min(safeW / 0.80, safeH);
      ctx.fillStyle = isDark ? tpl.accent : tpl.titleColor;
      drawFittedCanvasLines(motto1, FONT_MUOL, "", minD * 0.056, minD * 0.022, safeCx, safeTop + safeH * 0.060, safeW, safeH * 0.065, 1);
      drawFittedCanvasLines(motto2, FONT_MUOL, "", minD * 0.044, minD * 0.018, safeCx, safeTop + safeH * 0.125, safeW, safeH * 0.055, 1);
      drawKhmerDivider(ctx, safeCx, safeTop + safeH * 0.198, safeW * 0.46, isDark ? tpl.accent : tpl.titleColor);

      ctx.fillStyle = isDark ? "#FFFFFF" : tpl.titleColor;
      drawFittedCanvasLines(title, FONT_MUOL, "", minD * 0.047, minD * 0.018, safeCx, safeTop + safeH * 0.220, safeW, safeH * 0.275, 5);

      ctx.fillStyle = isDark ? "#86EFAC" : (tpl.accent || "#166534");
      drawFittedCanvasLines(subtitle, FONT_MUOL, "", minD * 0.040, minD * 0.016, safeCx, safeTop + safeH * 0.505, safeW, safeH * 0.088, 2);

      ctx.fillStyle = isDark ? "#FFFFFF" : tpl.titleColor;
      drawFittedCanvasLines(body, FONT_MUOL, "", minD * 0.048, minD * 0.018, safeCx, safeTop + safeH * 0.600, safeW, safeH * 0.082, 2);

      if (roleLine) {
        ctx.fillStyle = isDark ? "#FBBF24" : tpl.primary;
        drawFittedCanvasLines(roleLine, FONT_MUOL, "", minD * 0.052, minD * 0.018, safeCx, safeTop + safeH * 0.688, safeW, safeH * 0.078, 1);
      }

      ctx.fillStyle = isDark ? "#E2E8F0" : tpl.secondary;
      drawFittedCanvasLines(dateLine1 + "\n" + dateLine2, FONT_BODY, "bold", minD * 0.031, minD * 0.014, safeCx, safeTop + safeH * 0.778, safeW, safeH * 0.115, 2);
    } else if (tpl.category === "invite") {
      // Portrait Official Invitation / Ceremony Card
      ctx.fillStyle = isDark ? tpl.accent : tpl.primary;
      drawFittedCanvasLines(motto1, FONT_MUOL, "", safeW * 0.052, safeW * 0.022, safeCx, safeTop + safeH * 0.100, safeW, safeH * 0.055, 1);
      drawFittedCanvasLines(motto2, FONT_MUOL, "", safeW * 0.042, safeW * 0.018, safeCx, safeTop + safeH * 0.155, safeW, safeH * 0.048, 1);
      drawKhmerDivider(ctx, safeCx, safeTop + safeH * 0.215, safeW * 0.44, tpl.accent);

      ctx.fillStyle = tpl.titleColor;
      drawFittedCanvasLines(title, FONT_MUOL, "", safeW * 0.082, safeW * 0.030, safeCx, safeTop + safeH * 0.245, safeW, safeH * 0.090, 2);

      ctx.fillStyle = isDark ? "#E2E8F0" : tpl.primary;
      drawFittedCanvasLines(subtitle, FONT_MUOL, "", safeW * 0.044, safeW * 0.018, safeCx, safeTop + safeH * 0.340, safeW, safeH * 0.062, 2);

      ctx.fillStyle = fgMain;
      drawFittedCanvasLines(body, FONT_BODY, "", safeW * 0.038, safeW * 0.016, safeCx, safeTop + safeH * 0.410, safeW * 0.92, safeH * 0.295, 8);

      ctx.fillStyle = fgMuted;
      drawFittedCanvasLines(dateLine1 + "\n" + dateLine2, FONT_BODY, "", safeW * 0.031, safeW * 0.014, safeCx, safeTop + safeH * 0.715, safeW, safeH * 0.090, 2);
      ctx.fillStyle = isDark ? tpl.accent : tpl.primary;
      drawFittedCanvasLines(signerRole, FONT_MUOL, "", safeW * 0.036, safeW * 0.016, safeCx, safeTop + safeH * 0.812, safeW, safeH * 0.048, 1);
      drawFittedCanvasLines(signerName, FONT_MUOL, "", safeW * 0.036, safeW * 0.016, safeCx, safeTop + safeH * 0.862, safeW, safeH * 0.048, 1);
    } else {
      // Landscape Certificate / Diploma (Matches Image 3!)
      ctx.fillStyle = isDark ? tpl.accent : "#1F2937";
      drawFittedCanvasLines(motto1, FONT_MUOL, "", safeH * 0.034, safeH * 0.016, safeCx, safeTop + safeH * 0.115, safeW, safeH * 0.050, 1);
      drawFittedCanvasLines(motto2, FONT_MUOL, "", safeH * 0.028, safeH * 0.014, safeCx, safeTop + safeH * 0.165, safeW, safeH * 0.045, 1);

      // Main Title (បណ្ណសរសើរ / សញ្ញាបត្រ)
      ctx.fillStyle = tpl.titleColor;
      drawFittedCanvasLines(title, FONT_MUOL, "", safeH * 0.072, safeH * 0.028, safeCx, safeTop + safeH * 0.220, safeW, safeH * 0.105, 1);

      // Institution Subtitle
      ctx.fillStyle = isDark ? "#E2E8F0" : "#111827";
      drawFittedCanvasLines(subtitle, FONT_MUOL, "", safeH * 0.035, safeH * 0.016, safeCx, safeTop + safeH * 0.330, safeW, safeH * 0.068, 2);

      // Body Paragraph (Centered multi-line with crisp Khmer typography)
      ctx.fillStyle = fgMain;
      drawFittedCanvasLines(body, FONT_BODY, "", safeH * 0.033, safeH * 0.016, safeCx, safeTop + safeH * 0.405, safeW * 0.94, safeH * 0.255, 5);

      // Bottom-left Medal Badge (Matches Image 3!)
      drawMedalBadge(ctx, safeLeft + safeW * 0.10, safeTop + safeH * 0.745, Math.round(safeH * 0.056), tpl.medal, badgeVal);

      // Bottom-right Date, Stamp & Signatory Block (Matches Image 3!)
      const sx = safeLeft + safeW * 0.77;
      const sBoxW = safeW * 0.44;
      ctx.fillStyle = fgMuted;
      drawFittedCanvasLines(dateLine1 + "\n" + dateLine2, FONT_BODY, "", safeH * 0.023, safeH * 0.012, sx, safeTop + safeH * 0.665, sBoxW, safeH * 0.082, 2);
      ctx.fillStyle = isDark ? tpl.accent : "#111827";
      drawFittedCanvasLines(signerRole, FONT_MUOL, "", safeH * 0.025, safeH * 0.013, sx, safeTop + safeH * 0.752, sBoxW, safeH * 0.044, 1);
      if (stampImg) {
        ctx.save();
        ctx.globalAlpha = 0.82;
        ctx.drawImage(stampImg, sx - safeH * 0.06, safeTop + safeH * 0.76, safeH * 0.12, safeH * 0.12);
        ctx.restore();
      }
      ctx.fillStyle = tpl.titleColor;
      drawFittedCanvasLines(signerName, FONT_MUOL, "", safeH * 0.024, safeH * 0.013, sx, safeTop + safeH * 0.850, sBoxW, safeH * 0.044, 1);
    }
  }

  // ==================== PURE-JS ZIP & BATCH .DOCX GENERATOR (1-500+ PAGES!) ====================
  const CRC_TABLE = (() => {
    const t = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      t[n] = c >>> 0;
    }
    return t;
  })();

  function crc32(u8) {
    let c = 0xFFFFFFFF;
    for (let i = 0; i < u8.length; i++) c = CRC_TABLE[(c ^ u8[i]) & 0xFF] ^ (c >>> 8);
    return (c ^ 0xFFFFFFFF) >>> 0;
  }

  function buildStoredZip(files) {
    const enc = new TextEncoder();
    const parts = [];
    const cds = [];
    let offset = 0;

    for (const f of files) {
      const nameB = enc.encode(f.name);
      const dataB = (f.data instanceof Uint8Array) ? f.data : enc.encode(String(f.data));
      const crc = crc32(dataB);
      const lfh = new Uint8Array(30 + nameB.length);
      const dv = new DataView(lfh.buffer);
      dv.setUint32(0, 0x04034b50, true);
      dv.setUint16(4, 20, true);
      dv.setUint16(8, 0, true); // stored
      dv.setUint32(14, crc, true);
      dv.setUint32(18, dataB.length, true);
      dv.setUint32(22, dataB.length, true);
      dv.setUint16(26, nameB.length, true);
      lfh.set(nameB, 30);
      parts.push(lfh, dataB);

      const cd = new Uint8Array(46 + nameB.length);
      const cdv = new DataView(cd.buffer);
      cdv.setUint32(0, 0x02014b50, true);
      cdv.setUint16(4, 20, true);
      cdv.setUint16(6, 20, true);
      cdv.setUint32(16, crc, true);
      cdv.setUint32(20, dataB.length, true);
      cdv.setUint32(24, dataB.length, true);
      cdv.setUint16(28, nameB.length, true);
      cdv.setUint32(42, offset, true);
      cd.set(nameB, 46);
      cds.push(cd);

      offset += lfh.length + dataB.length;
    }

    const cdStart = offset;
    let cdLen = 0;
    for (const cd of cds) { parts.push(cd); cdLen += cd.length; }
    const eocd = new Uint8Array(22);
    const edv = new DataView(eocd.buffer);
    edv.setUint32(0, 0x06054b50, true);
    edv.setUint16(8, files.length, true);
    edv.setUint16(10, files.length, true);
    edv.setUint32(12, cdLen, true);
    edv.setUint32(16, cdStart, true);
    parts.push(eocd);

    const total = cdStart + cdLen + 22;
    const out = new Uint8Array(total);
    let p = 0;
    for (const chunk of parts) { out.set(chunk, p); p += chunk.length; }
    return out;
  }

  function dataUrlToBytes(dataUrl) {
    const b64 = String(dataUrl).split(",")[1] || "";
    const bin = atob(b64);
    const u8 = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
    return u8;
  }

  function buildDrawingXml(rId, cxEmu, cyEmu, docPrId) {
    return (
      `<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">` +
      `<wp:extent cx="${cxEmu}" cy="${cyEmu}"/>` +
      `<wp:docPr id="${docPrId}" name="MM_${docPrId}"/>` +
      `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">` +
      `<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
      `<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
      `<pic:nvPicPr><pic:cNvPr id="${docPrId}" name="MM_${docPrId}"/><pic:cNvPicPr/></pic:nvPicPr>` +
      `<pic:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
      `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cxEmu}" cy="${cyEmu}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
      `</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>`
    );
  }

  async function buildBatchMergedDocxBlob(tpl, contentCfg, rows, fmtOpts, extraAssets, sizeId, onProgress) {
    const sz = getSizeSpec(sizeId, tpl);
    const isGrid = (sz.cols * sz.rows > 1);
    const isLand = sz.pageLand;
    const canvas = getDomWorkCanvas(sz.pxW, sz.pxH);

    const zipFiles = [];
    const rels = [];
    const bodyParts = [];

    // Page size A4: Portrait 11906x16838 twips, Landscape 16838x11906 twips
    const pgW = isLand ? 16838 : 11906;
    const pgH = isLand ? 11906 : 16838;
    const orientAttr = isLand ? ' w:orient="landscape"' : "";
    const itemCx = Math.round(sz.widthCm * 360000);
    const itemCy = Math.round(sz.heightCm * 360000);

    for (let i = 0; i < rows.length; i++) {
      await renderTemplateToCanvas(canvas, tpl, contentCfg, rows[i], fmtOpts, extraAssets);
      const jpgDataUrl = canvas.toDataURL("image/jpeg", 0.92);
      const imgBytes = dataUrlToBytes(jpgDataUrl);
      const imgName = "media/mm_" + (i + 1) + ".jpg";
      const rId = "rId" + (i + 10);
      zipFiles.push({ name: "word/" + imgName, data: imgBytes });
      rels.push(`<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${imgName}"/>`);
      if (onProgress) onProgress(i + 1, rows.length);
      if (i % 6 === 5) await new Promise((r) => setTimeout(r, 0));
    }

    if (isGrid) {
      const perRow = sz.cols;
      const rowsPerPage = sz.rows;
      const perPage = perRow * rowsPerPage;
      const tblW = isLand ? 15800 : 11100;
      const cellW = Math.floor(tblW / perRow);

      for (let p = 0; p < rows.length; p += perPage) {
        if (p > 0) bodyParts.push(`<w:p><w:r><w:br w:type="page"/></w:r></w:p>`);
        bodyParts.push(`<w:tbl><w:tblPr><w:tblW w:w="${tblW}" w:type="dxa"/><w:jc w:val="center"/><w:tblBorders><w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/><w:insideH w:val="dashed" w:sz="4" w:color="CBD5E1"/><w:insideV w:val="dashed" w:sz="4" w:color="CBD5E1"/></w:tblBorders></w:tblPr>`);
        for (let rr = 0; rr < rowsPerPage; rr++) {
          const rowStart = p + rr * perRow;
          if (rowStart >= rows.length) break;
          bodyParts.push(`<w:tr>`);
          for (let cc = 0; cc < perRow; cc++) {
            const idx = rowStart + cc;
            if (idx < rows.length) {
              const drw = buildDrawingXml("rId" + (idx + 10), itemCx, itemCy, idx + 1);
              bodyParts.push(`<w:tc><w:tcPr><w:tcW w:w="${cellW}" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="40" w:after="40"/></w:pPr><w:r>${drw}</w:r></w:p></w:tc>`);
            } else {
              bodyParts.push(`<w:tc><w:tcPr><w:tcW w:w="${cellW}" w:type="dxa"/></w:tcPr><w:p/></w:tc>`);
            }
          }
          bodyParts.push(`</w:tr>`);
        }
        bodyParts.push(`</w:tbl>`);
      }
    } else {
      for (let i = 0; i < rows.length; i++) {
        if (i > 0) bodyParts.push(`<w:p><w:r><w:br w:type="page"/></w:r></w:p>`);
        const drw = buildDrawingXml("rId" + (i + 10), itemCx, itemCy, i + 1);
        bodyParts.push(`<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="0" w:after="0"/></w:pPr><w:r>${drw}</w:r></w:p>`);
      }
    }

    const docXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ` +
      `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ` +
      `xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">` +
      `<w:body>${bodyParts.join("")}` +
      `<w:sectPr><w:pgSz w:w="${pgW}" w:h="${pgH}"${orientAttr}/><w:pgMar w:top="240" w:right="240" w:bottom="240" w:left="240" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>` +
      `</w:body></w:document>`;

    const contentTypes =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/>` +
      `<Default Extension="jpg" ContentType="image/jpeg"/>` +
      `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
      `</Types>`;

    const rootRels =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>` +
      `</Relationships>`;

    const docRels =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join("")}</Relationships>`;

    zipFiles.push(
      { name: "[Content_Types].xml", data: contentTypes },
      { name: "_rels/.rels", data: rootRels },
      { name: "word/document.xml", data: docXml },
      { name: "word/_rels/document.xml.rels", data: docRels }
    );

    const zipBytes = buildStoredZip(zipFiles);
    return new Blob([zipBytes], { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });
  }

  // Build Flat OPC OOXML for direct insertion into open Word document (up to ~30 pages cleanly inline)
  async function buildFlatOpcForWordInsert(tpl, contentCfg, rows, fmtOpts, extraAssets, sizeId) {
    const sz = getSizeSpec(sizeId, tpl);
    const canvas = getDomWorkCanvas(sz.pxW, sz.pxH);
    const itemCx = Math.round(sz.widthCm * 360000);
    const itemCy = Math.round(sz.heightCm * 360000);
    const rels = [];
    const mediaParts = [];
    const bodyParts = [];

    for (let i = 0; i < rows.length; i++) {
      await renderTemplateToCanvas(canvas, tpl, contentCfg, rows[i], fmtOpts, extraAssets);
      const b64 = canvas.toDataURL("image/jpeg", 0.90).split(",")[1];
      const rId = "rIdMM" + (i + 1);
      const target = "media/mm_" + (i + 1) + ".jpg";
      rels.push(`<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${target}"/>`);
      mediaParts.push(
        `<pkg:part pkg:name="/word/${target}" pkg:contentType="image/jpeg" pkg:compression="store"><pkg:binaryData>${b64}</pkg:binaryData></pkg:part>`
      );
      if (i > 0) bodyParts.push(`<w:p><w:r><w:br w:type="page"/></w:r></w:p>`);
      bodyParts.push(`<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="0" w:after="0"/></w:pPr><w:r>${buildDrawingXml(rId, itemCx, itemCy, i + 1)}</w:r></w:p>`);
    }

    return (
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">` +
      `<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>` +
      `</Relationships></pkg:xmlData></pkg:part>` +
      `<pkg:part pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join("")}</Relationships>` +
      `</pkg:xmlData></pkg:part>` +
      mediaParts.join("") +
      `<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData>` +
      `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ` +
      `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ` +
      `xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">` +
      `<w:body>${bodyParts.join("")}</w:body></w:document>` +
      `</pkg:xmlData></pkg:part></pkg:package>`
    );
  }

  // Build clean print-ready HTML sheet arranged in exact Cambodia A4 grid (cm dimensions) for native macOS browser print!
  function buildPrintHtmlForPages(imgDataUrls, sizeSpec, titleText) {
    const sz = sizeSpec || CAMBODIA_SIZES[0];
    const perPage = Math.max(1, sz.cols * sz.rows);
    const orientCss = sz.pageLand ? "A4 landscape" : "A4 portrait";
    const pagesHtml = [];
    for (let p = 0; p < imgDataUrls.length; p += perPage) {
      const slice = imgDataUrls.slice(p, p + perPage);
      const cells = slice.map((u) =>
        `<div class="cell" style="width:${sz.widthCm}cm;height:${sz.heightCm}cm;"><img src="${u}" alt="Card" /></div>`
      ).join("");
      pagesHtml.push(`<section class="sheet"><div class="grid" style="grid-template-columns:repeat(${sz.cols}, ${sz.widthCm}cm);">${cells}</div></section>`);
    }
    return `<!DOCTYPE html><html lang="km"><head><meta charset="UTF-8"/><title>${String(titleText || "E.C.THOEURN Mail Merge Print").replace(/</g, "&lt;")}</title>` +
      `<style>@page{size:${orientCss};margin:0.4cm;}*{box-sizing:border-box;}body{margin:0;background:#e2e8f0;font-family:"Khmer OS Siemreap",-apple-system,sans-serif;}` +
      `.bar{position:sticky;top:0;background:#0f172a;color:#fff;padding:10px 16px;display:flex;align-items:center;justify-content:space-between;gap:12px;z-index:10;}` +
      `.bar button{background:#2563eb;color:#fff;border:none;border-radius:8px;padding:8px 16px;font-weight:700;cursor:pointer;font-size:13px;font-family:inherit;}` +
      `.sheet{background:#fff;width:${sz.pageLand ? "29.7cm" : "21cm"};min-height:${sz.pageLand ? "20.2cm" : "28.9cm"};margin:14px auto;padding:0.4cm;display:flex;align-items:center;justify-content:center;box-shadow:0 4px 16px rgba(0,0,0,0.15);page-break-after:always;}` +
      `.sheet:last-of-type{page-break-after:auto;}.grid{display:grid;gap:0.2cm;align-items:center;justify-items:center;}` +
      `.cell{border:${perPage > 1 ? "0.5pt dashed #cbd5e1" : "none"};display:flex;align-items:center;justify-content:center;overflow:hidden;}` +
      `.cell img{width:100%;height:100%;object-fit:contain;display:block;}` +
      `@media print{body{background:#fff;}.bar{display:none!important;}.sheet{margin:0;padding:0;box-shadow:none;width:auto;min-height:auto;}}</style>` +
      `</head><body><div class="bar"><div><strong>🖨️ E.C.THOEURN Mail Merge Print — ${imgDataUrls.length} សន្លឹក (${sz.label})</strong></div>` +
      `<button onclick="window.print()">🖨️ បោះពុម្ពឥឡូវនេះ (Print / Save PDF)</button></div>${pagesHtml.join("")}` +
      `<script>window.addEventListener("load",function(){setTimeout(function(){try{window.print();}catch(e){}},350);});<\/script></body></html>`;
  }

  // Merge Excel rows directly into the user's OWN currently open Word document (`«Field»` / `{{Field}}`)!
  function mergeIntoExistingWordOoxml(sourceOoxml, rows, fmtOpts) {
    const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const PKG_NS = "http://schemas.microsoft.com/office/2006/xmlPackage";
    const parser = new DOMParser();
    const doc = parser.parseFromString(sourceOoxml, "application/xml");
    const parts = doc.getElementsByTagNameNS(PKG_NS, "part");
    let body = null;
    for (let i = 0; i < parts.length; i++) {
      if ((parts[i].getAttribute("pkg:name") || parts[i].getAttribute("name")) === "/word/document.xml") {
        body = parts[i].getElementsByTagNameNS(W_NS, "body")[0];
        break;
      }
    }
    if (!body) body = doc.getElementsByTagNameNS(W_NS, "body")[0];
    if (!body || !rows || rows.length === 0) return sourceOoxml;

    const sectPr = Array.from(body.childNodes).find((n) => n.nodeType === 1 && n.localName === "sectPr") || null;
    const templateNodes = Array.from(body.childNodes).filter((n) => n !== sectPr).map((n) => n.cloneNode(true));
    while (body.firstChild) body.removeChild(body.firstChild);

    const replaceInContainer = (container, rowObj) => {
      const paras = Array.from(container.getElementsByTagNameNS(W_NS, "p"));
      if (container.localName === "p") paras.unshift(container);
      for (const p of paras) {
        const ts = Array.from(p.getElementsByTagNameNS(W_NS, "t"));
        if (ts.length === 0) continue;
        // Handle both single-run and split-run placeholders
        const full = ts.map((t) => t.textContent || "").join("");
        if (!/(?:«[^»]+»|\{\{[^}]+\}\}|<<[^>]+>>)/.test(full)) continue;
        const resolved = resolvePlaceholders(full, rowObj, fmtOpts);
        if (resolved !== full) {
          ts[0].textContent = resolved;
          try { ts[0].setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve"); } catch (e) {}
          for (let k = 1; k < ts.length; k++) ts[k].textContent = "";
        }
      }
    };

    for (let r = 0; r < rows.length; r++) {
      if (r > 0) {
        const brP = doc.createElementNS(W_NS, "w:p");
        const brR = doc.createElementNS(W_NS, "w:r");
        const br = doc.createElementNS(W_NS, "w:br");
        br.setAttributeNS(W_NS, "w:type", "page");
        brR.appendChild(br);
        brP.appendChild(brR);
        body.appendChild(brP);
      }
      for (const tn of templateNodes) {
        const clone = tn.cloneNode(true);
        if (clone.nodeType === 1) replaceInContainer(clone, rows[r]);
        body.appendChild(clone);
      }
    }
    if (sectPr) body.appendChild(sectPr);
    return new XMLSerializer().serializeToString(doc);
  }

  global.VthoeurnMailMergeMac = {
    TEMPLATES,
    CAMBODIA_SIZES,
    getSizeSpec,
    defaultSizeForCategory,
    getDomWorkCanvas,
    buildTodayKhmerDateLines,
    buildPrintHtmlForPages,
    isIssueDateCol,
    extractRowIssueDate,
    parseIsoOrFlexibleDate,
    getCategoryDefaults,
    getSampleDataset,
    parseDelimitedText,
    parseExcelFileSmart,
    formatSmartCellValue,
    resolvePlaceholders,
    renderTemplateToCanvas,
    buildBatchMergedDocxBlob,
    buildFlatOpcForWordInsert,
    mergeIntoExistingWordOoxml
  };
})(window);
