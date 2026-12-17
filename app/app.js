/* E.C.THOEURN-Q-FORMAT v39 — iPad, Android Tablet & Mobile Offline PWA Controller */
(function () {
  "use strict";

  const APP_VERSION = 39;
  const MIME_DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
  const MIME_PPTX = "application/vnd.openxmlformats-officedocument.presentationml.presentation";

  // ==================== STATE ====================
  const state = {
    lang: "km",
    thesisPreset: "ume",
    thesisFileBytes: null,
    thesisFileName: "",
    cleanFileBytes: null,
    cleanFileName: "",
    cbAttachBytes: null,
    cbAttachName: "",
    logoL: { dataUrl: "", width: 0, height: 0 },
    logoR: { dataUrl: "", width: 0, height: 0 },
    contentImages: [],
    layoutVariant: 0,
    templateVariant: 0,
    slThemeCat: "all",
    cbCat: "all",
    visCat: "all",
    activeChartSpec: null,
    deferredPrompt: null
  };

  // ==================== I18N ====================
  const I18N = {
    km: {
      brandName: "E.C.THOEURN-Q-FORMAT",
      headerSub: "កម្មវិធី Word & PowerPoint លើ iPad, Android Tablet & ទូរស័ព្ទ — Offline 100% & Auto-Update",
      installBtn: "ដំឡើងលើអេក្រង់ (App)",
      homeBtn: "គេហទំព័រដើម",
      tabThesis: "Format Thesis",
      tabSlides: "Auto Slide AI",
      tabCovers: "77 Coverbooks",
      tabClean: "Clean AI & Math",
      tabVisuals: "212 Visual Pro",
      thesisHeroTitle: "Format Thesis Auto — រៀបចំសារណា A4 ស្វ័យប្រវត្តិ (UME & វេស្ទើន WU)",
      thesisHeroSub: "បញ្ចូលឯកសារ .docx ឬ Paste អត្ថបទ ឬបង្កើតគំរូថ្មី → ទាញយក .docx បើកក្នុង Microsoft Word លើ iPad / Tablet ភ្លាមៗ",
      thesisPresetLbl: "១. ជ្រើសរើសទម្រង់សាកលវិទ្យាល័យ",
      thesisSourceLbl: "២. ប្រភពអត្ថបទ / ឯកសារ (.docx ឬ Paste អត្ថបទ)",
      dropDocxTitle: "ចុចជ្រើសរើស ឬទម្លាក់ឯកសារ .docx / .txt នៅទីនេះ",
      dropDocxSub: "ប្រសិនបើមិនដាក់ឯកសារទេ កម្មវិធីនឹងយកអត្ថបទខាងក្រោម (ឬបង្កើតគំរូសារណាពេញលេញដោយស្វ័យប្រវត្តិ)",
      thesisTextLbl: "ឬ Paste អត្ថបទសារណានៅទីនេះ (ជំពូកទី១, ១.១, ១.១.១... កម្មវិធីចាប់មាតិកាស្វ័យប្រវត្តិ)",
      thesisSettingsLbl: "៣. កំណត់ Header / Footer / លេខទំព័រ & Coverbook",
      btnGenThesis: "បង្កើត & ទាញយក .docx (បើកក្នុង Word)",
      btnShare: "Share / បើកផ្ទាល់",
      slideHeroTitle: "Auto Slide AI & 100 គំរូ Slide ហូលខ្មែរ (.pptx)",
      slideHeroSub: "Copy/Paste អត្ថបទ ឬជ្រើសរើសគំរូ ១០០ ម៉ូដ (៤៦ ស្លាយ/ម៉ូដ) → ទាញយក .pptx បើកក្នុង Microsoft PowerPoint ភ្លាមៗ",
      coverHeroTitle: "គម្រប Coverbook ៧៧ ម៉ូដ — A4 Editable .docx",
      coverHeroSub: "រួមមានគម្របផ្លូវការ UME អនុបណ្ឌិត ២ ទំព័រ, UME បរិញ្ញាបត្រ ២ ទំព័រ, សាកលវិទ្យាល័យ វេស្ទើន (WU) និងក្បាច់ខ្មែរគ្រប់ប្រភេទ",
      cleanHeroTitle: "Clean AI • Smart Khmer Justify • Math AI • Font Sync (.docx)",
      cleanHeroSub: "សម្អាតអត្ថបទពី ChatGPT / Gemini / PDF, តម្រឹមជួរខ្មែរស្អាត, បម្លែងរូបមន្ត LaTeX ជា Word Equation និងតម្រឹមពុម្ពអក្សរខ្មែរ-អង់គ្លេស",
      visHeroTitle: "212 Visual Pro — Charts (+Excel), SmartArt, Shapes, WordArt & Icons",
      visHeroSub: "ចុចជ្រើសរើសក្រាហ្វិកណាមួយ ដើម្បីកែទិន្នន័យ ឬទាញយកជាឯកសារ .docx Editable ភ្លាមៗ"
    },
    en: {
      brandName: "E.C.THOEURN-Q-FORMAT",
      headerSub: "Word & PowerPoint Suite for iPad, Android Tablet & Mobile — 100% Offline & Auto-Update",
      installBtn: "Install App",
      homeBtn: "Home",
      tabThesis: "Format Thesis",
      tabSlides: "Auto Slide AI",
      tabCovers: "77 Coverbooks",
      tabClean: "Clean AI & Math",
      tabVisuals: "212 Visual Pro",
      thesisHeroTitle: "Format Thesis Auto — A4 Standard (UME & Western University WU)",
      thesisHeroSub: "Upload .docx, paste text, or generate a full template → download .docx & open immediately in Microsoft Word",
      thesisPresetLbl: "1. Select University Standard Preset",
      thesisSourceLbl: "2. Source Document (.docx or Paste Text)",
      dropDocxTitle: "Tap to choose or drop a .docx / .txt file here",
      dropDocxSub: "Leave empty to use the text below, or auto-generate a complete A4 Thesis template",
      thesisTextLbl: "Or paste thesis text here (Chapters, 1.1, 1.1.1... Auto TOC detected)",
      thesisSettingsLbl: "3. Configure Header / Footer / Page Numbers & Coverbook",
      btnGenThesis: "Generate & Download .docx",
      btnShare: "Share / Open in Word",
      slideHeroTitle: "Auto Slide AI & 100 Khmer Hol Slide Themes (.pptx)",
      slideHeroSub: "Paste your text or pick from 100 Khmer themes (46 slides/deck) → download .pptx & open in PowerPoint",
      coverHeroTitle: "77 Editable Coverbooks — Universal A4 .docx",
      coverHeroSub: "Includes Official UME Master's 2-Page, UME Bachelor's 2-Page, Western University (WU) & Khmer Kbach editions",
      cleanHeroTitle: "Clean AI • Smart Khmer Justify • Math AI • Font Sync (.docx)",
      cleanHeroSub: "Clean ChatGPT/Gemini/PDF text, Khmer word-segmented justify, LaTeX → Word OMML equations, and dual-font sync",
      visHeroTitle: "212 Visual Pro — Charts (+Excel), SmartArt, Shapes, WordArt & Icons",
      visHeroSub: "Pick any visual to edit chart data or export an editable .docx immediately"
    }
  };

  function $(id) { return document.getElementById(id); }

  let toastTimer = null;
  function showToast(msg, kind) {
    const el = $("toast");
    if (!el) return;
    el.textContent = msg;
    el.className = "toast show" + (kind ? " " + kind : "");
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => { el.classList.remove("show"); }, 3400);
  }

  function applyLanguage(lang) {
    state.lang = lang === "en" ? "en" : "km";
    const dict = I18N[state.lang];
    document.documentElement.lang = state.lang;
    document.querySelectorAll("[data-i18n]").forEach((el) => {
      const k = el.getAttribute("data-i18n");
      if (dict[k]) el.textContent = dict[k];
    });
    $("btnLangKm").classList.toggle("active", state.lang === "km");
    $("btnLangEn").classList.toggle("active", state.lang === "en");
    try { localStorage.setItem("ect_pwa_lang", state.lang); } catch (_) {}
  }

  function detectDevice() {
    const ua = navigator.userAgent || "";
    const isIpad = /iPad/i.test(ua) || (navigator.platform === "MacIntel" && navigator.maxTouchPoints > 1);
    const isIphone = /iPhone|iPod/i.test(ua);
    const isAndroid = /Android/i.test(ua);
    const isTablet = isIpad || (isAndroid && !/Mobile/i.test(ua));
    let label = "Desktop";
    if (isIpad) label = "iPadOS";
    else if (isIphone) label = "iPhone";
    else if (isTablet) label = "Android Tablet";
    else if (isAndroid) label = "Android";
    else if (/Mac/i.test(ua)) label = "macOS";
    else if (/Win/i.test(ua)) label = "Windows";
    const badge = $("deviceBadge");
    if (badge) badge.textContent = label;
  }

  // ==================== ONLINE / OFFLINE & AUTO-UPDATE ====================
  function updateOnlineBadge(isOn) {
    const badge = $("netBadge");
    const lbl = $("netLabel");
    if (!badge || !lbl) return;
    if (isOn) {
      badge.className = "pill pill-online";
      badge.innerHTML = '<span class="dot dot-on"></span> <span id="netLabel">Online</span>';
    } else {
      badge.className = "pill pill-offline";
      badge.innerHTML = '<span class="dot dot-off"></span> <span id="netLabel">Offline Ready</span>';
    }
  }

  async function probeNetwork() {
    if (!navigator.onLine) {
      updateOnlineBadge(false);
      return false;
    }
    try {
      const res = await fetch("../version.json?t=" + Date.now(), { cache: "no-store" });
      if (res && res.ok) {
        updateOnlineBadge(true);
        const data = await res.json().catch(() => null);
        if (data && data.version && Number(data.version) > APP_VERSION) {
          showToast("មានកំណែថ្មី v" + data.version + "! ចុច ↻ Update ដើម្បីទាញយកភ្លាមៗ", "ok");
        }
        return true;
      }
    } catch (_) {}
    updateOnlineBadge(navigator.onLine);
    return navigator.onLine;
  }

  function registerServiceWorker() {
    if (!("serviceWorker" in navigator)) return;
    navigator.serviceWorker.register("./sw.js", { scope: "./" }).then((reg) => {
      reg.addEventListener("updatefound", () => {
        const nw = reg.installing;
        if (!nw) return;
        nw.addEventListener("statechange", () => {
          if (nw.state === "installed" && navigator.serviceWorker.controller) {
            nw.postMessage({ type: "SKIP_WAITING" });
            showToast("បានទាញយក Update ថ្មីរួចរាល់ — កំពុងផ្ទុកឡើងវិញ...", "ok");
          }
        });
      });
    }).catch(() => {});
  }

  async function forceUpdateApp() {
    showToast("កំពុងពិនិត្យ Update ថ្មី...", "");
    try {
      if ("serviceWorker" in navigator) {
        const reg = await navigator.serviceWorker.getRegistration("./");
        if (reg) await reg.update();
      }
      const res = await fetch("../version.json?t=" + Date.now(), { cache: "no-store" });
      if (res.ok) {
        const meta = await res.json();
        if (meta && Number(meta.version) > APP_VERSION) {
          if ("caches" in window) {
            const keys = await caches.keys();
            await Promise.all(keys.map((k) => caches.delete(k)));
          }
          window.location.reload();
          return;
        }
        showToast("កម្មវិធីរបស់អ្នកគឺជាកំណែថ្មីបំផុត v" + APP_VERSION + " (Offline 100% រួចរាល់!)", "ok");
        return;
      }
    } catch (_) {}
    showToast("កំពុងដំណើរការ Offline 100% (v" + APP_VERSION + ") — នឹង Sync ស្វ័យប្រវត្តិពេលមានអ៊ីនធឺណិត", "ok");
  }

  // ==================== PWA INSTALL MODAL ====================
  function openInstallModal() {
    $("installModal").classList.add("open");
    const btn = $("btnTriggerNativeInstall");
    if (btn) btn.style.display = state.deferredPrompt ? "inline-flex" : "none";
  }
  function closeInstallModal() {
    $("installModal").classList.remove("open");
  }

  // ==================== TAB NAVIGATION ====================
  function switchTab(tabKey) {
    document.querySelectorAll(".nav-tab").forEach((b) => {
      b.classList.toggle("active", b.getAttribute("data-tab") === tabKey);
    });
    document.querySelectorAll(".tab-panel").forEach((p) => {
      p.classList.toggle("active", p.id === "panel-" + tabKey);
    });
    window.scrollTo({ top: 0, behavior: "smooth" });
  }

  // ==================== FILE READING HELPERS ====================
  function readFileAsUint8(file) {
    return new Promise((resolve, reject) => {
      const fr = new FileReader();
      fr.onload = () => resolve(new Uint8Array(fr.result));
      fr.onerror = () => reject(new Error("File read failed"));
      fr.readAsArrayBuffer(file);
    });
  }

  function readFileAsText(file) {
    return new Promise((resolve, reject) => {
      const fr = new FileReader();
      fr.onload = () => resolve(String(fr.result || ""));
      fr.onerror = () => reject(new Error("Text read failed"));
      fr.readAsText(file, "utf-8");
    });
  }

  function readImageWithSize(file) {
    return new Promise((resolve, reject) => {
      const fr = new FileReader();
      fr.onload = () => {
        const dataUrl = String(fr.result || "");
        const img = new Image();
        img.onload = () => resolve({ dataUrl, width: img.naturalWidth || 200, height: img.naturalHeight || 200 });
        img.onerror = () => resolve({ dataUrl, width: 200, height: 200 });
        img.src = dataUrl;
      };
      fr.onerror = () => reject(new Error("Image read failed"));
      fr.readAsDataURL(file);
    });
  }

  function base64ToUint8(b64) {
    const clean = String(b64 || "").replace(/\s+/g, "");
    const bin = atob(clean);
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  }

  function unwrapOoxml(res, fallback) {
    if (typeof res === "string") return res;
    if (res && typeof res.oxml === "string") return res.oxml;
    return fallback;
  }

  function safeFilename(base, ext) {
    const cleaned = String(base || "document")
      .replace(/[\\/:*?"<>|]+/g, "_")
      .replace(/\s+/g, "_")
      .slice(0, 60) || "document";
    return cleaned + ext;
  }

  // ==================== TAB 1: FORMAT THESIS ====================
  const SAMPLE_THESIS_TEXT = [
    "ជំពូកទី១",
    "សេចក្តីផ្តើម",
    "១.១ បុព្វហេតុនៃការស្រាវជ្រាវ",
    "ការសិក្សាស្រាវជ្រាវនេះត្រូវបានរៀបចំឡើងតាមស្ដង់ដារសារណាបញ្ចប់ការសិក្សា ដោយប្រើប្រាស់ទំហំក្រដាស A4 និងពុម្ពអក្សរខ្មែរស្ដង់ដារ។",
    "១.១.១ ចំណោទបញ្ហា",
    "តើការគ្រប់គ្រងប្រព័ន្ធការងារ និងការអនុវត្តបច្ចេកវិទ្យាឌីជីថលមានឥទ្ធិពលយ៉ាងដូចម្តេចចំពោះប្រសិទ្ធភាពការងារ?",
    "១.២ គោលបំណងនៃការស្រាវជ្រាវ",
    "សិក្សាវិភាគពីកត្តាគន្លឹះដែលជំរុញឱ្យមានការរីកចម្រើន និងស្នើដំណោះស្រាយជាក់ស្តែង។",
    "ជំពូកទី២",
    "ទ្រឹស្តី និងការរំលឹកឡើងវិញនូវឯកសារពាក់ព័ន្ធ",
    "២.១ គោលគំនិតទូទៅ",
    "ទ្រឹស្តីពាក់ព័ន្ធនឹងការគ្រប់គ្រង និងការអភិវឌ្ឍធនធានមនុស្ស ត្រូវបានបកស្រាយលម្អិតក្នុងជំពូកនេះ។",
    "ជំពូកទី៣",
    "វិធីសាស្ត្រស្រាវជ្រាវ",
    "៣.១ ការរចនាការស្រាវជ្រាវ និងការប្រមូលទិន្នន័យ",
    "ការប្រមូលទិន្នន័យត្រូវបានអនុវត្តតាមបែបបរិមាណ និងគុណភាព ដោយមានការវិភាគស្ថិតិត្រឹមត្រូវ។",
    "ឯកសារយោង",
    "សារណា និងសៀវភៅគោលគ្រប់គ្រងរដ្ឋបាល និងសេដ្ឋកិច្ច, ភ្នំពេញ, ២០២៦។"
  ].join("\n");

  function setThesisPreset(preset) {
    const isWu = preset === "western";
    state.thesisPreset = isWu ? "western" : "ume";
    $("presetUme").classList.toggle("selected", !isWu);
    $("presetWestern").classList.toggle("selected", isWu);

    if (isWu) {
      $("thTopLeft").value = "សាកលវិទ្យាល័យ វេស្ទើន";
      $("thTopRight").value = "ផ្នែក៖ ............................";
      $("thBottomLeft").value = "ជំនាញ ៖ ............................";
      $("thBottomRight").value = "ទំព័រ";
      $("thTopLinePt").value = "0.75";
      $("thBottomLinePt").value = "0.75";
      $("thCoverAttach").value = "cb_77";
    } else {
      $("thTopLeft").value = "សាកលវិទ្យាល័យគ្រប់គ្រង និងសេដ្ឋកិច្ច";
      $("thTopRight").value = "(ប្រធានបទ)";
      $("thBottomLeft").value = "ចងក្រង និងរៀបរៀងដោយនិស្សិតជំនាន់ទី.....";
      $("thBottomRight").value = "ឯកទេស..........";
      $("thTopLinePt").value = "1";
      $("thBottomLinePt").value = "1";
      $("thCoverAttach").value = "cb_73";
    }
  }

  async function buildThesisDocxResult(overrideOpts) {
    const o = overrideOpts || {};
    const preset = o.universityPreset || state.thesisPreset;
    const topLeft = o.topLeft !== undefined ? o.topLeft : $("thTopLeft").value.trim();
    const topRight = o.topRight !== undefined ? o.topRight : $("thTopRight").value.trim();
    const bottomLeft = o.bottomLeft !== undefined ? o.bottomLeft : $("thBottomLeft").value.trim();
    const bottomRight = o.bottomRight !== undefined ? o.bottomRight : $("thBottomRight").value.trim();
    const pageNumMode = o.pageNumMode || $("thPageNumMode").value || "khmer";
    const topLinePt = parseFloat(o.topLinePt !== undefined ? o.topLinePt : $("thTopLinePt").value);
    const bottomLinePt = parseFloat(o.bottomLinePt !== undefined ? o.bottomLinePt : $("thBottomLinePt").value);
    const coverId = o.coverId !== undefined ? o.coverId : $("thCoverAttach").value;
    const doClean = o.cleanAi !== undefined ? o.cleanAi : $("thOptClean").checked;
    const doMath = o.mathAi !== undefined ? o.mathAi : $("thOptMath").checked;

    let flatOpc = "";
    if (o.docxBytes) {
      flatOpc = await window.VthoeurnDocxBridge.docxBytesToFlatOpc(o.docxBytes);
    } else if (state.thesisFileBytes && !o.rawText) {
      flatOpc = await window.VthoeurnDocxBridge.docxBytesToFlatOpc(state.thesisFileBytes);
    } else {
      const txt = (o.rawText !== undefined ? o.rawText : $("thesisRawText").value).trim() || SAMPLE_THESIS_TEXT;
      flatOpc = window.VthoeurnDocxBridge.plainTextToFlatOpc(txt, {
        khFont: "Khmer OS Siemreap",
        enFont: "Times New Roman",
        sizePt: 12
      });
    }

    if (doClean && window.VthoeurnOoxml.cleanAIOoxml) {
      flatOpc = unwrapOoxml(window.VthoeurnOoxml.cleanAIOoxml(flatOpc), flatOpc);
    }
    if (doMath && window.VthoeurnOoxml.convertMathInOoxml) {
      flatOpc = unwrapOoxml(window.VthoeurnOoxml.convertMathInOoxml(flatOpc), flatOpc);
    }

    const fmtRes = window.VthoeurnOoxml.formatThesisInOoxml(flatOpc, {
      universityPreset: preset,
      topLeft,
      topRight,
      bottomLeft,
      bottomRight,
      pageNumMode,
      topLinePt: isNaN(topLinePt) ? 1 : topLinePt,
      bottomLinePt: isNaN(bottomLinePt) ? 1 : bottomLinePt,
      applyPaperAndMargins: true,
      applyTypography: true,
      applyStructureAndToc: true
    });
    let finalFlat = fmtRes.oxml || flatOpc;

    // Optionally prepend Coverbook
    if (coverId && coverId !== "none" && window.VthoeurnKhmerTemplates) {
      const spec = (window.VthoeurnKhmerTemplates.COVER_BOOKS || []).find((c) => c.id === coverId);
      if (spec) {
        const covFlat = window.VthoeurnKhmerTemplates.buildCoverBookWordOoxml(spec, false, true);
        finalFlat = window.VthoeurnDocxBridge.prependCoverFlatOpcToDocFlatOpc(covFlat, finalFlat);
      }
    }

    const docxBytes = window.VthoeurnDocxBridge.flatOpcToDocxBytes(finalFlat, {
      universityPreset: preset,
      topLeft,
      topRight,
      bottomLeft,
      bottomRight,
      pageNumMode,
      topLinePt: isNaN(topLinePt) ? 1 : topLinePt,
      bottomLinePt: isNaN(bottomLinePt) ? 1 : bottomLinePt
    });

    const fname = safeFilename(
      (preset === "western" ? "Thesis_Western_WU_" : "Thesis_UME_") + (state.thesisFileName ? state.thesisFileName.replace(/\.docx$/i, "") : "A4"),
      ".docx"
    );
    return { bytes: docxBytes, fileName: fname, stats: fmtRes.stats };
  }

  async function handleGenerateThesis(useShare) {
    try {
      showToast("កំពុងរៀបចំ Format Thesis A4 (.docx)...", "");
      const res = await buildThesisDocxResult();
      if (useShare) {
        await window.VthoeurnDocxBridge.shareOrDownloadFile(res.bytes, res.fileName, MIME_DOCX);
      } else {
        window.VthoeurnDocxBridge.downloadBinaryFile(res.bytes, res.fileName, MIME_DOCX);
      }
      const st = res.stats || {};
      $("thesisStatusNote").textContent =
        "បង្កើតជោគជ័យ! ឯកសារ៖ " + res.fileName +
        " • " + Math.round(res.bytes.length / 1024) + " KB" +
        " • ជំពូក៖ " + (st.chapters || 0) + " • ចំណងជើងមាតិកា៖ " + (st.tocEntries || 0) +
        " — បើកក្នុង Microsoft Word ដើម្បីប្រើប្រាស់ភ្លាមៗ!";
      showToast("ទាញយក " + res.fileName + " ជោគជ័យ!", "ok");
    } catch (err) {
      console.error(err);
      showToast("មានបញ្ហា៖ " + (err && err.message ? err.message : err), "err");
    }
  }

  // ==================== TAB 2: AUTO SLIDE AI & 100 KHMER SLIDES ====================
  const SAMPLE_SLIDE_TEXT = [
    "១. សេចក្តីផ្តើម និងសារៈសំខាន់",
    "- បរិបទនៃការធ្វើបរិវត្តកម្មឌីជីថលក្នុងវិស័យអប់រំ និងរដ្ឋបាលសាធារណៈ",
    "- គោលបំណងសំខាន់ៗនៃការសិក្សាស្រាវជ្រាវប្រចាំឆ្នាំ ២០២៦",
    "- វិសាលភាព និងលទ្ធផលរំពឹងទុកសម្រាប់ស្ថាប័ន",
    "",
    "២. ដំណើរការអនុវត្តគម្រោង (៤ ជំហាន)",
    "ជំហានទី១៖ ការវិភាគតម្រូវការ និងកំណត់គោលដៅយុទ្ធសាស្ត្រ",
    "ជំហានទី២៖ ការរចនាប្រព័ន្ធ និងរៀបចំគំរូស្ដង់ដារ",
    "ជំហានទី៣៖ ការអនុវត្តសាកល្បង និងប្រមូលមតិកែលម្អ",
    "ជំហានទី៤៖ ការដាក់ឱ្យប្រើប្រាស់ពេញលេញ និងវាយតម្លៃប្រសិទ្ធភាព",
    "",
    "៣. តួលេខសមិទ្ធផលគន្លឹះ (KPI)",
    "- 95% កាត់បន្ថយពេលវេលារៀបចំឯកសារ និងស្លាយបទបង្ហាញ",
    "- 100% អនុលោមតាមស្ដង់ដារសាកលវិទ្យាល័យ A4 និង 16:9 HD",
    "- 77+ គម្រប Coverbook និង 100 គំរូ Slide ហូលខ្មែរ",
    "- 24/7 ប្រើប្រាស់បាន Offline លើ iPad, Android, Mac និង Windows",
    "",
    "៤. សេចក្តីសន្និដ្ឋាន និងអនុសាសន៍",
    "- ជំរុញការបណ្តុះបណ្តាលជំនាញឌីជីថលដល់និស្សិត និងបុគ្គលិក",
    "- បន្តអភិវឌ្ឍគុណភាព និងស្ដង់ដារឯកសារជាប្រចាំ"
  ].join("\n");

  function renderPwaContentImages() {
    const box = $("slContentImgsList");
    if (!box) return;
    if (!state.contentImages.length) {
      box.innerHTML = '<div style="font-size:0.8rem;color:#64748b;">មិនទាន់មានរូបភាពទេ — ចុច «+ បន្ថែមរូបភាព» ដើម្បីឱ្យ AI គណនាដាក់រូបភាពចូលស្លាយឱ្យត្រូវអត្ថន័យ ជាមួយស៊ុមស្អាត &amp; អត្ថបទបញ្ជាក់ខ្លី!</div>';
      return;
    }
    box.innerHTML = "";
    state.contentImages.forEach((im, idx) => {
      const row = document.createElement("div");
      row.className = "img-upload-row";
      const thumb = document.createElement("img");
      thumb.src = im.dataUrl;
      const inp = document.createElement("input");
      inp.type = "text";
      inp.value = im.caption || "";
      inp.placeholder = "អត្ថបទខ្លីបញ្ជាក់រូបភាព (Caption) & ពាក្យគន្លឹះ...";
      inp.oninput = () => { im.caption = inp.value; };
      const rm = document.createElement("button");
      rm.type = "button";
      rm.className = "mini-btn";
      rm.textContent = "លុប";
      rm.onclick = () => { state.contentImages.splice(idx, 1); renderPwaContentImages(); };
      row.appendChild(thumb);
      row.appendChild(inp);
      row.appendChild(rm);
      box.appendChild(row);
    });
  }

  function collectSlideOpts(overrideOpts) {
    const o = overrideOpts || {};
    const pgMode = o.pageNumStyle !== undefined ? o.pageNumStyle : ($("slPgStyle") ? $("slPgStyle").value : "khmer");
    return {
      organization: o.organization !== undefined ? o.organization : $("slOrg").value.trim(),
      organizationEn: o.organizationEn !== undefined ? o.organizationEn : $("slOrgEn").value.trim(),
      title: o.title !== undefined ? o.title : $("slTitle").value.trim(),
      subtitle: o.subtitle !== undefined ? o.subtitle : $("slSubtitle").value.trim(),
      presenter: o.presenter !== undefined ? o.presenter : $("slPresenter").value.trim(),
      professor: o.professor !== undefined ? o.professor : $("slProfessor").value.trim(),
      degree: o.degree !== undefined ? o.degree : $("slDegree").value.trim(),
      major: o.major !== undefined ? o.major : $("slMajor").value.trim(),
      themeChoice: o.themeChoice !== undefined ? o.themeChoice : $("slThemeChoice").value,
      rawText: o.rawText !== undefined ? o.rawText : $("slRawText").value,
      customHeaderLeft: o.customHeaderLeft !== undefined ? o.customHeaderLeft : ($("slHdrLeft") ? $("slHdrLeft").value.trim() : ""),
      customHeaderRight: o.customHeaderRight !== undefined ? o.customHeaderRight : ($("slHdrRight") ? $("slHdrRight").value.trim() : ""),
      customFooterText: o.customFooterText !== undefined ? o.customFooterText : ($("slFtrText") ? $("slFtrText").value.trim() : ""),
      showHeaderLogo: o.showHeaderLogo !== undefined ? o.showHeaderLogo : ($("slShowHdrLogo") ? $("slShowHdrLogo").checked : true),
      showPageNumbers: o.showPageNumbers !== undefined ? o.showPageNumbers : (pgMode !== "none"),
      pageNumStyle: pgMode === "arabic" ? "arabic" : "khmer",
      headingFont: o.headingFont || ($("slHeadFont") ? $("slHeadFont").value : "Khmer OS Muol Light"),
      headingSize: Number(o.headingSize || ($("slHeadSz") ? $("slHeadSz").value : 12)) || 12,
      bodyFont: o.bodyFont || ($("slBodyFont") ? $("slBodyFont").value : "Khmer OS Siemreap"),
      bodySize: Number(o.bodySize || ($("slBodySz") ? $("slBodySz").value : 11)) || 11,
      showAutoImageFrames: o.showAutoImageFrames !== undefined ? o.showAutoImageFrames : ($("slAutoImgFrames") ? $("slAutoImgFrames").checked : true),
      contentImages: o.contentImages || state.contentImages,
      includeCover: o.includeCover !== undefined ? o.includeCover : $("slIncCover").checked,
      includeAgenda: o.includeAgenda !== undefined ? o.includeAgenda : $("slIncAgenda").checked,
      includeSummary: o.includeSummary !== undefined ? o.includeSummary : $("slIncSummary").checked,
      smartDiagrams: o.smartDiagrams !== undefined ? o.smartDiagrams : $("slSmartDiag").checked,
      layoutVariant: o.layoutVariant !== undefined ? o.layoutVariant : state.layoutVariant,
      templateVariant: o.templateVariant !== undefined ? o.templateVariant : state.templateVariant,
      logoDataUrl: state.logoL.dataUrl || "",
      logoWidth: state.logoL.width || 0,
      logoHeight: state.logoL.height || 0,
      logoRightDataUrl: state.logoR.dataUrl || "",
      logoRightWidth: state.logoR.width || 0,
      logoRightHeight: state.logoR.height || 0
    };
  }

  function refreshSlideAiSummary() {
    if (!window.VthoeurnAutoSlideMac) return;
    const raw = $("slRawText").value.trim();
    const box = $("slAiSummary");
    if (!raw) {
      box.innerHTML = "វាយ ឬ Paste អត្ថបទខាងលើ (ឬចុច <strong>«ដាក់អត្ថបទគំរូសាកល្បង»</strong>) ដើម្បីឱ្យ AI វិភាគចំនួនស្លាយ, ពណ៌ និង SmartArt / Flowchart / KPI ដោយស្វ័យប្រវត្តិ។";
      return;
    }
    const plan = window.VthoeurnAutoSlideMac.analyzeAndPlan(collectSlideOpts());
    const badges = (plan.sections || []).map((s) => s.visualBadge || "Cards").slice(0, 8).join(" • ");
    box.innerHTML =
      "<strong>AI វិភាគរួចរាល់៖</strong> សរុប <strong>" + plan.estimatedTotalSlides + " ស្លាយ</strong>" +
      " • ប្រធានបទ៖ <strong>" + plan.domainLabelKh + "</strong>" +
      " • គំរូពណ៌៖ <strong>" + (plan.themeSpec ? (plan.themeSpec.label || plan.themeSpec.name || "Executive") : "Executive") + "</strong><br/>" +
      "ប្លង់ស្វ័យប្រវត្តិ៖ " + badges;
  }

  async function handleGenerateAutoSlide(useShare) {
    if (!window.VthoeurnAutoSlideMac) return;
    const raw = $("slRawText").value.trim();
    if (!raw) {
      $("slRawText").value = SAMPLE_SLIDE_TEXT;
      refreshSlideAiSummary();
    }
    try {
      showToast("កំពុងបង្កើតស្លាយ Executive AI (.pptx)...", "");
      const opts = collectSlideOpts();
      const res = window.VthoeurnAutoSlideMac.buildAutoSlideDeckPptxBase64(opts);
      const b64 = (typeof res === "string") ? res : (res && res.base64 ? res.base64 : "");
      if (!b64) throw new Error("មិនអាចបង្កើត .pptx បានទេ");
      const bytes = base64ToUint8(b64);
      const plan = window.VthoeurnAutoSlideMac.analyzeAndPlan(opts);
      const totalSlides = (res && res.totalSlides) || plan.estimatedTotalSlides;
      const fname = safeFilename("AutoSlide_" + (plan.presentationTitle || "Deck"), ".pptx");
      if (useShare) {
        await window.VthoeurnDocxBridge.shareOrDownloadFile(bytes, fname, MIME_PPTX);
      } else {
        window.VthoeurnDocxBridge.downloadBinaryFile(bytes, fname, MIME_PPTX);
      }
      showToast("បង្កើត " + fname + " (" + totalSlides + " ស្លាយ, " + Math.round(bytes.length / 1024) + " KB) ជោគជ័យ!", "ok");
    } catch (err) {
      console.error(err);
      showToast("មានបញ្ហាក្នុងការបង្កើតស្លាយ៖ " + (err && err.message ? err.message : err), "err");
    }
  }

  function populateSlideThemeDropdownAndGrid() {
    if (!window.VthoeurnKhmerTemplates) return;
    const themes = window.VthoeurnKhmerTemplates.SLIDE_THEMES || [];
    const sel = $("slThemeChoice");
    if (sel && sel.options.length <= 2) {
      themes.forEach((t, idx) => {
        const opt = document.createElement("option");
        opt.value = t.id;
        opt.textContent = (t.label || t.name || ("Theme " + (idx + 1))) + " (" + t.cat + ")";
        sel.appendChild(opt);
      });
    }

    // Category chips for 100 themes
    const cats = [
      { id: "all", label: "ទាំងអស់ (" + themes.length + ")" },
      { id: "admin", label: "រដ្ឋបាល" },
      { id: "econ", label: "សេដ្ឋកិច្ច" },
      { id: "acad", label: "សិក្សា/អប់រំ" },
      { id: "tech", label: "បច្ចេកវិទ្យា" },
      { id: "royal", label: "រាជវាំង/ប្រពៃណី" },
      { id: "kbach", label: "ក្បាច់ហូលខ្មែរ" }
    ];
    const chipWrap = $("slThemeChips");
    chipWrap.innerHTML = "";
    cats.forEach((c) => {
      const b = document.createElement("button");
      b.type = "button";
      b.className = "chip" + (state.slThemeCat === c.id ? " active" : "");
      b.textContent = c.label;
      b.onclick = () => {
        state.slThemeCat = c.id;
        populateSlideThemeDropdownAndGrid();
      };
      chipWrap.appendChild(b);
    });

    const q = ($("slThemeSearch").value || "").trim().toLowerCase();
    const list = themes.filter((t) => {
      const title = String(t.label || t.name || "");
      if (state.slThemeCat !== "all") {
        const tc = String(t.cat || "").toLowerCase();
        if (state.slThemeCat === "kbach") {
          if (!(t.kbach || /kbach|ហូល|ក្បាច់/i.test(title + " " + tc))) return false;
        } else if (!tc.includes(state.slThemeCat)) {
          return false;
        }
      }
      if (q && !(title.toLowerCase().includes(q) || String(t.id || "").toLowerCase().includes(q) || String(t.cat || "").toLowerCase().includes(q))) {
        return false;
      }
      return true;
    });

    const grid = $("slThemeGrid");
    grid.innerHTML = "";
    list.forEach((t, i) => {
      const card = document.createElement("div");
      card.className = "cat-card";
      const dk = t.dk || "#0d2348";
      const dk2 = t.dk2 || "#12366b";
      const acc = t.acc || "#d4a017";
      const lt = t.lt || "#f8fafc";
      const title = t.label || t.name || t.id;
      card.innerHTML =
        '<div class="cat-preview" style="background:linear-gradient(135deg,' + dk + ' 0%,' + dk2 + ' 100%);">' +
          '<div style="font-size:0.72rem;font-weight:700;opacity:0.9;">#' + (i + 1) + ' • 46 ស្លាយ 16:9</div>' +
          '<div class="cat-swatches">' +
            '<span class="cat-swatch" style="background:' + dk + ';"></span>' +
            '<span class="cat-swatch" style="background:' + acc + ';"></span>' +
            '<span class="cat-swatch" style="background:' + lt + ';"></span>' +
          '</div>' +
        '</div>' +
        '<div class="cat-body">' +
          '<div class="cat-name">' + escapeHtml(title) + '</div>' +
          '<div class="cat-meta">' + escapeHtml(t.cat || "Khmer Hol") + ' • .pptx Editable</div>' +
          '<button type="button" class="cat-btn">ទាញយក .pptx (46 ស្លាយ)</button>' +
        '</div>';
      card.querySelector(".cat-btn").onclick = () => exportKhmerSlideDeck(t);
      grid.appendChild(card);
    });
  }

  function exportKhmerSlideDeck(spec) {
    try {
      const title = spec.label || spec.name || spec.id;
      showToast("កំពុងបង្កើតគំរូ Slide 46 ទំព័រ (" + title + ")...", "");
      const res = window.VthoeurnKhmerTemplates.buildKhmerSlideTemplatePptxBase64(spec, 1, 46);
      const b64 = (typeof res === "string") ? res : (res && res.base64 ? res.base64 : "");
      const bytes = base64ToUint8(b64);
      const fname = safeFilename("KhmerSlide_" + spec.id + "_46p", ".pptx");
      window.VthoeurnDocxBridge.downloadBinaryFile(bytes, fname, MIME_PPTX);
      showToast("ទាញយក " + fname + " (46 ស្លាយ, " + Math.round(bytes.length / 1024) + " KB) ជោគជ័យ!", "ok");
    } catch (err) {
      console.error(err);
      showToast("មានបញ្ហា៖ " + (err && err.message ? err.message : err), "err");
    }
  }

  // ==================== TAB 3: 77 COVERBOOKS ====================
  function renderCoverbooksGrid() {
    if (!window.VthoeurnKhmerTemplates) return;
    const covers = window.VthoeurnKhmerTemplates.COVER_BOOKS || [];
    const cats = [
      { id: "all", label: "ទាំងអស់ (" + covers.length + ")" },
      { id: "featured", label: "★ UME & វេស្ទើន WU" },
      { id: "kbach", label: "ក្បាច់ខ្មែរ (Kbach)" },
      { id: "royal", label: "រាជវាំង / មាស" },
      { id: "classic", label: "បុរាណ / ផ្លូវការ" },
      { id: "modern", label: "ទំនើប / ស្អាត" }
    ];
    const chipWrap = $("cbChips");
    chipWrap.innerHTML = "";
    cats.forEach((c) => {
      const b = document.createElement("button");
      b.type = "button";
      b.className = "chip" + (state.cbCat === c.id ? " active" : "");
      b.textContent = c.label;
      b.onclick = () => { state.cbCat = c.id; renderCoverbooksGrid(); };
      chipWrap.appendChild(b);
    });

    // Sort featured UME & Western WU coverbooks to the top
    const featuredIds = new Set(["cb_73", "cb_76", "cb_77", "cb_74", "cb_75"]);
    const q = ($("cbSearch").value || "").trim().toLowerCase();
    const list = covers.slice().sort((a, b) => {
      const af = featuredIds.has(a.id) ? 0 : 1;
      const bf = featuredIds.has(b.id) ? 0 : 1;
      return af - bf;
    }).filter((c) => {
      const title = c.label || c.name || "";
      const hay = (c.id + " " + title + " " + (c.cat || "") + " " + (c.layout || "")).toLowerCase();
      if (state.cbCat === "featured" && !(featuredIds.has(c.id) || /ume|western|វេស្ទើន|អនុបណ្ឌិត|បរិញ្ញាបត្រ/.test(hay))) return false;
      if (state.cbCat === "kbach" && !/kbach|ivory|temple|palace|ក្បាច់|ប្រាសាទ/.test(hay)) return false;
      if (state.cbCat === "royal" && !/royal|gold|រាជ|មាស/.test(hay)) return false;
      if (state.cbCat === "classic" && !/classic|emerald|navy|official/.test(hay)) return false;
      if (state.cbCat === "modern" && !/modern|clean|minimal|teal|blue/.test(hay)) return false;
      if (q && !hay.includes(q)) return false;
      return true;
    });

    const grid = $("cbGrid");
    grid.innerHTML = "";
    list.forEach((c) => {
      const card = document.createElement("div");
      card.className = "cat-card";
      const title = c.label || c.name || c.id;
      const bg = c.prim || c.bg || c.dk || "#0d2348";
      const borderCol = c.acc || c.border || "#d4a017";
      const txtCol = c.txt || (/^#[def]/i.test(bg) ? "#0d2348" : "#ffffff");
      const isFeat = featuredIds.has(c.id);
      card.innerHTML =
        '<div class="cat-preview cat-preview-cover" style="background:' + bg + ';color:' + txtCol + ';border-bottom:4px solid ' + borderCol + ';">' +
          '<div style="border:2px solid ' + borderCol + ';padding:8px 12px;border-radius:6px;width:86%;">' +
            '<div style="font-size:0.7rem;font-weight:800;">' + (isFeat ? "★ OFFICIAL A4" : "A4 COVERBOOK") + '</div>' +
            '<div style="font-size:0.76rem;font-weight:700;margin-top:2px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">' + escapeHtml(title) + '</div>' +
          '</div>' +
        '</div>' +
        '<div class="cat-body">' +
          '<div class="cat-name">' + escapeHtml(title) + '</div>' +
          '<div class="cat-meta">' + escapeHtml(c.id.toUpperCase()) + ' • ' + escapeHtml(c.cat || "A4 Coverbook") + '</div>' +
          '<button type="button" class="cat-btn">' + (state.cbAttachBytes ? "ភ្ជាប់លើឯកសារ & ទាញយក .docx" : "ទាញយក Coverbook .docx") + '</button>' +
        '</div>';
      card.querySelector(".cat-btn").onclick = () => exportCoverbookDocx(c);
      grid.appendChild(card);
    });
  }

  async function exportCoverbookDocx(spec) {
    try {
      const title = spec.label || spec.name || spec.id;
      showToast("កំពុងបង្កើត Coverbook (" + title + ")...", "");
      const covFlat = window.VthoeurnKhmerTemplates.buildCoverBookWordOoxml(spec, false, true);
      let finalFlat = covFlat;
      if (state.cbAttachBytes) {
        const docFlat = await window.VthoeurnDocxBridge.docxBytesToFlatOpc(state.cbAttachBytes);
        finalFlat = window.VthoeurnDocxBridge.prependCoverFlatOpcToDocFlatOpc(covFlat, docFlat);
      }
      const bytes = window.VthoeurnDocxBridge.flatOpcToDocxBytes(finalFlat);
      const fname = safeFilename("Coverbook_" + spec.id, ".docx");
      window.VthoeurnDocxBridge.downloadBinaryFile(bytes, fname, MIME_DOCX);
      showToast("ទាញយក " + fname + " (" + Math.round(bytes.length / 1024) + " KB) ជោគជ័យ!", "ok");
    } catch (err) {
      console.error(err);
      showToast("មានបញ្ហា៖ " + (err && err.message ? err.message : err), "err");
    }
  }

  // ==================== TAB 4: CLEAN AI • JUSTIFY • MATH AI • FONT SYNC ====================
  async function buildCleanDocxResult(overrideOpts) {
    const o = overrideOpts || {};
    const doClean = o.cleanAi !== undefined ? o.cleanAi : $("clOptCleanAi").checked;
    const doJustify = o.justify !== undefined ? o.justify : $("clOptJustify").checked;
    const doMergePdf = o.mergePdf !== undefined ? o.mergePdf : $("clOptMergePdf").checked;
    const doMath = o.mathAi !== undefined ? o.mathAi : $("clOptMath").checked;
    const doFontSync = o.fontSync !== undefined ? o.fontSync : $("clOptFontSync").checked;
    const doFixTables = o.fixTables !== undefined ? o.fixTables : $("clOptFixTables").checked;
    const khFont = o.khFont || $("clKhFont").value;
    const khSize = parseFloat(o.khSize || $("clKhSize").value) || 12;
    const enFont = o.enFont || $("clEnFont").value;
    const enSize = parseFloat(o.enSize || $("clEnSize").value) || 12;

    let flat = "";
    if (o.docxBytes) {
      flat = await window.VthoeurnDocxBridge.docxBytesToFlatOpc(o.docxBytes);
    } else if (state.cleanFileBytes && !o.rawText) {
      flat = await window.VthoeurnDocxBridge.docxBytesToFlatOpc(state.cleanFileBytes);
    } else {
      let txt = (o.rawText !== undefined ? o.rawText : $("cleanRawText").value).trim();
      if (!txt) throw new Error("សូម Paste អត្ថបទ ឬជ្រើសរើសឯកសារ .docx ជាមុនសិន!");
      if (doMergePdf && window.VthoeurnOoxml.mergePdfBrokenLinesText) {
        txt = window.VthoeurnOoxml.mergePdfBrokenLinesText(txt, doClean);
      } else if (doClean && window.VthoeurnOoxml.cleanAITextString) {
        txt = window.VthoeurnOoxml.cleanAITextString(txt);
      }
      flat = window.VthoeurnDocxBridge.plainTextToFlatOpc(txt, { khFont, enFont, sizePt: khSize });
    }

    if (doClean && window.VthoeurnOoxml.cleanAIOoxml) flat = unwrapOoxml(window.VthoeurnOoxml.cleanAIOoxml(flat), flat);
    if (doMergePdf && window.VthoeurnOoxml.mergeBrokenPdfLinesInOoxml) flat = unwrapOoxml(window.VthoeurnOoxml.mergeBrokenPdfLinesInOoxml(flat), flat);
    if (doMath && window.VthoeurnOoxml.convertMathInOoxml) flat = unwrapOoxml(window.VthoeurnOoxml.convertMathInOoxml(flat), flat);
    if (doJustify && window.VthoeurnOoxml.justifyKhmerOoxml) flat = unwrapOoxml(window.VthoeurnOoxml.justifyKhmerOoxml(flat), flat);
    if (doFontSync && window.VthoeurnOoxml.syncKhmerEnglishFontsInOoxml) {
      flat = unwrapOoxml(window.VthoeurnOoxml.syncKhmerEnglishFontsInOoxml(flat, { khFont, khSize, enFont, enSize }), flat);
    }
    if (doFixTables) {
      if (window.VthoeurnOoxml.fixTablesInOoxml) flat = unwrapOoxml(window.VthoeurnOoxml.fixTablesInOoxml(flat, "fit"), flat);
      if (window.VthoeurnOoxml.fixImagesInOoxml) flat = unwrapOoxml(window.VthoeurnOoxml.fixImagesInOoxml(flat, "center"), flat);
      if (window.VthoeurnOoxml.fixListIndentInOoxml) flat = unwrapOoxml(window.VthoeurnOoxml.fixListIndentInOoxml(flat), flat);
    }

    const bytes = window.VthoeurnDocxBridge.flatOpcToDocxBytes(flat);
    const fname = safeFilename("Cleaned_" + (state.cleanFileName ? state.cleanFileName.replace(/\.docx$/i, "") : "Document"), ".docx");
    return { bytes, fileName: fname, flatOpc: flat };
  }

  async function handleRunCleanDocx() {
    try {
      showToast("កំពុងសម្អាត & រៀបចំឯកសារ .docx...", "");
      const res = await buildCleanDocxResult();
      window.VthoeurnDocxBridge.downloadBinaryFile(res.bytes, res.fileName, MIME_DOCX);
      $("cleanResultNote").textContent = "រួចរាល់! ទាញយក " + res.fileName + " (" + Math.round(res.bytes.length / 1024) + " KB) — បើកក្នុង Microsoft Word ភ្លាមៗ!";
      showToast("ទាញយក " + res.fileName + " ជោគជ័យ!", "ok");
    } catch (err) {
      showToast(err && err.message ? err.message : String(err), "err");
    }
  }

  async function handleCopyCleanText() {
    const raw = $("cleanRawText").value;
    if (!raw.trim()) {
      showToast("សូម Paste អត្ថបទជាមុនសិន!", "err");
      return;
    }
    let out = raw;
    if ($("clOptMergePdf").checked && window.VthoeurnOoxml.mergePdfBrokenLinesText) {
      out = window.VthoeurnOoxml.mergePdfBrokenLinesText(out, $("clOptCleanAi").checked);
    } else if ($("clOptCleanAi").checked && window.VthoeurnOoxml.cleanAITextString) {
      out = window.VthoeurnOoxml.cleanAITextString(out);
    }
    $("cleanRawText").value = out;
    try {
      await navigator.clipboard.writeText(out);
      showToast("បានសម្អាត & Copy អត្ថបទស្អាតរួចរាល់!", "ok");
    } catch (_) {
      showToast("បានសម្អាតអត្ថបទក្នុងប្រអប់រួចរាល់!", "ok");
    }
  }

  // ==================== TAB 5: 212 VISUAL PRO ====================
  function bgrToHexCss(bgr) {
    if (typeof bgr !== "number") return "#0d2348";
    const r = bgr & 0xff, g = (bgr >> 8) & 0xff, b = (bgr >> 16) & 0xff;
    return "#" + [r, g, b].map((x) => x.toString(16).padStart(2, "0")).join("");
  }

  function renderVisualCatalog() {
    if (!window.VthoeurnVisualCatalog) return;
    const items = window.VthoeurnVisualCatalog.ITEMS || [];
    const cats = [
      { id: "all", label: "ទាំងអស់ (" + items.length + ")" },
      { id: "chart", label: "Charts (+Excel)" },
      { id: "smartart", label: "SmartArt / Diagrams" },
      { id: "shape", label: "Shapes / Banners" },
      { id: "wordart", label: "WordArt" },
      { id: "icon", label: "Icons" }
    ];
    const chipWrap = $("visChips");
    chipWrap.innerHTML = "";
    cats.forEach((c) => {
      const b = document.createElement("button");
      b.type = "button";
      b.className = "chip" + (state.visCat === c.id ? " active" : "");
      b.textContent = c.label;
      b.onclick = () => { state.visCat = c.id; renderVisualCatalog(); };
      chipWrap.appendChild(b);
    });

    const q = ($("visSearch").value || "").trim().toLowerCase();
    const list = items.filter((it) => {
      if (state.visCat !== "all" && it.kind !== state.visCat) return false;
      if (q && !(String(it.label || "").toLowerCase().includes(q) || String(it.id || "").toLowerCase().includes(q) || String(it.cat || "").toLowerCase().includes(q))) return false;
      return true;
    });

    const grid = $("visGrid");
    grid.innerHTML = "";
    list.forEach((it) => {
      const card = document.createElement("div");
      card.className = "cat-card";
      const c1 = bgrToHexCss(it.c1);
      const c2 = bgrToHexCss(it.c2 || 0x0e99e6);
      const c3 = bgrToHexCss(it.c3 || 0x438d1f);
      card.innerHTML =
        '<div class="cat-preview" style="background:linear-gradient(135deg,' + c1 + ' 0%,' + c2 + ' 100%);height:76px;">' +
          '<div style="font-size:0.7rem;font-weight:800;text-transform:uppercase;opacity:0.9;">' + escapeHtml(it.kind) + '</div>' +
          '<div class="cat-swatches">' +
            '<span class="cat-swatch" style="background:' + c1 + ';"></span>' +
            '<span class="cat-swatch" style="background:' + c2 + ';"></span>' +
            '<span class="cat-swatch" style="background:' + c3 + ';"></span>' +
          '</div>' +
        '</div>' +
        '<div class="cat-body">' +
          '<div class="cat-name">' + escapeHtml(it.label || it.id) + '</div>' +
          '<div class="cat-meta">' + escapeHtml(it.cat || it.kind) + ' • Editable .docx</div>' +
          '<button type="button" class="cat-btn">' + (it.kind === "chart" ? "កែទិន្នន័យ & ទាញយក .docx" : "ទាញយក .docx") + '</button>' +
        '</div>';
      card.querySelector(".cat-btn").onclick = () => {
        if (it.kind === "chart") openChartModal(it);
        else exportNonChartVisualDocx(it);
      };
      grid.appendChild(card);
    });
  }

  function openChartModal(spec) {
    state.activeChartSpec = spec;
    $("chartModalTitle").textContent = "កែទិន្នន័យ៖ " + (spec.label || spec.id);
    $("chTitleInput").value = spec.title || spec.label || "ស្ថិតិលទ្ធផលប្រចាំឆ្នាំ";
    const rows = [
      ["ត្រីមាស ១", 42, 35],
      ["ត្រីមាស ២", 58, 49],
      ["ត្រីមាស ៣", 71, 63],
      ["ត្រីមាស ៤", 88, 79]
    ];
    const tbody = $("chDataRows");
    tbody.innerHTML = "";
    rows.forEach((r) => {
      const tr = document.createElement("tr");
      tr.innerHTML =
        '<td><input class="ch-cat" value="' + escapeHtml(r[0]) + '" /></td>' +
        '<td><input class="ch-v1" type="number" value="' + r[1] + '" /></td>' +
        '<td><input class="ch-v2" type="number" value="' + r[2] + '" /></td>';
      tbody.appendChild(tr);
    });
    $("chartModal").classList.add("open");
  }

  function closeChartModal() {
    $("chartModal").classList.remove("open");
  }

  function exportChartFromModal() {
    if (!state.activeChartSpec || !window.VthoeurnChartEditor) return;
    try {
      const cats = Array.from(document.querySelectorAll("#chDataRows .ch-cat")).map((el) => el.value.trim() || "Item");
      const v1 = Array.from(document.querySelectorAll("#chDataRows .ch-v1")).map((el) => parseFloat(el.value) || 0);
      const v2 = Array.from(document.querySelectorAll("#chDataRows .ch-v2")).map((el) => parseFloat(el.value) || 0);
      const chartData = {
        title: $("chTitleInput").value.trim() || state.activeChartSpec.label || "Chart",
        categories: cats,
        series: [
          { name: $("chSeries1Name").value.trim() || "Series 1", values: v1 },
          { name: $("chSeries2Name").value.trim() || "Series 2", values: v2 }
        ]
      };
      const flat = window.VthoeurnChartEditor.buildWordChartOoxmlWithData(state.activeChartSpec, chartData);
      const bytes = window.VthoeurnDocxBridge.flatOpcToDocxBytes(flat);
      const fname = safeFilename("Chart_" + state.activeChartSpec.id, ".docx");
      window.VthoeurnDocxBridge.downloadBinaryFile(bytes, fname, MIME_DOCX);
      closeChartModal();
      showToast("ទាញយក " + fname + " (Chart + Embedded Excel) ជោគជ័យ!", "ok");
    } catch (err) {
      console.error(err);
      showToast("មានបញ្ហា៖ " + (err && err.message ? err.message : err), "err");
    }
  }

  function exportNonChartVisualDocx(spec) {
    try {
      let flat = null;
      if (spec.kind === "smartart") flat = window.VthoeurnOoxml.buildSmartArtOoxml(spec);
      else if (spec.kind === "shape") flat = window.VthoeurnOoxml.buildShapeOoxml(spec);
      else if (spec.kind === "wordart") flat = window.VthoeurnOoxml.buildEditableWordArtOoxml(spec, spec.label);
      else if (spec.kind === "icon") flat = window.VthoeurnOoxml.buildIconOoxml(spec);
      if (!flat) throw new Error("មិនអាចបង្កើត Visual នេះបានទេ");
      const bytes = window.VthoeurnDocxBridge.flatOpcToDocxBytes(flat);
      const fname = safeFilename("Visual_" + spec.id, ".docx");
      window.VthoeurnDocxBridge.downloadBinaryFile(bytes, fname, MIME_DOCX);
      showToast("ទាញយក " + fname + " ជោគជ័យ!", "ok");
    } catch (err) {
      console.error(err);
      showToast("មានបញ្ហា៖ " + (err && err.message ? err.message : err), "err");
    }
  }

  function escapeHtml(s) {
    return String(s || "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }

  // ==================== WIRE EVENTS ON LOAD ====================
  function init() {
    detectDevice();
    registerServiceWorker();
    updateOnlineBadge(navigator.onLine);
    probeNetwork();

    window.addEventListener("online", () => { updateOnlineBadge(true); probeNetwork(); });
    window.addEventListener("offline", () => { updateOnlineBadge(false); showToast("បានប្ដូរទៅ Offline Mode — មុខងារទាំងអស់នៅដំណើរការ 100%!", "ok"); });

    // Capture Android/Chrome native PWA install event
    window.addEventListener("beforeinstallprompt", (e) => {
      e.preventDefault();
      state.deferredPrompt = e;
    });

    // Restore language
    try {
      const savedLang = localStorage.getItem("ect_pwa_lang");
      if (savedLang) applyLanguage(savedLang);
    } catch (_) {}

    // Header actions
    $("btnLangKm").onclick = () => applyLanguage("km");
    $("btnLangEn").onclick = () => applyLanguage("en");
    $("btnInstallPwa").onclick = openInstallModal;
    $("btnCloseInstallModal").onclick = closeInstallModal;
    $("btnCloseInstallModal2").onclick = closeInstallModal;
    $("btnTriggerNativeInstall").onclick = async () => {
      if (!state.deferredPrompt) return;
      state.deferredPrompt.prompt();
      await state.deferredPrompt.userChoice;
      state.deferredPrompt = null;
      closeInstallModal();
    };
    $("btnCheckUpdate").onclick = forceUpdateApp;

    // Main Tabs
    document.querySelectorAll(".nav-tab").forEach((b) => {
      b.onclick = () => switchTab(b.getAttribute("data-tab"));
    });

    // Tab 1: Format Thesis
    $("presetUme").onclick = () => setThesisPreset("ume");
    $("presetWestern").onclick = () => setThesisPreset("western");
    $("thesisFileInput").onchange = async (e) => {
      const f = e.target.files && e.target.files[0];
      if (!f) return;
      if (/\.docx$/i.test(f.name)) {
        state.thesisFileBytes = await readFileAsUint8(f);
        state.thesisFileName = f.name;
        $("thesisFileChip").innerHTML = '<span class="file-chip">' + escapeHtml(f.name) + ' (' + Math.round(f.size / 1024) + ' KB)</span>';
      } else {
        state.thesisFileBytes = null;
        state.thesisFileName = f.name;
        $("thesisRawText").value = await readFileAsText(f);
        $("thesisFileChip").innerHTML = '<span class="file-chip">' + escapeHtml(f.name) + ' (អានអត្ថបទរួច)</span>';
      }
      showToast("បានផ្ទុកឯកសារ " + f.name, "ok");
    };
    $("btnGenThesis").onclick = () => handleGenerateThesis(false);
    $("btnShareThesis").onclick = () => handleGenerateThesis(true);

    // Tab 2: Auto Slide AI & 100 Themes
    $("subtabSlideAi").onclick = () => {
      $("subtabSlideAi").classList.add("active");
      $("subtabSlideThemes").classList.remove("active");
      $("subpanel-slide-ai").style.display = "block";
      $("subpanel-slide-themes").style.display = "none";
    };
    $("subtabSlideThemes").onclick = () => {
      $("subtabSlideThemes").classList.add("active");
      $("subtabSlideAi").classList.remove("active");
      $("subpanel-slide-ai").style.display = "none";
      $("subpanel-slide-themes").style.display = "block";
    };
    $("btnLoadSampleSlide").onclick = () => {
      $("slRawText").value = SAMPLE_SLIDE_TEXT;
      refreshSlideAiSummary();
      showToast("បានដាក់អត្ថបទគំរូរួចរាល់ — ចុច «បង្កើត & ទាញយក .pptx»!", "ok");
    };
    $("slRawText").addEventListener("input", refreshSlideAiSummary);
    $("slThemeChoice").addEventListener("change", refreshSlideAiSummary);
    $("btnGenAutoSlide").onclick = () => handleGenerateAutoSlide(false);
    $("btnShareAutoSlide").onclick = () => handleGenerateAutoSlide(true);
    $("btnUpdateSlideLayout").onclick = () => {
      state.layoutVariant++;
      $("lblLayoutVar").textContent = "#" + (state.layoutVariant + 1);
      refreshSlideAiSummary();
      handleGenerateAutoSlide(false);
    };
    $("btnUpdateSlideTheme").onclick = () => {
      state.templateVariant++;
      $("lblThemeVar").textContent = "#" + (state.templateVariant + 1);
      refreshSlideAiSummary();
      handleGenerateAutoSlide(false);
    };

    // Dual Logo inputs
    $("slLogoLInput").onchange = async (e) => {
      const f = e.target.files && e.target.files[0];
      if (!f) return;
      state.logoL = await readImageWithSize(f);
      $("slLogoLPreview").src = state.logoL.dataUrl;
      $("slLogoLPreview").style.display = "block";
      $("slLogoLName").textContent = f.name;
    };
    $("slLogoLClear").onclick = () => {
      state.logoL = { dataUrl: "", width: 0, height: 0 };
      $("slLogoLPreview").style.display = "none";
      $("slLogoLName").textContent = "មិនទាន់ជ្រើសរើស";
      $("slLogoLInput").value = "";
    };
    $("slLogoRInput").onchange = async (e) => {
      const f = e.target.files && e.target.files[0];
      if (!f) return;
      state.logoR = await readImageWithSize(f);
      $("slLogoRPreview").src = state.logoR.dataUrl;
      $("slLogoRPreview").style.display = "block";
      $("slLogoRName").textContent = f.name;
    };
    $("slLogoRClear").onclick = () => {
      state.logoR = { dataUrl: "", width: 0, height: 0 };
      $("slLogoRPreview").style.display = "none";
      $("slLogoRName").textContent = "មិនទាន់ជ្រើសរើស";
      $("slLogoRInput").value = "";
    };

    // V38 Smart Content Images Upload
    if ($("slContentImgsInput")) {
      $("slContentImgsInput").onchange = async (e) => {
        const files = Array.from(e.target.files || []);
        for (const f of files) {
          const info = await readImageWithSize(f);
          state.contentImages.push({
            name: f.name,
            dataUrl: info.dataUrl,
            width: info.width,
            height: info.height,
            caption: f.name.replace(/\.[^.]+$/, "").replace(/[_\-]+/g, " "),
            slideIndex: -1
          });
        }
        renderPwaContentImages();
        if (files.length) showToast("បានបន្ថែមរូបភាព " + files.length + " — AI នឹងផ្គូផ្គងចូលស្លាយត្រូវអត្ថន័យ!", "ok");
        e.target.value = "";
      };
    }
    if ($("slContentImgsClear")) {
      $("slContentImgsClear").onclick = () => { state.contentImages = []; renderPwaContentImages(); };
    }

    // V38 Slide Redesign Existing .pptx Upload
    if ($("slRedesignInput")) {
      $("slRedesignInput").onchange = async (e) => {
        const f = e.target.files && e.target.files[0];
        if (!f) return;
        try {
          showToast("កំពុងវិភាគស្លាយចាស់ " + f.name + " ដើម្បី Redesign...", "");
          const bytes = await readFileAsUint8(f);
          const parsed = await window.VthoeurnAutoSlideMac.parsePptxToRedesignDataAsync(bytes);
          if (parsed.title) $("slTitle").value = parsed.title;
          if (parsed.subtitle) $("slSubtitle").value = parsed.subtitle;
          $("slRawText").value = parsed.rawText || "";
          if (parsed.extractedImages && parsed.extractedImages.length) {
            state.contentImages = parsed.extractedImages.slice();
            renderPwaContentImages();
          }
          refreshSlideAiSummary();
          if ($("slRedesignStatus")) {
            $("slRedesignStatus").textContent =
              "Redesign រួចរាល់! ទាញយកបាន " + parsed.slideCount + " ស្លាយ & " +
              (parsed.extractedImages ? parsed.extractedImages.length : 0) + " រូបភាពពី " + f.name +
              " — ចុច «បង្កើត & ទាញយក .pptx» ដើម្បីទទួលស្លាយថ្មីស្អាត!";
          }
          showToast("អានស្លាយចាស់ " + parsed.slideCount + " ទំព័រជោគជ័យ — ចុចបង្កើត .pptx ថ្មី!", "ok");
        } catch (err) {
          console.error(err);
          showToast("មិនអាចអាន .pptx បានទេ៖ " + (err && err.message ? err.message : err), "err");
        }
        e.target.value = "";
      };
    }

    $("slThemeSearch").addEventListener("input", populateSlideThemeDropdownAndGrid);

    // Tab 3: Coverbooks
    $("cbSearch").addEventListener("input", renderCoverbooksGrid);
    $("cbAttachFile").onchange = async (e) => {
      const f = e.target.files && e.target.files[0];
      if (!f) return;
      state.cbAttachBytes = await readFileAsUint8(f);
      state.cbAttachName = f.name;
      $("cbAttachLbl").textContent = "ភ្ជាប់លើ៖ " + f.name;
      $("cbAttachClear").style.display = "inline-flex";
      renderCoverbooksGrid();
      showToast("ជ្រើសគម្រប Coverbook ណាមួយដើម្បីភ្ជាប់លើ " + f.name, "ok");
    };
    $("cbAttachClear").onclick = () => {
      state.cbAttachBytes = null;
      state.cbAttachName = "";
      $("cbAttachLbl").textContent = "ភ្ជាប់លើ .docx មានស្រាប់ (ជម្រើស)";
      $("cbAttachClear").style.display = "none";
      $("cbAttachFile").value = "";
      renderCoverbooksGrid();
    };

    // Tab 4: Clean AI & Math
    $("cleanFileInput").onchange = async (e) => {
      const f = e.target.files && e.target.files[0];
      if (!f) return;
      if (/\.docx$/i.test(f.name)) {
        state.cleanFileBytes = await readFileAsUint8(f);
        state.cleanFileName = f.name;
        $("cleanFileChip").innerHTML = '<span class="file-chip">' + escapeHtml(f.name) + ' (' + Math.round(f.size / 1024) + ' KB)</span>';
      } else {
        state.cleanFileBytes = null;
        state.cleanFileName = f.name;
        $("cleanRawText").value = await readFileAsText(f);
        $("cleanFileChip").innerHTML = '<span class="file-chip">' + escapeHtml(f.name) + ' (អានអត្ថបទរួច)</span>';
      }
    };
    $("btnRunCleanDocx").onclick = handleRunCleanDocx;
    $("btnCopyCleanText").onclick = handleCopyCleanText;

    // Tab 5: Visual Pro
    $("visSearch").addEventListener("input", renderVisualCatalog);
    $("btnCloseChartModal").onclick = closeChartModal;
    $("btnCloseChartModal2").onclick = closeChartModal;
    $("btnExportChartDocx").onclick = exportChartFromModal;

    // Populate catalogs
    populateSlideThemeDropdownAndGrid();
    renderCoverbooksGrid();
    renderVisualCatalog();
  }

  // Programmatic verification bridge (for automated headless browser testing)
  window.VthoeurnPwaTest = {
    buildThesisDocxResult,
    buildCleanDocxResult,
    collectSlideOpts,
    base64ToUint8,
    SAMPLE_THESIS_TEXT,
    SAMPLE_SLIDE_TEXT
  };

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", init);
  } else {
    init();
  }
})();
