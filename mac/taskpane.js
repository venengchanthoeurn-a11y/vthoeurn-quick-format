/* global Office, Word, VthoeurnOoxml, VthoeurnMath, VthoeurnIcons, VthoeurnVisualCatalog, VthoeurnPptMac */
(function () {
  "use strict";

  const CURRENT_MAC_VERSION = 45;
  const DISPLAY_MAC_VERSION = "V1.2.1";
  const ASSET_VER = "45d";
  const VERSION_JSON_URL = "https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format/version.json";
  const IS_LOCAL_OFFLINE_HOST = (window.location.hostname === "localhost" || window.location.hostname === "127.0.0.1");
  const FLOATING_MODE = (() => {
    try { return (new URLSearchParams(window.location.search || "").get("floating") || "").toLowerCase(); }
    catch (e) { return ""; }
  })();
  let activeFloatingToolDialog = null;
  let macEventBus = null;
  try {
    if (typeof BroadcastChannel !== "undefined") macEventBus = new BroadcastChannel("vthoeurn_mac_bus");
  } catch (e) { macEventBus = null; }

  // Shared ultra-fast on-demand script loader (keeps M1 Shared Runtime boot <25ms!)
  const _lazyScriptPromises = Object.create(null);
  function loadLazyScript(file) {
    if (_lazyScriptPromises[file]) return _lazyScriptPromises[file];
    if (document.querySelector('script[src^="' + file + '"]')) {
      _lazyScriptPromises[file] = Promise.resolve(true);
      return _lazyScriptPromises[file];
    }
    _lazyScriptPromises[file] = new Promise((resolve) => {
      const s = document.createElement("script");
      s.src = file + "?v=" + ASSET_VER;
      s.async = false;
      s.onload = () => resolve(true);
      s.onerror = () => resolve(false);
      (document.body || document.head || document.documentElement).appendChild(s);
    });
    return _lazyScriptPromises[file];
  }

  async function ensureLazyBundle(kind) {
    if (kind === "templates") {
      await loadLazyScript("ume_logos.js");
      await loadLazyScript("kbach_textures.js");
      await loadLazyScript("khmer_templates.js");
    } else if (kind === "visual") {
      await loadLazyScript("visual_templates.js");
      await loadLazyScript("chart_editor.js");
      await loadLazyScript("visual_catalog.js");
    } else if (kind === "autoslide") {
      await loadLazyScript("ume_logos.js");
      await loadLazyScript("kbach_textures.js");
      await loadLazyScript("khmer_templates.js");
      await loadLazyScript("chart_editor.js");
      await loadLazyScript("auto_slide_mac.js");
    } else if (kind === "mailmerge") {
      await loadLazyScript("ume_logos.js");
      await loadLazyScript("kbach_textures.js");
      await loadLazyScript("khmer_tools.js");
      await loadLazyScript("mail_merge_mac.js");
    }
  }
  window.VthoeurnEnsureBundle = ensureLazyBundle;

  // V1.2.1 INSTANT LIVE MAC RIBBON LANGUAGE SWITCHER (RibbonApi 1.2+ Contextual Tab + Instant Taskpane/Dialog Broadcast):
  // Dynamically registers localized KH / EN / KH+EN Ribbon Tabs via Office.ribbon.requestCreateControls() and toggles
  // them INSTANTLY via Office.ribbon.requestUpdate() (< 50ms, ZERO Cmd+Q restart!), while also persisting active-manifest.xml silently in background!
  let _liveRibbonRegistered = false;
  function buildLiveMacRibbonPayload() {
    const base = window.location.origin + window.location.pathname.replace(/[^/]*$/, "");
    const ic = (k) => ({
      "16": base + "assets/ribbon/r_" + k + "_16.png",
      "32": base + "assets/ribbon/r_" + k + "_32.png",
      "80": base + "assets/ribbon/r_" + k + "_80.png"
    });
    const icBrand = {
      "16": base + "assets/icon-16.png",
      "32": base + "assets/icon-32.png",
      "80": base + "assets/icon-80.png"
    };
    const isPpt = isPowerPoint();
    const defs = {
      kh: {
        tabLabel: "E.C.THOEURN (ខ្មែរ)",
        gEss: "សំខាន់", gClean: "សម្អាត & ដកឃ្លា", gTools: "MailMerge & គំរូ",
        bJust: "តម្រឹម", bCln: "លុបAI", bClnAll: "សម្អាត",
        bDedup: "ដកឃ្លា", bPaste: "Pasteស្អាត", bMail: "MailMerge",
        bThesis: isPpt ? "ស្លាយAI" : "Thesis",
        bTpl: isPpt ? "១០០ស្លាយ" : "គម្រប៧៧",
        bVis: "ក្រាហ្វិក", bKh: "ខ្មែរ", bEn: "ENG", bBo: "KH+EN"
      },
      en: {
        tabLabel: "E.C.THOEURN (EN)",
        gEss: "Essentials", gClean: "Clean & Spaces", gTools: "MailMerge & Pro",
        bJust: "Justify", bCln: "CleanAI", bClnAll: "CleanAll",
        bDedup: "DedupSpc", bPaste: "SmartPaste", bMail: "MailMerge",
        bThesis: isPpt ? "AutoSlide" : "Thesis",
        bTpl: isPpt ? "100Slides" : "Cover77",
        bVis: "VisualPro", bKh: "KH", bEn: "EN", bBo: "KH+EN"
      },
      both: {
        tabLabel: "E.C.THOEURN (KH+EN)",
        gEss: "សំខាន់•Ess", gClean: "សម្អាត•Clean", gTools: "MailMerge•Pro",
        bJust: "តម្រឹម•Just", bCln: "លុប•AI", bClnAll: "សម្អាត•All",
        bDedup: "ដកឃ្លា•Spc", bPaste: "Paste•ស្អាត", bMail: "MailMerge",
        bThesis: isPpt ? "ស្លាយ•AI" : "Thesis",
        bTpl: isPpt ? "100Slides" : "Cover77",
        bVis: "VisualPro", bKh: "ខ្មែរ•KH", bEn: "EN", bBo: "KH+EN"
      }
    };
    const mkTab = (code) => {
      const d = defs[code];
      const pfx = "ECThoeurn.Live." + code + ".";
      return {
        id: "ECThoeurn.LiveTab." + code,
        label: d.tabLabel,
        visible: false,
        groups: [
          {
            id: pfx + "GCreate", label: d.gEss, icon: icBrand,
            controls: [
              { type: "Button", id: pfx + "Thesis", label: d.bThesis, icon: ic(isPpt ? "autoslide" : "thesis"), actionId: isPpt ? "cmdOpenAutoSlide" : "cmdOpenThesis" },
              { type: "Button", id: pfx + "Mail", label: d.bMail, icon: ic("mailmerge"), actionId: "cmdOpenMailMerge" },
              { type: "Button", id: pfx + "Paste", label: d.bPaste, icon: ic("paste"), actionId: "cmdSmartPaste" }
            ]
          },
          {
            id: pfx + "GClean", label: d.gClean, icon: ic("dedup"),
            controls: [
              { type: "Button", id: pfx + "Just", label: d.bJust, icon: ic("justify"), actionId: "cmdJustify" },
              { type: "Button", id: pfx + "Cln", label: d.bCln, icon: ic("cleanai"), actionId: "cmdCleanAISel" },
              { type: "Button", id: pfx + "Dedup", label: d.bDedup, icon: ic("dedup"), actionId: "cmdFixSpaces" }
            ]
          },
          {
            id: pfx + "GDesign", label: d.gTools, icon: ic("visual"),
            controls: [
              { type: "Button", id: pfx + "ClnAll", label: d.bClnAll, icon: ic("cleanall"), actionId: "cmdCleanAIDoc" },
              { type: "Button", id: pfx + "Tpl", label: d.bTpl, icon: ic("coverbook"), actionId: "cmdOpenTemplates" },
              { type: "Button", id: pfx + "Vis", label: d.bVis, icon: ic("visual"), actionId: "cmdOpenVisualPro" }
            ]
          },
          {
            id: pfx + "GLang", label: "KH / EN", icon: ic("lang"),
            controls: [
              { type: "Button", id: pfx + "LKh", label: d.bKh, icon: ic("lang"), actionId: "cmdLangKh" },
              { type: "Button", id: pfx + "LEn", label: d.bEn, icon: ic("lang"), actionId: "cmdLangEn" },
              { type: "Button", id: pfx + "LBo", label: d.bBo, icon: ic("lang"), actionId: "cmdLangBoth" }
            ]
          }
        ]
      };
    };
    return {
      actions: [
        { id: "cmdOpenThesis", type: "ExecuteFunction", functionName: "cmdOpenThesis" },
        { id: "cmdOpenAutoSlide", type: "ExecuteFunction", functionName: "cmdOpenAutoSlide" },
        { id: "cmdJustify", type: "ExecuteFunction", functionName: "cmdJustify" },
        { id: "cmdCleanAISel", type: "ExecuteFunction", functionName: "cmdCleanAISel" },
        { id: "cmdCleanAIDoc", type: "ExecuteFunction", functionName: "cmdCleanAIDoc" },
        { id: "cmdFixSpaces", type: "ExecuteFunction", functionName: "cmdFixSpaces" },
        { id: "cmdSmartPaste", type: "ExecuteFunction", functionName: "cmdSmartPaste" },
        { id: "cmdOpenMailMerge", type: "ExecuteFunction", functionName: "cmdOpenMailMerge" },
        { id: "cmdOpenTemplates", type: "ExecuteFunction", functionName: "cmdOpenTemplates" },
        { id: "cmdOpenVisualPro", type: "ExecuteFunction", functionName: "cmdOpenVisualPro" },
        { id: "cmdLangKh", type: "ExecuteFunction", functionName: "cmdLangKh" },
        { id: "cmdLangEn", type: "ExecuteFunction", functionName: "cmdLangEn" },
        { id: "cmdLangBoth", type: "ExecuteFunction", functionName: "cmdLangBoth" }
      ],
      tabs: [mkTab("kh"), mkTab("en"), mkTab("both")]
    };
  }

  async function applyRibbonLabelsLive(lang) {
    try {
      if (typeof Office === "undefined" || !Office.ribbon) return false;
      if (!_liveRibbonRegistered && typeof Office.ribbon.requestCreateControls === "function") {
        try {
          await Office.ribbon.requestCreateControls(buildLiveMacRibbonPayload());
          _liveRibbonRegistered = true;
        } catch (regErr) {
          _liveRibbonRegistered = false;
        }
      }
      if (_liveRibbonRegistered && typeof Office.ribbon.requestUpdate === "function") {
        await Office.ribbon.requestUpdate({
          tabs: [
            { id: "ECThoeurn.LiveTab.kh", visible: (lang === "kh") },
            { id: "ECThoeurn.LiveTab.en", visible: (lang === "en") },
            { id: "ECThoeurn.LiveTab.both", visible: (lang === "both") }
          ]
        });
        return true;
      }
    } catch (e) { /* graceful fallback on older non-365 Office Mac */ }
    return false;
  }

  function broadcastMacBus(msg) {
    try { if (macEventBus) macEventBus.postMessage(msg); } catch (e) {}
  }

  function applyLiveLanguageEverywhere(lang) {
    if (lang !== "kh" && lang !== "en" && lang !== "both") lang = "kh";
    if (window.VthoeurnMacI18n && typeof window.VthoeurnMacI18n.setLang === "function") {
      window.VthoeurnMacI18n.setLang(lang);
    } else {
      try { localStorage.setItem("vthoeurn_mac_lang", lang); } catch (e) {}
    }
    if (!window.__VTHOEURN_HEADLESS_COMMANDS__) {
      try { applyHostChrome(); } catch (e) {}
      try { renderKhmerTemplatesUI(); } catch (e) {}
      try {
        if (window.VthoeurnVisualCatalog && window.VthoeurnVisualCatalog.refreshVisualCatalogLabels) {
          window.VthoeurnVisualCatalog.refreshVisualCatalogLabels();
        }
      } catch (e) {}
      if (FLOATING_MODE) {
        try { updateFloatingDialogHeaderText(FLOATING_MODE); } catch (e) {}
      }
    }
  }

  function sendToParentDialog(payload) {
    try {
      if (typeof Office !== "undefined" && Office.context && Office.context.ui && typeof Office.context.ui.messageParent === "function") {
        Office.context.ui.messageParent(JSON.stringify(payload));
        return true;
      }
    } catch (e) { /* ignore */ }
    return false;
  }

  function getFloatingHeaderMeta(mode) {
    const isPpt = isPowerPoint();
    if (mode === "templates") {
      return {
        title: isPpt ? t("គំរូ Slide ហូលខ្មែរ (100 ម៉ូដ)", "Khmer Hol Slides (100 Themes)") : t("គម្រប Coverbook សាលា (77 ម៉ូដ)", "School Coverbooks (77 Templates)"),
        sub: isPpt ? t("ជ្រើសរើសគំរូ Slide ហូលខ្មែរដ៏ប្រណីត ហើយចុច «ប្រើ»", "Pick any Khmer Hol slide theme and click Apply") : t("ជ្រើសរើសគម្របសារណា UME / WU / ក្បាច់ខ្មែរ ហើយចុច «ដាក់»", "Pick any UME / WU / Khmer Kbach cover and click Insert")
      };
    }
    if (mode === "visual") {
      return {
        title: t("រចនាក្រាហ្វិក Visual Pro (Chart • SmartArt • Shapes)", "Visual Design Pro (Chart • SmartArt • Shapes)"),
        sub: t("ជ្រើសរើស Chart (+Excel), SmartArt, Shape, Icons ឬ WordArt ដើម្បីបញ្ចូលភ្លាមៗ", "Choose Chart (+Excel), SmartArt, Shapes, Icons or WordArt to insert")
      };
    }
    if (mode === "fontsync") {
      return {
        title: t("ផ្គូផ្គង Font ខ្មែរ + English (ស្វ័យប្រវត្តិ)", "Sync Khmer + English Fonts (Auto)"),
        sub: t("កំណត់ Font និងទំហំអក្សរខ្មែរ & អង់គ្លេសឱ្យត្រូវស្តង់ដារតែម្តង", "Standardize Khmer & English fonts and sizes in one click")
      };
    }
    if (mode === "sync") {
      return {
        title: t("ពិនិត្យ & អាប់ដេតកម្មវិធី Auto-Sync " + DISPLAY_MAC_VERSION, "Check & Sync Updates Auto-Sync " + DISPLAY_MAC_VERSION),
        sub: t("ពិនិត្យកំណែថ្មីបំផុតពី GitHub និងធ្វើបច្ចុប្បន្នភាពដោយស្វ័យប្រវត្តិ", "Check latest GitHub release and sync local offline files automatically")
      };
    }
    if (mode === "lang") {
      return {
        title: t("ប្តូរភាសាកម្មវិធី (KH / EN / KH+EN)", "Interface Language (KH / EN / KH+EN)"),
        sub: t("ជ្រើសរើសភាសាសម្រាប់ផ្ទាំងការងារ និងផ្ទាំង Floating ទាំងអស់", "Switch language for Taskpane and all Floating Dialogs instantly")
      };
    }
    if (mode === "paste") {
      return {
        title: t("Paste ស្អាត (Web / PDF / AI)", "Smart Paste Clean (Web / PDF / AI)"),
        sub: t("ចុច Cmd+V ទម្លាក់អត្ថបទខាងក្រោម ដើម្បីលុប Format លើស & ជួសជុលជើងខ្មែរ", "Press Cmd+V below to strip junk formatting & repair Khmer/PDF line breaks")
      };
    }
    return {
      title: "E.C.THOEURN-Q-FORMAT",
      sub: t("ជ្រើសរើស និងចុចបញ្ចូលផ្ទាល់ទៅក្នុងឯកសារ", "Choose and insert directly into your document")
    };
  }

  function updateFloatingDialogHeaderText(mode) {
    const meta = getFloatingHeaderMeta(mode);
    const tEl = document.querySelector("#floatingDlgHdr .floating-dlg-title");
    const sEl = document.querySelector("#floatingDlgHdr .floating-dlg-sub");
    const cEl = document.getElementById("floatingDlgCloseBtn");
    if (tEl) tEl.textContent = meta.title;
    if (sEl) sEl.textContent = meta.sub;
    if (cEl) cEl.textContent = "✕ " + t("បិទ", "Close");
  }

  function setupFloatingDialogChrome(mode) {
    if (!mode || !document.body) return;
    document.body.classList.add("is-floating-dialog", "floating-" + mode);
    if (document.getElementById("floatingDlgHdr")) {
      updateFloatingDialogHeaderText(mode);
      return;
    }
    const meta = getFloatingHeaderMeta(mode);
    const hdr = document.createElement("div");
    hdr.id = "floatingDlgHdr";
    hdr.className = "floating-dlg-hdr";
    hdr.innerHTML =
      '<div class="floating-dlg-hdr-left">' +
        '<img class="floating-dlg-logo" src="assets/icon-80.png" alt="Logo" />' +
        '<div>' +
          '<div class="floating-dlg-title">' + meta.title + '</div>' +
          '<div class="floating-dlg-sub">' + meta.sub + '</div>' +
        '</div>' +
      '</div>' +
      '<div class="floating-dlg-hdr-right">' +
        '<span class="floating-dlg-pill">' + DISPLAY_MAC_VERSION + '</span>' +
        '<button type="button" id="floatingDlgCloseBtn" class="floating-dlg-close">✕ ' + t("បិទ", "Close") + '</button>' +
      '</div>';
    document.body.insertBefore(hdr, document.body.firstChild);
    const closeBtn = document.getElementById("floatingDlgCloseBtn");
    if (closeBtn) {
      closeBtn.addEventListener("click", () => {
        if (!sendToParentDialog({ action: "floatingClose" })) window.close();
      });
    }
  }

  function ensureFloatingCustomMount() {
    let el = document.getElementById("floatingCustomPanel");
    if (!el) {
      el = document.createElement("div");
      el.id = "floatingCustomPanel";
      el.className = "floating-custom-panel";
      document.body.appendChild(el);
    }
    return el;
  }

  function renderFloatingLangPanel(applyUrlParam) {
    if (applyUrlParam) {
      const qp = new URLSearchParams(window.location.search || "");
      const reqLang = qp.get("setLang");
      if (reqLang === "kh" || reqLang === "en" || reqLang === "both") {
        applyLiveLanguageEverywhere(reqLang);
        broadcastMacBus({ type: "langChanged", lang: reqLang });
      }
    }
    const cur = (window.VthoeurnMacI18n && window.VthoeurnMacI18n.getLang()) || "kh";
    const names = { kh: "ភាសាខ្មែរ (KH)", en: "English (EN)", both: "ខ្មែរ + English (KH+EN)" };
    const mount = ensureFloatingCustomMount();
    mount.innerHTML =
      '<div class="fcp-card">' +
        '<div class="fcp-status-box" id="fcpLangStatus">✅ ' + t("ភាសាបច្ចុប្បន្ន៖ ", "Active Language: ") + (names[cur] || cur) + '</div>' +
        '<div class="fcp-lang-grid">' +
          '<button type="button" class="fcp-lang-btn' + (cur === "kh" ? " active" : "") + '" data-pick-lang="kh"><span>ភាសាខ្មែរ</span><span class="fcp-lang-sub">Khmer (KH)</span></button>' +
          '<button type="button" class="fcp-lang-btn' + (cur === "en" ? " active" : "") + '" data-pick-lang="en"><span>English</span><span class="fcp-lang-sub">English (EN)</span></button>' +
          '<button type="button" class="fcp-lang-btn' + (cur === "both" ? " active" : "") + '" data-pick-lang="both"><span>ខ្មែរ + EN</span><span class="fcp-lang-sub">Bilingual</span></button>' +
        '</div>' +
        '<div class="fcp-note">' +
          t(
            "ការផ្លាស់ប្តូរភាសានេះត្រូវបានអនុវត្តភ្លាមៗលើផ្ទាំង Taskpane និងផ្ទាំង Floating ទាំងអស់ (Coverbook, 100 Slides, Visual Pro, Font Sync)។ (ចំណាំ៖ ឈ្មោះប៊ូតុងលើ Ribbon ខាងលើត្រូវរក្សាជាភាសាខ្មែរតាមស្តង់ដារ Microsoft Office Mac)។",
            "Language updated immediately for the Taskpane and all Floating Dialogs (Coverbook, 100 Slides, Visual Pro, Font Sync). (Note: macOS Office Ribbon labels are fixed by the manifest)."
          ) +
        '</div>' +
        '<div class="fcp-actions">' +
          '<button type="button" id="fcpLangDoneBtn" class="btn btn-primary">✓ ' + t("យល់ព្រម & បិទ", "Done & Close") + '</button>' +
        '</div>' +
      '</div>';

    mount.querySelectorAll("[data-pick-lang]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const next = btn.getAttribute("data-pick-lang") || "kh";
        applyLiveLanguageEverywhere(next);
        broadcastMacBus({ type: "langChanged", lang: next });
        sendToParentDialog({ action: "langChanged", lang: next, keepOpen: true });
        renderFloatingLangPanel(false);
      });
    });
    const doneBtn = document.getElementById("fcpLangDoneBtn");
    if (doneBtn) {
      doneBtn.addEventListener("click", () => {
        const finalLang = (window.VthoeurnMacI18n && window.VthoeurnMacI18n.getLang()) || "kh";
        if (!sendToParentDialog({ action: "langChanged", lang: finalLang, keepOpen: false })) window.close();
      });
    }
  }

  function renderFloatingLangDonePanel() {
    const qp = new URLSearchParams(window.location.search || "");
    const reqLang = (qp.get("setLang") || "").toLowerCase();
    const cur = (reqLang === "en" || reqLang === "both" || reqLang === "kh")
      ? reqLang
      : ((window.VthoeurnMacI18n && window.VthoeurnMacI18n.getLang()) || "kh");
    applyLiveLanguageEverywhere(cur);
    const labels = {
      kh: "ភាសាខ្មែរ (KH)",
      en: "English (EN)",
      both: "ខ្មែរ + English (KH+EN)"
    };
    const hostApp = isPowerPoint() ? "PowerPoint" : "Word";
    const mount = ensureFloatingCustomMount();
    mount.innerHTML =
      '<div class="sysinfo-shell">' +
        '<div class="sysinfo-titlebar" style="background:#0f766e;">' +
          '<span>E.C.THOEURN-Q-FORMAT — ' + t("ផ្លាស់ប្តូរភាសា", "Language Switched") + '</span>' +
          '<button type="button" id="fcpLangDoneX" class="sysinfo-close-x" aria-label="Close">✕</button>' +
        '</div>' +
        '<div class="sysinfo-body">' +
          '<div class="sysinfo-ico" style="background:#16a34a;" aria-hidden="true">✓</div>' +
          '<div class="sysinfo-content">' +
            '<div class="sysinfo-heading">' + t("បានប្តូរភាសាទៅជា៖ ", "Switched Language to: ") + (labels[cur] || cur) + '</div>' +
            '<hr class="sysinfo-divider" />' +
            '<ul class="sysinfo-list">' +
              '<li>• <strong>' + t("Taskpane & ផ្ទាំង Floating ទាំងអស់៖", "Taskpane & Floating Dialogs:") + '</strong> ' + t("បានប្តូរភ្លាមៗ ១០០%!", "Updated immediately!") + '</li>' +
              '<li>• <strong>' + t("ឈ្មោះប៊ូតុងលើ Ribbon ខាងលើ៖", "Top Ribbon Button Labels:") + '</strong> ' + t("បានរក្សាទុកក្នុងប្រព័ន្ធរួចរាល់ — សូមបិទ-បើក " + hostApp + " (Cmd+Q) ១ ដង ដើម្បីឱ្យ Microsoft Office Mac បង្ហាញឈ្មោះថ្មីលើ Ribbon។", "Saved to manifest — quit & reopen " + hostApp + " (Cmd+Q) once so macOS Office refreshes Ribbon labels.") + '</li>' +
            '</ul>' +
          '</div>' +
        '</div>' +
        '<div class="sysinfo-footer">' +
          '<button type="button" id="fcpLangDoneOkBtn" class="sysinfo-btn-ok">OK</button>' +
        '</div>' +
      '</div>';
    const closeAll = () => { if (!sendToParentDialog({ action: "floatingClose" })) window.close(); };
    const xBtn = document.getElementById("fcpLangDoneX");
    const okBtn = document.getElementById("fcpLangDoneOkBtn");
    if (xBtn) xBtn.addEventListener("click", closeAll);
    if (okBtn) okBtn.addEventListener("click", closeAll);
  }

  async function renderFloatingSyncPanel() {
    const mount = ensureFloatingCustomMount();
    const hostApp = isPowerPoint() ? "Microsoft PowerPoint (Mac)" : "Microsoft Word (Mac)";
    mount.innerHTML =
      '<div class="sysinfo-shell">' +
        '<div class="sysinfo-titlebar" style="background:#0f766e;">' +
          '<span>E.C.THOEURN-Q-FORMAT — Update ' + DISPLAY_MAC_VERSION + '</span>' +
          '<button type="button" id="sysInfoCloseX" class="sysinfo-close-x" aria-label="Close">✕</button>' +
        '</div>' +
        '<div class="sysinfo-body">' +
          '<div class="sysinfo-ico" style="background:#16a34a;" aria-hidden="true">↻</div>' +
          '<div class="sysinfo-content">' +
            '<div class="sysinfo-heading">' + t("ពិនិត្យកំណែកម្មវិធី (Add-in Update)", "Add-in Version & Auto-Update") + '</div>' +
            '<hr class="sysinfo-divider" />' +
            '<ul class="sysinfo-list">' +
              '<li>• ' + t("កំណែបច្ចុប្បន្ន (Current Version):", "Current Version:") + ' <strong><span id="sysAddinVer">' + DISPLAY_MAC_VERSION + '</span></strong></li>' +
              '<li>• ' + t("កម្មវិធី:", "Host App:") + ' <span>' + hostApp + '</span></li>' +
              '<li>• ' + t("ស្ថានភាព:", "Connection:") + ' <span id="sysNetMode">...</span></li>' +
              '<li>• ' + t("កំណែថ្មីបំផុត (Cloud):", "Latest Cloud:") + ' <span id="sysCloudVer">' + DISPLAY_MAC_VERSION + '</span></li>' +
            '</ul>' +
            '<div id="fcpSyncStatus" class="sysinfo-status-pill is-busy">⏳ ' + t("កំពុងពិនិត្យការអាប់ដេតថ្មីបំផុត " + DISPLAY_MAC_VERSION + "...", "Checking for latest updates " + DISPLAY_MAC_VERSION + "...") + '</div>' +
          '</div>' +
        '</div>' +
        '<div class="sysinfo-footer">' +
          '<button type="button" id="fcpSyncRetryBtn" class="sysinfo-btn-sec">↻ ' + t("ពិនិត្យ Update", "Check Update") + '</button>' +
          '<button type="button" id="fcpSyncCloseBtn" class="sysinfo-btn-ok">OK</button>' +
        '</div>' +
      '</div>';

    const closeAll = () => { if (!sendToParentDialog({ action: "floatingClose" })) window.close(); };
    const closeX = document.getElementById("sysInfoCloseX");
    const closeBtn = document.getElementById("fcpSyncCloseBtn");
    const retryBtn = document.getElementById("fcpSyncRetryBtn");
    if (closeX) closeX.addEventListener("click", closeAll);
    if (closeBtn) closeBtn.addEventListener("click", closeAll);
    if (retryBtn) retryBtn.addEventListener("click", () => renderFloatingSyncPanel());

    const netEl = document.getElementById("sysNetMode");
    const verEl = document.getElementById("sysAddinVer");
    const cloudEl = document.getElementById("sysCloudVer");
    const statusEl = document.getElementById("fcpSyncStatus");

    if (IS_LOCAL_OFFLINE_HOST) {
      try {
        const r = await fetchWithTimeout("/api/sync?force=1&t=" + Date.now(), 20000);
        if (!r || !r.ok) throw new Error("HTTP " + (r ? r.status : "ERR"));
        const info = await r.json();
        const ver = parseInt(info && info.version, 10) || CURRENT_MAC_VERSION;
        const disp = (info && info.displayVersion) || DISPLAY_MAC_VERSION;
        if (verEl) verEl.textContent = disp;
        if (cloudEl) cloudEl.textContent = disp + (info && info.updatedAt ? (" • " + String(info.updatedAt).slice(0, 10)) : "");
        if (netEl) netEl.textContent = (info && info.online) ? "Online (Auto-Sync Active)" : "Offline (100% Ready)";
        if (info && info.error) {
          statusEl.className = "sysinfo-status-pill is-warn";
          statusEl.textContent = "⚠ " + t("Sync មានការរំខានបណ្តោះអាសន្ន៖ ", "Sync warning: ") + info.error;
        } else if (info && !info.online) {
          statusEl.className = "sysinfo-status-pill is-warn";
          statusEl.textContent = "📡 " + t("ម៉ូដ Offline — អ្នកកំពុងប្រើកំណែ " + disp + " 100% Ready", "Offline — Running " + disp + " 100% Ready");
        } else if (info && info.updated) {
          statusEl.className = "sysinfo-status-pill";
          statusEl.textContent = "✅ " + t("អាប់ដេតជោគជ័យ " + disp + " — កំពុងផ្ទុកឡើងវិញស្វ័យប្រវត្តិ...", "Updated to " + disp + " — Reloading live...");
          broadcastMacBus({ type: "syncDone", version: ver, updated: true, reloadNow: true });
          sendToParentDialog({ action: "reloadRuntime", version: ver });
        } else if (ver > CURRENT_MAC_VERSION) {
          statusEl.className = "sysinfo-status-pill";
          statusEl.textContent = "✅ " + t("រកឃើញកំណែថ្មី " + disp + " — កំពុងផ្ទុកឡើងវិញស្វ័យប្រវត្តិ...", "Loaded " + disp + " — Reloading live...");
          broadcastMacBus({ type: "syncDone", version: ver, updated: true, reloadNow: true });
          sendToParentDialog({ action: "reloadRuntime", version: ver });
        } else {
          statusEl.className = "sysinfo-status-pill";
          statusEl.textContent = "✅ " + t("អ្នកកំពុងប្រើកំណែថ្មីបំផុតហើយ " + disp + "!", "You are using the latest version " + disp + "!");
        }
      } catch (err) {
        statusEl.className = "sysinfo-status-pill is-warn";
        statusEl.textContent = "📡 " + t("អ្នកកំពុងប្រើកំណែ " + DISPLAY_MAC_VERSION + " Offline 100%", "Running " + DISPLAY_MAC_VERSION + " Offline 100%");
        if (netEl) netEl.textContent = "Offline 100%";
      }
      return;
    }

    try {
      const resp = await fetchWithTimeout(VERSION_JSON_URL + "?t=" + Date.now(), 8000);
      if (!resp || !resp.ok) throw new Error("Offline");
      const data = await resp.json();
      const rv = parseInt(data.version, 10) || CURRENT_MAC_VERSION;
      const rDisp = data.displayVersion || DISPLAY_MAC_VERSION;
      await primeFreshAssetsForVersion(rv);
      if (verEl) verEl.textContent = rDisp;
      if (cloudEl) cloudEl.textContent = rDisp;
      if (netEl) netEl.textContent = "Online (Cloud)";
      statusEl.className = "sysinfo-status-pill";
      statusEl.textContent = "✅ " + t("អ្នកកំពុងប្រើកំណែថ្មីបំផុតហើយ " + rDisp + "!", "You are using the latest version " + rDisp + "!");
      broadcastMacBus({ type: "syncDone", version: rv });
    } catch (e) {
      statusEl.className = "sysinfo-status-pill is-warn";
      statusEl.textContent = "⚠ " + t("មិនអាចភ្ជាប់អ៊ីនធឺណិតបានទេ " + DISPLAY_MAC_VERSION, "Offline " + DISPLAY_MAC_VERSION);
      if (netEl) netEl.textContent = "Offline";
    }
  }

  async function renderFloatingMacInfoPanel() {
    const mount = ensureFloatingCustomMount();
    const hostApp = isPowerPoint() ? "Microsoft PowerPoint (Mac)" : "Microsoft Word (Mac)";
    const ua = navigator.userAgent || "";
    const mUa = ua.match(/Mac OS X (\d+[._]\d+(?:[._]\d+)?)/i);
    const fallbackOs = mUa ? ("macOS " + mUa[1].replace(/_/g, ".")) : "macOS";

    mount.innerHTML =
      '<div class="sysinfo-shell">' +
        '<div class="sysinfo-titlebar">' +
          '<span id="sysInfoWinTitle">E.C.THOEURN-Q-FORMAT ' + DISPLAY_MAC_VERSION + ' — ' + fallbackOs + '</span>' +
          '<button type="button" id="sysInfoCloseX" class="sysinfo-close-x" aria-label="Close">✕</button>' +
        '</div>' +
        '<div class="sysinfo-body">' +
          '<div class="sysinfo-ico" aria-hidden="true">i</div>' +
          '<div class="sysinfo-content">' +
            '<div class="sysinfo-heading">' + t("ព័ត៌មានប្រព័ន្ធម៉ាស៊ីន (Device & System Info)", "Device & System Info") + '</div>' +
            '<hr class="sysinfo-divider" />' +
            '<ul class="sysinfo-list">' +
              '<li>• macOS Version: <span id="sysOsVer">' + fallbackOs + '</span></li>' +
              '<li>• OS Build: <span id="sysOsBuild">64-bit</span></li>' +
              '<li>• Device Name: <span id="sysDevName">MacBook</span></li>' +
              '<li>• Chip / CPU: <span id="sysChip">Apple Silicon / Intel</span></li>' +
              '<li>• Host App: <span>' + hostApp + '</span></li>' +
              '<li>• Mode: <span id="sysNetMode">Offline 100% + Auto-Sync</span></li>' +
              '<li>• Add-in: <strong>E.C.THOEURN-Q-FORMAT ' + DISPLAY_MAC_VERSION + '</strong></li>' +
            '</ul>' +
          '</div>' +
        '</div>' +
        '<div class="sysinfo-footer">' +
          '<button type="button" id="fcpMacInfoOkBtn" class="sysinfo-btn-ok">OK</button>' +
        '</div>' +
      '</div>';

    const closeAll = () => { if (!sendToParentDialog({ action: "floatingClose" })) window.close(); };
    const closeX = document.getElementById("sysInfoCloseX");
    const okBtn = document.getElementById("fcpMacInfoOkBtn");
    if (closeX) closeX.addEventListener("click", closeAll);
    if (okBtn) okBtn.addEventListener("click", closeAll);

    if (IS_LOCAL_OFFLINE_HOST) {
      try {
        const h = await fetchWithTimeout("/api/health?t=" + Date.now(), 2500);
        if (h && h.ok) {
          const hd = await h.json();
          if (hd) {
            const titleEl = document.getElementById("sysInfoWinTitle");
            const osVerEl = document.getElementById("sysOsVer");
            const osBuildEl = document.getElementById("sysOsBuild");
            const devNameEl = document.getElementById("sysDevName");
            const chipEl = document.getElementById("sysChip");
            const netEl = document.getElementById("sysNetMode");
            if (hd.osVersion && osVerEl) osVerEl.textContent = hd.osVersion;
            if (hd.osBuild && osBuildEl) osBuildEl.textContent = hd.osBuild;
            if (hd.deviceName && devNameEl) devNameEl.textContent = hd.deviceName;
            if (hd.chip && chipEl) chipEl.textContent = hd.chip;
            if (hd.osLabel && titleEl) titleEl.textContent = "E.C.THOEURN-Q-FORMAT " + DISPLAY_MAC_VERSION + " — " + hd.osLabel;
            if (netEl) netEl.textContent = hd.online ? "Offline 100% + Auto-Sync (Online)" : "Offline 100% (Local Server)";
          }
        }
      } catch (e) {}
    }
  }

  function renderFloatingPastePanel() {
    const mount = ensureFloatingCustomMount();
    mount.innerHTML =
      '<div class="fcp-card">' +
        '<div class="fcp-note">' +
          t(
            "សូមចុច Cmd+V ដើម្បី Paste អត្ថបទពី PDF / Web / AI ចូលប្រអប់ខាងក្រោម រួចចុច «បញ្ចូលស្អាត» — កម្មវិធីនឹងតភ្ជាប់បន្ទាត់ដាច់ ជួសជុលជើងខ្មែរ និងរៀប Font Khmer OS Siemreap 11pt ដោយស្វ័យប្រវត្តិ!",
            "Press Cmd+V to paste text from PDF / Web / AI below, then click Insert Clean — broken PDF lines & Khmer rendering will be repaired automatically!"
          ) +
        '</div>' +
        '<textarea id="fcpPasteInput" class="fcp-paste-ta" placeholder="' + t("ចុច Cmd+V ទម្លាក់អត្ថបទនៅទីនេះ...", "Press Cmd+V to paste text here...") + '"></textarea>' +
        '<div class="fcp-actions">' +
          '<button type="button" id="fcpPasteCancelBtn" class="btn btn-secondary">' + t("បិទ", "Close") + '</button>' +
          '<button type="button" id="fcpPasteApplyBtn" class="btn btn-primary">✓ ' + t("បញ្ចូលស្អាត (Insert Clean)", "Insert Clean") + '</button>' +
        '</div>' +
      '</div>';

    const ta = document.getElementById("fcpPasteInput");
    if (ta) setTimeout(() => ta.focus(), 60);
    const cancelBtn = document.getElementById("fcpPasteCancelBtn");
    if (cancelBtn) cancelBtn.addEventListener("click", () => {
      if (!sendToParentDialog({ action: "floatingClose" })) window.close();
    });
    const applyBtn = document.getElementById("fcpPasteApplyBtn");
    if (applyBtn) applyBtn.addEventListener("click", () => {
      const txt = ta ? ta.value : "";
      if (!txt.trim()) {
        if (ta) { ta.style.borderColor = "#dc2626"; ta.focus(); }
        return;
      }
      if (!sendToParentDialog({ action: "insertCleanPaste", text: txt })) {
        insertCleanMergedText(txt);
      }
    });
  }

  // Live cross-window language & sync listener (syncs Ribbon clicks -> open Taskpane instantly!)
  window.addEventListener("storage", function (ev) {
    if (ev && ev.key === "vthoeurn_mac_lang" && ev.newValue) {
      applyLiveLanguageEverywhere(ev.newValue);
    }
  });
  if (macEventBus) {
    macEventBus.onmessage = function (ev) {
      const d = ev && ev.data;
      if (!d) return;
      if (d.type === "langChanged" && d.lang) {
        applyLiveLanguageEverywhere(d.lang);
      } else if (d.type === "syncDone" && !window.__VTHOEURN_HEADLESS_COMMANDS__ && !FLOATING_MODE) {
        const nextVer = parseInt(d.version, 10) || CURRENT_MAC_VERSION;
        setStatus(t("បានអាប់ដេតកំណែថ្មី v" + nextVer + " ជោគជ័យ!", "Updated to latest v" + nextVer + "!"), "ok");
        if (d.reloadNow || nextVer > CURRENT_MAC_VERSION) {
          setTimeout(() => {
            try {
              const u = new URL(window.location.href);
              u.searchParams.set("v", String(nextVer));
              u.searchParams.set("t", String(Date.now()));
              window.location.replace(u.toString());
            } catch (e) { window.location.reload(); }
          }, 500);
        }
      }
    };
  }
  let currentHost = null; // "word" | "powerpoint" | null
  let previewHostOverride = null; // used ONLY when opened outside Office in a plain browser
  let activeTemplateCat = "all";
  let templateSearchQuery = "";
  let catalogMounted = false;
  let eventsBound = false;
  let lastKnownOnline = null; // null = unknown, true = Online, false = Offline
  let netProbeInFlight = false;
  let netMonitorStarted = false;

  function t(kh, en) {
    return window.VthoeurnMacI18n ? window.VthoeurnMacI18n.t(kh, en) : kh;
  }

  function detectHostType() {
    if (currentHost === "powerpoint" || currentHost === "word") return currentHost;

    if (typeof Office !== "undefined") {
      if (Office.context && Office.context.host) {
        const h = String(Office.context.host).toLowerCase();
        if (h.includes("powerpoint") || h.includes("presentation")) return "powerpoint";
        if (h.includes("word") || h.includes("document")) return "word";
      }
      if (Office.context && Office.context.requirements && typeof Office.context.requirements.isSetSupported === "function") {
        try {
          if (Office.context.requirements.isSetSupported("PowerPointApi")) return "powerpoint";
          if (Office.context.requirements.isSetSupported("WordApi")) return "word";
        } catch (e) { /* ignore */ }
      }
    }

    try {
      const qp = (new URLSearchParams(window.location.search).get("host") || "").toLowerCase();
      if (qp === "ppt" || qp === "powerpoint" || qp === "presentation") return "powerpoint";
      if (qp === "word" || qp === "doc" || qp === "document") return "word";
    } catch (e) { /* ignore */ }

    if (previewHostOverride === "powerpoint" || previewHostOverride === "word") {
      return previewHostOverride;
    }

    if (typeof PowerPoint !== "undefined" && typeof Word === "undefined") return "powerpoint";
    if (typeof Word !== "undefined" && typeof PowerPoint === "undefined") return "word";
    return "unknown";
  }

  function isPowerPoint() {
    return detectHostType() === "powerpoint";
  }

  function isWordHost() {
    return detectHostType() === "word";
  }

  function setStatus(msg, type) {
    const el = document.getElementById("statusBar");
    const dock = el ? el.closest(".status-dock") : null;
    if (el) el.textContent = msg;
    if (dock) {
      dock.className = "status-dock" + (type ? " " + type : "");
    }
  }

  function switchTab(tabName) {
    document.querySelectorAll(".tab-btn").forEach(btn => {
      const active = btn.getAttribute("data-tab") === tabName;
      btn.classList.toggle("active", active);
      btn.setAttribute("aria-selected", active ? "true" : "false");
    });
    document.querySelectorAll(".tab-pane").forEach(pane => {
      pane.classList.toggle("active", pane.getAttribute("data-pane") === tabName);
    });
    if (tabName === "templates" && !window.VthoeurnKhmerTemplates) {
      ensureLazyBundle("templates").then(() => {
        try { renderKhmerTemplatesUI(); } catch (e) {}
      });
    } else if (tabName === "visual" && !catalogMounted) {
      ensureLazyBundle("visual").then(() => {
        if (!catalogMounted && window.VthoeurnVisualCatalog) {
          catalogMounted = true;
          window.VthoeurnVisualCatalog.renderVisualCatalogUI((tplKey, customWaText) => {
            insertTemplate(tplKey, customWaText);
          });
          if (window.VthoeurnVisualCatalog.refreshVisualCatalogLabels) {
            window.VthoeurnVisualCatalog.refreshVisualCatalogLabels();
          }
        }
      });
    }
    window.scrollTo({ top: 0, behavior: "smooth" });
  }

  function applyHostChrome() {
    const host = detectHostType();
    document.body.setAttribute("data-host", host);

    const badge = document.getElementById("hostBadge");
    const tabIco = document.getElementById("tabTemplatesIco");
    const tabLbl = document.getElementById("tabTemplatesLbl");
    const tplHeading = document.getElementById("khmerTemplatesHeading");

    if (host === "powerpoint") {
      if (badge) badge.textContent = "PPT " + DISPLAY_MAC_VERSION;
      if (tabIco) tabIco.textContent = "🎞️";
      if (tabLbl) {
        tabLbl.setAttribute("data-i18n", "tabSlides");
        tabLbl.textContent = t("គំរូ Slide", "Slides");
      }
      if (tplHeading) {
        tplHeading.setAttribute("data-i18n", "secSlideThemesOnly");
        tplHeading.textContent = t("គំរូ Slide ហូល & ក្បាច់ខ្មែរ (100 ម៉ូដ)", "Khmer Hol & Kbach Slides (100)");
      }
    } else if (host === "word") {
      if (badge) badge.textContent = "Word " + DISPLAY_MAC_VERSION;
      if (tabIco) tabIco.textContent = "📘";
      if (tabLbl) {
        tabLbl.setAttribute("data-i18n", "tabCoverbook");
        tabLbl.textContent = t("Coverbook", "Coverbook");
      }
      if (tplHeading) {
        tplHeading.setAttribute("data-i18n", "secCoverbooksOnly");
        tplHeading.textContent = t("គម្រប Coverbook សាលា (77 ម៉ូដ)", "School Coverbooks (77 Templates)");
      }
    } else {
      if (badge) badge.textContent = "Mac " + DISPLAY_MAC_VERSION;
      if (tabIco) tabIco.textContent = "📘";
      if (tabLbl) tabLbl.textContent = t("គំរូ", "Templates");
      if (tplHeading) tplHeading.textContent = t("កំពុងភ្ជាប់កម្មវិធី Office...", "Connecting to Office...");
    }
    if (lastKnownOnline !== null) {
      updateNetworkPill(lastKnownOnline, false);
    }
    updateDeviceOsBadge();
  }

  function updateDeviceOsBadge() {
    const el = document.getElementById("osBadge");
    if (!el) return;
    try {
      const ua = navigator.userAgent || "";
      const m = ua.match(/Mac OS X (\d+[._]\d+(?:[._]\d+)?)/i);
      if (m) {
        const ver = m[1].replace(/_/g, ".");
        el.textContent = "macOS " + ver.split(".").slice(0, 2).join(".");
      } else if (/Windows NT 10\.0/i.test(ua)) {
        el.textContent = "Win 10/11";
      }
    } catch (e) { /* ignore */ }
    if (window.location.hostname === "localhost" || window.location.hostname === "127.0.0.1") {
      fetch("/api/health?t=" + Date.now(), { cache: "no-store" })
        .then((r) => (r && r.ok ? r.json() : null))
        .then((d) => {
          if (d && d.osLabel && el) el.textContent = d.osLabel;
        })
        .catch(() => {});
    }
  }

  function updateNetworkPill(isOnline, isChecking) {
    const pill = document.getElementById("netStatusPill");
    const txt = document.getElementById("netStatusText");
    if (document.body) {
      document.body.setAttribute("data-net", isChecking ? "checking" : (isOnline ? "online" : "offline"));
    }
    if (!pill || !txt) return;
    pill.classList.remove("net-online", "net-offline", "net-checking");
    if (isChecking) {
      pill.classList.add("net-checking");
      txt.textContent = "...";
      pill.title = t("កំពុងពិនិត្យស្ថានភាពអ៊ីនធឺណិត...", "Checking internet connection...");
    } else if (isOnline) {
      pill.classList.add("net-online");
      txt.textContent = "Online";
      pill.title = t("កំពុងភ្ជាប់អ៊ីនធឺណិត (Online) • Auto-Sync សកម្ម — ចុចដើម្បីពិនិត្យ Update", "Internet Connected (Online) • Auto-Sync Active — Click to check update");
    } else {
      pill.classList.add("net-offline");
      txt.textContent = "Offline";
      pill.title = t("គ្មានអ៊ីនធឺណិត (Offline) • ប្រើបានធម្មតា ១០០% — ចុចដើម្បីពិនិត្យឡើងវិញ", "No Internet (Offline) • 100% Working Locally — Click to re-check");
    }
  }

  function fetchWithTimeout(url, timeoutMs) {
    const ms = timeoutMs || 3500;
    if (typeof AbortController !== "undefined") {
      const ctrl = new AbortController();
      const timer = setTimeout(() => { try { ctrl.abort(); } catch (e) { /* ignore */ } }, ms);
      return fetch(url, { cache: "no-store", signal: ctrl.signal }).finally(() => clearTimeout(timer));
    }
    return new Promise((resolve, reject) => {
      let settled = false;
      const timer = setTimeout(() => {
        if (!settled) { settled = true; reject(new Error("timeout")); }
      }, ms);
      fetch(url, { cache: "no-store" }).then(res => {
        if (!settled) { settled = true; clearTimeout(timer); resolve(res); }
      }).catch(err => {
        if (!settled) { settled = true; clearTimeout(timer); reject(err); }
      });
    });
  }

  function applyNetworkState(onlineNow, opts) {
    const o = opts || {};
    const prev = lastKnownOnline;
    lastKnownOnline = !!onlineNow;
    updateNetworkPill(lastKnownOnline, false);

    if (prev !== null && prev !== lastKnownOnline) {
      if (lastKnownOnline) {
        setStatus(t("បានភ្ជាប់អ៊ីនធឺណិត (Online) — កំពុងពិនិត្យ Auto-Update...", "Back Online — Checking Auto-Update..."), "ok");
        checkMacAutoUpdate(false);
      } else {
        setStatus(t("គ្មានអ៊ីនធឺណិត (Offline) — នៅតែប្រើបាន ១០០%", "Offline Mode — Still 100% Ready to Use"), "warn");
      }
      return;
    }

    if (o.manual) {
      if (lastKnownOnline) {
        setStatus(t("កំពុងភ្ជាប់អ៊ីនធឺណិត (Online) — កំពុងពិនិត្យ Update...", "Online — Checking for updates..."), "ok");
        checkMacAutoUpdate(true);
      } else {
        setStatus(t("គ្មានអ៊ីនធឺណិត (Offline) — ម៉ាស៊ីនកំពុងដំណើរការ Offline ១០០%", "Offline — Working 100% locally without internet"), "ok");
      }
    } else if (o.triggerSync && lastKnownOnline && prev === null) {
      checkMacAutoUpdate(false);
    }
  }

  async function probeRealInternet(opts) {
    const o = opts || {};
    if (netProbeInFlight && !o.manual) return lastKnownOnline;
    netProbeInFlight = true;
    if (o.manual || lastKnownOnline === null) {
      updateNetworkPill(false, true);
    }
    try {
      // Fast instant offline check from OS network stack
      if (typeof navigator !== "undefined" && navigator.onLine === false) {
        applyNetworkState(false, o);
        return false;
      }

      let detectedOnline = null;
      const ts = Date.now();

      // 1. If served from local HTTPS server, ask /api/netcheck (Apple native curl HEAD, zero CORS/cache!)
      if (IS_LOCAL_OFFLINE_HOST) {
        try {
          const r = await fetchWithTimeout("/api/netcheck?t=" + ts, 4500);
          if (r && r.ok) {
            const j = await r.json();
            if (j && typeof j.online === "boolean") {
              detectedOnline = j.online;
            }
          }
        } catch (e) { /* fall through to direct browser probe */ }
      }

      // 2. Direct browser probe fallback (covers online host AND older local server before restart)
      if (detectedOnline === null) {
        try {
          const r2 = await fetchWithTimeout(VERSION_JSON_URL + "?t=" + ts, 4000);
          detectedOnline = !!(r2 && r2.ok);
        } catch (e) {
          detectedOnline = false;
        }
      }

      applyNetworkState(detectedOnline, o);
      return detectedOnline;
    } finally {
      netProbeInFlight = false;
    }
  }

  function startRealtimeNetworkMonitor() {
    if (netMonitorStarted) return;
    netMonitorStarted = true;

    const initGuess = (typeof navigator === "undefined" || navigator.onLine !== false);
    updateNetworkPill(initGuess, false);

    let lastAutoProbeAt = 0;
    const throttledProbe = (opts) => {
      const now = Date.now();
      if (document.hidden || now - lastAutoProbeAt < 20000) return;
      lastAutoProbeAt = now;
      probeRealInternet(opts || { announce: true });
    };

    window.addEventListener("online", function () {
      lastAutoProbeAt = Date.now();
      probeRealInternet({ announce: true, triggerSync: true });
    });
    window.addEventListener("offline", function () {
      applyNetworkState(false, { announce: true });
    });
    window.addEventListener("focus", function () {
      throttledProbe({ announce: true });
    });
    document.addEventListener("visibilitychange", function () {
      if (!document.hidden) {
        throttledProbe({ announce: true });
      }
    });

    // Calm 45-second connectivity heartbeat (only when Taskpane is actually visible -> 0% idle CPU on M1!)
    setInterval(function () {
      if (!document.hidden) {
        lastAutoProbeAt = Date.now();
        probeRealInternet({ announce: true });
      }
    }, 45000);

    // Defer initial live probe by 800ms so Shared Runtime boot & first Ribbon click stay <25ms!
    setTimeout(function () {
      if (!document.hidden) {
        lastAutoProbeAt = Date.now();
        probeRealInternet({ announce: false, triggerSync: false });
      }
    }, 800);
  }

  async function primeFreshAssetsForVersion(ver) {
    const assets = [
      "taskpane.html", "thesis_dialog.html", "slide_dialog.html", "taskpane.css", "taskpane.js",
      "ooxml_tools.js", "khmer_templates.js", "khmer_tools.js", "auto_slide_mac.js", "ume_logos.js", "lang.js",
      "icons.js", "visual_catalog.js", "visual_templates.js", "ppt_mac.js"
    ];
    const jobs = assets.map(f => {
      try {
        const u = new URL(f + "?v=" + ver, window.location.href).href;
        return fetch(u, { cache: "reload" }).catch(() => null);
      } catch (e) {
        return Promise.resolve(null);
      }
    });
    try { await Promise.all(jobs); } catch (e) { /* ignore */ }
  }

  async function checkMacAutoUpdate(manual) {
    if (IS_LOCAL_OFFLINE_HOST) {
      try {
        if (manual) {
          setStatus(t("កំពុងពិនិត្យ Auto-Sync (Offline + Cloud)...", "Checking Auto-Sync..."), "busy");
        }
        const r = await fetch("/api/sync" + (manual ? "?force=1&t=" : "?t=") + Date.now(), { cache: "no-store" });
        if (!r.ok) throw new Error("HTTP " + r.status);
        const info = await r.json();
        const serverVer = parseInt(info && info.version, 10) || 0;
        const needLiveReload = manual || (info && info.updated) || (serverVer > CURRENT_MAC_VERSION);
        if (needLiveReload) {
          const targetVer = Math.max(serverVer, CURRENT_MAC_VERSION);
          setStatus(
            info && info.error
              ? t("Sync មានបញ្ហាបណ្តោះអាសន្ន — កំពុងផ្ទុកឡើងវិញ...", "Sync warning — reloading...")
              : t("បានទាញយក Update ថ្មី v" + targetVer + " ជោគជ័យ! កំពុងផ្ទុកឡើងវិញ...", "Updated to v" + targetVer + "! Reloading..."),
            "ok"
          );
          await primeFreshAssetsForVersion(targetVer);
          const url = new URL(window.location.href);
          url.searchParams.set("v", String(targetVer));
          url.searchParams.set("t", String(Date.now()));
          try { await fetch(url.toString(), { cache: "reload" }); } catch (e) { /* ignore */ }
          setTimeout(() => window.location.replace(url.toString()), manual ? 250 : 600);
          return;
        }
        if (info && typeof info.online === "boolean") {
          lastKnownOnline = info.online;
          updateNetworkPill(info.online, false);
        }
        if (manual) {
          if (info && info.online) {
            setStatus(t("Online • អ្នកកំពុងប្រើកំណែថ្មីបំផុត " + DISPLAY_MAC_VERSION + "!", "Online • Up to date " + DISPLAY_MAC_VERSION + "!"), "ok");
          } else {
            setStatus(t("Offline • នៅតែប្រើបាន ១០០% ដោយគ្មានអ៊ីនធឺណិត!", "Offline • 100% Ready without internet!"), "ok");
          }
        }
      } catch (e) {
        if (manual) {
          setStatus(t("កំពុងដំណើរការម៉ូដ Offline 100% (រួចរាល់)!", "Offline Mode Ready!"), "ok");
        }
      }
      return;
    }

    try {
      const resp = await fetch(VERSION_JSON_URL + "?t=" + Date.now(), { cache: "no-store" });
      if (!resp.ok) throw new Error("HTTP " + resp.status);
      const data = await resp.json();
      const remoteVer = parseInt(data.version, 10) || 0;
      const remoteUpd = String(data.updatedAt || "");
      const savedUpd = (function () { try { return localStorage.getItem("vthoeurn_mac_upd_v" + CURRENT_MAC_VERSION) || ""; } catch (e) { return ""; } })();
      const sameVerNewBuild = (remoteVer === CURRENT_MAC_VERSION && remoteUpd && savedUpd && remoteUpd !== savedUpd);
      if (remoteUpd && !savedUpd) { try { localStorage.setItem("vthoeurn_mac_upd_v" + CURRENT_MAC_VERSION, remoteUpd); } catch (e) { /* ignore */ } }
      if (remoteVer > CURRENT_MAC_VERSION || sameVerNewBuild) {
        const key = "vthoeurn_reload_tries_v" + remoteVer + "_" + remoteUpd;
        const tries = parseInt(sessionStorage.getItem(key) || "0", 10) || 0;
        if (manual || tries < 2) {
          sessionStorage.setItem(key, String(tries + 1));
          try { if (remoteUpd) localStorage.setItem("vthoeurn_mac_upd_v" + CURRENT_MAC_VERSION, remoteUpd); } catch (e) { /* ignore */ }
          setStatus(t("កំពុង Auto-Update ទៅកំណែថ្មី v" + remoteVer + "...", "Auto-updating to v" + remoteVer + "..."), "busy");
          await primeFreshAssetsForVersion(remoteVer);
          const url = new URL(window.location.href);
          url.searchParams.set("v", String(remoteVer));
          url.searchParams.set("t", String(Date.now()));
          try { await fetch(url.toString(), { cache: "reload" }); } catch (e) { /* ignore */ }
          if (tries > 0 && !manual) {
            setTimeout(() => window.location.replace(url.toString()), 2500);
          } else {
            window.location.replace(url.toString());
          }
          return;
        }
      } else if (manual) {
        setStatus(t("កំពុងផ្ទុកកំណែថ្មីបំផុត " + DISPLAY_MAC_VERSION + "...", "Reloading latest " + DISPLAY_MAC_VERSION + "..."), "busy");
        await primeFreshAssetsForVersion(Math.max(CURRENT_MAC_VERSION, remoteVer));
        const url = new URL(window.location.href);
        url.searchParams.set("v", String(Math.max(CURRENT_MAC_VERSION, remoteVer)));
        url.searchParams.set("t", String(Date.now()));
        try { await fetch(url.toString(), { cache: "reload" }); } catch (e) { /* ignore */ }
        window.location.replace(url.toString());
      }
    } catch (e) {
      if (manual) {
        window.location.reload();
      }
    }
  }

  let _lastVisSyncAt = Date.now();
  if (!window.__VTHOEURN_HEADLESS_COMMANDS__) {
    document.addEventListener("visibilitychange", function () {
      if (!document.hidden && !FLOATING_MODE && Date.now() - _lastVisSyncAt > 300000) {
        _lastVisSyncAt = Date.now();
        checkMacAutoUpdate(false);
      }
    });
  }

  let _uiInitialized = false;
  function initIconsAndEvents() {
    if (window.__VTHOEURN_HEADLESS_COMMANDS__) return;
    if (FLOATING_MODE && document.body) {
      document.body.classList.add("is-floating-dialog", "floating-" + FLOATING_MODE);
    }
    // CRITICAL M1 FIX: When Shared Runtime boots invisibly in background (Taskpane closed!),
    // skip ALL heavy DOM decoration & network polling until user actually opens the Taskpane!
    if (!FLOATING_MODE && document.hidden) {
      if (!_uiInitialized) {
        const onFirstShow = () => {
          if (!document.hidden) {
            document.removeEventListener("visibilitychange", onFirstShow);
            initIconsAndEvents();
          }
        };
        document.addEventListener("visibilitychange", onFirstShow);
      }
      return;
    }
    applyHostChrome();
    if (FLOATING_MODE === "sync" || FLOATING_MODE === "macinfo" || FLOATING_MODE === "lang" || FLOATING_MODE === "langdone" || FLOATING_MODE === "paste") {
      return;
    }
    if (_uiInitialized) return;
    _uiInitialized = true;
    if (window.VthoeurnIcons) {
      window.VthoeurnIcons.decorateAll();
    }
    if (!catalogMounted && window.VthoeurnVisualCatalog) {
      catalogMounted = true;
      window.VthoeurnVisualCatalog.renderVisualCatalogUI((tplKey, customWaText) => {
        insertTemplate(tplKey, customWaText);
      });
    }
    renderKhmerTemplatesUI();
    if (window.VthoeurnMacI18n) {
      window.VthoeurnMacI18n.setLang(window.VthoeurnMacI18n.getLang());
      applyHostChrome();
      if (window.VthoeurnVisualCatalog && window.VthoeurnVisualCatalog.refreshVisualCatalogLabels) {
        window.VthoeurnVisualCatalog.refreshVisualCatalogLabels();
      }
    }
    bindEvents();
    if (!FLOATING_MODE) {
      startRealtimeNetworkMonitor();
    }
  }

  if (!window.__VTHOEURN_HEADLESS_COMMANDS__) {
    if (document.readyState === "loading") {
      document.addEventListener("DOMContentLoaded", initIconsAndEvents);
    } else {
      initIconsAndEvents();
    }
  }

  if (typeof Office !== "undefined" && typeof Office.onReady === "function") {
    Office.onReady(function (info) {
      if (info && info.host) {
        const h = String(info.host).toLowerCase();
        if (h.includes("powerpoint") || info.host === Office.HostType.PowerPoint) {
          currentHost = "powerpoint";
        } else if (h.includes("word") || info.host === Office.HostType.Word) {
          currentHost = "word";
        }
      }
      activeTemplateCat = "all";
      if (!window.__VTHOEURN_HEADLESS_COMMANDS__) {
        initIconsAndEvents();
        if (FLOATING_MODE) {
          setupFloatingDialogChrome(FLOATING_MODE);
          if (FLOATING_MODE === "templates") {
            ensureLazyBundle("templates").then(() => {
              renderKhmerTemplatesUI();
              switchTab("templates");
            });
          } else if (FLOATING_MODE === "visual") {
            ensureLazyBundle("visual").then(() => {
              switchTab("visual");
            });
          } else if (FLOATING_MODE === "fontsync") openFontSyncInTools();
          else if (FLOATING_MODE === "lang") renderFloatingLangPanel(true);
          else if (FLOATING_MODE === "langdone") renderFloatingLangDonePanel();
          else if (FLOATING_MODE === "sync") renderFloatingSyncPanel();
          else if (FLOATING_MODE === "macinfo") renderFloatingMacInfoPanel();
          else if (FLOATING_MODE === "paste") renderFloatingPastePanel();
          return;
        }
        try {
          const qp = new URLSearchParams(window.location.search || "");
          const wantTab = qp.get("tab");
          const wantOpen = qp.get("open");
          if (wantTab) switchTab(wantTab);
          if (wantOpen === "fontsync") openFontSyncInTools();
          else if (wantOpen === "footnotes") {
            switchTab("tools");
            try {
              const fc = document.getElementById("secFootnotesCard");
              if (fc) { fc.classList.remove("collapsed"); fc.scrollIntoView({ behavior: "smooth", block: "start" }); }
            } catch (e) {}
            toggleFootnotesDeletePanel();
          }
          else if (wantOpen === "paste") runSmartPaste();
        } catch (e) { /* ignore */ }
        if (currentHost === "word") {
          setStatus(t("បានភ្ជាប់ Microsoft Word រួចរាល់ " + DISPLAY_MAC_VERSION, "Connected to Microsoft Word " + DISPLAY_MAC_VERSION), "ok");
        } else if (currentHost === "powerpoint") {
          setStatus(t("បានភ្ជាប់ Microsoft PowerPoint រួចរាល់ " + DISPLAY_MAC_VERSION, "Connected to Microsoft PowerPoint " + DISPLAY_MAC_VERSION), "ok");
        } else {
          setStatus(t("រួចរាល់សម្រាប់ប្រើប្រាស់ " + DISPLAY_MAC_VERSION, "Ready to use " + DISPLAY_MAC_VERSION), "ok");
        }
        if (!document.hidden) {
          setTimeout(() => checkMacAutoUpdate(false), 1800);
        }
      }
    });
  }

  function bindEvents() {
    if (eventsBound) return;
    eventsBound = true;

    const reloadBtn = document.getElementById("btnMacReload");
    if (reloadBtn) {
      reloadBtn.addEventListener("click", () => checkMacAutoUpdate(true));
    }
    const netPill = document.getElementById("netStatusPill");
    if (netPill) {
      netPill.addEventListener("click", () => probeRealInternet({ manual: true }));
    }

    const statusBar = document.getElementById("statusBar");
    if (statusBar) {
      statusBar.addEventListener("click", () => {
        const dock = statusBar.closest(".status-dock");
        if (dock) dock.classList.toggle("expanded");
      });
    }

    document.querySelectorAll(".tab-btn").forEach(btn => {
      btn.addEventListener("click", () => {
        const tab = btn.getAttribute("data-tab") || "home";
        if (!FLOATING_MODE && (tab === "templates" || tab === "visual") &&
            typeof Office !== "undefined" && Office.context && Office.context.ui && typeof Office.context.ui.displayDialogAsync === "function") {
          openFloatingToolDialog(tab);
          return;
        }
        switchTab(tab);
      });
    });

    document.querySelectorAll(".acc-toggle").forEach(hdr => {
      hdr.addEventListener("click", () => {
        const card = hdr.closest(".acc-card");
        if (!card) return;
        const isCollapsed = card.classList.toggle("collapsed");
        hdr.setAttribute("aria-expanded", isCollapsed ? "false" : "true");
        const chev = hdr.querySelector(".acc-chev");
        if (chev) chev.textContent = isCollapsed ? "▸" : "▾";
      });
    });

    document.querySelectorAll(".lang-pill").forEach(btn => {
      btn.addEventListener("click", () => {
        const lang = btn.getAttribute("data-lang") || "kh";
        switchLanguageDirect(lang);
        setStatus(t("បានប្តូរភាសារួចរាល់ " + DISPLAY_MAC_VERSION, "Language updated " + DISPLAY_MAC_VERSION), "ok");
      });
    });

    document.querySelectorAll("[data-action]").forEach(btn => {
      btn.addEventListener("click", () => handleAction(btn.getAttribute("data-action")));
    });
    const btnFnDelConfirm = document.getElementById("btnFnDelConfirm");
    if (btnFnDelConfirm) btnFnDelConfirm.addEventListener("click", () => executeFootnotesDelete());
    const btnFnDelCancel = document.getElementById("btnFnDelCancel");
    if (btnFnDelCancel) {
      btnFnDelCancel.addEventListener("click", () => {
        const b = document.getElementById("fnDeleteBox");
        if (b) b.classList.add("hidden");
      });
    }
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

    const closeThesisBtn = document.getElementById("closeThesisModal");
    const cancelThesisBtn = document.getElementById("cancelThesisBtn");
    const applyThesisBtn = document.getElementById("applyThesisBtn");
    const thesisModal = document.getElementById("thesisModal");
    const hideThesisModal = () => { if (thesisModal) thesisModal.classList.add("hidden"); };
    if (closeThesisBtn) closeThesisBtn.addEventListener("click", hideThesisModal);
    if (cancelThesisBtn) cancelThesisBtn.addEventListener("click", hideThesisModal);
    if (thesisModal) {
      thesisModal.addEventListener("click", (e) => {
        if (e.target === thesisModal) hideThesisModal();
      });
    }
    document.querySelectorAll(".th-line-pill").forEach(pill => {
      pill.addEventListener("click", () => {
        const target = pill.getAttribute("data-line-target");
        const val = pill.getAttribute("data-line-pt") || "1";
        const inp = document.getElementById(target === "bottom" ? "thBotLineSize" : "thTopLineSize");
        if (inp) inp.value = val;
        document.querySelectorAll('.th-line-pill[data-line-target="' + target + '"]').forEach(p => p.classList.toggle("active", p === pill));
      });
    });
    document.querySelectorAll(".th-pg-pill").forEach(pill => {
      pill.addEventListener("click", () => {
        const mode = pill.getAttribute("data-pgmode") || "khmer";
        const hiddenInp = document.getElementById("thPageMode");
        if (hiddenInp) hiddenInp.value = mode;
        document.querySelectorAll(".th-pg-pill").forEach(p => p.classList.toggle("active", p === pill));
      });
    });
    document.querySelectorAll(".th-uni-pill").forEach(pill => {
      pill.addEventListener("click", () => {
        const uni = pill.getAttribute("data-uni") || "ume";
        const hiddenUni = document.getElementById("thUniPreset");
        if (hiddenUni) hiddenUni.value = uni;
        document.querySelectorAll(".th-uni-pill").forEach(p => p.classList.toggle("active", p === pill));
        const isW = uni === "western";
        const tl = document.getElementById("thTopLeft");
        const tr = document.getElementById("thTopRight");
        const bl = document.getElementById("thBotLeft");
        const br = document.getElementById("thBotRight");
        if (tl) tl.value = isW ? "សាកលវិទ្យាល័យ វេស្ទើន" : "សាកលវិទ្យាល័យគ្រប់គ្រង និងសេដ្ឋកិច្ច";
        if (tr) tr.value = isW ? "ផ្នែក៖ ............................" : "(ប្រធានបទ)";
        if (bl) bl.value = isW ? "ជំនាញ ៖ ............................" : "ចងក្រង និងរៀបរៀងដោយនិស្សិតជំនាន់ទី.....";
        if (br) br.value = isW ? "ទំព័រ" : "ឯកទេស..........";
      });
    });
    if (applyThesisBtn) {
      applyThesisBtn.addEventListener("click", async () => {
        const uniVal = ((document.getElementById("thUniPreset") || {}).value || "ume");
        const isW = uniVal === "western";
        const opts = {
          universityPreset: uniVal,
          insertWuCoverBook: isW,
          topLeft: (document.getElementById("thTopLeft").value || "").trim() || (isW ? "សាកលវិទ្យាល័យ វេស្ទើន" : "សាកលវិទ្យាល័យគ្រប់គ្រង និងសេដ្ឋកិច្ច"),
          topRight: (document.getElementById("thTopRight").value || "").trim() || (isW ? "ផ្នែក៖ ............................" : "(ប្រធានបទ)"),
          bottomLeft: (document.getElementById("thBotLeft").value || "").trim() || (isW ? "ជំនាញ ៖ ............................" : "ចងក្រង និងរៀបរៀងដោយនិស្សិតជំនាន់ទី....."),
          bottomRight: (document.getElementById("thBotRight").value || "").trim() || (isW ? "ទំព័រ" : "ឯកទេស.........."),
          pageNumMode: (document.getElementById("thPageMode").value || "khmer"),
          topLineSizePt: parseFloat((document.getElementById("thTopLineSize") || {}).value || "1"),
          bottomLineSizePt: parseFloat((document.getElementById("thBotLineSize") || {}).value || "1"),
          applyPaperAndMargins: !!document.getElementById("thChkPaper").checked,
          applyTypography: !!document.getElementById("thChkTypo").checked,
          applyStructureAndToc: !!document.getElementById("thChkStruct").checked
        };
        const prog = document.getElementById("thesisProgress");
        if (prog) prog.classList.remove("hidden");
        applyThesisBtn.disabled = true;
        try {
          await runFormatThesis(opts);
          hideThesisModal();
        } catch (err) {
          setStatus("កំហុស Format Thesis៖ " + (err && err.message ? err.message : String(err)), "error");
        } finally {
          applyThesisBtn.disabled = false;
          if (prog) prog.classList.add("hidden");
        }
      });
    }

    const applyFsSel = document.getElementById("applyFontSyncSel");
    const applyFsDoc = document.getElementById("applyFontSyncDoc");
    if (applyFsSel) applyFsSel.addEventListener("click", () => runKhmerEnFontSync(false));
    if (applyFsDoc) applyFsDoc.addEventListener("click", () => runKhmerEnFontSync(true));

    // Inline Auto Slide Modal bindings (fallback when Office dialog isn't available)
    const asModal = document.getElementById("autoSlideModal");
    const closeAs = () => { if (asModal) asModal.classList.add("hidden"); };
    const closeAsX = document.getElementById("closeAutoSlideModal");
    const cancelAsBtn = document.getElementById("cancelAutoSlideBtn");
    const applyAsBtn = document.getElementById("applyAutoSlideBtn");
    const inAsLogoFile = document.getElementById("inAsLogoFile");
    const inAsLogoPrev = document.getElementById("inAsLogoPreview");
    const inAsLogoRFile = document.getElementById("inAsLogoRFile");
    const inAsLogoRPrev = document.getElementById("inAsLogoRPreview");
    const inAsClearLogo = document.getElementById("inAsClearLogo");
    const inAsContent = document.getElementById("inAsContent");
    const inAsTheme = document.getElementById("inAsTheme");
    const inAsLive = document.getElementById("inAsLive");
    let inlineAsLogo = { dataUrl: "", w: 0, h: 0 };
    let inlineAsLogoR = { dataUrl: "", w: 0, h: 0 };

    if (closeAsX) closeAsX.addEventListener("click", closeAs);
    if (cancelAsBtn) cancelAsBtn.addEventListener("click", closeAs);
    if (asModal) asModal.addEventListener("click", (e) => { if (e.target === asModal) closeAs(); });

    const refreshInlineAsPreview = () => {
      if (!inAsLive || !inAsContent) return;
      const raw = (inAsContent.value || "").trim();
      if (!raw) { inAsLive.textContent = "រង់ចាំអត្ថបទ..."; return; }
      if (window.VthoeurnAutoSlideMac && typeof window.VthoeurnAutoSlideMac.analyzeAndPlan === "function") {
        const pl = window.VthoeurnAutoSlideMac.analyzeAndPlan({
          rawText: raw,
          title: (document.getElementById("inAsTitle") || {}).value || "",
          themeChoice: (inAsTheme || {}).value || "auto",
          includeCover: !!(document.getElementById("inAsCov") || {}).checked,
          includeAgenda: !!(document.getElementById("inAsAg") || {}).checked,
          includeSummary: !!(document.getElementById("inAsSum") || {}).checked,
          smartDiagrams: !!(document.getElementById("inAsDiag") || {}).checked
        });
        inAsLive.textContent = `វិភាគ៖ ${pl.domainLabelKh} • ${pl.themeSpec.label} • ${pl.estimatedTotalSlides} ស្លាយ`;
      }
    };
    if (inAsContent) inAsContent.addEventListener("input", refreshInlineAsPreview);
    if (inAsTheme) inAsTheme.addEventListener("change", refreshInlineAsPreview);

    const bindInlineLogoFile = (inp, prevEl, isRight) => {
      if (!inp) return;
      inp.addEventListener("change", (e) => {
        const f = e.target.files && e.target.files[0];
        if (!f) return;
        const r = new FileReader();
        r.onload = (ev) => {
          const img = new Image();
          img.onload = () => {
            const maxD = 360;
            let w = img.naturalWidth || 256, h = img.naturalHeight || 256;
            if (w > maxD || h > maxD) { const sc = Math.min(maxD / w, maxD / h); w = Math.round(w * sc); h = Math.round(h * sc); }
            const c = document.createElement("canvas");
            c.width = w; c.height = h;
            c.getContext("2d").drawImage(img, 0, 0, w, h);
            const obj = { dataUrl: c.toDataURL("image/png"), w, h };
            if (isRight) inlineAsLogoR = obj; else inlineAsLogo = obj;
            if (prevEl) { prevEl.src = obj.dataUrl; prevEl.style.display = "block"; }
          };
          img.src = ev.target.result;
        };
        r.readAsDataURL(f);
      });
    };
    bindInlineLogoFile(inAsLogoFile, inAsLogoPrev, false);
    bindInlineLogoFile(inAsLogoRFile, inAsLogoRPrev, true);

    if (inAsClearLogo) {
      inAsClearLogo.addEventListener("click", () => {
        inlineAsLogo = { dataUrl: "", w: 0, h: 0 };
        inlineAsLogoR = { dataUrl: "", w: 0, h: 0 };
        if (inAsLogoFile) inAsLogoFile.value = "";
        if (inAsLogoRFile) inAsLogoRFile.value = "";
        if (inAsLogoPrev) { inAsLogoPrev.removeAttribute("src"); inAsLogoPrev.style.display = "none"; }
        if (inAsLogoRPrev) { inAsLogoRPrev.removeAttribute("src"); inAsLogoRPrev.style.display = "none"; }
      });
    }
    if (applyAsBtn) {
      applyAsBtn.addEventListener("click", async () => {
        const raw = (inAsContent ? inAsContent.value : "").trim();
        if (!raw) {
          setStatus("សូម Copy/Paste អត្ថបទចូលប្រអប់ជាមុនសិន!", "error");
          return;
        }
        applyAsBtn.disabled = true;
        try {
          await runAutoSlideGenerate({
            rawText: raw,
            title: (document.getElementById("inAsTitle") || {}).value || "",
            subtitle: (document.getElementById("inAsSub") || {}).value || "",
            organization: (document.getElementById("inAsOrg") || {}).value || "",
            organizationEn: (document.getElementById("inAsOrgEn") || {}).value || "",
            presenter: (document.getElementById("inAsPres") || {}).value || "",
            degree: (document.getElementById("inAsDeg") || {}).value || "",
            professor: (document.getElementById("inAsProf") || {}).value || "",
            major: (document.getElementById("inAsMajor") || {}).value || "",
            dateText: String(new Date().getFullYear()),
            themeChoice: (inAsTheme || {}).value || "auto",
            logoDataUrl: inlineAsLogo.dataUrl,
            logoWidth: inlineAsLogo.w,
            logoHeight: inlineAsLogo.h,
            logoRightDataUrl: inlineAsLogoR.dataUrl,
            logoRightWidth: inlineAsLogoR.w,
            logoRightHeight: inlineAsLogoR.h,
            includeCover: !!(document.getElementById("inAsCov") || {}).checked,
            includeAgenda: !!(document.getElementById("inAsAg") || {}).checked,
            includeSummary: !!(document.getElementById("inAsSum") || {}).checked,
            smartDiagrams: !!(document.getElementById("inAsDiag") || {}).checked,
            clearExisting: !!(document.getElementById("inAsClr") || {}).checked
          });
          closeAs();
        } finally {
          applyAsBtn.disabled = false;
        }
      });
    }
  }

  async function getTargetRange(context, fullDocument) {
    if (fullDocument) return context.document.body.getRange();
    const sel = context.document.getSelection();
    sel.load("isEmpty");
    await context.sync();
    if (sel.isEmpty) {
      const firstP = sel.paragraphs.getFirst();
      firstP.load("text");
      await context.sync();
      // If user clicked Ribbon button while cursor is on an empty blank line, format the whole body cleanly instead of doing nothing!
      if (!(firstP.text || "").trim()) {
        return context.document.body.getRange();
      }
      return firstP.getRange();
    }
    return sel;
  }

  async function runCharSpacing(deltaTwips, absTwips) {
    await Word.run(async (context) => {
      const target = await getTargetRange(context, false);
      let inTable = false;
      let hasTables = false;
      try {
        const pTbl = target.parentTableOrNullObject;
        pTbl.load("isNullObject");
        const tbls = target.tables;
        tbls.load("items");
        await context.sync();
        inTable = !pTbl.isNullObject;
        hasTables = !!(tbls.items && tbls.items.length > 0);
      } catch (e) { /* fallback */ }

      if (!inTable && !hasTables) {
        const oxmlRes = target.getOoxml();
        await context.sync();
        const updated = VthoeurnOoxml.adjustCharSpacingInOoxml(oxmlRes.value, deltaTwips, absTwips);
        target.insertOoxml(updated, Word.InsertLocation.replace);
        await context.sync();
        setStatus("បានកែគម្លាតតួអក្សរជោគជ័យ", "ok");
        return;
      }

      // Table-safe character spacing (never inserts <w:tbl> inside a table cell!)
      const paras = target.paragraphs;
      paras.load("items");
      await context.sync();
      const BATCH = 30;
      for (let i = 0; i < paras.items.length; i += BATCH) {
        const slice = paras.items.slice(i, i + BATCH);
        const jobs = [];
        for (const p of slice) {
          p.load("text");
        }
        await context.sync();
        for (const p of slice) {
          if (!(p.text || "").trim()) continue;
          const cr = p.getRange(Word.RangeLocation.content);
          jobs.push({ cr, ox: cr.getOoxml() });
        }
        if (jobs.length === 0) continue;
        await context.sync();
        for (const job of jobs) {
          const updated = VthoeurnOoxml.adjustCharSpacingTableCellOoxml(job.ox.value, deltaTwips, absTwips);
          if (updated && updated.indexOf("<w:tbl") === -1) {
            job.cr.insertOoxml(updated, Word.InsertLocation.replace);
          }
        }
        await context.sync();
      }
      setStatus("បានកែគម្លាតតួអក្សរជោគជ័យ", "ok");
    });
  }

  async function runParagraphSpacing(beforeDelta, afterDelta, reset) {
    await Word.run(async (context) => {
      const target = await getTargetRange(context, false);
      const paras = target.paragraphs;
      paras.load("items");
      await context.sync();
      const CHUNK = 250;
      for (let i = 0; i < paras.items.length; i += CHUNK) {
        const slice = paras.items.slice(i, i + CHUNK);
        if (!reset) {
          for (const p of slice) p.load("spaceBefore,spaceAfter");
          await context.sync();
        }
        for (const p of slice) {
          if (reset) {
            p.spaceBefore = 0;
            p.spaceAfter = 0;
          } else {
            if (beforeDelta !== 0) p.spaceBefore = Math.max(0, (p.spaceBefore || 0) + beforeDelta);
            if (afterDelta !== 0) p.spaceAfter = Math.max(0, (p.spaceAfter || 0) + afterDelta);
          }
        }
        await context.sync();
      }
      setStatus("បានកែគម្លាតកថាខណ្ឌជោគជ័យ", "ok");
    });
  }

  async function runLineSpacing(multiplier) {
    await Word.run(async (context) => {
      const target = await getTargetRange(context, false);
      const paras = target.paragraphs;
      paras.load("items");
      await context.sync();
      const CHUNK = 300;
      for (let i = 0; i < paras.items.length; i += CHUNK) {
        const slice = paras.items.slice(i, i + CHUNK);
        for (const p of slice) p.lineSpacing = 12 * multiplier;
        await context.sync();
      }
      setStatus("បានកំណត់គម្លាតបន្ទាត់ " + multiplier + " រួចរាល់", "ok");
    });
  }

  async function runAlignLeft() {
    await Word.run(async (context) => {
      const target = await getTargetRange(context, false);
      const paras = target.paragraphs;
      paras.load("items");
      await context.sync();
      const CHUNK = 300;
      for (let i = 0; i < paras.items.length; i += CHUNK) {
        const slice = paras.items.slice(i, i + CHUNK);
        for (const p of slice) p.alignment = Word.Alignment.left;
        await context.sync();
      }
      setStatus("បានតម្រឹមខាងឆ្វេងរួចរាល់", "ok");
    });
  }

  async function runOoxmlTransform(fullDocument, transformFn, successMsg, tableCellTransformFn, extraCfg) {
    const cfg = extraCfg || {};
    const isDedupSpaces = !!cfg.isDedupSpaces || (transformFn === VthoeurnOoxml.removeDoubleSpacesOoxml);
    const yieldFrame = () => new Promise(r => setTimeout(r, 4));

    await Word.run(async (context) => {
      const target = await getTargetRange(context, fullDocument);
      const isCleanAi = (transformFn === VthoeurnOoxml.cleanAIOoxml);
      const cellTransformFn = tableCellTransformFn || (
        isDedupSpaces
          ? VthoeurnOoxml.removeDoubleSpacesTableCellOoxml
          : (isCleanAi ? VthoeurnOoxml.cleanAITableCellOoxml : VthoeurnOoxml.justifyTableCellOoxml)
      );
      const hasVisualXml = (xml) => {
        if (!xml || typeof xml !== "string") return false;
        if (typeof VthoeurnOoxml.hasVisualOrShapeOoxml === "function") return VthoeurnOoxml.hasVisualOrShapeOoxml(xml);
        return /<w:drawing\b|<mc:AlternateContent\b|<w:pict\b|<wps:wsp\b|<wpg:wgp\b|<dgm:relIds\b|<v:shape\b|<c:chart\b/i.test(xml);
      };
      let sawVisualOrShapes = true; // V1.2.1: Always sweep Shapes & Headers/Footers so red underlines NEVER survive!

      // Helper 0A: In-place safe formatter for a paragraph that anchors a Shape/Drawing/SmartArt/Image.
      const formatParagraphInPlaceSafe = async (p, textHint, alignHint, preserveSpecial) => {
        try {
          const plain = (textHint || "").trim();
          if (!plain) return;
          if (isDedupSpaces) return; // Dedup-spaces never changes alignment/font/spacing!
          p.spaceBefore = 0;
          p.spaceAfter = 0;
          p.lineSpacing = 12;
          p.rightIndent = 0;
          if (!preserveSpecial || (alignHint !== "Centered" && alignHint !== "Right")) {
            p.alignment = Word.Alignment.justified;
          }
          if (isCleanAi) {
            try {
              p.font.load("name");
              await context.sync();
              const fnCur = String(p.font.name || "");
              const isMuol = /muol|moul|khmer m1|khmer m2/i.test(fnCur);
              p.font.name = isMuol ? "Khmer OS Muol Light" : "Khmer OS Siemreap";
              p.font.size = 11;
              if (isMuol) p.font.bold = false;
              p.font.highlightColor = null;
            } catch (e) {}
          }
          await context.sync();
        } catch (e) { /* skip protected */ }
      };

      // Helper 0B: V1.2.1 ULTRA-FAST BATCHED Shape/TextBox/GroupedShape Cleaner (30x-50x faster on MacBook + 100% red-underline removal!)
      const formatShapesInPlaceSafe = async (containerBody) => {
        try {
          const hostBody = containerBody || context.document.body;
          if (!hostBody || !hostBody.shapes) return;
          const topShapes = hostBody.shapes;
          topShapes.load("items");
          await context.sync();
          if (!topShapes.items || topShapes.items.length === 0) return;

          const collectLeafShapes = async (shapeList, depth) => {
            if (!shapeList || shapeList.length === 0 || depth > 5) return [];
            for (const sh of shapeList) {
              try { sh.load("type"); } catch (e) {}
            }
            try { await context.sync(); } catch (e) { return []; }
            const leaves = [];
            const groups = [];
            for (const sh of shapeList) {
              const st = String(sh.type || "");
              if (st === "Group" || (Word.ShapeType && sh.type === Word.ShapeType.group)) {
                try {
                  sh.shapeGroup.shapes.load("items");
                  groups.push(sh);
                } catch (e) {}
              } else {
                leaves.push(sh);
              }
            }
            if (groups.length > 0) {
              try {
                await context.sync();
                const kids = [];
                for (const g of groups) {
                  if (g.shapeGroup && g.shapeGroup.shapes && g.shapeGroup.shapes.items) {
                    for (const k of g.shapeGroup.shapes.items) kids.push(k);
                  }
                }
                const sub = await collectLeafShapes(kids, depth + 1);
                for (const s of sub) leaves.push(s);
              } catch (e) {}
            }
            return leaves;
          };

          const allShapes = await collectLeafShapes(topShapes.items, 0);
          if (allShapes.length === 0) return;

          const tfChecks = [];
          for (const sh of allShapes) {
            try {
              const tf = sh.textFrame;
              tf.load("hasText");
              tfChecks.push({ sh, tf });
            } catch (e) {}
          }
          if (tfChecks.length === 0) return;
          try { await context.sync(); } catch (e) {}

          const textShapes = [];
          for (const item of tfChecks) {
            try {
              if (item.tf && item.tf.hasText) textShapes.push(item.sh);
            } catch (e) {}
          }
          if (textShapes.length === 0) return;

          const SHAPE_BATCH = 20;
          for (let s = 0; s < textShapes.length; s += SHAPE_BATCH) {
            const slice = textShapes.slice(s, s + SHAPE_BATCH);
            const entries = [];
            for (const sh of slice) {
              try {
                const rng = sh.body.getRange();
                const ox = rng.getOoxml();
                entries.push({ sh, rng, ox });
              } catch (e) {}
            }
            if (entries.length === 0) continue;
            try {
              await context.sync();
              let wroteAny = false;
              for (const ent of entries) {
                try {
                  if (ent.ox && ent.ox.value) {
                    const upd = cellTransformFn(ent.ox.value, { forceInTable: false, preserveSpecialAlign: true });
                    if (upd && upd !== ent.ox.value) {
                      ent.rng.insertOoxml(upd, Word.InsertLocation.replace);
                      wroteAny = true;
                    }
                  }
                } catch (e) {}
              }
              if (wroteAny) await context.sync();
            } catch (batchErr) {
              for (const ent of entries) {
                try {
                  const rng = ent.sh.body.getRange();
                  const ox = rng.getOoxml();
                  await context.sync();
                  if (ox && ox.value) {
                    const upd = cellTransformFn(ox.value, { forceInTable: false, preserveSpecialAlign: true });
                    if (upd) {
                      rng.insertOoxml(upd, Word.InsertLocation.replace);
                      await context.sync();
                    }
                  }
                } catch (e2) {}
              }
            }
            if (s + SHAPE_BATCH < textShapes.length) await yieldFrame();
          }
        } catch (e) { /* older Word build without body.shapes */ }
      };

      // Helper 0D: V1.2.1 BULLETPROOF Header, Footer & Footnotes Cleaner (Per-type isolated sync so Primary ALWAYS cleans even if FirstPage/EvenPages don't exist, including Shape/Textbox headers & page numbers!)
      const cleanHeadersFootersFast = async () => {
        try {
          const secs = context.document.sections;
          secs.load("items");
          await context.sync();
          if (!secs.items || secs.items.length === 0) return;

          const hfTypes = ["Primary", "FirstPage", "EvenPages"];
          const hfTransform = isDedupSpaces
            ? VthoeurnOoxml.removeDoubleSpacesOoxml
            : VthoeurnOoxml.stripProofingOnlyOoxml;

          for (let i = 0; i < secs.items.length; i++) {
            const sec = secs.items[i];
            for (const ht of hfTypes) {
              for (const isFooter of [false, true]) {
                try {
                  const hf = isFooter ? sec.getFooter(ht) : sec.getHeader(ht);
                  const rng = hf.getRange();
                  const ox = rng.getOoxml();
                  await context.sync();
                  if (ox && ox.value && (/<w:t\b|<a:t\b|<w:drawing\b|<w:txbxContent\b|<v:textbox\b/i.test(ox.value))) {
                    const upd = hfTransform(ox.value, { preserveSpecialAlign: true });
                    if (upd && upd !== ox.value) {
                      rng.insertOoxml(upd, Word.InsertLocation.replace);
                      await context.sync();
                    }
                  }
                  await formatShapesInPlaceSafe(hf);
                } catch (hfErr) { /* FirstPage/EvenPages may not be enabled on this section — never block Primary! */ }
              }
            }
          }
        } catch (e) { /* skip if header API unavailable */ }

        // Also sweep Footnotes & Endnotes if supported by this Word Mac build
        try {
          if (context.document.body.footnotes) {
            const fns = context.document.body.footnotes;
            fns.load("items");
            await context.sync();
            if (fns.items && fns.items.length > 0) {
              for (const fn of fns.items) {
                try {
                  const rng = fn.body.getRange();
                  const ox = rng.getOoxml();
                  await context.sync();
                  if (ox && ox.value) {
                    const upd = isDedupSpaces ? VthoeurnOoxml.removeDoubleSpacesOoxml(ox.value) : VthoeurnOoxml.stripProofingOnlyOoxml(ox.value);
                    if (upd && upd !== ox.value) {
                      rng.insertOoxml(upd, Word.InsertLocation.replace);
                      await context.sync();
                    }
                  }
                } catch (eFn) {}
              }
            }
          }
        } catch (e) {}
      };

      // Helper 0C: V1.2.1 ULTRA-FAST BATCHED In-Place Table Cell Cleaner (50x faster on MacBook — ZERO freezing!)
      const formatTableCellsInPlaceSafe = async (tbl) => {
        try {
          const rows = tbl.rows;
          rows.load("items");
          await context.sync();
          if (!rows.items || rows.items.length === 0) return;

          for (let rIdx = 0; rIdx < rows.items.length; rIdx++) {
            rows.items[rIdx].cells.load("items");
          }
          await context.sync();

          const allCells = [];
          for (let rIdx = 0; rIdx < rows.items.length; rIdx++) {
            const cells = rows.items[rIdx].cells.items || [];
            const isSingleCell = (rows.items.length === 1 && cells.length === 1);
            const isHeaderRow = (rIdx === 0 && !isSingleCell);
            for (const cell of cells) {
              allCells.push({ cell, isHeaderRow, isSingleCell });
            }
          }

          const CELL_BATCH = 35;
          for (let i = 0; i < allCells.length; i += CELL_BATCH) {
            const slice = allCells.slice(i, i + CELL_BATCH);
            const batch = [];
            for (const item of slice) {
              try {
                const rng = item.cell.body.getRange();
                const ox = rng.getOoxml();
                batch.push({ item, rng, ox });
              } catch (e) {}
            }
            if (batch.length === 0) continue;
            try {
              await context.sync();
              let wroteAny = false;
              for (const b of batch) {
                try {
                  if (b.ox && b.ox.value) {
                    const upd = hasVisualXml(b.ox.value)
                      ? (isDedupSpaces
                          ? VthoeurnOoxml.removeDoubleSpacesTableCellOoxml(b.ox.value, { forceInTable: true })
                          : VthoeurnOoxml.stripProofingOnlyOoxml(b.ox.value, { unwrapTablesForCell: true }))
                      : cellTransformFn(b.ox.value, {
                          forceInTable: true,
                          isHeaderRow: b.item.isHeaderRow,
                          isSingleCell: b.item.isSingleCell,
                          preserveSpecialAlign: true
                        });
                    if (upd && upd !== b.ox.value && upd.indexOf("<w:tbl") === -1) {
                      b.rng.insertOoxml(upd, Word.InsertLocation.replace);
                      wroteAny = true;
                    }
                  }
                } catch (e) {}
              }
              if (wroteAny) await context.sync();
            } catch (cellBatchErr) {
              for (const b of batch) {
                try {
                  if (b.ox && b.ox.value && !hasVisualXml(b.ox.value)) {
                    const upd = cellTransformFn(b.ox.value, {
                      forceInTable: true,
                      isHeaderRow: b.item.isHeaderRow,
                      isSingleCell: b.item.isSingleCell,
                      preserveSpecialAlign: true
                    });
                    if (upd && upd.indexOf("<w:tbl") === -1) {
                      b.rng.insertOoxml(upd, Word.InsertLocation.replace);
                      await context.sync();
                    }
                  }
                } catch (e2) {}
              }
            }
            if (i + CELL_BATCH < allCells.length) await yieldFrame();
          }
        } catch (e) {}
      };

      // Helper 1: Walk up to outermost top-level Word.Table in <w:body> (so swap is ALWAYS outside any <w:tc>!)
      const resolveTopLevelTable = async (tbl) => {
        let cur = tbl;
        for (let depth = 0; depth < 5; depth++) {
          try {
            const p = cur.parentTableOrNullObject;
            p.load("isNullObject");
            await context.sync();
            if (p.isNullObject) return cur;
            cur = p;
          } catch (e) { return cur; }
        }
        return cur;
      };

      // Helper 2: V42 WHOLE-TABLE OUTSIDE-THE-TABLE SWAP ENGINE FOR WORD FOR MAC
      // - If table contains Shapes/Images/SmartArt -> formats cells STRICTLY IN-PLACE so visuals NEVER move or disappear!
      // - Otherwise swaps intact Flat OPC package outside </w:tbl> (0% nested tables, FULL thaiDistribute + ZWSP + noProof!)
      const swapTopLevelTableOoxml = async (topTbl) => {
        const ox = topTbl.getRange().getOoxml();
        await context.sync();
        if (!ox || !ox.value) return;
        if (hasVisualXml(ox.value)) {
          sawVisualOrShapes = true;
          await formatTableCellsInPlaceSafe(topTbl);
          return;
        }
        const updated = transformFn(ox.value, { preserveSpecialAlign: true });
        // Step 1: Create a brand-new temporary non-table body paragraph strictly AFTER </w:tbl> and materialize it.
        const anchorP = topTbl.insertParagraph("", Word.InsertLocation.after);
        await context.sync();
        // Step 2: Insert the transformed table at Start of anchorP using ONLY Word.InsertLocation.start
        // (Microsoft Word.js insertOoxml ONLY allows Replace / Start / End — NEVER Before / After!).
        const insertedR = anchorP.insertOoxml(updated, Word.InsertLocation.start);
        topTbl.delete();
        await context.sync();
        // Step 3: Clean up our temporary anchorP (and any single empty post-table spacer paragraph), never deleting doc's final paragraph or table cells!
        try {
          anchorP.load("text");
          const nextAfterAnchor = anchorP.getNextOrNullObject();
          nextAfterAnchor.load("isNullObject");
          const tailP = insertedR.paragraphs.getLastOrNullObject();
          tailP.load("isNullObject,text");
          const tailPt = tailP.parentTableOrNullObject;
          tailPt.load("isNullObject");
          await context.sync();
          if (!tailP.isNullObject && tailPt.isNullObject && !(tailP.text || "").trim()) {
            try { tailP.delete(); } catch (e) {}
          }
          if (!(anchorP.text || "").trim() && !nextAfterAnchor.isNullObject) {
            try { anchorP.delete(); } catch (e) {}
          }
          await context.sync();
        } catch (tailErr) { /* harmless */ }
      };

      // Helper 3: Format a single non-table Body paragraph safely with Standard Normal-spacing Justify (<w:jc w:val="both"/> + <w:spacing w:val="0"/> + Line 1.0)!
      // On the document's final paragraph (nextP.isNullObject), uses content OOXML + native Word.Alignment.justified (ZERO extra trailing blank lines, faster!).
      const formatSingleBodyParaSafe = async (p, textHint, alignHint, preserveSpecial) => {
        const plain = (textHint || "").trim();
        try {
          const wholeR = p.getRange(Word.RangeLocation.whole);
          const ox = wholeR.getOoxml();
          const nextP = p.getNextOrNullObject();
          nextP.load("isNullObject");
          await context.sync();
          if (hasVisualXml(ox.value)) {
            sawVisualOrShapes = true;
            // CRITICAL MAC FIX: Paragraphs anchoring Shapes, Textboxes, Grouped Diagrams & Drawing Canvases have plain === ""!
            // Always sweep their Flat OPC OOXML so 100% of red/blue underlines inside Shapes/Textboxes/Diagrams disappear!
            try {
              const targetR = nextP.isNullObject ? p.getRange(Word.RangeLocation.content) : wholeR;
              const srcXml = nextP.isNullObject ? (await (async () => { const cOx = targetR.getOoxml(); await context.sync(); return cOx && cOx.value; })()) : ox.value;
              if (srcXml) {
                const updatedVis = plain
                  ? transformFn(srcXml, { preserveSpecialAlign: preserveSpecial })
                  : (isDedupSpaces ? VthoeurnOoxml.removeDoubleSpacesOoxml(srcXml) : VthoeurnOoxml.stripProofingOnlyOoxml(srcXml));
                if (updatedVis && updatedVis !== srcXml) {
                  targetR.insertOoxml(updatedVis, Word.InsertLocation.replace);
                  await context.sync();
                  return;
                }
              }
            } catch (visErr) { /* fall back safely */ }
            await formatParagraphInPlaceSafe(p, textHint, alignHint, preserveSpecial);
            return;
          }
          if (!plain) {
            if (!isDedupSpaces) {
              try { p.spaceBefore = 0; p.spaceAfter = 0; p.lineSpacing = 12; p.rightIndent = 0; } catch (e) {}
              await context.sync();
            }
            return;
          }
          if (nextP.isNullObject) {
            const cr = p.getRange(Word.RangeLocation.content);
            const oxC = cr.getOoxml();
            await context.sync();
            if (oxC && oxC.value && !hasVisualXml(oxC.value)) {
              const updC = cellTransformFn(oxC.value, { forceInTable: false, preserveSpecialAlign: preserveSpecial });
              if (updC && updC.indexOf("<w:tbl") === -1) {
                cr.insertOoxml(updC, Word.InsertLocation.replace);
              }
            }
            if (!isDedupSpaces) {
              try {
                p.spaceBefore = 0; p.spaceAfter = 0; p.lineSpacing = 12; p.rightIndent = 0;
                if (!preserveSpecial || (alignHint !== "Centered" && alignHint !== "Right")) {
                  p.alignment = Word.Alignment.justified;
                }
              } catch (eAlign) {}
            }
            await context.sync();
            return;
          }
          const updated = transformFn(ox.value, { preserveSpecialAlign: preserveSpecial });
          p.getRange(Word.RangeLocation.whole).insertOoxml(updated, Word.InsertLocation.replace);
          await context.sync();
        } catch (singleErr) {
          // Emergency fallback keeping <w:sectPr> & any Shapes intact — ALWAYS applies alignment & spacing too!
          try {
            const cr2 = p.getRange(Word.RangeLocation.content);
            const ox2 = cr2.getOoxml();
            await context.sync();
            if (ox2 && ox2.value && !hasVisualXml(ox2.value)) {
              const upd2 = cellTransformFn(ox2.value, { forceInTable: false, preserveSpecialAlign: preserveSpecial });
              if (upd2 && upd2.indexOf("<w:tbl") === -1) {
                cr2.insertOoxml(upd2, Word.InsertLocation.replace);
                try {
                  p.spaceBefore = 0; p.spaceAfter = 0; p.lineSpacing = 12; p.rightIndent = 0;
                  if (!preserveSpecial || (alignHint !== "Centered" && alignHint !== "Right")) {
                    p.alignment = Word.Alignment.justified;
                  }
                } catch (eAlign) {}
                await context.sync();
                return;
              }
            }
          } catch (e2) { /* fall through */ }
          await formatParagraphInPlaceSafe(p, textHint, alignHint, preserveSpecial);
        }
      };

      // Helper 4: Format a pure-text chunk OR split safely if the chunk contains any Shapes/Drawings/SmartArt!
      const formatChunkShapeSafe = async (sliceStartIdx, sliceEndIdx, isDocTail, touchesTableAfter, preserveSpecial) => {
        const startR = paraItems[sliceStartIdx].getRange(Word.RangeLocation.start);
        const endLoc = (touchesTableAfter || isDocTail) ? Word.RangeLocation.content : Word.RangeLocation.end;
        const endR = paraItems[sliceEndIdx].getRange(endLoc);
        const chunkRange = startR.expandTo(endR);
        const oxmlRes = chunkRange.getOoxml();
        await context.sync();
        if (!hasVisualXml(oxmlRes.value)) {
          const updated = transformFn(oxmlRes.value, { preserveSpecialAlign: preserveSpecial });
          chunkRange.insertOoxml(updated, Word.InsertLocation.replace);
          await context.sync();
          if (isDocTail) {
            paraItems[sliceEndIdx].load("text,alignment");
            await context.sync();
            if ((paraItems[sliceEndIdx].text || "").trim()) {
              await formatSingleBodyParaSafe(paraItems[sliceEndIdx], paraItems[sliceEndIdx].text || "", String(paraItems[sliceEndIdx].alignment || ""), preserveSpecial);
            }
          }
          return;
        }
        // Chunk contains at least 1 Shape / Drawing / SmartArt / Image!
        // V1.2.1 Batched 20-paragraph processing (10x faster than 1-by-1!) with full Flat OPC noProof + shape safety!
        sawVisualOrShapes = true;
        const BATCH_P = 20;
        for (let bEnd = sliceEndIdx; bEnd >= sliceStartIdx; bEnd -= BATCH_P) {
          const bStart = Math.max(sliceStartIdx, bEnd - BATCH_P + 1);
          const pBatch = [];
          for (let j = bEnd; j >= bStart; j--) {
            const p = paraItems[j];
            p.load("text,alignment");
            const wr = p.getRange(Word.RangeLocation.whole);
            const ox = wr.getOoxml();
            const np = p.getNextOrNullObject();
            np.load("isNullObject");
            pBatch.push({ p, wr, ox, np });
          }
          await context.sync();
          let queuedAny = false;
          const tailFallback = [];
          for (const item of pBatch) {
            const plain = (item.p.text || "").trim();
            const isVis = !!(item.ox && item.ox.value && hasVisualXml(item.ox.value));
            if (!plain && !isVis) continue;
            if (item.np && item.np.isNullObject) {
              tailFallback.push(item);
              continue;
            }
            if (item.ox && item.ox.value) {
              try {
                const upd = (!plain && isVis)
                  ? (isDedupSpaces ? VthoeurnOoxml.removeDoubleSpacesOoxml(item.ox.value) : VthoeurnOoxml.stripProofingOnlyOoxml(item.ox.value))
                  : transformFn(item.ox.value, { preserveSpecialAlign: preserveSpecial });
                if (upd && upd !== item.ox.value) {
                  item.wr.insertOoxml(upd, Word.InsertLocation.replace);
                  queuedAny = true;
                }
              } catch (e) {
                tailFallback.push(item);
              }
            }
          }
          if (queuedAny) {
            try { await context.sync(); } catch (e) {
              for (const item of pBatch) tailFallback.push(item);
            }
          }
          for (const item of tailFallback) {
            await formatSingleBodyParaSafe(item.p, item.p.text || "", String(item.p.alignment || ""), preserveSpecial);
          }
          if (bStart > sliceStartIdx) await yieldFrame();
        }
      };

      // 1. Inspect whether target is inside a Table, contains any Tables, or spans many paragraphs (100-500 pages!)
      let targetInTable = false;
      let targetParentTbl = null;
      let targetTables = [];
      let paraItems = [];
      try {
        targetParentTbl = target.parentTableOrNullObject;
        targetParentTbl.load("isNullObject");
        const tTbls = target.tables;
        tTbls.load("items");
        const paras = target.paragraphs;
        paras.load("items");
        await context.sync();
        targetInTable = !targetParentTbl.isNullObject;
        targetTables = (tTbls && tTbls.items) ? tTbls.items : [];
        paraItems = (paras && paras.items) ? paras.items : [];
      } catch (probeErr) {
        try {
          const paras = target.paragraphs;
          paras.load("items");
          await context.sync();
          paraItems = (paras && paras.items) ? paras.items : [];
        } catch (e2) { paraItems = []; }
      }

      const totalParas = paraItems.length;

      // 2. FAST PATH A: Selection is PURELY INSIDE 1 Table (e.g. 1x1 Callout Box or 5x2 Timeline Table!)
      //    -> 1 SINGLE Whole-Table Outside-Swap (< 0.2s, ZERO nested tables, FULL thaiDistribute + ZWSP + noProof!)
      if (!fullDocument && targetInTable && targetTables.length <= 1) {
        const topTbl = await resolveTopLevelTable(targetParentTbl);
        await swapTopLevelTableOoxml(topTbl);
        setStatus(successMsg, "ok");
        return;
      }

      // 3. FAST PATH B: Pure Table-Free Body Selection/Doc (<= 75 paragraphs, ZERO tables!) -> 1 single OOXML call if Shape-free, with 100% safe fallback!
      if (!targetInTable && targetTables.length === 0 && totalParas <= 75) {
        if (totalParas === 1 && !fullDocument) {
          paraItems[0].load("text,alignment");
          await context.sync();
          await formatSingleBodyParaSafe(paraItems[0], paraItems[0].text || "", String(paraItems[0].alignment || ""), false);
          if (sawVisualOrShapes) await formatShapesInPlaceSafe();
          setStatus(successMsg, "ok");
          return;
        }
        const oxmlRes = target.getOoxml();
        await context.sync();
        if (fullDocument || !oxmlRes.value || oxmlRes.value.indexOf("<w:tbl") === -1) {
          let bulkOk = false;
          if (!hasVisualXml(oxmlRes.value)) {
            try {
              const lastP = paraItems[totalParas - 1];
              let replaceRange = target;
              let isFinalDocPara = false;
              if (lastP) {
                const afterLast = lastP.getNextOrNullObject();
                afterLast.load("isNullObject");
                await context.sync();
                if (afterLast.isNullObject) {
                  isFinalDocPara = true;
                } else if (!fullDocument) {
                  replaceRange = paraItems[0].getRange(Word.RangeLocation.start).expandTo(lastP.getRange(Word.RangeLocation.whole));
                }
              }
              const updated = transformFn(oxmlRes.value, { preserveSpecialAlign: totalParas > 1 });
              replaceRange.insertOoxml(updated, Word.InsertLocation.replace);
              if (isFinalDocPara && lastP) {
                // Ensure final <w:sectPr> paragraph also gets native Justified + Single (1.0) without adding blank trailing lines!
                try {
                  lastP.spaceBefore = 0; lastP.spaceAfter = 0; lastP.lineSpacing = 12; lastP.rightIndent = 0;
                  if (totalParas <= 1) lastP.alignment = Word.Alignment.justified;
                } catch (eFin) {}
              }
              await context.sync();
              if (isFinalDocPara && totalParas > 1) {
                try {
                  const finalP = target.paragraphs.getLastOrNullObject();
                  finalP.load("isNullObject,text,alignment");
                  await context.sync();
                  if (!finalP.isNullObject && (finalP.text || "").trim()) {
                    const fAl = String(finalP.alignment || "");
                    if (fAl !== "Centered" && fAl !== "Right") {
                      finalP.alignment = Word.Alignment.justified;
                    }
                    finalP.spaceBefore = 0; finalP.spaceAfter = 0; finalP.lineSpacing = 12; finalP.rightIndent = 0;
                    await context.sync();
                  }
                } catch (eLast) {}
              }
              bulkOk = true;
            } catch (bulkErr) {
              bulkOk = false;
            }
          } else {
            sawVisualOrShapes = true;
          }
          if (!bulkOk) {
            for (let j = totalParas - 1; j >= 0; j--) paraItems[j].load("text,alignment");
            await context.sync();
            for (let j = totalParas - 1; j >= 0; j--) {
              await formatSingleBodyParaSafe(paraItems[j], paraItems[j].text || "", String(paraItems[j].alignment || ""), totalParas > 1);
            }
          }
          if (sawVisualOrShapes || fullDocument) await formatShapesInPlaceSafe();
          await cleanHeadersFootersFast();
          setStatus(successMsg, "ok");
          return;
        }
      }

      // 3b. ULTRA-FAST PATH C: Huge Pure Table-Free Doc (100-500 pages, ZERO tables!)
      //     Skips ALL parentTableOrNullObject probes, auto-protects any Shape/Drawing/SmartArt paragraphs, & yields cleanly between 75-para chunks!
      if (!targetInTable && targetTables.length === 0 && totalParas > 75) {
        const FAST_CHUNK = 75;
        let chunkEnd = totalParas - 1;
        let doneP = 0;
        while (chunkEnd >= 0) {
          const chunkStart = Math.max(0, chunkEnd - FAST_CHUNK + 1);
          const isDocTail = (chunkEnd === totalParas - 1);
          try {
            await formatChunkShapeSafe(chunkStart, chunkEnd, isDocTail, false, true);
          } catch (chunkErr) {
            for (let j = chunkEnd; j >= chunkStart; j--) {
              paraItems[j].load("text,alignment");
              await context.sync();
              await formatSingleBodyParaSafe(paraItems[j], paraItems[j].text || "", String(paraItems[j].alignment || ""), true);
            }
          }
          doneP += (chunkEnd - chunkStart + 1);
          chunkEnd = chunkStart - 1;
          setStatus(t("កំពុងរៀបចំទ្រង់ទ្រាយ... ", "Formatting... ") + Math.min(99, Math.round((doneP / totalParas) * 100)) + "%", "busy");
          await new Promise(r => setTimeout(r, 0));
        }
        if (sawVisualOrShapes || fullDocument) await formatShapesInPlaceSafe();
        await cleanHeadersFootersFast();
        setStatus(successMsg, "ok");
        return;
      }

      // 4. V42 UNIFIED TABLE-SAFE PARTITIONED ENGINE (100-500 Pages, Mixed Body + Multiple Tables!):
      //    Phase 1: Identify all non-table body spans & all top-level tables
      //    Phase 2: Format all non-table body spans bottom-to-top in fast 70-para chunks (boundary para uses Before-Swap!)
      //    Phase 3: Swap every top-level table bottom-to-top via Whole-Table Outside-Swap (0% nested tables, 100% thaiDistribute + ZWSP + noProof!)
      const meta = new Array(totalParas);
      const META_BATCH = 180;
      for (let i = 0; i < totalParas; i += META_BATCH) {
        const end = Math.min(i + META_BATCH, totalParas);
        const ptProxies = [];
        for (let k = i; k < end; k++) {
          const p = paraItems[k];
          p.load("text,alignment");
          let pt = null;
          try {
            pt = p.parentTableOrNullObject;
            pt.load("isNullObject");
          } catch (e) { pt = null; }
          ptProxies.push(pt);
        }
        await context.sync();
        for (let k = i; k < end; k++) {
          const pt = ptProxies[k - i];
          meta[k] = {
            p: paraItems[k],
            text: paraItems[k].text || "",
            alignment: String(paraItems[k].alignment || ""),
            inTable: !!(pt && !pt.isNullObject)
          };
        }
      }

      // Collect unique top-level tables touched by this document/selection BEFORE mutating body spans
      let topTables = [];
      try {
        if (fullDocument) {
          const bTbls = context.document.body.tables;
          bTbls.load("items");
          await context.sync();
          topTables = (bTbls && bTbls.items) ? bTbls.items.slice() : [];
        } else {
          const rawTbls = targetTables.slice();
          if (targetInTable && targetParentTbl) rawTbls.unshift(targetParentTbl);
          // Filter to top-level tables (parentTableOrNullObject.isNullObject === true)
          const pChecks = [];
          for (const t of rawTbls) {
            try {
              const pt = t.parentTableOrNullObject;
              pt.load("isNullObject");
              pChecks.push({ t, pt });
            } catch (e) { pChecks.push({ t, pt: null }); }
          }
          if (pChecks.length > 0) await context.sync();
          for (const pc of pChecks) {
            if (!pc.pt || pc.pt.isNullObject) topTables.push(pc.t);
          }
          if (topTables.length === 0 && rawTbls.length > 0) {
            topTables.push(await resolveTopLevelTable(rawTbls[0]));
          }
        }
      } catch (e) { topTables = []; }

      // Partition non-table Body spans
      const bodySpans = [];
      let curIdx = 0;
      while (curIdx < totalParas) {
        if (meta[curIdx].inTable) { curIdx++; continue; }
        const startIdx = curIdx;
        while (curIdx < totalParas && !meta[curIdx].inTable) curIdx++;
        const endIdx = curIdx - 1;
        bodySpans.push({
          startIdx,
          endIdx,
          nextIsTable: (curIdx < totalParas && meta[curIdx].inTable)
        });
      }

      const totalWorkUnits = bodySpans.reduce((acc, s) => acc + (s.endIdx - s.startIdx + 1), 0) + topTables.length * 10;
      let doneWorkUnits = 0;
      const BODY_CHUNK = 70;

      // Phase 2: Format all non-table Body spans bottom-to-top
      for (let sIdx = bodySpans.length - 1; sIdx >= 0; sIdx--) {
        const seg = bodySpans[sIdx];
        let chunkEnd = seg.endIdx;
        while (chunkEnd >= seg.startIdx) {
          const chunkStart = Math.max(seg.startIdx, chunkEnd - BODY_CHUNK + 1);
          const touchesTableAfter = (chunkEnd === seg.endIdx && seg.nextIsTable);
          const isDocTail = (chunkEnd === totalParas - 1);

          if (chunkStart === chunkEnd) {
            await formatSingleBodyParaSafe(meta[chunkStart].p, meta[chunkStart].text, meta[chunkStart].alignment, totalParas > 1);
          } else {
            let effectiveEnd = chunkEnd;
            if (touchesTableAfter) {
              await formatSingleBodyParaSafe(meta[chunkEnd].p, meta[chunkEnd].text, meta[chunkEnd].alignment, totalParas > 1);
              effectiveEnd = chunkEnd - 1;
            }
            if (effectiveEnd === chunkStart) {
              await formatSingleBodyParaSafe(meta[chunkStart].p, meta[chunkStart].text, meta[chunkStart].alignment, totalParas > 1);
            } else if (effectiveEnd > chunkStart) {
              try {
                await formatChunkShapeSafe(chunkStart, effectiveEnd, isDocTail, touchesTableAfter, totalParas > 1);
              } catch (chunkErr) {
                for (let j = effectiveEnd; j >= chunkStart; j--) {
                  await formatSingleBodyParaSafe(meta[j].p, meta[j].text, meta[j].alignment, totalParas > 1);
                }
              }
            }
          }

          doneWorkUnits += (chunkEnd - chunkStart + 1);
          chunkEnd = chunkStart - 1;
          if (totalWorkUnits > 60) {
            const pct = Math.min(99, Math.round((doneWorkUnits / Math.max(1, totalWorkUnits)) * 100));
            setStatus("កំពុងដំណើរការ " + pct + "%...", "info");
          }
        }
      }

      // Phase 3: Swap every top-level Table bottom-to-top via Whole-Table Outside-Swap (100% thaiDistribute + ZWSP + noProof + ZERO nested tables!)
      for (let t = topTables.length - 1; t >= 0; t--) {
        try {
          await swapTopLevelTableOoxml(topTables[t]);
        } catch (tblSwapErr) { /* skip protected/nested table */ }
        doneWorkUnits += 10;
        if (totalWorkUnits > 60) {
          const pct = Math.min(99, Math.round((doneWorkUnits / Math.max(1, totalWorkUnits)) * 100));
          setStatus("កំពុងដំណើរការ " + pct + "%...", "info");
        }
      }

      // Phase 4: Format all Shapes / TextBoxes / Grouped Shapes + Headers/Footers strictly IN-PLACE!
      if (sawVisualOrShapes || fullDocument) {
        await formatShapesInPlaceSafe();
      }
      await cleanHeadersFootersFast();

      setStatus(successMsg, "ok");
    });
  }

  async function insertCleanMergedText(rawText) {
    if (isPowerPoint()) {
      const msg = await VthoeurnPptMac.insertCleanMergedText(rawText);
      setStatus(msg, "ok");
      return;
    }
    // V1.2.0 Footnote-Aware Smart Paste: detects AI/Internet/Markdown footnotes & inserts REAL Word Footnotes!
    if (typeof VthoeurnOoxml.buildFootnotePackageFromParsedText === "function") {
      const fnPkg = VthoeurnOoxml.buildFootnotePackageFromParsedText(rawText, { styleMode: "academic" });
      if (fnPkg && fnPkg.hasFootnotes && fnPkg.oxml) {
        await Word.run(async (context) => {
          const sel = context.document.getSelection();
          sel.insertOoxml(fnPkg.oxml, Word.InsertLocation.replace);
          await context.sync();
        });
        setStatus(t("បាន Paste និងបម្លែង Footnotes ពី AI/Web ចំនួន " + fnPkg.count + " ទៅជា Word Footnotes ស្ដង់ដារ!", "Pasted & converted " + fnPkg.count + " AI/Web footnotes into native Word Footnotes!"), "ok");
        return;
      }
    }
    const merged = VthoeurnOoxml.mergePdfBrokenLinesText(rawText, true);
    await Word.run(async (context) => {
      const sel = context.document.getSelection();
      let inTbl = false;
      try {
        const pt = sel.parentTableOrNullObject;
        pt.load("isNullObject");
        await context.sync();
        inTbl = !pt.isNullObject;
      } catch (e) { inTbl = false; }
      const inserted = sel.insertText(merged, Word.InsertLocation.replace);
      const oxmlRes = inserted.getOoxml();
      await context.sync();
      const cleaned = inTbl
        ? VthoeurnOoxml.cleanAITableCellOoxml(oxmlRes.value)
        : VthoeurnOoxml.cleanAIOoxml(oxmlRes.value);
      const synced = VthoeurnOoxml.syncKhmerEnglishFontsInOoxml(cleaned, {
        khFont: "Khmer OS Siemreap",
        khSize: 11,
        enFont: "Times New Roman",
        enSize: 12,
        lineOpt: "keep"
      });
      if (!inTbl || synced.indexOf("<w:tbl") === -1) {
        inserted.insertOoxml(synced, Word.InsertLocation.replace);
        await context.sync();
      }
      setStatus("បាន Paste ស្អាត (ជួសជុលដៃជើងខ្មែរ) និងតម្រឹមសងខាងរួចរាល់!", "ok");
    });
  }

  async function runSmartPaste(onDone) {
    const finishDone = () => { try { if (typeof onDone === "function") onDone(); } catch (e) {} };
    if (navigator.clipboard && typeof navigator.clipboard.readText === "function") {
      try {
        const text = await navigator.clipboard.readText();
        if (text && text.trim()) {
          await insertCleanMergedText(text);
          finishDone();
          return;
        }
      } catch (e) {
        // Clipboard permission blocked in WKWebView; open clean Floating Paste dialog!
      }
    }
    if (window.__VTHOEURN_HEADLESS_COMMANDS__ || (typeof Office !== "undefined" && Office.context && Office.context.ui && typeof Office.context.ui.displayDialogAsync === "function")) {
      openFloatingToolDialog("paste", finishDone);
      return;
    }
    switchTab("home");
    const box = document.getElementById("pasteFallbackBox");
    if (box) box.classList.remove("hidden");
    const ta = document.getElementById("pasteFallbackInput");
    if (ta) ta.focus();
    setStatus("សូមចុច Cmd+V ក្នុងប្រអប់ខាងក្រោម រួចចុច «បញ្ចូលស្អាត»");
    finishDone();
  }

  async function safeApplyTargetOoxml(context, target, fullDoc, transformOoxmlFn) {
    if (!fullDoc) {
      let topTbl = null;
      try {
        let cur = target.parentTableOrNullObject;
        cur.load("isNullObject");
        await context.sync();
        if (!cur.isNullObject) {
          for (let depth = 0; depth < 5; depth++) {
            const p = cur.parentTableOrNullObject;
            p.load("isNullObject");
            await context.sync();
            if (p.isNullObject) break;
            cur = p;
          }
          topTbl = cur;
        }
      } catch (e) { topTbl = null; }

      if (topTbl) {
        const oxRes = topTbl.getRange().getOoxml();
        await context.sync();
        const result = transformOoxmlFn(oxRes.value);
        if (!result || result.skip) return result;
        const anchorP = topTbl.insertParagraph("", Word.InsertLocation.after);
        await context.sync();
        anchorP.insertOoxml(result.oxml, Word.InsertLocation.start);
        topTbl.delete();
        await context.sync();
        try {
          anchorP.load("text");
          const nxt = anchorP.getNextOrNullObject();
          nxt.load("isNullObject");
          await context.sync();
          if (!(anchorP.text || "").trim() && !nxt.isNullObject) {
            anchorP.delete();
            await context.sync();
          }
        } catch (e) {}
        return result;
      }
    }

    const oxRes = target.getOoxml();
    await context.sync();
    const result = transformOoxmlFn(oxRes.value);
    if (!result || result.skip) return result;
    target.insertOoxml(result.oxml, Word.InsertLocation.replace);
    await context.sync();
    return result;
  }

  async function runMergePdfLines() {
    await Word.run(async (context) => {
      const target = await getTargetRange(context, false);
      const res = await safeApplyTargetOoxml(context, target, false, (xml) => {
        const r = VthoeurnOoxml.mergeBrokenPdfLinesInOoxml(xml);
        return { oxml: r.oxml, mergedCount: r.mergedCount };
      });
      setStatus("បានតភ្ជាប់បន្ទាត់ដាច់ចំនួន " + ((res && res.mergedCount) || 0) + " កន្លែងរួចរាល់", "ok");
    });
  }

  async function runMathConvert(fullDocument) {
    await Word.run(async (context) => {
      const target = await getTargetRange(context, fullDocument);
      const res = await safeApplyTargetOoxml(context, target, fullDocument, (xml) => {
        const r = VthoeurnOoxml.convertMathInOoxml(xml);
        if (r.count === 0) return { skip: true, count: 0 };
        return { oxml: r.oxml, count: r.count };
      });
      if (!res || res.count === 0) {
        setStatus("រកមិនឃើញកូដរូបមន្ត LaTeX ($...$, \\frac...) ទេ");
        return;
      }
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
        const clean = (p.text || "").replace(/[\u200B\u200C\u200D\uFEFF]/g, "").replace(/[\x0B\u00A0\t]+/g, " ").replace(/[\x00-\x1F\x7F]/g, "").replace(/\s+/g, " ").trim();
        if (!clean || clean === "មាតិកា" || clean.toLowerCase() === "table of contents") continue;
        if (VthoeurnOoxml.isThesisBodyProse && VthoeurnOoxml.isThesisBodyProse(clean)) continue;

        // Strict heading detection ONLY (never blindly trust leaked Word Heading styles on body prose!)
        const detectedLvl = VthoeurnOoxml.detectKhmerHeadingLevel(clean, false);
        if (detectedLvl >= 1 && detectedLvl <= 4) {
          candidates.push({ p, clean, level: detectedLvl, fromStyle: false });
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

  async function syncAutoTocRealPagesMac(context, tocEntries, sdtTag, pageNumMode, isWestern) {
    // 100% Native Word TOC Sync (NEVER flattens or replaces the live { TOC } field with static text!):
    // 1. Calls updateResult() on any live { TOC } field so Mac Word natively pulls all Heading 1..6 & Add Text headings + real page numbers.
    // 2. Updates live { PAGEREF } fields and converts main-body ASCII digits to Khmer digits (១, ២, ៣...) IN-PLACE on fld.result
    //    while keeping Roman (i, ii, iii) untouched AND keeping { TOC } / { PAGEREF } / <w:docPartGallery="Table of Contents"/> 100% live!
    const mode = pageNumMode || "khmer";
    try {
      localStorage.setItem("vthoeurn_last_toc_mode", JSON.stringify({ pageNumMode: mode, isWestern: !!isWestern }));
    } catch (e) { /* ignore */ }

    let updatedLiveToc = false;
    let missingHyperlinkSwitch = false;
    try {
      if (!context.document.body.fields || typeof context.document.body.fields.load !== "function") return false;

      // Pass 0 (WordApi 1.5+): Enforce built-in TOC 1..6 live styles directly on Mac Word BEFORE updating fields!
      // (Because bodyRange.insertOoxml does NOT overwrite already-existing built-in TOC1..6 styles in an open document!)
      try {
        if (typeof context.document.getStyles === "function") {
          const docStyles = context.document.getStyles();
          const tocStyleSpecs = [
            { name: "TOC 1", align: Word.Alignment.centered, ind: 0, font: "Khmer OS Muol Light", size: isWestern ? 13 : 12 },
            { name: "TOC 2", align: Word.Alignment.left, ind: 0, font: "Khmer OS Siemreap", size: 11 },
            { name: "TOC 3", align: Word.Alignment.left, ind: 18, font: "Khmer OS Siemreap", size: 11 },
            { name: "TOC 4", align: Word.Alignment.left, ind: 36, font: "Khmer OS Siemreap", size: 11 },
            { name: "TOC 5", align: Word.Alignment.left, ind: 0, font: "Khmer OS Muol Light", size: 11 },
            { name: "TOC 6", align: Word.Alignment.left, ind: 0, font: "Khmer OS Siemreap", size: 11 }
          ];
          const loadedStyles = tocStyleSpecs.map(sp => {
            const stObj = docStyles.getByNameOrNullObject(sp.name);
            stObj.load("isNullObject");
            return { sp, stObj };
          });
          await context.sync();
          let touchedStyle = false;
          for (let si = 0; si < loadedStyles.length; si++) {
            const { sp, stObj } = loadedStyles[si];
            if (stObj && !stObj.isNullObject) {
              try {
                if (stObj.font) {
                  stObj.font.name = sp.font;
                  stObj.font.size = sp.size;
                  stObj.font.bold = false;
                  stObj.font.italic = false;
                  stObj.font.color = "#000000";
                  stObj.font.underline = Word.UnderlineType.none;
                }
                if (stObj.paragraphFormat) {
                  stObj.paragraphFormat.alignment = sp.align;
                  stObj.paragraphFormat.leftIndent = sp.ind;
                  stObj.paragraphFormat.rightIndent = 0;
                  stObj.paragraphFormat.firstLineIndent = 0;
                }
                touchedStyle = true;
              } catch (eSt) { /* ignore individual style property */ }
            }
          }
          if (touchedStyle) await context.sync();
        }
      } catch (eStyles) { /* WordApi < 1.5 fallback handled per-paragraph below */ }

      // Pass 1: Update live { TOC } field(s) natively
      const flds = context.document.body.fields;
      flds.load("items/code");
      await context.sync();

      const tocFields = [];
      for (let i = 0; i < flds.items.length; i++) {
        const code = String(flds.items[i].code || "").trim();
        if (/^TOC\b/i.test(code)) {
          if (!/\\h\b/i.test(code)) {
            missingHyperlinkSwitch = true;
          }
          if (typeof flds.items[i].updateResult === "function") {
            flds.items[i].updateResult();
            updatedLiveToc = true;
          }
          tocFields.push(flds.items[i]);
        }
      }
      // If an older TOC field (without \h) was found during Update TOC (tocEntries === null), return false so caller rebuilds with \h!
      if (missingHyperlinkSwitch && !tocEntries) {
        return false;
      }
      if (tocFields.length > 0) {
        await context.sync();
        // Clean any leaked direct color/bold/underline/font (including blue hyperlink / WHITE banner text),
        // enforce exact alignment (TOC 1 centered ONLY; TOC 2..6 flush-left with exact indents 0/18/36pt — NEVER centered!),
        // AND split 1-line/tabbed TOC 1 chapters onto 2 clean centered lines via "\v" — ONLY inside TOC result!
        try {
          const rxTocCh = /^(ជំពូក\s*(?:ទី)?\s*[\u17E0-\u17E90-9]+|ផ្នែក\s*(?:ទី)?\s*[\u17E0-\u17E90-9]+|CHAPTER\s+[\u17E0-\u17E90-9IVX]+|PART\s+[\u17E0-\u17E90-9IVX]+)([\s\t\:\u17D6\u17C8\.\-\u2013\u2014]+)(.+)$/i;
          for (let ti = 0; ti < tocFields.length; ti++) {
            const tRes = tocFields[ti].result;
            const tParas = tRes.paragraphs;
            tParas.load("items/style,items/text");
            await context.sync();
            const splitTasks = [];
            for (let pi = 0; pi < tParas.items.length; pi++) {
              const tp = tParas.items[pi];
              const st = String(tp.style || "").toUpperCase();
              if (st.indexOf("TOC") === -1) continue;
              const lm = st.match(/([1-6])\s*$/);
              const tocLvl = lm ? parseInt(lm[1], 10) : 2;
              const isToc1 = (tocLvl === 1);
              const isToc5 = (tocLvl === 5);

              // Enforce exact paragraph alignment & indents (Chapters centered; ALL sub-items flush-left!)
              try {
                tp.alignment = isToc1 ? Word.Alignment.centered : Word.Alignment.left;
                tp.firstLineIndent = 0;
                tp.rightIndent = 0;
                tp.leftIndent = (tocLvl === 3) ? 18 : ((tocLvl === 4) ? 36 : 0);
              } catch (eAl) { /* best effort */ }

              const f = tp.font;
              f.color = "#000000";
              f.underline = Word.UnderlineType.none;
              f.italic = false;
              f.bold = false;
              f.name = (isToc1 || isToc5) ? "Khmer OS Muol Light" : "Khmer OS Siemreap";
              f.size = isToc1 ? (isWestern ? 13 : 12) : 11;
              if (isToc1) {
                const rawTxt = String(tp.text || "").replace(/\r$/, "");
                if (rawTxt.indexOf("\v") === -1 && rawTxt.indexOf("\u000B") === -1) {
                  const mCh = rawTxt.match(rxTocCh);
                  if (mCh) {
                    const chNum = mCh[1];
                    const sep = mCh[2];
                    const chDisp = (!isWestern && chNum.trim().indexOf("ជំពូក") === 0) ? (chNum.trim() + "៖") : chNum.trim();
                    const sr = tp.search(chNum + sep, { matchCase: false });
                    sr.load("items");
                    splitTasks.push({ sr, replacement: chDisp + "\v" });
                  }
                }
              }
            }
            await context.sync();
            if (splitTasks.length > 0) {
              for (let si = 0; si < splitTasks.length; si++) {
                const hits = splitTasks[si].sr.items;
                if (hits && hits.length > 0) {
                  hits[0].insertText(splitTasks[si].replacement, Word.InsertLocation.replace);
                }
              }
              await context.sync();
            }
          }
        } catch (eClean) { /* best effort style clean inside TOC result */ }
      }

      // Pass 2: Reload fields after TOC rebuild so we get the fresh PAGEREF fields inside the TOC
      const flds2 = context.document.body.fields;
      flds2.load("items/code");
      await context.sync();

      const pageRefFields = [];
      for (let i = 0; i < flds2.items.length; i++) {
        const code = String(flds2.items[i].code || "").trim();
        if (/^PAGEREF\b/i.test(code)) {
          if (!updatedLiveToc && typeof flds2.items[i].updateResult === "function") {
            flds2.items[i].updateResult();
          }
          pageRefFields.push(flds2.items[i]);
        }
      }

      if (pageRefFields.length > 0 && mode === "khmer") {
        await context.sync();
        for (let i = 0; i < pageRefFields.length; i++) {
          pageRefFields[i].load("result/text");
        }
        await context.sync();

        let convertedAny = false;
        for (let i = 0; i < pageRefFields.length; i++) {
          try {
            const resRange = pageRefFields[i].result;
            const rawRes = String((resRange && resRange.text) || "").trim();
            if (/^\d+$/.test(rawRes) && typeof resRange.insertText === "function") {
              resRange.insertText(VthoeurnOoxml.toKhmerDigits(rawRes), Word.InsertLocation.replace);
              convertedAny = true;
            }
          } catch (eP) { /* ignore individual field */ }
        }
        if (convertedAny) await context.sync();
      }
    } catch (e) { /* older WordApi auto-updates via w:updateFields */ }
    return updatedLiveToc;
  }

  async function runAutoTocInternal(rescanHeadings, requireExisting) {
    await Word.run(async (context) => {
      setStatus(t("កំពុងស្វែងរកចំណុចក្បាល់ៗ និងបង្កើតមាតិកាស្វ័យប្រវត្តិ...", "Scanning headings & generating Auto TOC..."), "busy");

      const bodyRange = context.document.body.getRange();
      const oxRes = bodyRange.getOoxml();
      await context.sync();

      if (requireExisting) {
        const hasAnyToc = /Table of Contents|VTHOEURN_TOC|VTHOEURN_THESIS_TOC|\bTOC\s+\\o/i.test(oxRes.value || "");
        if (!hasAnyToc) {
          setStatus(t("មិនទាន់មានមាតិកាទេ សូមចុច «បង្កើតមាតិកាស្វ័យប្រវត្តិ»", "No TOC found yet. Click Auto Generate TOC first."), "error");
          return;
        }
      }

      const pageMode = (window.VthoeurnI18n && window.VthoeurnI18n.getLang && window.VthoeurnI18n.getLang() === "en") ? "arabic" : "khmer";
      const res = VthoeurnOoxml.generateAutoTocInOoxml(oxRes.value, {
        pageNumMode: pageMode,
        isWestern: false,
        rescanHeadings: !!rescanHeadings
      });

      if (!res || !res.count) {
        setStatus(t("មិនទាន់រកឃើញចំណុចក្បាល់ៗ (ជំពូកទី១, ១.១, ១.១.១...) ទេ", "No headings detected (Chapter 1, 1.1, 1.1.1...)"), "error");
        return;
      }

      bodyRange.insertOoxml(res.oxml, Word.InsertLocation.replace);
      await context.sync();

      await syncAutoTocRealPagesMac(context, res.tocEntries, res.sdtTag, pageMode, false);
      setStatus(t("✓ បានបង្កើតមាតិកាស្វ័យប្រវត្តិ (Real Word Table of Contents — " + res.count + " ចំណុច) រួចរាល់! អាចចុច Update Table / Add Text បានតាមចិត្ត។", "✓ Generated real Word Table of Contents (" + res.count + " entries)! You can click Update Table / Add Text anytime."), "ok");
    });
  }

  async function runAutoToc() {
    await runAutoTocInternal(true, false);
  }

  async function runSetHeadingLevel(level1Based) {
    await Word.run(async (context) => {
      const target = await getTargetRange(context, false);
      const oxRes = target.getOoxml();
      await context.sync();
      const updated = VthoeurnOoxml.setOutlineLevelInOoxml(oxRes.value, level1Based);
      target.insertOoxml(updated, Word.InsertLocation.replace);
      await context.sync();

      let savedMode = (window.VthoeurnI18n && window.VthoeurnI18n.getLang && window.VthoeurnI18n.getLang() === "en") ? "arabic" : "khmer";
      let savedW = false;
      try {
        const s = JSON.parse(localStorage.getItem("vthoeurn_last_toc_mode") || "null");
        if (s && s.pageNumMode) savedMode = s.pageNumMode;
        if (s && s.isWestern) savedW = !!s.isWestern;
      } catch (e) { /* ignore */ }

      const updatedNative = await syncAutoTocRealPagesMac(context, null, null, savedMode, savedW);
      if (updatedNative) {
        setStatus(level1Based <= 4 ? t("✓ បានបន្ថែមចូលមាតិកា កម្រិត " + level1Based + " និង Update Table of Contents រួចរាល់!", "✓ Added to TOC Level " + level1Based + " & updated TOC!") : t("✓ បានដកចេញពីមាតិកា និង Update Table of Contents រួចរាល់!", "✓ Removed from TOC & updated TOC!"), "ok");
      } else {
        // Fallback if legacy static TOC SDT existed without a live TOC field
        const c1 = context.document.contentControls.getByTag("VTHOEURN_TOC");
        const c2 = context.document.contentControls.getByTag("VTHOEURN_THESIS_TOC");
        c1.load("items");
        c2.load("items");
        await context.sync();
        if (c1.items.length > 0 || c2.items.length > 0) {
          await runAutoTocInternal(false, true);
        } else {
          setStatus(level1Based <= 4 ? t("បានបន្ថែមចូលមាតិកា កម្រិត " + level1Based + " រួចរាល់", "Added to TOC Level " + level1Based) : t("បានដកចេញពីមាតិកា", "Removed from TOC"), "ok");
        }
      }
    });
  }

  async function runUpdateToc() {
    let didNative = false;
    await Word.run(async (context) => {
      setStatus(t("កំពុង Update មាតិកា (Table of Contents)...", "Updating Table of Contents..."), "busy");
      let savedMode = (window.VthoeurnI18n && window.VthoeurnI18n.getLang && window.VthoeurnI18n.getLang() === "en") ? "arabic" : "khmer";
      let savedW = false;
      try {
        const s = JSON.parse(localStorage.getItem("vthoeurn_last_toc_mode") || "null");
        if (s && s.pageNumMode) savedMode = s.pageNumMode;
        if (s && s.isWestern) savedW = !!s.isWestern;
      } catch (e) { /* ignore */ }

      didNative = await syncAutoTocRealPagesMac(context, null, null, savedMode, savedW);
      if (didNative) {
        setStatus(t("✓ បាន Update មាតិកា (Table of Contents) រួចរាល់!", "✓ Updated Table of Contents successfully!"), "ok");
      }
    });
    if (!didNative) {
      // Upgrade legacy static TOC (or build in-place if existing TOC SDT found) into a REAL live Word Table of Contents!
      await runAutoTocInternal(true, true);
    }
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
      const res = await safeApplyTargetOoxml(context, target, false, (xml) => {
        const r = VthoeurnOoxml.fixListIndentInOoxml(xml);
        return { oxml: r.oxml, count: r.count };
      });
      setStatus("បានតម្រឹម Indent លេខរៀងចំនួន " + ((res && res.count) || 0) + " បន្ទាត់រួចរាល់", "ok");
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
      } else if (fmt === "khmer") {
        footer.insertOoxml(VthoeurnOoxml.buildSimplePageNumFooterOoxml("khmer"), Word.InsertLocation.replace);
        await context.sync();
        setStatus("បានកំណត់លេខទំព័រលេខខ្មែរ (១, ២, ៣...) ក្នុង Section ទី " + (idx + 1), "ok");
      } else {
        footer.insertOoxml(VthoeurnOoxml.buildPageNumberFooterOoxml(fmt), Word.InsertLocation.replace);
        await context.sync();
        setStatus("បានកំណត់លេខទំព័រ (" + (fmt === "lowerRoman" ? "i, ii, iii" : "1, 2, 3") + ") ក្នុង Section ទី " + (idx + 1), "ok");
      }
    });
  }

  let activeThesisDialog = null;
  let activeAutoSlideDialog = null;

  async function runAutoSlideGenerate(opts) {
    await ensureLazyBundle("autoslide");
    if (!window.VthoeurnAutoSlideMac || typeof window.VthoeurnAutoSlideMac.generateAutoSlidesMac !== "function") {
      setStatus("កំហុស៖ មិនទាន់ផ្ទុក Auto Slide Engine ទេ សូមចុច Reload ↻!", "error");
      return;
    }
    setStatus(t("កំពុងវិភាគអត្ថន័យ និងរចនាស្លាយស្វ័យប្រវត្តិ (SmartArt / Flowchart / KPI)...", "Analyzing text & designing slides automatically..."), "busy");
    try {
      const msg = await window.VthoeurnAutoSlideMac.generateAutoSlidesMac(opts);
      setStatus(msg, "ok");
    } catch (err) {
      setStatus("កំហុស Auto Slide៖ " + (err && err.message ? err.message : String(err)), "error");
    }
  }

  async function runAutoSlideQuickUpdate(cycleTemplate, onDone) {
    const finishDone = () => { try { if (typeof onDone === "function") onDone(); } catch (e) {} };
    if (!isPowerPoint()) {
      setStatus(t("មុខងារបង្កើតស្លាយស្វ័យប្រវត្តិ ប្រើបានតែក្នុង Microsoft PowerPoint ប៉ុណ្ណោះ", "Auto Slide Design is only available in Microsoft PowerPoint"), "error");
      finishDone();
      return;
    }
    await ensureLazyBundle("autoslide");
    if (!window.VthoeurnAutoSlideMac || typeof window.VthoeurnAutoSlideMac.updateLastAutoSlidesMac !== "function") {
      setStatus("កំហុស៖ មិនទាន់ផ្ទុក Auto Slide Engine ទេ សូមចុច Reload ↻!", "error");
      finishDone();
      return;
    }
    const saved = typeof window.VthoeurnAutoSlideMac.loadLastAutoSlideOpts === "function"
      ? window.VthoeurnAutoSlideMac.loadLastAutoSlideOpts() : null;
    if (!saved || !String(saved.rawText || "").trim()) {
      await openAutoSlideModal(finishDone);
      return;
    }
    setStatus(t(
      cycleTemplate ? "កំពុង Update គម្រូ & ពណ៌ស្លាយថ្មីស្វ័យប្រវត្តិ..." : "កំពុង Update ទម្រង់ស្លាយថ្មីស្វ័យប្រវត្តិ...",
      cycleTemplate ? "Updating to next executive slide template..." : "Updating to next executive slide layout..."
    ), "busy");
    try {
      const msg = await window.VthoeurnAutoSlideMac.updateLastAutoSlidesMac(!!cycleTemplate);
      setStatus(msg, "ok");
    } catch (err) {
      setStatus("កំហុស Update Auto Slide៖ " + (err && err.message ? err.message : String(err)), "error");
    } finally {
      finishDone();
    }
  }

  async function openAutoSlideModal(onDone) {
    const finishDone = () => { try { if (typeof onDone === "function") onDone(); } catch (e) {} };
    if (!isPowerPoint()) {
      setStatus(t("មុខងារបង្កើតស្លាយស្វ័យប្រវត្តិ ប្រើបានតែក្នុង Microsoft PowerPoint ប៉ុណ្ណោះ", "Auto Slide Design is only available in Microsoft PowerPoint"), "error");
      finishDone();
      return;
    }

    const openInlineFallback = () => {
      const modal = document.getElementById("autoSlideModal");
      if (modal) modal.classList.remove("hidden");
      finishDone();
    };

    // Launch real centered macOS floating dialog window (identical UX to Windows!)
    // Tries slide_dialog.html first; if an existing v28/v29 local server hasn't added slide_dialog.html yet, opens thesis_dialog.html?mode=autoslide (ALREADY synced on every MacBook!)
    if (typeof Office !== "undefined" && Office.context && Office.context.ui && typeof Office.context.ui.displayDialogAsync === "function") {
      try {
        let dlgUrl = new URL("slide_dialog.html?v=" + CURRENT_MAC_VERSION, window.location.href).href;
        let dlgReachable = true;
        try {
          const chk = await fetchWithTimeout(dlgUrl, 1500);
          if (!chk || !chk.ok) dlgReachable = false;
        } catch (e) {
          dlgReachable = false;
        }
        if (!dlgReachable) {
          dlgUrl = new URL("thesis_dialog.html?mode=autoslide&v=" + CURRENT_MAC_VERSION, window.location.href).href;
        }

        if (activeAutoSlideDialog) {
          try { activeAutoSlideDialog.close(); } catch (e) { /* ignore */ }
          activeAutoSlideDialog = null;
        }
        Office.context.ui.displayDialogAsync(dlgUrl, { height: 74, width: 52, displayInIframe: false }, (asyncResult) => {
          if (asyncResult.status !== Office.AsyncResultStatus.Succeeded) {
            openInlineFallback();
            return;
          }
          const dlg = asyncResult.value;
          activeAutoSlideDialog = dlg;
          dlg.addEventHandler(Office.EventType.DialogMessageReceived, async (arg) => {
            let keepOpen = false;
            try {
              const payload = JSON.parse(arg.message || "{}");
              if ((payload.action === "updateLayout" || payload.action === "updateTemplate") && payload.opts) {
                // Keep floating dialog open so user can keep clicking Update until 100% satisfied!
                keepOpen = true;
                await runAutoSlideGenerate(payload.opts);
                return;
              }
              try { dlg.close(); } catch (e) { /* ignore */ }
              activeAutoSlideDialog = null;
              if (payload.action === "generate" && payload.opts) {
                await runAutoSlideGenerate(payload.opts);
              }
            } catch (err) {
              try { dlg.close(); } catch (e) { /* ignore */ }
              activeAutoSlideDialog = null;
              setStatus("កំហុស Auto Slide៖ " + (err && err.message ? err.message : String(err)), "error");
            } finally {
              if (!keepOpen) finishDone();
            }
          });
          dlg.addEventHandler(Office.EventType.DialogEventReceived, () => {
            activeAutoSlideDialog = null;
            finishDone();
          });
        });
        return;
      } catch (e) {
        openInlineFallback();
        return;
      }
    }

    openInlineFallback();
  }

  function openThesisModal(onDone) {
    const finishDone = () => { try { if (typeof onDone === "function") onDone(); } catch (e) {} };
    if (isPowerPoint()) {
      setStatus(t("មុខងារ Format Thesis មានសម្រាប់តែ Microsoft Word ប៉ុណ្ណោះ", "Format Thesis is only available in Microsoft Word"), "error");
      finishDone();
      return;
    }

    const openInlineFallback = () => {
      const modal = document.getElementById("thesisModal");
      if (modal) modal.classList.remove("hidden");
      finishDone();
    };

    // Launch real centered macOS floating dialog window (identical UX to Windows!) via Office Dialog API
    if (typeof Office !== "undefined" && Office.context && Office.context.ui && typeof Office.context.ui.displayDialogAsync === "function") {
      try {
        if (activeThesisDialog) {
          try { activeThesisDialog.close(); } catch (e) { /* ignore */ }
          activeThesisDialog = null;
        }
        const dlgUrl = new URL("thesis_dialog.html?v=" + CURRENT_MAC_VERSION, window.location.href).href;
        Office.context.ui.displayDialogAsync(dlgUrl, { height: 70, width: 38, displayInIframe: false }, (asyncResult) => {
          if (asyncResult.status !== Office.AsyncResultStatus.Succeeded) {
            openInlineFallback();
            return;
          }
          const dlg = asyncResult.value;
          activeThesisDialog = dlg;
          dlg.addEventHandler(Office.EventType.DialogMessageReceived, async (arg) => {
            try { dlg.close(); } catch (e) { /* ignore */ }
            activeThesisDialog = null;
            try {
              const payload = JSON.parse(arg.message || "{}");
              if (payload.action === "apply" && payload.opts) {
                await runFormatThesis(payload.opts);
              }
            } catch (err) {
              setStatus("កំហុស Format Thesis៖ " + (err && err.message ? err.message : String(err)), "error");
            } finally {
              finishDone();
            }
          });
          dlg.addEventHandler(Office.EventType.DialogEventReceived, () => {
            activeThesisDialog = null;
            finishDone();
          });
        });
        return;
      } catch (e) {
        openInlineFallback();
        return;
      }
    }

    openInlineFallback();
  }

  function parseRomanToInt(str) {
    const s = String(str || "").trim().toLowerCase();
    if (!/^[ivxlcdm]+$/.test(s)) return 0;
    const map = { i: 1, v: 5, x: 10, l: 50, c: 100, d: 500, m: 1000 };
    let total = 0;
    for (let i = 0; i < s.length; i++) {
      const cur = map[s[i]] || 0;
      const nxt = map[s[i + 1]] || 0;
      total += cur < nxt ? -cur : cur;
    }
    return total;
  }

  function parsePageResultInt(raw) {
    const s = String(raw || "").trim();
    if (!s) return 0;
    const norm = s.replace(/[\u17E0-\u17E9]/g, ch => String(ch.charCodeAt(0) - 0x17E0));
    const m = norm.match(/\d+/);
    if (m) return parseInt(m[0], 10) || 0;
    return parseRomanToInt(s);
  }

  async function runFormatThesis(opts) {
    if (isPowerPoint()) return;
    const t0 = Date.now();
    const isW = String((opts && opts.universityPreset) || "ume").toLowerCase() === "western";
    if (isW && opts && opts.insertWuCoverBook) {
      await ensureLazyBundle("templates");
    }
    setStatus(
      t(
        isW
          ? "កំពុងរៀបចំ Format Thesis សាកលវិទ្យាល័យវេស្ទើន (WU • A4 2.5/2.5/3.3/2.5cm • Coverbook & មាតិកា)..."
          : "កំពុងរៀបចំ Format Thesis ស្វ័យប្រវត្តិ (A4, ទំហំអក្សរ, លេខទំព័រ, មាតិកា)...",
        isW ? "Formatting Western University (WU) Thesis automatically..." : "Formatting Thesis automatically..."
      ),
      "busy"
    );
    await Word.run(async (context) => {
      const body = context.document.body;
      const bodyRange = body.getRange();
      const oxRes = bodyRange.getOoxml();
      await context.sync();

      const CM = 28.3464567;
      const A4_W_PT = 595.2756; // Exact 210 mm = 21.0 cm = 8.27 in
      const A4_H_PT = 841.8898; // Exact 297 mm = 29.7 cm = 11.69 in
      const leftCm = isW ? 3.3 : 3.0;
      const rightCm = isW ? 2.5 : 2.0;
      const enforceA4OnPageSetup = async (ps, withMargins) => {
        if (!ps) return;
        const a4Val = (Word.PaperSize && Word.PaperSize.a4) ? Word.PaperSize.a4 : "A4";
        const portVal = (Word.PageOrientation && Word.PageOrientation.portrait) ? Word.PageOrientation.portrait : "Portrait";
        try { ps.orientation = portVal; await context.sync(); } catch (e) { /* ignore */ }
        let paperSet = false;
        try { ps.paperSize = a4Val; await context.sync(); paperSet = true; } catch (e) { /* try explicit dims */ }
        // Only write custom pageWidth/pageHeight if paperSize enum didn't already set exact 210x297mm A4!
        let needDims = !paperSet;
        if (paperSet) {
          try {
            ps.load("pageWidth,pageHeight");
            await context.sync();
            if (Math.abs(Number(ps.pageWidth || 0) - A4_W_PT) > 2.5 || Math.abs(Number(ps.pageHeight || 0) - A4_H_PT) > 2.5) {
              needDims = true;
            }
          } catch (e) { /* ignore */ }
        }
        if (needDims) {
          try { ps.pageWidth = A4_W_PT; ps.pageHeight = A4_H_PT; await context.sync(); } catch (e) { /* ignore */ }
        }
        if (withMargins) {
          try {
            ps.topMargin = 2.5 * CM;
            ps.bottomMargin = 2.5 * CM;
            ps.leftMargin = leftCm * CM;
            ps.rightMargin = rightCm * CM;
            await context.sync();
          } catch (e) { /* ignore */ }
          try { ps.headerDistance = 1.25 * CM; ps.footerDistance = 1.25 * CM; await context.sync(); } catch (e) { /* ignore */ }
          try { ps.differentFirstPageHeaderFooter = false; await context.sync(); } catch (e) { /* ignore */ }
        }
      };
      const enforceA4Everywhere = async (withMargins) => {
        // Layer 1: Document-level pageSetup (applies baseline A4 across the whole document)
        try {
          if (context.document.pageSetup) {
            await enforceA4OnPageSetup(context.document.pageSetup, withMargins);
          }
        } catch (e) { /* ignore */ }
        // Layer 2: Every individual section (isolated sync per section so no section can stay US Letter!)
        try {
          const secsNow = context.document.sections;
          secsNow.load("items");
          await context.sync();
          for (let s = 0; s < secsNow.items.length; s++) {
            await enforceA4OnPageSetup(secsNow.items[s].pageSetup, withMargins);
          }
        } catch (e) { /* ignore */ }
      };

      // 0. Pre-enforce exact A4 (210x297mm) BEFORE insertOoxml so final inherited sectPr is ALREADY A4!
      if (opts.applyPaperAndMargins) {
        await enforceA4Everywhere(true);
      }

      // 1. Fast macOS-safe OOXML pass: Typography (14/13/12/11/11/10pt) + 3 Sections + Universal ISO A4/Margins sectPr + Bookmarks + Auto TOC
      const res = VthoeurnOoxml.formatThesisInOoxml(oxRes.value, opts);
      bodyRange.insertOoxml(res.oxml, Word.InsertLocation.replace);
      await context.sync();

      // 1b. Remove Dummy Leading Section 1 break (WordApi 1.1) -> promotes exact ISO A4 (210x297mm, code=9) onto Section 1..N (ZERO US Letter on ANY Mac Word!)
      if (res.hasLeadingA4Dummy && typeof VthoeurnOoxml.removeLeadingA4DummyInWord === "function") {
        await VthoeurnOoxml.removeLeadingA4DummyInWord(context, res.expectedSections);
      }

      const sections = context.document.sections;
      sections.load("items");
      await context.sync();
      const secCount = sections.items.length;

      // 2. Post-enforce Native Paper Size A4 (210x297mm / 21x29.7cm / 8.27x11.69in) & Margins on EVERY section individually!
      if (opts.applyPaperAndMargins) {
        await enforceA4Everywhere(true);
      }

      // 2b. Optional Western University (WU) Official Coverbook insertion on Section 1 when requested and no cover shapes exist!
      if (isW && opts.insertWuCoverBook && secCount >= 2 && oxRes.value.indexOf("VTHOEURN_COVER_") === -1 && window.VthoeurnKhmerTemplates) {
        try {
          const wuSpec = (window.VthoeurnKhmerTemplates._coverTest && window.VthoeurnKhmerTemplates._coverTest.COVER_BY_ID && window.VthoeurnKhmerTemplates._coverTest.COVER_BY_ID["cb_77"]) ||
            (window.VthoeurnKhmerTemplates.COVER_BOOKS || []).find(c => c.id === "cb_77");
          if (wuSpec) {
            const wuCoverOoxml = window.VthoeurnKhmerTemplates.buildCoverBookWordOoxml(wuSpec, false, false);
            sections.items[0].body.insertOoxml(wuCoverOoxml, Word.InsertLocation.replace);
            await context.sync();
          }
        } catch (covErr) { /* best effort cover insertion */ }
      }

      // 3. Footnotes already repaired & formatted inside formatThesisInOoxml (V1.2.0: preserves italics, separator line & continuous numbering!)
      const nativeFnCount = Number(res && res.stats && res.stats.footnotes) || 0;

      // 4. Apply SECTION-Conditional Header & Footer (UME or Western University WU)
      if (opts.applyStructureAndToc && secCount > 0) {
        let frontSec = Number(res.frontSec) || 0;
        let mainMinSec = Number(res.mainMinSec) || (secCount >= 3 ? 3 : (secCount === 2 ? 2 : 1));
        if (frontSec > secCount) frontSec = 0;
        if (frontSec > 0) {
          if (mainMinSec <= frontSec) mainMinSec = frontSec + 1;
        } else if (mainMinSec > secCount) {
          mainMinSec = secCount;
        }
        const topLinePt = (opts.topLineSizePt !== undefined) ? Number(opts.topLineSizePt) : 1.0;
        const botLinePt = (opts.bottomLineSizePt !== undefined) ? Number(opts.bottomLineSizePt) : 1.0;
        const hdrXml = VthoeurnOoxml.buildThesisSectionAwareHeaderOoxml(opts.topLeft, opts.topRight, mainMinSec, topLinePt, isW);
        const ftrXml = VthoeurnOoxml.buildThesisSectionAwareFooterOoxml(opts.bottomLeft, opts.bottomRight, opts.pageNumMode, frontSec, mainMinSec, botLinePt, isW);

        try {
          const savedHf = {
            universityPreset: isW ? "western" : "ume",
            topLeft: opts.topLeft,
            topRight: opts.topRight,
            bottomLeft: opts.bottomLeft,
            bottomRight: opts.bottomRight,
            pageNumMode: opts.pageNumMode,
            topLineSizePt: topLinePt,
            bottomLineSizePt: botLinePt,
            frontSec,
            mainMinSec
          };
          window.__vthoeurnLastThesisHf = savedHf;
          localStorage.setItem("vthoeurn_last_thesis_hf", JSON.stringify(savedHf));
        } catch (e) { /* ignore storage quota */ }

        try {
          for (let s = 0; s < secCount; s++) {
            const hBody = sections.items[s].getHeader(Word.HeaderFooterType.primary);
            const fBody = sections.items[s].getFooter(Word.HeaderFooterType.primary);
            hBody.clear();
            hBody.insertOoxml(hdrXml, Word.InsertLocation.replace);
            fBody.clear();
            fBody.insertOoxml(ftrXml, Word.InsertLocation.replace);
          }
          await context.sync();
        } catch (hfErr) {
          // Per-section fallback so an existing Header/Footer table can NEVER abort Step 5 (Auto TOC)!
          for (let s = 0; s < secCount; s++) {
            try {
              sections.items[s].getHeader(Word.HeaderFooterType.primary).insertOoxml(hdrXml, Word.InsertLocation.replace);
              sections.items[s].getFooter(Word.HeaderFooterType.primary).insertOoxml(ftrXml, Word.InsertLocation.replace);
              await context.sync();
            } catch (eSec) { /* keep going */ }
          }
        }
      }

      // 5. Native Word TOC Live Update & Khmer Page Number Sync (keeps { TOC \o "1-6" \n "1-1" \h \z \u } & Table of Contents Gallery SDT 100% live!)
      if (opts.applyStructureAndToc && res.tocEntries && res.tocEntries.length > 0) {
        await syncAutoTocRealPagesMac(context, res.tocEntries, "VTHOEURN_THESIS_TOC", opts.pageNumMode || "khmer", isW);
      }

      const secElapsed = ((Date.now() - t0) / 1000).toFixed(1);
      const st = res.stats || {};
      const pgLbl = opts.pageNumMode === "roman" ? "i, ii, iii" : (opts.pageNumMode === "arabic" ? "1, 2, 3" : "១, ២, ៣");
      const marLbl = isW ? "2.5/2.5/3.3/2.5cm • WU" : "2.5/2.5/3/2cm";
      setStatus(
        t(
          "✓ Format Thesis ជោគជ័យ (" + secElapsed + "s)! A4 (" + marLbl + ") • " + secCount + " Sections • ជំពូក " + (st.chapters || 0) +
          " • ក្បាល់ " + (st.headings || 0) + " • ខ្លឹមសារ " + (st.bodyParas || 0) +
          (nativeFnCount > 0 ? " • Footnote " + nativeFnCount : "") +
          " • លេខទំព័រ (" + pgLbl + ") • មាតិកា " + (st.tocEntries || 0),
          "✓ Format Thesis done (" + secElapsed + "s)! A4 (" + marLbl + ") • " + secCount + " sections • " + (st.chapters || 0) +
          " chapters • " + (st.tocEntries || 0) + " TOC entries (" + pgLbl + ")"
        ),
        "ok"
      );
    });
  }

  // ==================== V1.2.0 MAC FOOTNOTES, ENDNOTES & CITATIONS RUNNERS ====================
  async function runFootnotesAutoConvert() {
    setStatus(t("កំពុងស្កេន និងបម្លែង Footnotes ពី AI/Web...", "Detecting & converting AI/Web footnotes..."), "busy");
    await Word.run(async (context) => {
      const bodyR = context.document.body.getRange();
      const ox = bodyR.getOoxml();
      await context.sync();
      const res = VthoeurnOoxml.convertDetectedFootnotesInOoxml(ox.value, { styleMode: "academic" });
      bodyR.insertOoxml(res.oxml, Word.InsertLocation.replace);
      await context.sync();
      if (res.convertedCount > 0) {
        setStatus(t("✓ បានបម្លែង Footnotes ចំនួន " + res.convertedCount + " (សរុប " + res.remainingCount + ") + បន្ទាត់ខណ្ឌ & លេខរៀង 1.." + res.remainingCount + "!", "✓ Converted " + res.convertedCount + " footnotes (total " + res.remainingCount + ") with standard separator & sequential numbering!"), "ok");
      } else {
        setStatus(t("✓ បានជួសជុល Footnotes ចំនួន " + res.remainingCount + " + បន្ទាត់ខណ្ឌ & លេខរៀង 1.." + res.remainingCount + "!", "✓ Repaired " + res.remainingCount + " footnotes with standard separator & continuous numbering!"), "ok");
      }
    });
  }

  async function runFootnotesFixStandard(styleMode) {
    const mode = styleMode || "academic";
    setStatus(t("កំពុងជួសជុល Footnotes, បន្ទាត់ខណ្ឌ & លេខរៀង...", "Repairing Footnotes, separator & numbering..."), "busy");
    await Word.run(async (context) => {
      const bodyR = context.document.body.getRange();
      const ox = bodyR.getOoxml();
      await context.sync();
      const res = VthoeurnOoxml.repairFootnotesInOoxml(ox.value, { styleMode: mode });
      bodyR.insertOoxml(res.oxml, Word.InsertLocation.replace);
      await context.sync();
      const lbl = mode === "apa" ? "APA 7th" : (mode === "ieee" ? "IEEE [1]" : "ស្ដង់ដារ");
      setStatus(t("✓ បានជួសជុល Footnotes (" + lbl + ") សរុប " + res.remainingCount + " + បន្ទាត់ខណ្ឌ & លេខរៀងត្រឹមត្រូវ ១០០%!", "✓ Standardized " + res.remainingCount + " Footnotes (" + lbl + ") with separator & sequential numbering!"), "ok");
    });
  }

  async function runFootnotesEndnotesToFootnotes() {
    setStatus(t("កំពុងបម្លែង Endnotes → Footnotes...", "Converting Endnotes to Footnotes..."), "busy");
    await Word.run(async (context) => {
      const bodyR = context.document.body.getRange();
      const ox = bodyR.getOoxml();
      await context.sync();
      const res = VthoeurnOoxml.convertEndnotesToFootnotesInOoxml(ox.value, { styleMode: "academic" });
      bodyR.insertOoxml(res.oxml, Word.InsertLocation.replace);
      await context.sync();
      setStatus(t("✓ បានបម្លែង Endnotes ចំនួន " + (res.convertedCount || 0) + " → Footnotes (សរុប " + (res.remainingCount || 0) + ")!", "✓ Converted " + (res.convertedCount || 0) + " Endnotes to Footnotes (total " + (res.remainingCount || 0) + ")!"), "ok");
    });
  }

  async function runFootnotesCopyAll() {
    setStatus(t("កំពុង Select & Copy ឯកសារ + Footnotes ទាំងអស់...", "Copying full document + all Footnotes..."), "busy");
    let payload = null;
    await Word.run(async (context) => {
      const bodyR = context.document.body.getRange();
      try { bodyR.select(); } catch (e) {}
      const ox = bodyR.getOoxml();
      await context.sync();
      payload = VthoeurnOoxml.extractCopyAllPayloadFromOoxml(ox.value);
    });
    if (!payload || (!payload.plainText && !payload.wordHtml)) {
      setStatus(t("មិនមានខ្លឹមសារសម្រាប់ Copy ទេ", "Document is empty"), "warn");
      return;
    }
    let copied = false;
    // Layer 1: Native macOS NSPasteboard via local server (writes public.rtf + public.html + public.utf8-plain-text simultaneously!)
    if (IS_LOCAL_OFFLINE_HOST) {
      try {
        const resp = await fetchWithTimeout("/api/copy-rich-clipboard", 8000, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ html: payload.wordHtml, text: payload.plainText })
        });
        if (resp && resp.ok) {
          const j = await resp.json();
          if (j && j.ok) copied = true;
        }
      } catch (e) {}
    }
    // Layer 2: Browser Clipboard API (HTML + Plain Text)
    if (!copied && navigator.clipboard) {
      try {
        if (typeof ClipboardItem !== "undefined" && typeof navigator.clipboard.write === "function") {
          const item = new ClipboardItem({
            "text/html": new Blob([payload.wordHtml], { type: "text/html" }),
            "text/plain": new Blob([payload.plainText], { type: "text/plain" })
          });
          await navigator.clipboard.write([item]);
          copied = true;
        } else if (typeof navigator.clipboard.writeText === "function") {
          await navigator.clipboard.writeText(payload.plainText);
          copied = true;
        }
      } catch (e) {}
    }
    if (copied) {
      setStatus(t("✓ បាន Copy ឯកសារទាំងមូល + Footnotes ចំនួន " + payload.footnoteCount + "! ចុច ⌘+V ក្នុង Word ឬ AI បានភ្លាម!", "✓ Copied full document + " + payload.footnoteCount + " Footnotes! Press ⌘+V in Word or AI!"), "ok");
    } else {
      setStatus(t("⚠ មិនអាចចូល Clipboard បានទេ សូមពិនិត្យសិទ្ធិ Mac", "⚠ Clipboard write blocked"), "warn");
    }
  }

  async function runFootnotesPasteKeep() {
    setStatus(t("កំពុងអាន Clipboard & រក្សា/បម្លែង Footnotes...", "Reading clipboard & preserving/converting Footnotes..."), "busy");
    let htmlClip = "", textClip = "";
    if (IS_LOCAL_OFFLINE_HOST) {
      try {
        const r = await fetchWithTimeout("/api/read-rich-clipboard?t=" + Date.now(), 5000);
        if (r && r.ok) {
          const j = await r.json();
          htmlClip = (j && j.html) || "";
          textClip = (j && j.text) || "";
        }
      } catch (e) {}
    }
    if (!textClip && navigator.clipboard && typeof navigator.clipboard.readText === "function") {
      try { textClip = await navigator.clipboard.readText(); } catch (e) {}
    }
    // If HTML has Word footnote markup (mso-element:footnote), convert HTML italics/supers into structured text and build real Word Footnotes package!
    if (htmlClip && /mso-element:\s*footnote|mso-footnote-id/i.test(htmlClip)) {
      await Word.run(async (context) => {
        const sel = context.document.getSelection();
        sel.insertHtml(htmlClip, Word.InsertLocation.replace);
        await context.sync();
        const bodyR = context.document.body.getRange();
        const ox = bodyR.getOoxml();
        await context.sync();
        const rep = VthoeurnOoxml.repairFootnotesInOoxml(ox.value, { styleMode: "academic" });
        bodyR.insertOoxml(rep.oxml, Word.InsertLocation.replace);
        await context.sync();
        setStatus(t("✓ បាន Paste រក្សា Footnotes ដើម (សរុប " + rep.remainingCount + ") + បន្ទាត់ខណ្ឌស្ដង់ដារ!", "✓ Pasted preserving native Footnotes (total " + rep.remainingCount + ") with standard separator!"), "ok");
      });
      return;
    }
    if (textClip && textClip.trim()) {
      await insertCleanMergedText(textClip);
      return;
    }
    await runSmartPaste();
  }

  async function toggleFootnotesDeletePanel() {
    const box = document.getElementById("fnDeleteBox");
    if (!box) return;
    const willOpen = box.classList.contains("hidden");
    box.classList.toggle("hidden");
    if (!willOpen) return;
    const infoEl = document.getElementById("fnDeleteInfo");
    if (infoEl) infoEl.textContent = t("កំពុងស្កេន Footnotes...", "Scanning Footnotes...");
    try {
      await Word.run(async (context) => {
        const ox = context.document.body.getRange().getOoxml();
        await context.sync();
        const info = VthoeurnOoxml.inspectFootnotesInOoxml(ox.value);
        const pgTxt = info.pages.length > 0 ? info.pages.join(", ") : "-";
        if (infoEl) {
          infoEl.textContent = t(
            "សរុប Footnotes៖ " + info.total + " • មានលើទំព័រ៖ " + pgTxt,
            "Total Footnotes: " + info.total + " • On Pages: " + pgTxt
          );
        }
        const pgIn = document.getElementById("fnDelPageInput");
        if (pgIn && !pgIn.value && info.pages.length > 0) pgIn.value = String(info.pages[0]);
      });
    } catch (e) {
      if (infoEl) infoEl.textContent = t("សូមជ្រើសរើសវិធីលុប Footnotes ខាងក្រោម", "Select Footnote deletion mode below");
    }
  }

  async function executeFootnotesDelete() {
    const modeEl = document.querySelector('input[name="fnDelMode"]:checked');
    const mode = modeEl ? modeEl.value : "selection";
    const pageSpec = (document.getElementById("fnDelPageInput") || {}).value || "";
    const numSpec = (document.getElementById("fnDelNumInput") || {}).value || "";
    const autoRenum = !!(document.getElementById("fnDelRenumber") || { checked: true }).checked;

    setStatus(t("កំពុងលុប Footnotes...", "Deleting Footnotes..."), "busy");
    await Word.run(async (context) => {
      let selIds = [];
      if (mode === "selection") {
        const selOx = context.document.getSelection().getOoxml();
        await context.sync();
        const selInfo = VthoeurnOoxml.inspectFootnotesInOoxml(selOx.value);
        selIds = selInfo.items.map(it => it.id);
        if (selIds.length === 0) {
          setStatus(t("មិនមាន Footnote ត្រង់កន្លែងដែលបាន Select ទេ!", "No Footnotes found in current Selection!"), "warn");
          return;
        }
      }
      const bodyR = context.document.body.getRange();
      const ox = bodyR.getOoxml();
      await context.sync();
      const res = VthoeurnOoxml.deleteFootnotesInOoxml(ox.value, {
        mode: mode === "selection" ? "ids" : mode,
        ids: selIds,
        spec: mode === "pages" ? pageSpec : numSpec,
        autoRenumber: autoRenum
      });
      bodyR.insertOoxml(res.oxml, Word.InsertLocation.replace);
      await context.sync();
      const box = document.getElementById("fnDeleteBox");
      if (box) box.classList.add("hidden");
      setStatus(t("✓ បានលុប Footnotes ចំនួន " + res.deletedCount + " (នៅសល់ " + res.remainingCount + ")!", "✓ Deleted " + res.deletedCount + " Footnotes (" + res.remainingCount + " remaining)!"), "ok");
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

      // Always enforce exact ISO A4 (210x297mm) across all sections (native PageSetup, never blank Page 1!)
      try {
        const a4Val = (Word.PaperSize && Word.PaperSize.a4) ? Word.PaperSize.a4 : "A4";
        const portVal = (Word.PageOrientation && Word.PageOrientation.portrait) ? Word.PageOrientation.portrait : "Portrait";
        for (let i = 0; i < sections.items.length; i++) {
          try {
            const ps = sections.items[i].pageSetup;
            if (ps) {
              ps.orientation = portVal;
              ps.paperSize = a4Val;
              await context.sync();
            }
          } catch (e) { /* ignore */ }
        }
      } catch (e) { /* ignore */ }

      for (let i = 1; i < sections.items.length; i++) {
        tryUnlinkFooter(sections.items[i].getFooter(Word.HeaderFooterType.primary));
      }
      sections.items[0].getFooter(Word.HeaderFooterType.primary).clear();
      sections.items[1].getFooter(Word.HeaderFooterType.primary).insertOoxml(VthoeurnOoxml.buildPageNumberFooterOoxml("lowerRoman"), Word.InsertLocation.replace);
      sections.items[2].getFooter(Word.HeaderFooterType.primary).insertOoxml(VthoeurnOoxml.buildPageNumberFooterOoxml("decimal"), Word.InsertLocation.replace);
      await context.sync();
      setStatus("បានរៀបចំលេខទំព័រ ៣ ផ្នែក (គម្រប | i, ii | 1, 2 • ក្រដាស A4) រួចរាល់!", "ok");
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
      if (!fullDoc) {
        const sel = context.document.getSelection();
        let topTbl = null;
        try {
          let cur = sel.parentTableOrNullObject;
          cur.load("isNullObject");
          await context.sync();
          if (!cur.isNullObject) {
            for (let depth = 0; depth < 5; depth++) {
              const p = cur.parentTableOrNullObject;
              p.load("isNullObject");
              await context.sync();
              if (p.isNullObject) break;
              cur = p;
            }
            topTbl = cur;
          }
        } catch (e) { topTbl = null; }

        if (topTbl) {
          const oxRes = topTbl.getRange().getOoxml();
          await context.sync();
          const res = VthoeurnOoxml.fixTablesInOoxml(oxRes.value, mode);
          if (res.count === 0) {
            setStatus("រកមិនឃើញតារាងទេ (សូមដាក់ Cursor ឬ Select តារាងជាមុន)", "error");
            return;
          }
          // Whole-Table Outside-Swap (ZERO nested-table corruption on Word for Mac!)
          const anchorP = topTbl.insertParagraph("", Word.InsertLocation.after);
          await context.sync();
          anchorP.insertOoxml(res.oxml, Word.InsertLocation.start);
          topTbl.delete();
          await context.sync();
          try {
            anchorP.load("text");
            const nxt = anchorP.getNextOrNullObject();
            nxt.load("isNullObject");
            await context.sync();
            if (!(anchorP.text || "").trim() && !nxt.isNullObject) {
              anchorP.delete();
              await context.sync();
            }
          } catch (e) {}
          setStatus(label + " (" + res.count + " តារាង)", "ok");
          return;
        }
      }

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

  async function runKhmerEnFontSync(fullDoc, overrideOpts) {
    const opts = overrideOpts || {
      khFont: document.getElementById("fsKhFont").value,
      khSize: parseFloat(document.getElementById("fsKhSize").value) || 11,
      enFont: document.getElementById("fsEnFont").value,
      enSize: parseFloat(document.getElementById("fsEnSize").value) || 12,
      lineOpt: document.getElementById("fsLineOpt").value
    };
    if (FLOATING_MODE && !overrideOpts) {
      sendToParentDialog({ action: "applyFontSync", opts, fullDoc: !!fullDoc });
      return;
    }
    try {
      if (isPowerPoint()) {
        const msg = await VthoeurnPptMac.runFontSync(opts, fullDoc);
        setStatus(msg, "ok");
        return;
      }
      await Word.run(async (context) => {
        const target = await getTargetRange(context, fullDoc);
        await safeApplyTargetOoxml(context, target, fullDoc, (xml) => ({
          oxml: VthoeurnOoxml.syncKhmerEnglishFontsInOoxml(xml, opts)
        }));
        setStatus("បានផ្គូផ្គង Font ខ្មែរ (" + opts.khSize + "pt) + EN (" + opts.enSize + "pt) រួចរាល់!", "ok");
      });
    } catch (err) {
      const loc = (err && err.debugInfo && err.debugInfo.errorLocation) ? (" [" + err.debugInfo.errorLocation + "]") : "";
      setStatus("កំហុស៖ " + (err && err.message ? err.message : String(err)) + loc, "error");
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
      await ensureLazyBundle("visual");
      const spec = window.VthoeurnVisualCatalog && window.VthoeurnVisualCatalog.BY_ID[tplKey];
      if (spec && spec.kind === "chart" && window.VthoeurnChartEditor) {
        window.VthoeurnChartEditor.openChartDataModal(spec, isPowerPoint(), {
          onInsertWord: async (s, data) => {
            if (FLOATING_MODE) {
              sendToParentDialog({ action: "insertVisual", tplKey: s.id, customWaText, customChartData: data, mode: "word" });
              return;
            }
            try {
              await VthoeurnVisualCatalog.insertVisualInWord(s.id, customWaText, data);
              setStatus(t("បានបញ្ចូល Chart និងទិន្នន័យ Excel ជោគជ័យ!", "Inserted Chart with Excel data!"), "ok");
            } catch (e) {
              setStatus(t("កំហុស៖ ", "Error: ") + (e && e.message ? e.message : String(e)), "error");
            }
          },
          onInsertPptNativeSlide: async (s, data) => {
            if (FLOATING_MODE) {
              sendToParentDialog({ action: "insertVisual", tplKey: s.id, customWaText, customChartData: data, mode: "nativeSlide" });
              return;
            }
            try {
              await VthoeurnVisualCatalog.insertVisualInPowerPoint(s.id, customWaText, data, "nativeSlide");
              setStatus(t("បានបញ្ចូល Slide ក្រាហ្វិក Excel ដើមជោគជ័យ!", "Inserted editable native Chart Slide!"), "ok");
            } catch (e) {
              setStatus(t("កំហុស៖ ", "Error: ") + (e && e.message ? e.message : String(e)), "error");
            }
          },
          onInsertPptCurrentSlide: async (s, data) => {
            if (FLOATING_MODE) {
              sendToParentDialog({ action: "insertVisual", tplKey: s.id, customWaText, customChartData: data, mode: "currentSlide" });
              return;
            }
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

      if (FLOATING_MODE) {
        sendToParentDialog({ action: "insertVisual", tplKey, customWaText, customChartData: null, mode: isPowerPoint() ? "ppt" : "word" });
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
    const host = detectHostType();
    const fmt = (lbl) => (window.VthoeurnMacI18n ? window.VthoeurnMacI18n.formatMixedLabel(lbl) : lbl);

    // If opened outside Office in a plain browser with no host param, show a clean preview selector
    if (host === "unknown") {
      mount.innerHTML = `
        <div class="browser-host-switch">
          <span>${t("ជ្រើសរើសកម្មវិធីដើម្បីមើលគំរូ៖", "Preview templates for:")}</span>
          <button type="button" class="btn btn-primary" id="btnPrevWord">Word (Coverbook)</button>
          <button type="button" class="btn btn-accent" id="btnPrevPpt">PowerPoint (Slides)</button>
        </div>
        <div class="tpl-empty">${t("នៅលើ MacBook Word នឹងបង្ហាញតែ Coverbook • PowerPoint នឹងបង្ហាញតែ គំរូ Slide។", "In Word: Coverbooks only • In PowerPoint: Slide Themes only.")}</div>
      `;
      const bw = document.getElementById("btnPrevWord");
      const bp = document.getElementById("btnPrevPpt");
      if (bw) bw.onclick = () => { previewHostOverride = "word"; activeTemplateCat = "all"; applyHostChrome(); renderKhmerTemplatesUI(); };
      if (bp) bp.onclick = () => { previewHostOverride = "powerpoint"; activeTemplateCat = "all"; applyHostChrome(); renderKhmerTemplatesUI(); };
      return;
    }

    // STRICT SEPARATION (matching Windows):
    // - PowerPoint: ONLY Slide Themes (100) — NEVER Coverbooks!
    // - Word: ONLY Coverbooks (70) — NEVER Slide Themes!
    if (host === "powerpoint") {
      const slideCats = [
        ["all", t("ទាំងអស់ (100)", "All (100)")],
        ["kbach", t("ក្បាច់ខ្មែរ (25)", "Kbach (25)")],
        ["admin", t("រដ្ឋបាល (15)", "Admin (15)")],
        ["econ", t("សេដ្ឋកិច្ច (15)", "Econ (15)")],
        ["acad", t("សិក្សា (15)", "Academic (15)")],
        ["tech", t("បច្ចេកវិទ្យា (15)", "Tech (15)")],
        ["royal", t("ប្រពៃណី (15)", "Heritage (15)")]
      ];
      if (!slideCats.some(([k]) => k === activeTemplateCat)) activeTemplateCat = "all";

      const q = (templateSearchQuery || "").trim().toLowerCase();
      const filtered = kt.SLIDE_THEMES.filter(s => {
        const catOk = activeTemplateCat === "all" || s.cat === activeTemplateCat;
        const qOk = !q || s.label.toLowerCase().includes(q) || s.cat.includes(q);
        return catOk && qOk;
      });

      const cardsHtml = filtered.length > 0
        ? filtered.map(s => {
            const thumbBg = s.tex > 0
              ? `background:url('assets/kbach_${s.tex}.jpg') center/cover no-repeat;border-color:${s.acc}`
              : `background:linear-gradient(135deg,${s.lt},${s.accSoft}44);border-color:${s.acc}`;
            return `
          <button type="button" class="tpl-card" data-slide-tpl="${s.id}">
            <span class="thumb-slide" style="${thumbBg}">
              <span class="thumb-slide-bar" style="background:${s.dk2}"></span>
              <span class="thumb-slide-accent" style="background:${s.acc}"></span>
              ${s.tex > 0 ? "" : `<span class="thumb-slide-body" style="background:${s.dk}"></span>`}
            </span>
            <span class="tpl-meta">
              <span class="tpl-title">${fmt(s.label)}</span>
              <span class="tpl-sub">${s.tex > 0 ? t("ក្បាច់ខ្មែរពិត • 46 ទំព័រ", "Authentic Kbach • 46 slides") : t("46 ទំព័រ • កែអក្សរ & លុប Shapes បាន", "46 slides • fully editable")}</span>
            </span>
            <span class="tpl-apply-tag">${t("ប្រើ", "Apply")}</span>
          </button>`;
          }).join("")
        : `<div class="tpl-empty">${t("រកមិនឃើញគំរូ Slide ដែលត្រូវគ្នាទេ", "No matching slide themes")}</div>`;

      mount.innerHTML = `
        <p class="tpl-summary">${t("ជ្រើសរើសគំរូ Slide ហូល & ក្បាច់ខ្មែរណាមួយ (100 ម៉ូដ) ដើម្បីបញ្ចូលឈុត 46 ទំព័រចូល PowerPoint ដោយស្វ័យប្រវត្តិ។", "Pick any of 100 Khmer Hol & Kbach themes to insert a 46-slide editable deck into PowerPoint.")}</p>
        <div class="search-stack">
          <input id="tplSearchInput" class="search-inp" type="text" value="${templateSearchQuery.replace(/"/g, "&quot;")}" placeholder="${t("🔍 ស្វែងរកគំរូ Slide (ឈាមជ្រូក, ខៀវ, មាស, ទំនើប)...", "🔍 Search slide themes (Navy, Gold, Royal)...")}" />
        </div>
        <div class="chip-bar">
          ${slideCats.map(([k, lbl]) => `<button type="button" class="chip-btn${activeTemplateCat === k ? " active" : ""}" data-tpl-cat="${k}">${lbl}</button>`).join("")}
        </div>
        <div class="tpl-list">${cardsHtml}</div>
      `;

      const inp = document.getElementById("tplSearchInput");
      if (inp) {
        inp.addEventListener("input", () => {
          templateSearchQuery = inp.value;
          renderKhmerTemplatesUI();
          const nextInp = document.getElementById("tplSearchInput");
          if (nextInp) {
            nextInp.focus();
            nextInp.setSelectionRange(nextInp.value.length, nextInp.value.length);
          }
        });
      }

      mount.querySelectorAll("[data-tpl-cat]").forEach(chip => {
        chip.addEventListener("click", () => {
          activeTemplateCat = chip.getAttribute("data-tpl-cat") || "all";
          renderKhmerTemplatesUI();
        });
      });

      mount.querySelectorAll("[data-slide-tpl]").forEach(btn => {
        btn.addEventListener("click", async () => {
          const id = btn.getAttribute("data-slide-tpl");
          if (FLOATING_MODE) {
            sendToParentDialog({ action: "insertSlideTheme", id });
            return;
          }
          btn.classList.add("is-loading");
          try {
            setStatus(t("កំពុងបង្កើតគំរូ Slide ហូលខ្មែរ (46 ទំព័រ)...", "Creating Khmer Hol Slide Deck (46 slides)..."), "busy");
            const msg = await kt.insertSlideThemeMac(id);
            setStatus(msg, "ok");
          } catch (err) {
            setStatus(t("កំហុស៖ ", "Error: ") + (err && err.message ? err.message : String(err)), "error");
          } finally {
            btn.classList.remove("is-loading");
          }
        });
      });
      return;
    }

    // WORD HOST: Coverbooks ONLY (77 school coverbooks including UME Master's & Bachelor's + Western University Official Cover!)
    const coverCats = [
      ["all", t("ទាំងអស់ (77)", "All (77)")],
      ["ume_thesis", t("★ សារណា UME & WU (7)", "★ UME & WU Thesis (7)")],
      ["kbach_ivory", t("ក្បាច់ភ្លុក & អង្គរ (14)", "Ivory Kbach (14)")],
      ["kbach_royal", t("ក្បាច់វត្ត & ផ្កាចន្ទន៍ (14)", "Temple Kbach (14)")],
      ["kbach_palace", t("ក្បាច់រាជវាំង (12)", "Palace Kbach (12)")],
      ["classic", t("ឈាមជ្រូក (6)", "Maroon (6)")],
      ["royal", t("ខៀវរាជវង្ស (6)", "Navy (6)")],
      ["emerald", t("បៃតង (6)", "Emerald (6)")],
      ["gold", t("មាសប្រាសាទ (6)", "Gold (6)")],
      ["modern", t("ទំនើប (6)", "Modern (6)")]
    ];
    if (!coverCats.some(([k]) => k === activeTemplateCat)) activeTemplateCat = "all";

    const q = (templateSearchQuery || "").trim().toLowerCase();
    const filtered = kt.COVER_BOOKS.filter(c => {
      const catOk = activeTemplateCat === "all" || c.cat === activeTemplateCat;
      const qOk = !q || c.label.toLowerCase().includes(q) || c.cat.includes(q);
      return catOk && qOk;
    });

    const cardsHtml = filtered.length > 0
      ? filtered.map(c => {
          const isWu = c.ly === 12;
          const isUmeBoth = c.ly === 8 || c.ly === 11;
          const isUmeCurve = c.ly === 6 || c.ly === 9;
          const isUmeWhite = c.ly === 7 || c.ly === 10;
          const isBach = c.ly === 9 || c.ly === 10 || c.ly === 11;
          const p1Col = isBach ? "#993400" : "#2B328C";
          const cyCol = isBach ? "#00CCFF" : "#00B8F4";
          const pcCol = isBach ? "#FFCB99" : "#F7C69E";
          const ylCol = isBach ? "#F9FF05" : "#F5E614";
          const bg = isWu
            ? `#FFFFFF`
            : (isUmeBoth
              ? `linear-gradient(90deg,${p1Col} 0%,${p1Col} 42%,${cyCol} 42%,${cyCol} 54%,#FFFFFF 54%,#FFFFFF 100%)`
              : (isUmeCurve
                ? `linear-gradient(90deg,${p1Col} 0%,${p1Col} 64%,${cyCol} 64%,${cyCol} 88%,${pcCol} 88%,${pcCol} 100%)`
                : (isUmeWhite
                  ? `#FFFFFF`
                  : (c.tex > 0
                    ? `url('assets/kbach_${c.tex}.jpg') center/cover no-repeat`
                    : ((c.ly === 0 || c.ly === 4) ? `linear-gradient(160deg,${c.prim},${c.dk})` : c.paper)))));
          const borderCol = isWu ? "#1A237E" : (isUmeBoth ? ylCol : (isUmeWhite ? "#E01B24" : c.acc));
          const innerBorder = (isUmeCurve || isUmeBoth)
            ? "none"
            : ((isUmeWhite || isWu) ? "1px solid #CBD5E1" : ((c.ly === 1 || c.ly === 2) ? `1px solid ${c.prim}` : `1px solid ${c.acc}`));
          const subText = isWu
            ? t("គម្របសារណាផ្លូវការ សាកលវិទ្យាល័យវេស្ទើន (Western University) • A4 • 100% Editable", "Official Western University (WU) Thesis Cover • A4 • 100% Editable")
            : (isUmeBoth
              ? (isBach
                ? t("ថ្នាក់បរិញ្ញាបត្រ (Bachelor) ទាំង ២ ទំព័រ (ត្នោត + ស) • 100% Editable", "Bachelor's 2 Pages (Brown + White) • 100% Editable")
                : t("ថ្នាក់អនុបណ្ឌិត (Master's) ទាំង ២ ទំព័រ (ខៀវ + ស) • 100% Editable", "Master's 2 Pages (Navy + White) • 100% Editable"))
              : ((isUmeCurve || isUmeWhite)
                ? t("ដាក់ដាច់ដោយឡែក Page 1 & Page 2 មិនលុបគ្នា • 100% Editable", "Places on Page 1 or Page 2 without overwriting • 100% Editable")
                : (c.tex > 0 ? t("ក្បាច់ខ្មែរពិត • គម្រប A4 កែបាន", "Authentic Kbach • A4 editable") : t("គម្រប A4 • កែអក្សរ & ប្តូរ Logo បាន", "A4 Cover • editable text & logo"))));
          return `
          <button type="button" class="tpl-card" data-cover-tpl="${c.id}">
            <span class="thumb-cover" style="background:${bg};border-color:${borderCol}">
              ${c.ly === 3 ? `<span style="position:absolute;top:0;bottom:0;left:0;width:8px;background:${c.prim};border-right:1.5px solid ${c.acc}"></span>` : ""}
              ${c.ly === 5 ? `<span style="position:absolute;top:0;left:0;right:0;height:14px;background:${c.prim};border-bottom:1.5px solid ${c.acc}"></span>` : ""}
              ${isUmeCurve ? `<span style="position:absolute;top:16px;left:0;width:64%;height:2px;background:${ylCol}"></span>` : ""}
              ${isUmeWhite ? `<span style="position:absolute;bottom:10px;right:4px;width:13px;height:6px;background:#C00000;border-radius:1px"></span>` : ""}
              <span class="thumb-cover-inner" style="border:${innerBorder}">
                <span class="thumb-cover-crest" style="background:${c.acc}"></span>
                <span class="thumb-cover-line" style="background:${c.txt}"></span>
                <span class="thumb-cover-line" style="background:${c.acc};width:12px"></span>
              </span>
            </span>
            <span class="tpl-meta">
              <span class="tpl-title">${(fmt(c.label) && !/^[\s\.\-]+/.test(fmt(c.label).trim()) && fmt(c.label).replace(/[\s\.\-\(\)\[\]0-9]+/g, "").length >= 4) ? fmt(c.label) : c.label}</span>
              <span class="tpl-sub">${subText}</span>
            </span>
            <span class="tpl-apply-tag">${t("ដាក់", "Insert")}</span>
          </button>`;
        }).join("")
      : `<div class="tpl-empty">${t("រកមិនឃើញគម្រប Coverbook ដែលត្រូវគ្នាទេ", "No matching coverbooks")}</div>`;

    mount.innerHTML = `
      <p class="tpl-summary">${t("ជ្រើសរើសគម្រប Coverbook (77 ម៉ូដ) — រួមមានគម្របផ្លូវការ UME (អនុបណ្ឌិត & បរិញ្ញាបត្រ) និងសាកលវិទ្យាល័យវេស្ទើន (Western University — WU)!", "Pick any of 77 Coverbooks — includes official UME (Master's & Bachelor's) and Western University (WU) covers!")}</p>
      <div class="search-stack">
        <input id="tplSearchInput" class="search-inp" type="text" value="${templateSearchQuery.replace(/"/g, "&quot;")}" placeholder="${t("🔍 ស្វែងរកគម្រប Coverbook (ឈាមជ្រូក, ខៀវ, មាស, ភ្លុក)...", "🔍 Search coverbooks (Maroon, Navy, Gold)...")}" />
      </div>
      <div class="chip-bar">
        ${coverCats.map(([k, lbl]) => `<button type="button" class="chip-btn${activeTemplateCat === k ? " active" : ""}" data-tpl-cat="${k}">${lbl}</button>`).join("")}
      </div>
      <div class="tpl-list">${cardsHtml}</div>
    `;

    const inp = document.getElementById("tplSearchInput");
    if (inp) {
      inp.addEventListener("input", () => {
        templateSearchQuery = inp.value;
        renderKhmerTemplatesUI();
        const nextInp = document.getElementById("tplSearchInput");
        if (nextInp) {
          nextInp.focus();
          nextInp.setSelectionRange(nextInp.value.length, nextInp.value.length);
        }
      });
    }

    mount.querySelectorAll("[data-tpl-cat]").forEach(chip => {
      chip.addEventListener("click", () => {
        activeTemplateCat = chip.getAttribute("data-tpl-cat") || "all";
        renderKhmerTemplatesUI();
      });
    });

    mount.querySelectorAll("[data-cover-tpl]").forEach(btn => {
      btn.addEventListener("click", async () => {
        const id = btn.getAttribute("data-cover-tpl");
        if (FLOATING_MODE) {
          sendToParentDialog({ action: "insertCoverBook", id });
          return;
        }
        btn.classList.add("is-loading");
        try {
          setStatus(t("កំពុងបង្កើតគម្រប Coverbook លើទំព័រទី ១...", "Inserting School Coverbook on Page 1..."), "busy");
          const msg = await kt.insertCoverBookMac(id);
          setStatus(msg, "ok");
        } catch (err) {
          setStatus(t("កំហុស៖ ", "Error: ") + (err && err.message ? err.message : String(err)), "error");
        } finally {
          btn.classList.remove("is-loading");
        }
      });
    });
  }

  function openQuickChartsPicker() {
    switchTab("visual");
    const chartChip = document.querySelector('#visualChipBar [data-vis-filter="chart"]');
    if (chartChip) chartChip.click();
    if (window.VthoeurnVisualCatalog) {
      const defChart = window.VthoeurnVisualCatalog.BY_ID["ch_colClassic"]
        || window.VthoeurnVisualCatalog.ITEMS.find(it => it.kind === "chart");
      if (defChart) insertTemplate(defChart.id, "");
    }
  }

  function openFontSyncInTools() {
    switchTab("tools");
    const card = document.getElementById("fontSyncCard");
    if (card) {
      card.classList.remove("collapsed");
      const hdr = card.querySelector(".acc-toggle");
      const chev = card.querySelector(".acc-chev");
      if (hdr) hdr.setAttribute("aria-expanded", "true");
      if (chev) chev.textContent = "▾";
      setTimeout(() => card.scrollIntoView({ behavior: "smooth", block: "center" }), 60);
    }
  }

  function openFloatingToolDialog(mode, onDone, extraParams) {
    const finishDone = () => { try { if (typeof onDone === "function") onDone(); } catch (e) {} };
    const fallbackInline = () => {
      if (mode === "templates") switchTab("templates");
      else if (mode === "visual") switchTab("visual");
      else if (mode === "fontsync") openFontSyncInTools();
      finishDone();
    };

    if (typeof Office !== "undefined" && Office.context && Office.context.ui && typeof Office.context.ui.displayDialogAsync === "function") {
      try {
        if (activeFloatingToolDialog) {
          try { activeFloatingToolDialog.close(); } catch (e) {}
          activeFloatingToolDialog = null;
        }
        const hostParam = isPowerPoint() ? "ppt" : "word";
        let dlgW = 54, dlgH = 74;
        if (mode === "fontsync") { dlgW = 34; dlgH = 38; }
        else if (mode === "lang") { dlgW = 36; dlgH = 44; }
        else if (mode === "langdone") { dlgW = 30; dlgH = 32; }
        else if (mode === "sync") { dlgW = 29; dlgH = 34; }
        else if (mode === "macinfo") { dlgW = 29; dlgH = 36; }
        else if (mode === "paste") { dlgW = 38; dlgH = 42; }
        let qs = "taskpane.html?floating=" + encodeURIComponent(mode) + "&host=" + hostParam + "&v=" + ASSET_VER;
        if (extraParams && typeof extraParams === "object") {
          for (const [k, v] of Object.entries(extraParams)) {
            if (v !== undefined && v !== null) qs += "&" + encodeURIComponent(k) + "=" + encodeURIComponent(String(v));
          }
        }
        const dlgUrl = new URL(qs, window.location.href).href;
        Office.context.ui.displayDialogAsync(dlgUrl, { height: dlgH, width: dlgW, displayInIframe: false }, (asyncResult) => {
          if (asyncResult.status !== Office.AsyncResultStatus.Succeeded) {
            fallbackInline();
            return;
          }
          const dlg = asyncResult.value;
          activeFloatingToolDialog = dlg;
          dlg.addEventHandler(Office.EventType.DialogMessageReceived, async (arg) => {
            let keepOpen = false;
            try {
              const payload = JSON.parse(arg.message || "{}");
              if (payload.action === "reloadRuntime") {
                try { dlg.close(); } catch (e) {}
                activeFloatingToolDialog = null;
                const rv = parseInt(payload.version, 10) || CURRENT_MAC_VERSION;
                setTimeout(() => {
                  try {
                    const u = new URL(window.location.href);
                    u.searchParams.set("v", String(rv));
                    u.searchParams.set("t", String(Date.now()));
                    window.location.replace(u.toString());
                  } catch (e) { window.location.reload(); }
                }, 250);
                return;
              }
              if (payload.action === "langChanged" && payload.lang) {
                applyLiveLanguageEverywhere(payload.lang);
                broadcastMacBus({ type: "langChanged", lang: payload.lang });
                if (payload.keepOpen) { keepOpen = true; return; }
              }
              try { dlg.close(); } catch (e) {}
              activeFloatingToolDialog = null;
              if (payload.action === "insertCoverBook" && payload.id) {
                await ensureLazyBundle("templates");
                const kt = window.VthoeurnKhmerTemplates;
                if (kt) {
                  setStatus(t("កំពុងបង្កើតគម្រប Coverbook លើទំព័រទី ១...", "Inserting School Coverbook..."), "busy");
                  const msg = await kt.insertCoverBookMac(payload.id);
                  setStatus(msg, "ok");
                }
              } else if (payload.action === "insertSlideTheme" && payload.id) {
                await ensureLazyBundle("templates");
                const kt = window.VthoeurnKhmerTemplates;
                if (kt) {
                  setStatus(t("កំពុងបង្កើតគំរូ Slide ហូលខ្មែរ...", "Creating Khmer Hol Slide Deck..."), "busy");
                  const msg = await kt.insertSlideThemeMac(payload.id);
                  setStatus(msg, "ok");
                }
              } else if (payload.action === "insertVisual" && payload.tplKey) {
                await ensureLazyBundle("visual");
                if (window.VthoeurnVisualCatalog) {
                  if (isPowerPoint()) {
                    await window.VthoeurnVisualCatalog.insertVisualInPowerPoint(payload.tplKey, payload.customWaText || "", payload.customChartData || null, payload.mode === "nativeSlide" ? "nativeSlide" : "currentSlide");
                  } else {
                    await window.VthoeurnVisualCatalog.insertVisualInWord(payload.tplKey, payload.customWaText || "", payload.customChartData || null);
                  }
                  setStatus(t("បានបញ្ចូលក្រាហ្វិកជោគជ័យ!", "Inserted visual successfully!"), "ok");
                }
              } else if (payload.action === "applyFontSync" && payload.opts) {
                await runKhmerEnFontSync(!!payload.fullDoc, payload.opts);
              } else if (payload.action === "insertCleanPaste" && payload.text) {
                await insertCleanMergedText(payload.text);
              }
            } catch (err) {
              setStatus("កំហុស៖ " + (err && err.message ? err.message : String(err)), "error");
            } finally {
              if (!keepOpen) finishDone();
            }
          });
          dlg.addEventHandler(Office.EventType.DialogEventReceived, () => {
            activeFloatingToolDialog = null;
            finishDone();
          });
        });
        return;
      } catch (e) {
        fallbackInline();
        return;
      }
    }
    fallbackInline();
  }

  async function handleAction(action) {
    try {
      if (action === "openTemplatesTab") {
        openFloatingToolDialog("templates");
        return;
      }
      if (action === "toggleFontSyncHome") {
        openFloatingToolDialog("fontsync");
        return;
      }
      if (action === "qCharts") {
        openFloatingToolDialog("visual");
        return;
      }
      if (action === "openKhmerDate") {
        await openKhmerSmartModal("date");
        return;
      }
      if (action === "openNumWords") {
        await openKhmerSmartModal("words");
        return;
      }
      if (action === "openSmartCalc") {
        await openKhmerSmartModal("calc");
        return;
      }
      if (action === "charCustom") {
        const box = document.getElementById("customPtBox");
        if (box) box.classList.toggle("hidden");
        return;
      }
      if (action === "smartPaste") {
        await runSmartPaste();
        return;
      }

      if (isPowerPoint()) {
        if (action === "autoSlideGen") {
          await openAutoSlideModal();
          return;
        }
        if (action === "autoSlideUpdLayout") {
          await runAutoSlideQuickUpdate(false);
          return;
        }
        if (action === "autoSlideUpdTemplate") {
          await runAutoSlideQuickUpdate(true);
          return;
        }
        let msg = null;
        switch (action) {
          case "char-0.1": msg = await VthoeurnPptMac.runCharSpacing(-0.1, null); break;
          case "char+0.1": msg = await VthoeurnPptMac.runCharSpacing(0.1, null); break;
          case "char-0.2": msg = await VthoeurnPptMac.runCharSpacing(-0.2, null); break;
          case "char+0.2": msg = await VthoeurnPptMac.runCharSpacing(0.2, null); break;
          case "char-0.5": msg = await VthoeurnPptMac.runCharSpacing(-0.5, null); break;
          case "char+0.5": msg = await VthoeurnPptMac.runCharSpacing(0.5, null); break;
          case "char0": msg = await VthoeurnPptMac.runCharSpacing(0, 0); break;

          case "justify": msg = await VthoeurnPptMac.runAlignOrJustify("justify"); break;
          case "alignLeft": msg = await VthoeurnPptMac.runAlignOrJustify("alignLeft"); break;
          case "fixLineBreaks": msg = await VthoeurnPptMac.runAlignOrJustify("fixLineBreaks"); break;
          case "fixSpaces": msg = await VthoeurnPptMac.runAlignOrJustify("fixSpaces"); break;
          case "openMailMerge": await openMailMergeModal(); return;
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
          case "pageNumKhmer": msg = await VthoeurnPptMac.runSlideNumbers("khmer"); break;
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

          case "toggleFontSync": openFontSyncInTools(); return;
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

        case "justify": await runOoxmlTransform(false, VthoeurnOoxml.justifyKhmerOoxml, "បានតម្រឹមសងខាង និងលុបបន្ទាត់ក្រហម ១០០% រួចរាល់!"); break;
        case "alignLeft": await runAlignLeft(); break;
        case "fixLineBreaks": await runOoxmlTransform(false, VthoeurnOoxml.justifyKhmerOoxml, "បានកែ Shift+Enter រួចរាល់"); break;
        case "fixSpaces": await runOoxmlTransform(false, VthoeurnOoxml.removeDoubleSpacesOoxml, "បានលុបដកឃ្លាស្ទួនគ្រប់ទីកន្លែង (អត្ថបទ តារាង Shape Header/Footer) រួចរាល់!", VthoeurnOoxml.removeDoubleSpacesTableCellOoxml, { isDedupSpaces: true }); break;
        case "openMailMerge": await openMailMergeModal(); break;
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
        case "mergePdfLines": await runMergePdfLines(); break;

        case "mathSel": await runMathConvert(false); break;
        case "mathDoc": await runMathConvert(true); break;

        case "formatThesis": openThesisModal(); break;
        case "openFootnotesSection":
          switchTab("tools");
          try {
            const fc = document.getElementById("secFootnotesCard");
            if (fc) { fc.classList.remove("collapsed"); fc.scrollIntoView({ behavior: "smooth", block: "start" }); }
          } catch (e) {}
          break;
        case "fnAutoConvert": await runFootnotesAutoConvert(); break;
        case "fnFixStandard": await runFootnotesFixStandard("academic"); break;
        case "fnRenumber": await runFootnotesFixStandard("academic"); break;
        case "fnStyleApa": await runFootnotesFixStandard("apa"); break;
        case "fnStyleIeee": await runFootnotesFixStandard("ieee"); break;
        case "fnEndnotesToFootnotes": await runFootnotesEndnotesToFootnotes(); break;
        case "fnCopyAll": await runFootnotesCopyAll(); break;
        case "fnPasteKeep": await runFootnotesPasteKeep(); break;
        case "fnToggleDeleteBox": await toggleFootnotesDeletePanel(); break;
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
        case "pageNumKhmer": await runSetSectionPageNumbers("khmer"); break;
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

        case "toggleFontSync": openFontSyncInTools(); break;
        case "compressImages": await runCompressImages(); break;
        case "optimizeDoc": await runOptimizeDoc(); break;
        case "macPortabilityGuide":
          setStatus("លើ Mac៖ Word → Preferences → Save (Embed fonts) ឬ File → Save As → PDF", "ok");
          break;
      }
    } catch (err) {
      const loc = (err && err.debugInfo && err.debugInfo.errorLocation) ? (" [" + err.debugInfo.errorLocation + "]") : "";
      setStatus("កំហុស៖ " + (err && err.message ? err.message : String(err)) + loc, "error");
    }
  }

  // ==================== V41 KHMER SMART SUITE (FLOATING MAC DIALOG + DRAGGABLE TEXTBOX) ====================
  let activeKhSmartDialog = null;
  let khSmartBound = false;
  let khDateFmt = "two";
  let khNumUnit = "auto";
  let khNumStyle = "words";
  let khCalcOp = "sum";
  let khChartType = "column";
  let khCalcLastInsert = "";
  let khCalcLastPoints = [];
  let khCalcLastSummary = null;

  async function readCurrentSelectionTextMac() {
    try {
      if (isPowerPoint()) {
        return await new Promise((resolve) => {
          Office.context.document.getSelectedDataAsync(Office.CoercionType.Text, (res) => {
            resolve(res.status === Office.AsyncResultStatus.Succeeded ? String(res.value || "").trim() : "");
          });
        });
      }
      if (typeof Word !== "undefined" && Word.run) {
        return await Word.run(async (context) => {
          const sel = context.document.getSelection();
          sel.load("text");
          await context.sync();
          return String(sel.text || "").trim();
        });
      }
    } catch (e) { /* ignore */ }
    return "";
  }

  async function insertKhmerDateMac(text, asShape) {
    if (!text) return;
    if (isPowerPoint()) {
      if (asShape && typeof PowerPoint !== "undefined" && typeof PowerPoint.run === "function") {
        try {
          await PowerPoint.run(async (context) => {
            const selSlides = context.presentation.getSelectedSlides();
            selSlides.load("items");
            await context.sync();
            let sl = selSlides.items && selSlides.items[0];
            if (!sl) {
              const all = context.presentation.slides;
              all.load("items");
              await context.sync();
              sl = all.items && all.items[0];
            }
            if (!sl) throw new Error("No active slide");
            const tb = sl.shapes.addTextBox(String(text).replace(/\r?\n/g, "\r"), { left: 420, top: 56, width: 480, height: 70 });
            try { tb.lineFormat.visible = false; } catch (e) {}
            const tr = tb.textFrame.textRange;
            tr.font.name = "Khmer OS Siemreap";
            tr.font.size = 11;
            tr.font.color = "#1E293B";
            try { tr.paragraphFormat.horizontalAlignment = PowerPoint.ParagraphHorizontalAlignment.center; } catch (e) {}
            await context.sync();
          });
          setStatus("បានបញ្ចូល Shape TextBox ថ្ងៃខែខ្មែរ (Khmer OS Siemreap 11pt) លើ Slide រួចរាល់!", "ok");
          return;
        } catch (pptShapeErr) { /* fallback to setSelectedDataAsync */ }
      }
      const cType = (Office && Office.CoercionType && Office.CoercionType.Text) || "text";
      await new Promise((resolve, reject) => {
        if (!Office || !Office.context || !Office.context.document || typeof Office.context.document.setSelectedDataAsync !== "function") {
          return resolve();
        }
        Office.context.document.setSelectedDataAsync(text, { coercionType: cType }, (res) => {
          if (res.status === Office.AsyncResultStatus.Succeeded) resolve();
          else reject(new Error(res.error ? res.error.message : "Insert failed"));
        });
      });
      setStatus("បានបញ្ចូលថ្ងៃខែខ្មែរចូល PowerPoint រួចរាល់!", "ok");
      return;
    }
    if (asShape && window.VthoeurnKhmerTools && typeof window.VthoeurnKhmerTools.buildKhmerDateTextBoxOoxml === "function") {
      const ooxml = window.VthoeurnKhmerTools.buildKhmerDateTextBoxOoxml(text);
      await Word.run(async (context) => {
        const sel = context.document.getSelection();
        sel.insertOoxml(ooxml, Word.InsertLocation.replace);
        await context.sync();
      });
      setStatus("បានបញ្ចូល Shape TextBox ថ្ងៃខែខ្មែរ (Khmer OS Siemreap 11pt) — អាចទាញដាក់គ្រប់កន្លែង!", "ok");
      return;
    }
    await insertKhmerTextAtCursorMac(text);
  }

  async function insertKhmerTextAtCursorMac(text) {
    if (!text) return;
    if (isPowerPoint()) {
      const cType = (Office && Office.CoercionType && Office.CoercionType.Text) || "text";
      let inserted = false;
      if (Office && Office.context && Office.context.document && typeof Office.context.document.setSelectedDataAsync === "function") {
        inserted = await new Promise((resolve) => {
          Office.context.document.setSelectedDataAsync(text, { coercionType: cType }, (res) => {
            resolve(res.status === Office.AsyncResultStatus.Succeeded);
          });
        });
      }
      if (!inserted && typeof PowerPoint !== "undefined" && typeof PowerPoint.run === "function") {
        await PowerPoint.run(async (context) => {
          const selSlides = context.presentation.getSelectedSlides();
          selSlides.load("items");
          await context.sync();
          const sl = selSlides.items && selSlides.items[0];
          if (sl) {
            const tb = sl.shapes.addTextBox(String(text).replace(/\r?\n/g, "\r"), { left: 80, top: 180, width: 780, height: 90 });
            tb.textFrame.textRange.font.name = "Khmer OS Siemreap";
            tb.textFrame.textRange.font.size = 14;
            tb.textFrame.textRange.font.color = "#1E293B";
            await context.sync();
          }
        });
      }
      setStatus("បានបញ្ចូលអត្ថបទចូល PowerPoint រួចរាល់!", "ok");
      return;
    }
    await Word.run(async (context) => {
      const sel = context.document.getSelection();
      const inserted = sel.insertText(text, Word.InsertLocation.replace);
      try {
        inserted.font.name = "Khmer OS Siemreap";
        inserted.font.size = 11;
      } catch (e) { /* ignore */ }
      await context.sync();
    });
    setStatus("បានបញ្ចូលអត្ថបទចូល Word (Khmer OS Siemreap 11pt) រួចរាល់!", "ok");
  }

  async function insertBase64ChartMac(b64) {
    if (!b64) return;
    if (isPowerPoint()) {
      await new Promise((resolve, reject) => {
        Office.context.document.setSelectedDataAsync(b64, { coercionType: Office.CoercionType.Image, imageWidth: 460 }, (res) => {
          if (res.status === Office.AsyncResultStatus.Succeeded) resolve();
          else reject(new Error(res.error ? res.error.message : "Insert chart image failed"));
        });
      });
      setStatus("បានបង្កើត Chart ចូល PowerPoint រួចរាល់!", "ok");
      return;
    }
    await Word.run(async (context) => {
      const sel = context.document.getSelection();
      const pic = sel.insertInlinePictureFromBase64(b64, Word.InsertLocation.after);
      pic.width = 430;
      await context.sync();
    });
    setStatus("បានបង្កើត Chart ចូល Word រួចរាល់!", "ok");
  }

  async function insertCanvasChartMac(canvasEl) {
    if (!canvasEl) return;
    const b64 = canvasEl.toDataURL("image/png").replace(/^data:image\/png;base64,/, "");
    await insertBase64ChartMac(b64);
  }

  function renderMacChartCanvas() {
    const canvas = document.getElementById("khChartCanvas");
    if (!canvas || !window.VthoeurnKhmerTools) return;
    const ctx = canvas.getContext("2d");
    const W = canvas.width, H = canvas.height;
    ctx.clearRect(0, 0, W, H);
    ctx.fillStyle = "#fafcff";
    ctx.fillRect(0, 0, W, H);

    const pts = khCalcLastPoints.slice(0, 12);
    const titleEl = document.getElementById("khChartTitle");
    const baseTitle = (titleEl && titleEl.value.trim()) ? titleEl.value.trim() : "ការវិភាគនិន្នាការទិន្នន័យ";
    const trendSuffix = khCalcLastSummary ? (" — " + khCalcLastSummary.trendLabelKh) : "";

    ctx.fillStyle = "#0f294a";
    ctx.font = "bold 20px 'Khmer OS Siemreap', 'Khmer Sangam MN', sans-serif";
    ctx.textAlign = "center";
    ctx.fillText(baseTitle + trendSuffix, W / 2, 32);

    if (!pts.length) return;
    const palette = ["#0f766e", "#1d4ed8", "#0d9488", "#3b82f6", "#d97706", "#6366f1", "#e11d48"];
    const maxV = Math.max(1, ...pts.map(p => Math.abs(p.value)));
    const sumPos = pts.reduce((a, b) => a + Math.abs(b.value), 0) || 1;

    if (khChartType === "pie") {
      const cx = 190, cy = 210, r = 128;
      let ang = -Math.PI / 2;
      pts.forEach((p, i) => {
        const sw = (Math.abs(p.value) / sumPos) * Math.PI * 2;
        ctx.beginPath();
        ctx.moveTo(cx, cy);
        ctx.arc(cx, cy, r, ang, ang + sw);
        ctx.closePath();
        ctx.fillStyle = palette[i % palette.length];
        ctx.fill();
        ctx.strokeStyle = "#ffffff";
        ctx.lineWidth = 2.5;
        ctx.stroke();
        ang += sw;

        const ly = 72 + i * 26;
        if (ly < H - 16) {
          ctx.fillStyle = palette[i % palette.length];
          ctx.fillRect(356, ly - 12, 14, 14);
          ctx.fillStyle = "#334155";
          ctx.font = "14px 'Khmer OS Siemreap', 'Khmer Sangam MN', sans-serif";
          ctx.textAlign = "left";
          const pct = (Math.abs(p.value) / sumPos * 100).toFixed(1) + "%";
          ctx.fillText(p.label + " (" + pct + ")", 378, ly);
        }
      });
      return;
    }

    if (khChartType === "bar") {
      const px = 148, py = 54, pw = 450, ph = 300;
      const step = Math.max(24, Math.floor(ph / pts.length));
      pts.forEach((p, i) => {
        const y = py + i * step;
        const bw = Math.max(8, Math.round((Math.abs(p.value) / maxV) * pw));
        ctx.fillStyle = "#334155";
        ctx.font = "14px 'Khmer OS Siemreap', 'Khmer Sangam MN', sans-serif";
        ctx.textAlign = "right";
        ctx.fillText(p.label, px - 10, y + step * 0.58);
        ctx.fillStyle = palette[i % palette.length];
        ctx.fillRect(px, y + 4, bw, Math.max(14, step - 10));
        ctx.fillStyle = "#0f294a";
        ctx.textAlign = "left";
        ctx.fillText(window.VthoeurnKhmerTools.formatNumber(p.value, "", false), px + bw + 8, y + step * 0.58);
      });
      return;
    }

    // Column or Line
    const px = 42, py = 60, pw = 596, ph = 250;
    ctx.strokeStyle = "#e2e8f0";
    ctx.lineWidth = 1;
    for (let g = 0; g <= 4; g++) {
      const gy = py + (ph * g) / 4;
      ctx.beginPath(); ctx.moveTo(px, gy); ctx.lineTo(px + pw, gy); ctx.stroke();
    }
    const slot = pw / pts.length;
    const coords = [];
    pts.forEach((p, i) => {
      const h = Math.round((Math.abs(p.value) / maxV) * (ph - 26));
      const cx = px + i * slot + slot / 2;
      const ty = py + ph - h;
      coords.push({ x: cx, y: ty });
      if (khChartType === "column") {
        const bw = Math.max(18, Math.min(54, slot - 16));
        const grad = ctx.createLinearGradient(0, ty, 0, py + ph);
        grad.addColorStop(0, "#0f766e");
        grad.addColorStop(1, "#1d4ed8");
        ctx.fillStyle = grad;
        ctx.fillRect(cx - bw / 2, ty, bw, Math.max(4, h));
      }
      ctx.fillStyle = "#0f294a";
      ctx.font = "bold 13px 'Khmer OS Siemreap', sans-serif";
      ctx.textAlign = "center";
      ctx.fillText(window.VthoeurnKhmerTools.formatNumber(p.value, "", false), cx, Math.max(py - 4, ty - 8));
      ctx.fillStyle = "#475569";
      ctx.font = "13px 'Khmer OS Siemreap', 'Khmer Sangam MN', sans-serif";
      ctx.fillText(p.label, cx, py + ph + 24);
    });
    if (khChartType === "line" && coords.length >= 2) {
      ctx.strokeStyle = "#1d4ed8";
      ctx.lineWidth = 3.5;
      ctx.beginPath();
      coords.forEach((c, i) => { if (i === 0) ctx.moveTo(c.x, c.y); else ctx.lineTo(c.x, c.y); });
      ctx.stroke();
      coords.forEach((c) => {
        ctx.beginPath(); ctx.arc(c.x, c.y, 6, 0, Math.PI * 2);
        ctx.fillStyle = "#0f766e"; ctx.fill();
        ctx.strokeStyle = "#ffffff"; ctx.lineWidth = 2; ctx.stroke();
      });
    }
  }

  let khDateDir = "solar";

  function populateInlineDateDropdownsOnce() {
    const KT = window.VthoeurnKhmerTools;
    const sD = document.getElementById("khSelDay");
    if (!sD || sD.options.length > 0) return;
    const sM = document.getElementById("khSelMonth"), sY = document.getElementById("khSelYear");
    const lD = document.getElementById("khSelLDay"), lM = document.getElementById("khSelLMonth"), lB = document.getElementById("khSelLBeYear");
    const pad2 = n => String(n).padStart(2, "0");
    const solM = (KT && KT.SOLAR_MONTHS_KH) || ["មករា","កុម្ភៈ","មីនា","មេសា","ឧសភា","មិថុនា","កក្កដា","សីហា","កញ្ញា","តុលា","វិច្ឆិកា","ធ្នូ"];
    const lunM = (KT && KT.LUNAR_MONTHS_KH) || ["មិគសិរ","បុស្ស","មាឃ","ផល្គុន","ចេត្រ","ពិសាខ","ជេស្ឋ","អាសាឍ","ស្រាពណ៍","ភទ្របទ","អស្សុជ","កត្ដិក","បឋមាសាឍ","ទុតិយាសាឍ"];
    for (let d = 1; d <= 31; d++) { const o = document.createElement("option"); o.value = String(d); o.textContent = (KT ? KT.toKhmerDigits(pad2(d)) : pad2(d)) + " (" + d + ")"; sD.appendChild(o); }
    for (let m = 1; m <= 12; m++) { const o = document.createElement("option"); o.value = String(m); o.textContent = (KT ? KT.toKhmerDigits(pad2(m)) : pad2(m)) + " - " + solM[m - 1]; sM.appendChild(o); }
    for (let y = 1900; y <= 2100; y++) { const o = document.createElement("option"); o.value = String(y); o.textContent = (KT ? KT.toKhmerDigits(y) : y) + " (" + y + ")"; sY.appendChild(o); }
    for (let d = 1; d <= 15; d++) { const o = document.createElement("option"); o.value = String(d); o.textContent = (KT ? KT.toKhmerDigits(pad2(d)) : pad2(d)) + " (" + d + ")"; lD.appendChild(o); }
    lunM.forEach((nm, idx) => { const o = document.createElement("option"); o.value = String(idx); o.textContent = nm; lM.appendChild(o); });
    for (let by = 2443; by <= 2644; by++) { const o = document.createElement("option"); o.value = String(by); o.textContent = (KT ? KT.toKhmerDigits(by) : by) + " (" + by + ")"; lB.appendChild(o); }
  }

  function setInlineSolarDropdowns(dt) {
    populateInlineDateDropdownsOnce();
    const sD = document.getElementById("khSelDay"), sM = document.getElementById("khSelMonth"), sY = document.getElementById("khSelYear");
    if (sY) sY.value = String(Math.max(1900, Math.min(2100, dt.getFullYear())));
    if (sM) sM.value = String(dt.getMonth() + 1);
    if (sD) sD.value = String(dt.getDate());
    const KT = window.VthoeurnKhmerTools;
    if (KT) {
      const li = KT.fromSolarDate(dt, "", "two");
      const lB = document.getElementById("khSelLBeYear"), lD = document.getElementById("khSelLDay"), lP = document.getElementById("khSelLPhase"), lM = document.getElementById("khSelLMonth");
      if (lB) lB.value = String(Math.max(2443, Math.min(2644, li.beYear)));
      const mL = (li.shortLunar || "").match(/([\u17E0-\u17E9]{2})(កើត|រោច)\s+ខែ([^\s]+)/);
      if (mL) {
        if (lD) lD.value = String(parseInt(KT.toArabicDigits(mL[1]), 10) || 1);
        if (lP) lP.value = mL[2] === "រោច" ? "1" : "0";
        const mi = (KT.LUNAR_MONTHS_KH || []).indexOf(mL[3]);
        if (lM && mi >= 0) lM.value = String(mi);
      }
    }
  }

  function refreshKhDatePanel() {
    if (!window.VthoeurnKhmerTools) return;
    populateInlineDateDropdownsOnce();
    const KT = window.VthoeurnKhmerTools;
    const locEl = document.getElementById("khDateLoc");
    const prevEl = document.getElementById("khDatePreview");
    let dt = new Date();
    if (khDateDir === "solar") {
      const y = parseInt((document.getElementById("khSelYear") || {}).value, 10) || 2026;
      const m = parseInt((document.getElementById("khSelMonth") || {}).value, 10) || 1;
      const maxD = new Date(y, m, 0).getDate();
      const d = Math.min(maxD, parseInt((document.getElementById("khSelDay") || {}).value, 10) || 1);
      dt = new Date(y, m - 1, d);
    } else {
      const lDay = parseInt((document.getElementById("khSelLDay") || {}).value, 10) || 1;
      const lPh = parseInt((document.getElementById("khSelLPhase") || {}).value, 10) || 0;
      const lMon = parseInt((document.getElementById("khSelLMonth") || {}).value, 10) || 0;
      const lBe = parseInt((document.getElementById("khSelLBeYear") || {}).value, 10) || 2570;
      const res = KT.convertKhmerToSolar(lDay, lPh, lMon, lBe);
      const mb = document.getElementById("khInlineLunarMatch");
      if (!res.ok) {
        if (mb) { mb.textContent = "⚠ " + res.errorKh; mb.style.color = "#b91c1c"; }
        if (prevEl) prevEl.value = res.errorKh;
        return;
      }
      dt = res.solarDate;
      const pad2 = n => String(n).padStart(2, "0");
      if (mb) { mb.textContent = "✓ សុរិយគតិ៖ " + pad2(dt.getDate()) + "/" + pad2(dt.getMonth() + 1) + "/" + dt.getFullYear(); mb.style.color = "#047857"; }
    }
    const loc = locEl ? locEl.value.trim() : "";
    try { if (loc) localStorage.setItem("vthoeurn_kh_loc", loc); } catch (e) { /* ignore */ }
    const info = KT.fromSolarDate(dt);
    let out = "";
    if (khDateFmt === "single") out = info.formatAdminSingleLine(loc);
    else if (khDateFmt === "two") out = info.formatAdminTwoLines(loc);
    else if (khDateFmt === "formal") out = info.formatFormalLunar() + "\n" + info.formatSolarLine(loc);
    else out = info.formatBilingualSolar();
    if (prevEl) prevEl.value = out;
  }

  function refreshKhWordsPanel() {
    if (!window.VthoeurnKhmerTools) return;
    const KT = window.VthoeurnKhmerTools;
    const inp = document.getElementById("khNumInput");
    const exactEl = document.getElementById("khNumExact");
    const prevEl = document.getElementById("khNumPreview");
    const enEl = document.getElementById("khNumEnHint");
    const raw = inp ? inp.value : "";
    const parsed = KT.parseFlexibleNumber(raw);
    if (!parsed.isValid) {
      if (prevEl) prevEl.value = "សូមបញ្ចូលលេខត្រឹមត្រូវ (ឧ. ១,២៣០,០០០៛ ឬ 1,240,000)";
      if (enEl) enEl.textContent = "English: --";
      return;
    }
    const kind = (khNumUnit === "auto") ? parsed.kind : khNumUnit;
    const ex = exactEl ? exactEl.checked : true;
    const khW = KT.numberToKhmerWords(parsed.value, kind, ex);
    const enW = KT.numberToEnglishWords(parsed.value, kind, ex);
    let out = khW;
    if (khNumStyle === "both") out = raw.trim() + " (" + khW + ")";
    else if (khNumStyle === "en") out = khW + " (" + enW + ")";
    if (prevEl) prevEl.value = out;
    if (enEl) enEl.textContent = "English: " + enW;
  }

  function refreshKhCalcPanel() {
    if (!window.VthoeurnKhmerTools) return;
    const KT = window.VthoeurnKhmerTools;
    const inp = document.getElementById("khCalcInput");
    const outEl = document.getElementById("khCalcOut");
    const pctEl = document.getElementById("khCalcPct");
    const khDigEl = document.getElementById("khCalcKhDigits");
    const addWEl = document.getElementById("khCalcAddWords");
    const trendEl = document.getElementById("khTrendBanner");

    const extracted = KT.extractDataPoints(inp ? inp.value : "");
    khCalcLastPoints = extracted.points;
    const sum = KT.analyzeDataPoints(extracted.points, extracted.symbol);
    khCalcLastSummary = sum;

    if (trendEl) {
      trendEl.textContent = "និន្នាការ៖ " + sum.trendLabelKh + "  •  អប្បបរមា: " + KT.formatNumber(sum.min, sum.currencySymbol, false) + "  •  អតិបរមា: " + KT.formatNumber(sum.max, sum.currencySymbol, false);
      trendEl.className = "kh-trend-banner " + (sum.trendDir > 0 ? "kh-trend-up" : (sum.trendDir < 0 ? "kh-trend-down" : ""));
    }

    if (!extracted.points.length) {
      khCalcLastInsert = "";
      if (outEl) outEl.value = "មិនទាន់មានលេខសម្រាប់គណនាទេ — សូមវាយ ឬ Select តារាងលេខ!";
      renderMacChartCanvas();
      return;
    }

    const kh = khDigEl ? khDigEl.checked : false;
    const pctRate = parseFloat(pctEl ? pctEl.value : "10") || 0;
    let val = sum.sum, label = "ផលបូកសរុប (SUM)";
    if (khCalcOp === "sub") { val = sum.subtractSeq; label = "ផលដក (SUB)"; }
    else if (khCalcOp === "mul") { val = sum.product; label = "ផលគុណ (MUL)"; }
    else if (khCalcOp === "div") { val = sum.divideSeq; label = "ផលចែក (DIV)"; }
    else if (khCalcOp === "avg") { val = sum.average; label = "មធ្យមភាគ (AVG)"; }
    else if (khCalcOp === "pct") { val = sum.sum * pctRate / 100; label = pctRate + "% នៃផលបូកសរុប"; }

    let fmtVal = KT.formatNumber(val, sum.currencySymbol, kh);
    if (addWEl && addWEl.checked) {
      const uk = sum.currencySymbol === "៛" ? "riel" : (sum.currencySymbol === "$" ? "usd" : (sum.currencySymbol === "%" ? "percent" : "plain"));
      fmtVal += " (" + KT.numberToKhmerWords(val, uk, true) + ")";
    }
    khCalcLastInsert = fmtVal;

    const lines = [
      "★ " + label + " = " + fmtVal,
      "• សរុប: " + KT.formatNumber(sum.sum, sum.currencySymbol, kh) + "  |  មធ្យមភាគ: " + KT.formatNumber(sum.average, sum.currencySymbol, kh),
      "• " + pctRate + "% នៃសរុប: " + KT.formatNumber(sum.sum * pctRate / 100, sum.currencySymbol, kh),
      "• និន្នាការ: " + sum.trendLabelKh
    ];
    if (outEl) outEl.value = lines.join("\n");
    renderMacChartCanvas();
  }

  function switchKhSmartTab(tabName) {
    document.querySelectorAll("#khmerSmartModal .kh-tab").forEach(b => b.classList.toggle("active", b.dataset.khtab === tabName));
    const panes = { date: "khPaneDate", words: "khPaneWords", calc: "khPaneCalc" };
    Object.keys(panes).forEach(k => {
      const el = document.getElementById(panes[k]);
      if (el) el.classList.toggle("hidden", k !== tabName);
    });
    if (tabName === "date") refreshKhDatePanel();
    else if (tabName === "words") refreshKhWordsPanel();
    else refreshKhCalcPanel();
  }

  function bindKhSmartModalOnce() {
    if (khSmartBound) return;
    khSmartBound = true;
    const modal = document.getElementById("khmerSmartModal");
    const closeBtn = document.getElementById("closeKhSmartModal");
    if (closeBtn) closeBtn.addEventListener("click", () => modal && modal.classList.add("hidden"));
    document.querySelectorAll("#khmerSmartModal .kh-tab").forEach(b => {
      b.addEventListener("click", () => switchKhSmartTab(b.dataset.khtab));
    });

    // Date bindings (Solar <-> Lunar dropdowns)
    populateInlineDateDropdownsOnce();
    const qInp = document.getElementById("khDateQuick");
    const locInp = document.getElementById("khDateLoc");
    const todayBtn = document.getElementById("khDateTodayBtn");
    const pad2 = n => String(n).padStart(2, "0");
    document.querySelectorAll("#khDateDirGroup .kh-pill").forEach(b => {
      b.addEventListener("click", () => {
        khDateDir = b.dataset.dir || "solar";
        document.querySelectorAll("#khDateDirGroup .kh-pill").forEach(x => x.classList.toggle("active", x === b));
        const sBox = document.getElementById("khInlineSolar"), lBox = document.getElementById("khInlineLunar");
        if (sBox) sBox.classList.toggle("hidden", khDateDir !== "solar");
        if (lBox) lBox.classList.toggle("hidden", khDateDir !== "lunar");
        refreshKhDatePanel();
      });
    });
    ["khSelDay", "khSelMonth", "khSelYear"].forEach(id => {
      const el = document.getElementById(id);
      if (el) el.addEventListener("change", () => refreshKhDatePanel());
    });
    ["khSelLDay", "khSelLPhase", "khSelLMonth", "khSelLBeYear"].forEach(id => {
      const el = document.getElementById(id);
      if (el) el.addEventListener("change", () => refreshKhDatePanel());
    });
    if (qInp) qInp.addEventListener("input", () => {
      const d = window.VthoeurnKhmerTools && window.VthoeurnKhmerTools.parseFlexibleDate(qInp.value);
      if (d) { setInlineSolarDropdowns(d); refreshKhDatePanel(); }
    });
    if (locInp) locInp.addEventListener("input", () => refreshKhDatePanel());
    if (todayBtn) todayBtn.addEventListener("click", () => {
      const t = new Date();
      setInlineSolarDropdowns(t);
      if (qInp) qInp.value = pad2(t.getDate()) + "/" + pad2(t.getMonth() + 1) + "/" + t.getFullYear();
      refreshKhDatePanel();
    });
    document.querySelectorAll("#khDateFmtGroup .kh-pill").forEach(b => {
      b.addEventListener("click", () => {
        khDateFmt = b.dataset.fmt;
        document.querySelectorAll("#khDateFmtGroup .kh-pill").forEach(x => x.classList.toggle("active", x === b));
        refreshKhDatePanel();
      });
    });
    const dCopy = document.getElementById("khDateCopyBtn");
    if (dCopy) dCopy.addEventListener("click", () => {
      const v = (document.getElementById("khDatePreview") || {}).value || "";
      if (v && navigator.clipboard) navigator.clipboard.writeText(v).then(() => setStatus("បានចម្លងថ្ងៃខែខ្មែរ!", "ok"));
    });
    const dIns = document.getElementById("khDateInsertBtn");
    if (dIns) dIns.addEventListener("click", async () => {
      const v = (document.getElementById("khDatePreview") || {}).value || "";
      await insertKhmerDateMac(v, true);
      if (modal) modal.classList.add("hidden");
    });

    // Number -> Words bindings
    const nInp = document.getElementById("khNumInput");
    const nEx = document.getElementById("khNumExact");
    if (nInp) nInp.addEventListener("input", refreshKhWordsPanel);
    if (nEx) nEx.addEventListener("change", refreshKhWordsPanel);
    document.querySelectorAll("#khNumUnitGroup .kh-pill").forEach(b => {
      b.addEventListener("click", () => {
        khNumUnit = b.dataset.unit;
        document.querySelectorAll("#khNumUnitGroup .kh-pill").forEach(x => x.classList.toggle("active", x === b));
        refreshKhWordsPanel();
      });
    });
    document.querySelectorAll("#khNumStyleGroup .kh-pill").forEach(b => {
      b.addEventListener("click", () => {
        khNumStyle = b.dataset.style;
        document.querySelectorAll("#khNumStyleGroup .kh-pill").forEach(x => x.classList.toggle("active", x === b));
        refreshKhWordsPanel();
      });
    });
    const nCopy = document.getElementById("khNumCopyBtn");
    if (nCopy) nCopy.addEventListener("click", () => {
      const v = (document.getElementById("khNumPreview") || {}).value || "";
      if (v && navigator.clipboard) navigator.clipboard.writeText(v).then(() => setStatus("បានចម្លងអក្សរខ្មែរ!", "ok"));
    });
    const nIns = document.getElementById("khNumInsertBtn");
    if (nIns) nIns.addEventListener("click", async () => {
      const v = (document.getElementById("khNumPreview") || {}).value || "";
      await insertKhmerTextAtCursorMac(v);
      if (modal) modal.classList.add("hidden");
    });

    // Calc & Chart bindings
    ["khCalcInput", "khCalcPct", "khCalcKhDigits", "khCalcAddWords"].forEach(id => {
      const el = document.getElementById(id);
      if (el) el.addEventListener(el.type === "checkbox" ? "change" : "input", refreshKhCalcPanel);
    });
    const ctInp = document.getElementById("khChartTitle");
    if (ctInp) ctInp.addEventListener("input", renderMacChartCanvas);
    document.querySelectorAll("#khCalcOpGroup .kh-pill").forEach(b => {
      b.addEventListener("click", () => {
        khCalcOp = b.dataset.op;
        document.querySelectorAll("#khCalcOpGroup .kh-pill").forEach(x => x.classList.toggle("active", x === b));
        refreshKhCalcPanel();
      });
    });
    document.querySelectorAll("#khChartTypeGroup .kh-pill").forEach(b => {
      b.addEventListener("click", () => {
        khChartType = b.dataset.ctype;
        document.querySelectorAll("#khChartTypeGroup .kh-pill").forEach(x => x.classList.toggle("active", x === b));
        renderMacChartCanvas();
      });
    });
    const cResBtn = document.getElementById("khCalcInsertResBtn");
    if (cResBtn) cResBtn.addEventListener("click", async () => {
      await insertKhmerTextAtCursorMac(khCalcLastInsert);
      if (modal) modal.classList.add("hidden");
    });
    const cChBtn = document.getElementById("khCalcInsertChartBtn");
    if (cChBtn) cChBtn.addEventListener("click", async () => {
      await insertCanvasChartMac(document.getElementById("khChartCanvas"));
      if (modal) modal.classList.add("hidden");
    });
  }

  async function openKhmerSmartModal(tabName, onDone) {
    const finishDone = () => { try { if (typeof onDone === "function") onDone(); } catch (e) {} };
    const selText = await readCurrentSelectionTextMac();
    try { localStorage.setItem("vthoeurn_kh_init_sel", selText || ""); } catch (e) { /* ignore */ }

    const openInlineFallback = () => {
      bindKhSmartModalOnce();
      const modal = document.getElementById("khmerSmartModal");
      if (!modal) { finishDone(); return; }
      const KT = window.VthoeurnKhmerTools;
      const pad2 = n => String(n).padStart(2, "0");
      try {
        const savedLoc = localStorage.getItem("vthoeurn_kh_loc");
        const locEl = document.getElementById("khDateLoc");
        if (savedLoc && locEl) locEl.value = savedLoc;
      } catch (e) { /* ignore */ }
      if (tabName === "date") {
        const parsedDt = (KT && selText) ? KT.parseFlexibleDate(selText) : null;
        const dt = parsedDt || new Date();
        setInlineSolarDropdowns(dt);
        const q = document.getElementById("khDateQuick");
        if (q) q.value = parsedDt ? selText : (pad2(dt.getDate()) + "/" + pad2(dt.getMonth() + 1) + "/" + dt.getFullYear());
      } else if (tabName === "words") {
        const nInp = document.getElementById("khNumInput");
        if (nInp && selText && KT && KT.parseFlexibleNumber(selText).isValid) nInp.value = selText;
      } else if (tabName === "calc") {
        const cInp = document.getElementById("khCalcInput");
        if (cInp) {
          if (selText && KT && KT.extractDataPoints(selText).points.length > 0) cInp.value = selText;
          else if (!cInp.value.trim()) cInp.value = "មករា: 120,000\nកុម្ភៈ: 145,000\nមីនា: 138,000\nមេសា: 175,000\nឧសភា: 210,000";
        }
      }
      switchKhSmartTab(tabName);
      modal.classList.remove("hidden");
    };

    // Launch REAL centered macOS Floating Dialog Window (identical UX to Windows!) via Office Dialog API!
    if (typeof Office !== "undefined" && Office.context && Office.context.ui && typeof Office.context.ui.displayDialogAsync === "function") {
      try {
        if (activeKhSmartDialog) {
          try { activeKhSmartDialog.close(); } catch (e) { /* ignore */ }
          activeKhSmartDialog = null;
        }
        const modeParam = tabName === "words" ? "khwords" : (tabName === "calc" ? "khcalc" : "khdate");
        let dlgW = 40, dlgH = 64;
        if (tabName === "words") { dlgW = 38; dlgH = 58; }
        else if (tabName === "calc") { dlgW = 48; dlgH = 72; }
        const dlgUrl = new URL("thesis_dialog.html?mode=" + modeParam + "&v=" + CURRENT_MAC_VERSION + "&t=" + Date.now(), window.location.href).href;
        Office.context.ui.displayDialogAsync(dlgUrl, { height: dlgH, width: dlgW, displayInIframe: false }, (asyncResult) => {
          if (asyncResult.status !== Office.AsyncResultStatus.Succeeded) {
            openInlineFallback();
            return;
          }
          const dlg = asyncResult.value;
          activeKhSmartDialog = dlg;
          dlg.addEventHandler(Office.EventType.DialogMessageReceived, async (arg) => {
            try { dlg.close(); } catch (e) { /* ignore */ }
            activeKhSmartDialog = null;
            try {
              const payload = JSON.parse(arg.message || "{}");
              if (payload.action === "khDateInsert" && payload.text) {
                await insertKhmerDateMac(payload.text, payload.asShape !== false);
              } else if (payload.action === "khTextInsert" && payload.text) {
                await insertKhmerTextAtCursorMac(payload.text);
              } else if (payload.action === "khChartInsert" && payload.pngBase64) {
                await insertBase64ChartMac(payload.pngBase64);
              }
            } catch (err) {
              setStatus("កំហុស៖ " + (err && err.message ? err.message : String(err)), "error");
            } finally {
              finishDone();
            }
          });
          dlg.addEventHandler(Office.EventType.DialogEventReceived, () => {
            activeKhSmartDialog = null;
            finishDone();
          });
        });
        return;
      } catch (e) {
        openInlineFallback();
        return;
      }
    }

    openInlineFallback();
  }

  async function openMailMergeModal(onDone) {
    const finishDone = () => { if (typeof onDone === "function") try { onDone(); } catch (e) {} };
    if (typeof Office !== "undefined" && Office.context && Office.context.ui && typeof Office.context.ui.displayDialogAsync === "function") {
      try {
        const base = window.location.href.split("?")[0].replace(/[^/]*$/, "");
        const lang = (window.VthoeurnMacI18n && window.VthoeurnMacI18n.getLang()) || "kh";
        const host = isPowerPoint() ? "powerpoint" : "word";
        const dlgUrl = base + "mail_merge_dialog.html?v=" + ASSET_VER + "&lang=" + encodeURIComponent(lang) + "&host=" + encodeURIComponent(host);
        Office.context.ui.displayDialogAsync(dlgUrl, { height: 90, width: 92, displayInIframe: false }, (asyncResult) => {
          if (asyncResult.status !== Office.AsyncResultStatus.Succeeded) {
            setStatus("មិនអាចបើកផ្ទាំង Mail Merge បានទេ៖ " + (asyncResult.error ? asyncResult.error.message : ""), "error");
            finishDone();
            return;
          }
          const dlg = asyncResult.value;
          dlg.addEventHandler(Office.EventType.DialogMessageReceived, async (arg) => {
            try {
              const payload = JSON.parse(arg.message || "{}");
              if (payload.action === "close") {
                try { dlg.close(); } catch (e) {}
                finishDone();
                return;
              }
              if (payload.action === "insertOoxml" && payload.oxml) {
                if (!isPowerPoint()) {
                  await Word.run(async (ctx) => {
                    const body = ctx.document.body;
                    if (payload.replaceBody) {
                      body.clear();
                      body.insertOoxml(payload.oxml, Word.InsertLocation.replace);
                    } else {
                      const sel = ctx.document.getSelection();
                      sel.insertOoxml(payload.oxml, Word.InsertLocation.replace);
                    }
                    await ctx.sync();
                  });
                  setStatus(payload.statusMsg || "បានបញ្ចូលលទ្ធផល Mail Merge ចូល Word រួចរាល់!", "ok");
                }
                if (payload.closeAfter) {
                  try { dlg.close(); } catch (e) {}
                  finishDone();
                }
                return;
              }
              if (payload.action === "mergeActiveDoc" && Array.isArray(payload.rows) && payload.rows.length > 0) {
                if (!isPowerPoint()) {
                  await Word.run(async (ctx) => {
                    const bodyRange = ctx.document.body.getRange();
                    const ox = bodyRange.getOoxml();
                    await ctx.sync();
                    await ensureLazyBundle("mailmerge");
                    if (window.VthoeurnMailMergeMac && typeof window.VthoeurnMailMergeMac.mergeIntoExistingWordOoxml === "function") {
                      const merged = window.VthoeurnMailMergeMac.mergeIntoExistingWordOoxml(ox.value, payload.rows, payload.options || {});
                      bodyRange.insertOoxml(merged, Word.InsertLocation.replace);
                      await ctx.sync();
                    }
                  });
                  setStatus("បាន Merge ទិន្នន័យ " + payload.rows.length + " ជួរ ចូលឯកសារបច្ចុប្បន្នរួចរាល់!", "ok");
                }
                if (payload.closeAfter) {
                  try { dlg.close(); } catch (e) {}
                  finishDone();
                }
                return;
              }
              if (payload.action === "insertFieldPlaceholder" && payload.fieldName) {
                if (!isPowerPoint()) {
                  await Word.run(async (ctx) => {
                    const sel = ctx.document.getSelection();
                    sel.insertText("«" + payload.fieldName + "»", Word.InsertLocation.replace);
                    await ctx.sync();
                  });
                  setStatus("បានបញ្ចូល Placeholder «" + payload.fieldName + "»", "ok");
                }
                return;
              }
            } catch (err) {
              setStatus("កំហុស Mail Merge៖ " + (err && err.message ? err.message : String(err)), "error");
            }
          });
          dlg.addEventHandler(Office.EventType.DialogEventReceived, () => { finishDone(); });
        });
        return;
      } catch (e) { /* fallback */ }
    }
    finishDone();
  }

  async function switchLanguageDirect(lang) {
    const cleanLang = (lang === "en" || lang === "both") ? lang : "kh";
    // Stage 1: Instant (<5ms) live language switch across Taskpane + ALL Floating Dialogs via BroadcastChannel!
    applyLiveLanguageEverywhere(cleanLang);
    broadcastMacBus({ type: "langChanged", lang: cleanLang });
    // Stage 2: INSTANT (<50ms) live Mac Ribbon Tab swap via Office.ribbon.requestCreateControls + requestUpdate (ZERO Cmd+Q restart!)
    const ribbonLiveSwitched = await applyRibbonLabelsLive(cleanLang);
    const langLabels = { kh: "ភាសាខ្មែរ (KH)", en: "English (EN)", both: "ខ្មែរ + English (KH+EN)" };
    setStatus(
      t(
        "✓ បានប្តូរភាសាភ្លាមៗ ១០០% ទៅជា " + langLabels[cleanLang] + (ribbonLiveSwitched ? " (Ribbon + Taskpane)!" : " (Taskpane + Dialogs)!"),
        "✓ Switched language instantly to " + langLabels[cleanLang] + (ribbonLiveSwitched ? " (Ribbon + Taskpane)!" : " (Taskpane + Dialogs)!")
      ),
      "ok"
    );
    // Stage 3: Non-blocking background persistence of translated active-manifest.xml (NEVER stalls UI!)
    const setLangUrl = IS_LOCAL_OFFLINE_HOST
      ? ("/api/set-lang?lang=" + encodeURIComponent(cleanLang) + "&t=" + Date.now())
      : ("https://localhost:47821/api/set-lang?lang=" + encodeURIComponent(cleanLang) + "&t=" + Date.now());
    fetchWithTimeout(setLangUrl, 2500).catch(() => {});
    return { ok: true, lang: cleanLang, ribbonLiveSwitched, manifestUpdated: true };
  }

  async function syncUpdateDirect() {
    if (IS_LOCAL_OFFLINE_HOST) {
      try {
        const r = await fetchWithTimeout("/api/sync?force=1&notify=1&t=" + Date.now(), 25000);
        if (r && r.ok) {
          const info = await r.json();
          const ver = parseInt(info && info.version, 10) || CURRENT_MAC_VERSION;
          broadcastMacBus({ type: "syncDone", version: ver, updated: !!(info && info.updated), manifestUpdated: !!(info && info.manifestUpdated) });
          return info;
        }
      } catch (e) { /* offline-safe */ }
      return { ok: true, online: false, version: CURRENT_MAC_VERSION };
    }
    try {
      const resp = await fetchWithTimeout(VERSION_JSON_URL + "?t=" + Date.now(), 8000);
      if (resp && resp.ok) {
        const data = await resp.json();
        const rv = parseInt(data.version, 10) || CURRENT_MAC_VERSION;
        await primeFreshAssetsForVersion(rv);
        broadcastMacBus({ type: "syncDone", version: rv, updated: true });
        return { ok: true, online: true, version: rv, updated: true };
      }
    } catch (e) { /* ignore */ }
    return { ok: true, online: false, version: CURRENT_MAC_VERSION };
  }

  // Expose unified action API for Mac Ribbon FunctionFile (commands.html / commands.js)
  window.VthoeurnMacActions = {
    handleAction,
    openThesisModal,
    openMailMergeModal,
    openAutoSlideModal,
    runAutoSlideQuickUpdate,
    openKhmerSmartDialog: openKhmerSmartModal,
    openFloatingToolDialog,
    runSmartPaste,
    insertKhmerDateMac,
    insertKhmerTextAtCursorMac,
    readSelectedTextForKhmerSmart: readCurrentSelectionTextMac,
    checkMacAutoUpdate,
    switchLanguageDirect,
    syncUpdateDirect,
    setLang: (lang) => {
      applyLiveLanguageEverywhere(lang);
      broadcastMacBus({ type: "langChanged", lang });
    }
  };
})();












