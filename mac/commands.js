/* global Office, VthoeurnMacActions, VthoeurnKhmerTools, VthoeurnAutoSlideMac */
(function (global) {
  "use strict";

  const SCRIPT_VER = "44a";
  const _loadedScripts = Object.create(null);
  let _activeActionLock = false;
  let _activeActionLockAt = 0;

  function loadScriptOnce(file) {
    if (_loadedScripts[file]) return _loadedScripts[file];
    // Skip if already present in DOM
    const existing = document.querySelector('script[src^="' + file + '"]');
    if (existing) {
      _loadedScripts[file] = Promise.resolve(true);
      return _loadedScripts[file];
    }
    _loadedScripts[file] = new Promise((resolve) => {
      const s = document.createElement("script");
      s.src = file + "?v=" + SCRIPT_VER;
      s.async = false;
      s.onload = () => resolve(true);
      s.onerror = () => resolve(false);
      (document.body || document.head || document.documentElement).appendChild(s);
    });
    return _loadedScripts[file];
  }

  async function ensureLazyBundle(kind) {
    if (typeof global.VthoeurnEnsureBundle === "function") {
      return global.VthoeurnEnsureBundle(kind);
    }
    if (kind === "templates") {
      await loadScriptOnce("ume_logos.js");
      await loadScriptOnce("kbach_textures.js");
      await loadScriptOnce("khmer_templates.js");
    } else if (kind === "visual") {
      await loadScriptOnce("visual_templates.js");
      await loadScriptOnce("chart_editor.js");
      await loadScriptOnce("visual_catalog.js");
    } else if (kind === "autoslide") {
      await loadScriptOnce("ume_logos.js");
      await loadScriptOnce("kbach_textures.js");
      await loadScriptOnce("khmer_templates.js");
      await loadScriptOnce("chart_editor.js");
      await loadScriptOnce("auto_slide_mac.js");
    }
  }

  function makeCmd(runner) {
    return async function (event) {
      let finished = false;
      const done = () => {
        if (finished) return;
        finished = true;
        try {
          if (event && typeof event.completed === "function") event.completed();
        } catch (e) {}
      };
      // Deadlock guard: if an Office.js IPC call stalled >15s, never lock the Ribbon on M1!
      if (_activeActionLock && (Date.now() - _activeActionLockAt) < 15000) {
        done();
        return;
      }
      _activeActionLock = true;
      _activeActionLockAt = Date.now();
      try {
        await runner(event, done);
      } catch (err) {
        try { console.error("[E.C.THOEURN Ribbon]", err); } catch (e) {}
      } finally {
        _activeActionLock = false;
        _activeActionLockAt = 0;
        done();
      }
    };
  }

  // Zero-Freeze Shared Runtime Dialog Launcher for MacBook M1:
  // In Shared Runtime (lifetime="long"), the runtime stays alive permanently so we MUST call `event.completed()`
  // immediately once the dialog launch kicks off — NEVER hold `event.completed()` open while the user views a dialog
  // (holding it shows Mac Office's "Add-in is working on your request" freeze banner & blocks all other Ribbon buttons!).
  function makeDialogCmd(openFn) {
    return function (event) {
      let finished = false;
      const done = () => {
        if (finished) return;
        finished = true;
        try {
          if (event && typeof event.completed === "function") event.completed();
        } catch (e) {}
      };
      const isSharedRuntime = !global.__VTHOEURN_HEADLESS_COMMANDS__;
      const dialogCb = isSharedRuntime ? (() => {}) : done;
      try {
        const ret = openFn(dialogCb);
        if (isSharedRuntime) {
          // Release the Ribbon command slot immediately in Shared Runtime so M1 UI stays 100% snappy!
          if (ret && typeof ret.then === "function") {
            ret.then(() => done(), () => done());
            setTimeout(done, 120);
          } else {
            done();
          }
        } else if (ret && typeof ret.catch === "function") {
          ret.catch(() => done());
        }
      } catch (err) {
        try { console.error("[E.C.THOEURN Dialog Cmd]", err); } catch (e) {}
        done();
      }
    };
  }

  function runAction(actionName) {
    return makeCmd(async () => {
      if (!global.VthoeurnMacActions || typeof global.VthoeurnMacActions.handleAction !== "function") return;
      await global.VthoeurnMacActions.handleAction(actionName);
    });
  }

  const CMDS = {
    // Group 1: Brand + 3 Stacked (ភាសា KH/EN, Update V1.2.0, macOS Version)
    cmdLangKh: makeDialogCmd(async (done) => {
      if (!global.VthoeurnMacActions) return done();
      await global.VthoeurnMacActions.switchLanguageDirect("kh");
      return global.VthoeurnMacActions.openFloatingToolDialog("langdone", done, { setLang: "kh" });
    }),
    cmdLangEn: makeDialogCmd(async (done) => {
      if (!global.VthoeurnMacActions) return done();
      await global.VthoeurnMacActions.switchLanguageDirect("en");
      return global.VthoeurnMacActions.openFloatingToolDialog("langdone", done, { setLang: "en" });
    }),
    cmdLangBoth: makeDialogCmd(async (done) => {
      if (!global.VthoeurnMacActions) return done();
      await global.VthoeurnMacActions.switchLanguageDirect("both");
      return global.VthoeurnMacActions.openFloatingToolDialog("langdone", done, { setLang: "both" });
    }),
    cmdSyncNow: makeDialogCmd((done) => {
      if (!global.VthoeurnMacActions) return done();
      return global.VthoeurnMacActions.openFloatingToolDialog("sync", done);
    }),
    cmdMacVersion: makeDialogCmd((done) => {
      if (!global.VthoeurnMacActions) return done();
      return global.VthoeurnMacActions.openFloatingToolDialog("macinfo", done);
    }),

    // Group 2: Essentials (1-Click) — Word & PowerPoint
    cmdOpenThesis: makeDialogCmd(async (done) => {
      if (!global.VthoeurnMacActions) return done();
      await ensureLazyBundle("templates");
      return global.VthoeurnMacActions.openThesisModal(done);
    }),
    cmdOpenAutoSlide: makeDialogCmd(async (done) => {
      if (!global.VthoeurnMacActions) return done();
      await ensureLazyBundle("autoslide");
      return global.VthoeurnMacActions.openAutoSlideModal(done);
    }),
    cmdSlideUpdLayout: makeDialogCmd(async (done) => {
      if (!global.VthoeurnMacActions) return done();
      await ensureLazyBundle("autoslide");
      return global.VthoeurnMacActions.runAutoSlideQuickUpdate(false, done);
    }),
    cmdSlideUpdTpl: makeDialogCmd(async (done) => {
      if (!global.VthoeurnMacActions) return done();
      await ensureLazyBundle("autoslide");
      return global.VthoeurnMacActions.runAutoSlideQuickUpdate(true, done);
    }),
    cmdSlideRedesign: makeDialogCmd(async (done) => {
      if (!global.VthoeurnMacActions) return done();
      await ensureLazyBundle("autoslide");
      return global.VthoeurnMacActions.openAutoSlideModal(done);
    }),
    cmdJustify: runAction("justify"),
    cmdCleanAISel: runAction("cleanAISel"),
    cmdSmartPaste: makeDialogCmd((done) => {
      if (!global.VthoeurnMacActions) return done();
      return global.VthoeurnMacActions.runSmartPaste(done);
    }),
    cmdTocAuto: runAction("tocAuto"),
    cmdMathSel: runAction("mathSel"),

    // Group 3: Khmer Calendar, Number->Words & Excel Calculator + Chart
    cmdKhDateToday: makeCmd(async () => {
      const KT = global.VthoeurnKhmerTools;
      if (!KT || !global.VthoeurnMacActions) return;
      let loc = "...............";
      try { loc = localStorage.getItem("vthoeurn_kh_loc") || loc; } catch (e) {}
      const now = new Date();
      const fmt = KT.convertSolarToKhmer(now, loc, "twoLines").text;
      await global.VthoeurnMacActions.insertKhmerDateMac(fmt, true);
    }),
    cmdKhDateConvert: makeCmd(async () => {
      const KT = global.VthoeurnKhmerTools;
      if (!KT || !global.VthoeurnMacActions) return;
      let loc = "...............";
      try { loc = localStorage.getItem("vthoeurn_kh_loc") || loc; } catch (e) {}
      const sel = await global.VthoeurnMacActions.readSelectedTextForKhmerSmart();
      const dt = (sel && KT.parseFlexibleDate(sel)) || new Date();
      const fmt = KT.convertSolarToKhmer(dt, loc, "twoLines").text;
      await global.VthoeurnMacActions.insertKhmerDateMac(fmt, true);
    }),
    cmdOpenKhDate: makeDialogCmd((done) => {
      if (!global.VthoeurnMacActions) return done();
      return global.VthoeurnMacActions.openKhmerSmartDialog("date", done);
    }),
    cmdNumWordsQuick: makeDialogCmd(async (done) => {
      const KT = global.VthoeurnKhmerTools;
      if (!KT || !global.VthoeurnMacActions) return done();
      const sel = await global.VthoeurnMacActions.readSelectedTextForKhmerSmart();
      const res = sel ? KT.convertNumberToWords(sel, "auto", true, "words") : null;
      if (res && res.text) {
        await global.VthoeurnMacActions.insertKhmerTextAtCursorMac(res.text);
        done();
      } else {
        return global.VthoeurnMacActions.openKhmerSmartDialog("words", done);
      }
    }),
    cmdOpenNumWords: makeDialogCmd((done) => {
      if (!global.VthoeurnMacActions) return done();
      return global.VthoeurnMacActions.openKhmerSmartDialog("words", done);
    }),
    cmdOpenCalcChart: makeDialogCmd((done) => {
      if (!global.VthoeurnMacActions) return done();
      return global.VthoeurnMacActions.openKhmerSmartDialog("calc", done);
    }),

    // Group 4: Character / Line / Paragraph Spacing & Alignment
    cmdCharM01: runAction("char-0.1"),
    cmdCharP01: runAction("char+0.1"),
    cmdCharM02: runAction("char-0.2"),
    cmdCharP02: runAction("char+0.2"),
    cmdCharM05: runAction("char-0.5"),
    cmdCharP05: runAction("char+0.5"),
    cmdCharReset: runAction("char0"),

    cmdLine10: runAction("line1.0"),
    cmdLine115: runAction("line1.15"),
    cmdLine125: runAction("line1.25"),
    cmdLine15: runAction("line1.5"),
    cmdLine20: runAction("line2.0"),

    cmdAlignLeft: runAction("alignLeft"),
    cmdFixSpaces: runAction("fixSpaces"),
    cmdFixLineBreaks: runAction("fixLineBreaks"),
    cmdParaBP6: runAction("paraBefore+6"),
    cmdParaBM6: runAction("paraBefore-6"),
    cmdParaAP6: runAction("paraAfter+6"),
    cmdParaAM6: runAction("paraAfter-6"),
    cmdParaReset: runAction("paraReset"),

    // Group 5: Clean AI Doc + Merge PDF + Math Doc
    cmdCleanAIDoc: runAction("cleanAIDoc"),
    cmdMergePdf: runAction("mergePdfLines"),
    cmdMathDoc: runAction("mathDoc"),

    // Group 6: TOC / Lists / Page Numbers & Sections
    cmdTocUpdate: runAction("tocUpdate"),
    cmdTocL1: runAction("tocL1"),
    cmdTocL2: runAction("tocL2"),
    cmdTocL3: runAction("tocL3"),
    cmdTocL4: runAction("tocL4"),
    cmdTocRemove: runAction("tocRemove"),
    cmdFixList: runAction("fixListIndent"),
    cmdListRestart: runAction("listRestart1"),

    // Footnotes, Endnotes & Citations (V1.2.0)
    cmdFnConvert: runAction("fnAutoConvert"),
    cmdFnFix: runAction("fnFixStandard"),
    cmdFnRenum: runAction("fnRenumber"),
    cmdFnCopyAll: runAction("fnCopyAll"),
    cmdFnPasteKeep: runAction("fnPasteKeep"),
    cmdFnApa: runAction("fnStyleApa"),
    cmdFnIeee: runAction("fnStyleIeee"),
    cmdFnEnd2Fn: runAction("fnEndnotesToFootnotes"),
    cmdFnDelDlg: makeCmd(async () => {
      try {
        if (global.Office && global.Office.addin && typeof global.Office.addin.showAsTaskpane === "function") {
          await global.Office.addin.showAsTaskpane();
        }
      } catch (e) {}
      if (global.VthoeurnMacActions && typeof global.VthoeurnMacActions.handleAction === "function") {
        await global.VthoeurnMacActions.handleAction("openFootnotesSection");
        await global.VthoeurnMacActions.handleAction("fnToggleDeleteBox");
      }
    }),

    cmdPage3Parts: runAction("pageSetup3Parts"),
    cmdPageKhmer: runAction("pageNumKhmer"),
    cmdPageRoman: runAction("pageNumRoman"),
    cmdPageArabic: runAction("pageNumArabic"),
    cmdPageRemove: runAction("pageNumRemove"),
    cmdSectionNext: runAction("insertSectionNext"),
    cmdLandscape: runAction("makePageLandscape"),

    // Group 7: Images / Tables / Optimization
    cmdImgInline: runAction("imgInLine"),
    cmdImgTopBot: runAction("imgTopBottom"),
    cmdImgSquare: runAction("imgSquare"),
    cmdImgFit: runAction("imgFitPage"),
    cmdImgAll: runAction("imgFixAllDoc"),
    cmdTblCur: runAction("tableFixCurrent"),
    cmdTblAll: runAction("tableFixAll"),
    cmdTblFit: runAction("tableFitWindow"),
    cmdTblHdr2: runAction("tableHeader2Rows"),
    cmdOptimize: runAction("optimizeDoc"),
    cmdCompressImg: runAction("compressImages"),

    // Group 7 & 8: Centered Floating Dialog Windows (Coverbook 77 / 100 Slides / Visual Pro / Font Sync!)
    cmdOpenTemplates: makeDialogCmd(async (done) => {
      if (!global.VthoeurnMacActions) return done();
      await ensureLazyBundle("templates");
      return global.VthoeurnMacActions.openFloatingToolDialog("templates", done);
    }),
    cmdOpenVisualPro: makeDialogCmd(async (done) => {
      if (!global.VthoeurnMacActions) return done();
      await ensureLazyBundle("visual");
      return global.VthoeurnMacActions.openFloatingToolDialog("visual", done);
    }),
    cmdOpenFontSync: makeDialogCmd((done) => {
      if (!global.VthoeurnMacActions) return done();
      return global.VthoeurnMacActions.openFloatingToolDialog("fontsync", done);
    })
  };

  function registerAll() {
    for (const [name, fn] of Object.entries(CMDS)) {
      global[name] = fn;
      try {
        if (global.Office && global.Office.actions && typeof global.Office.actions.associate === "function") {
          global.Office.actions.associate(name, fn);
        }
      } catch (e) {}
    }
  }

  registerAll();
  if (global.Office) {
    // Only assign Office.initialize in standalone commands.html; in Shared Runtime taskpane.html uses Office.onReady!
    if (global.__VTHOEURN_HEADLESS_COMMANDS__) {
      global.Office.initialize = function () {
        registerAll();
      };
    }
    if (typeof global.Office.onReady === "function") {
      global.Office.onReady(function () {
        registerAll();
      });
    }
  }
})(window);
