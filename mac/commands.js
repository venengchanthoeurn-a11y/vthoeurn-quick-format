/* global Office, VthoeurnMacActions, VthoeurnKhmerTools, VthoeurnAutoSlideMac */
(function (global) {
  "use strict";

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
      try {
        await runner(event, done);
      } catch (err) {
        try { console.error("[E.C.THOEURN Ribbon]", err); } catch (e) {}
      } finally {
        done();
      }
    };
  }

  // Official Microsoft Office.js pattern for FunctionFile Floating Dialogs:
  // Keep FunctionFile alive until DialogMessageReceived completes OR user closes the dialog, THEN call event.completed()!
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
      try {
        const ret = openFn(done);
        if (ret && typeof ret.catch === "function") {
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
    // Brand & Language / Sync — Apply live immediately + show sleek centered Floating Confirmation/Update Dialog!
    cmdLangKh: makeDialogCmd((done) => {
      if (!global.VthoeurnMacActions) return done();
      global.VthoeurnMacActions.setLang("kh");
      return global.VthoeurnMacActions.openFloatingToolDialog("lang", done, { setLang: "kh" });
    }),
    cmdLangEn: makeDialogCmd((done) => {
      if (!global.VthoeurnMacActions) return done();
      global.VthoeurnMacActions.setLang("en");
      return global.VthoeurnMacActions.openFloatingToolDialog("lang", done, { setLang: "en" });
    }),
    cmdLangBoth: makeDialogCmd((done) => {
      if (!global.VthoeurnMacActions) return done();
      global.VthoeurnMacActions.setLang("both");
      return global.VthoeurnMacActions.openFloatingToolDialog("lang", done, { setLang: "both" });
    }),
    cmdSyncNow: makeDialogCmd((done) => {
      if (!global.VthoeurnMacActions) return done();
      return global.VthoeurnMacActions.openFloatingToolDialog("sync", done);
    }),

    // Group 2: Essentials (1-Click) — Word & PowerPoint
    cmdOpenThesis: makeDialogCmd((done) => {
      if (!global.VthoeurnMacActions) return done();
      return global.VthoeurnMacActions.openThesisModal(done);
    }),
    cmdOpenAutoSlide: makeDialogCmd((done) => {
      if (!global.VthoeurnMacActions) return done();
      return global.VthoeurnMacActions.openAutoSlideModal(done);
    }),
    cmdSlideUpdLayout: makeDialogCmd((done) => {
      if (!global.VthoeurnMacActions) return done();
      return global.VthoeurnMacActions.runAutoSlideQuickUpdate(false, done);
    }),
    cmdSlideUpdTpl: makeDialogCmd((done) => {
      if (!global.VthoeurnMacActions) return done();
      return global.VthoeurnMacActions.runAutoSlideQuickUpdate(true, done);
    }),
    cmdSlideRedesign: makeDialogCmd((done) => {
      if (!global.VthoeurnMacActions) return done();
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
    cmdOpenTemplates: makeDialogCmd((done) => {
      if (!global.VthoeurnMacActions) return done();
      return global.VthoeurnMacActions.openFloatingToolDialog("templates", done);
    }),
    cmdOpenVisualPro: makeDialogCmd((done) => {
      if (!global.VthoeurnMacActions) return done();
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
    // Define BOTH Office.initialize (required by legacy macOS FunctionFile host) AND Office.onReady!
    global.Office.initialize = function () {
      registerAll();
    };
    if (typeof global.Office.onReady === "function") {
      global.Office.onReady(function () {
        registerAll();
      });
    }
  }
})(window);
