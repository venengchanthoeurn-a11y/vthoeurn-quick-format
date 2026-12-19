/* global Office, VthoeurnMacActions, VthoeurnKhmerTools, VthoeurnAutoSlideMac */
(function (global) {
  "use strict";

  function makeCmd(runner) {
    return async function (event) {
      try {
        await runner(event);
      } catch (err) {
        try { console.error("[E.C.THOEURN Ribbon]", err); } catch (e) {}
      } finally {
        try {
          if (event && typeof event.completed === "function") event.completed();
        } catch (e) {}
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
    // Brand & Language / Sync
    cmdLangKh: makeCmd(async () => { if (global.VthoeurnMacActions) global.VthoeurnMacActions.setLang("kh"); }),
    cmdLangEn: makeCmd(async () => { if (global.VthoeurnMacActions) global.VthoeurnMacActions.setLang("en"); }),
    cmdLangBoth: makeCmd(async () => { if (global.VthoeurnMacActions) global.VthoeurnMacActions.setLang("both"); }),
    cmdSyncNow: makeCmd(async () => {
      if (global.VthoeurnMacActions && typeof global.VthoeurnMacActions.checkMacAutoUpdate === "function") {
        await global.VthoeurnMacActions.checkMacAutoUpdate(true);
      }
    }),

    // Group 2: Essentials (1-Click) — Word & PowerPoint
    cmdOpenThesis: makeCmd(async () => {
      if (global.VthoeurnMacActions) global.VthoeurnMacActions.openThesisModal();
    }),
    cmdOpenAutoSlide: makeCmd(async () => {
      if (global.VthoeurnMacActions) global.VthoeurnMacActions.openAutoSlideModal();
    }),
    cmdSlideUpdLayout: makeCmd(async () => {
      if (global.VthoeurnAutoSlideMac && typeof global.VthoeurnAutoSlideMac.updateLastAutoSlidesMac === "function") {
        await global.VthoeurnAutoSlideMac.updateLastAutoSlidesMac("layout");
      }
    }),
    cmdSlideUpdTpl: makeCmd(async () => {
      if (global.VthoeurnAutoSlideMac && typeof global.VthoeurnAutoSlideMac.updateLastAutoSlidesMac === "function") {
        await global.VthoeurnAutoSlideMac.updateLastAutoSlidesMac("template");
      }
    }),
    cmdSlideRedesign: makeCmd(async () => {
      if (global.VthoeurnMacActions) global.VthoeurnMacActions.openAutoSlideModal();
    }),
    cmdJustify: runAction("justify"),
    cmdCleanAISel: runAction("cleanAISel"),
    cmdSmartPaste: makeCmd(async () => {
      if (global.VthoeurnMacActions) await global.VthoeurnMacActions.runSmartPaste();
    }),
    cmdTocAuto: runAction("tocAuto"),
    cmdMathSel: runAction("mathSel"),

    // Group 3: Khmer Calendar, Number->Words & Excel Calculator + Chart
    cmdKhDateToday: makeCmd(async () => {
      const KT = global.VthoeurnKhmerTools;
      if (!KT || !global.VthoeurnMacActions) return;
      const now = new Date();
      const fmt = KT.convertSolarToKhmer(now, "...............", "twoLines").text;
      await global.VthoeurnMacActions.insertKhmerDateMac(fmt, true);
    }),
    cmdKhDateConvert: makeCmd(async () => {
      const KT = global.VthoeurnKhmerTools;
      if (!KT || !global.VthoeurnMacActions) return;
      const sel = await global.VthoeurnMacActions.readSelectedTextForKhmerSmart();
      const dt = (sel && KT.parseFlexibleDate(sel)) || new Date();
      const fmt = KT.convertSolarToKhmer(dt, "...............", "twoLines").text;
      await global.VthoeurnMacActions.insertKhmerDateMac(fmt, true);
    }),
    cmdOpenKhDate: makeCmd(async () => {
      if (global.VthoeurnMacActions) await global.VthoeurnMacActions.openKhmerSmartDialog("date");
    }),
    cmdNumWordsQuick: makeCmd(async () => {
      const KT = global.VthoeurnKhmerTools;
      if (!KT || !global.VthoeurnMacActions) return;
      const sel = await global.VthoeurnMacActions.readSelectedTextForKhmerSmart();
      const res = sel ? KT.convertNumberToWords(sel, "auto", true, "words") : null;
      if (res && res.text) {
        await global.VthoeurnMacActions.insertKhmerTextAtCursorMac(res.text);
      } else {
        await global.VthoeurnMacActions.openKhmerSmartDialog("words");
      }
    }),
    cmdOpenNumWords: makeCmd(async () => {
      if (global.VthoeurnMacActions) await global.VthoeurnMacActions.openKhmerSmartDialog("words");
    }),
    cmdOpenCalcChart: makeCmd(async () => {
      if (global.VthoeurnMacActions) await global.VthoeurnMacActions.openKhmerSmartDialog("calc");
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
    cmdCompressImg: runAction("compressImages")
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
  if (global.Office && typeof global.Office.onReady === "function") {
    global.Office.onReady(() => registerAll());
  }
})(window);
