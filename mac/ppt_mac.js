/* global Office, PowerPoint, VthoeurnOoxml, VthoeurnMath */
(function (global) {
  "use strict";

  const SUPERS = { "0": "⁰", "1": "¹", "2": "²", "3": "³", "4": "⁴", "5": "⁵", "6": "⁶", "7": "⁷", "8": "⁸", "9": "⁹", "+": "⁺", "-": "⁻", "=": "⁼", "(": "⁽", ")": "⁾", "n": "ⁿ", "i": "ⁱ", "x": "ˣ", "y": "ʸ" };
  const SUBS = { "0": "₀", "1": "₁", "2": "₂", "3": "₃", "4": "₄", "5": "₅", "6": "₆", "7": "₇", "8": "₈", "9": "₉", "+": "₊", "-": "₋", "=": "₌", "(": "₍", ")": "₎", "a": "ₐ", "e": "ₑ", "i": "ᵢ", "n": "ₙ", "x": "ₓ" };
  const GREEK_SYM = {
    times: "×", div: "÷", pm: "±", mp: "∓", cdot: "⋅", neq: "≠", ne: "≠", leq: "≤", le: "≤", geq: "≥", ge: "≥",
    approx: "≈", equiv: "≡", rightarrow: "→", to: "→", leftarrow: "←", leftrightarrow: "↔", Rightarrow: "⇒",
    infty: "∞", sum: "∑", prod: "∏", int: "∫", partial: "∂", nabla: "∇", forall: "∀", exists: "∃",
    in: "∈", notin: "∉", subset: "⊂", cup: "∪", cap: "∩", degree: "°", angle: "∠", perp: "⊥", parallel: "∥",
    alpha: "α", beta: "β", gamma: "γ", delta: "δ", epsilon: "ε", theta: "θ", lambda: "λ", mu: "μ",
    pi: "π", rho: "ρ", sigma: "σ", tau: "τ", phi: "φ", omega: "ω", Delta: "Δ", Sigma: "Σ", Omega: "Ω"
  };

  function toSuper(s) {
    return Array.from(s).map(c => SUPERS[c] || c).join("");
  }
  function toSub(s) {
    return Array.from(s).map(c => SUBS[c] || c).join("");
  }

  function latexToUnicodeMath(latex) {
    let s = String(latex || "").trim();
    s = s.replace(/\\ce\{([^}]+)\}/g, (_, f) => f.replace(/(\d+)/g, m => toSub(m)));
    for (let p = 0; p < 4; p++) {
      s = s.replace(/\\(?:d|t)?frac\{([^{}]+)\}\{([^{}]+)\}/g, "($1)/($2)");
      s = s.replace(/\\sqrt\{([^{}]+)\}/g, "√($1)");
    }
    s = s.replace(/\^\{([^{}]+)\}/g, (_, g) => toSuper(g));
    s = s.replace(/\^([0-9a-zA-Z\+\-])/g, (_, g) => toSuper(g));
    s = s.replace(/_\{([^{}]+)\}/g, (_, g) => toSub(g));
    s = s.replace(/_([0-9a-zA-Z\+\-])/g, (_, g) => toSub(g));
    s = s.replace(/\\([a-zA-Z]+)/g, (_, cmd) => GREEK_SYM[cmd] || cmd);
    s = s.replace(/[{}]/g, "");
    return s;
  }

  function convertLatexSpansInText(raw) {
    if (!raw || (!raw.includes("$") && !raw.includes("\\(") && !raw.includes("\\["))) {
      return { text: raw, count: 0 };
    }
    let count = 0;
    const replaceFn = (_, body) => {
      count++;
      return latexToUnicodeMath(body);
    };
    let out = raw
      .replace(/\$\$([\s\S]+?)\$\$/g, replaceFn)
      .replace(/\\\[([\s\S]+?)\\\]/g, replaceFn)
      .replace(/\\\(([\s\S]+?)\\\)/g, replaceFn)
      .replace(/\$([^$\n]+?)\$/g, replaceFn);
    return { text: out, count };
  }

  async function getSelectedSlidesList(context) {
    try {
      const selSlides = context.presentation.getSelectedSlides();
      selSlides.load("items/id");
      await context.sync();
      if (selSlides.items && selSlides.items.length > 0) return selSlides.items;
    } catch (e) { /* fallback */ }
    const all = context.presentation.slides;
    all.load("items/id");
    await context.sync();
    return all.items && all.items.length > 0 ? [all.items[0]] : [];
  }

  async function getActiveSlide(context) {
    const list = await getSelectedSlidesList(context);
    return list[0] || null;
  }

  async function collectTargetShapes(context, allSlides) {
    const shapes = [];
    if (allSlides) {
      const slides = context.presentation.slides;
      slides.load("items");
      await context.sync();
      for (let i = 0; i < slides.items.length; i += 25) {
        const slice = slides.items.slice(i, i + 25);
        for (const sl of slice) sl.shapes.load("items");
        await context.sync();
        for (const sl of slice) {
          for (const sh of sl.shapes.items) shapes.push(sh);
        }
      }
      return shapes;
    }

    // Check if user selected multiple slides (e.g. Cmd+A / Ctrl+A selecting 100-500 slides in thumbnail pane!)
    const selSlides = await getSelectedSlidesList(context);
    if (selSlides.length > 1) {
      for (let i = 0; i < selSlides.length; i += 25) {
        const slice = selSlides.slice(i, i + 25);
        for (const sl of slice) sl.shapes.load("items");
        await context.sync();
        for (const sl of slice) {
          for (const sh of sl.shapes.items) shapes.push(sh);
        }
      }
      return shapes;
    }

    try {
      const selSh = context.presentation.getSelectedShapes();
      selSh.load("items");
      await context.sync();
      if (selSh.items.length > 0) return selSh.items;
    } catch (e) { /* fallback to active slide */ }

    const slide = selSlides[0] || null;
    if (!slide) return shapes;
    slide.shapes.load("items");
    await context.sync();
    return slide.shapes.items;
  }

  async function expandShapesRecursive(context, rawShapes, depth) {
    if (!rawShapes || rawShapes.length === 0 || depth > 5) return [];
    for (const sh of rawShapes) {
      try { sh.load("id,type"); } catch (e) { /* skip */ }
    }
    await context.sync();

    const result = [];
    const groupChildren = [];
    const tables = [];

    for (const sh of rawShapes) {
      const t = String(sh.type || "");
      if (t === "Group" || (PowerPoint.ShapeType && sh.type === PowerPoint.ShapeType.group)) {
        try {
          sh.group.shapes.load("items");
          groupChildren.push(sh);
          continue;
        } catch (e) { /* fallback */ }
      }
      if (t === "Table" || (PowerPoint.ShapeType && sh.type === PowerPoint.ShapeType.table)) {
        try {
          const tbl = sh.getTable();
          tbl.load("rowCount,columnCount");
          tables.push(tbl);
          continue;
        } catch (e) { /* fallback */ }
      }
      result.push(sh);
    }

    if (groupChildren.length > 0 || tables.length > 0) {
      await context.sync();
    }

    if (groupChildren.length > 0) {
      const nestedRaw = [];
      for (const g of groupChildren) {
        try {
          if (g.group && g.group.shapes && g.group.shapes.items) {
            for (const c of g.group.shapes.items) nestedRaw.push(c);
          }
        } catch (e) { /* skip */ }
      }
      const expanded = await expandShapesRecursive(context, nestedRaw, depth + 1);
      for (const ex of expanded) result.push(ex);
    }

    if (tables.length > 0) {
      const cells = [];
      for (const tbl of tables) {
        const rows = Math.min(tbl.rowCount || 0, 80);
        const cols = Math.min(tbl.columnCount || 0, 30);
        const isSingleCell = (rows === 1 && cols === 1);
        for (let r = 0; r < rows; r++) {
          for (let c = 0; c < cols; c++) {
            try {
              const cell = tbl.getCellOrNullObject(r, c);
              cell.load("isNullObject");
              cells.push({ cell, rowIndex: r, colIndex: c, isSingleCell });
            } catch (e) { /* skip */ }
          }
        }
      }
      if (cells.length > 0) {
        await context.sync();
        for (const item of cells) {
          if (!item.cell.isNullObject) {
            try {
              // PowerPoint.TableCell (PowerPointApi 1.8/1.9) has .text, .font, .horizontalAlignment, .margins — NOT .textFrame!
              result.push({
                cell: item.cell,
                isTableCell: true,
                rowIndex: item.rowIndex,
                colIndex: item.colIndex,
                isSingleCell: item.isSingleCell
              });
            } catch (e) { /* skip */ }
          }
        }
      }
    }

    return result;
  }

  const NON_TEXT_SHAPE_TYPES = new Set([
    "Image", "Line", "Media", "Unsupported", "Ink", "Model3D", "Graphic", "ContentApp", "Chart", "SmartArt"
  ]);

  // Unified Shape + PowerPoint.TableCell accessors (PowerPoint.TableCell uses .text/.font/.horizontalAlignment directly!)
  function getItemText(sh) {
    try {
      return sh.isTableCell ? String(sh.cell.text || "") : String(sh.textFrame.textRange.text || "");
    } catch (e) { return ""; }
  }
  function setItemText(sh, val) {
    if (sh.isTableCell) sh.cell.text = val;
    else sh.textFrame.textRange.text = val;
  }
  function getItemFont(sh) {
    try {
      return sh.isTableCell ? sh.cell.font : sh.textFrame.textRange.font;
    } catch (e) { return null; }
  }
  function getItemHorizAlign(sh) {
    try {
      return sh.isTableCell
        ? String(sh.cell.horizontalAlignment || "")
        : String(sh.textFrame.textRange.paragraphFormat.horizontalAlignment || "");
    } catch (e) { return ""; }
  }
  function setItemHorizAlign(sh, al) {
    try {
      if (sh.isTableCell) sh.cell.horizontalAlignment = al;
      else sh.textFrame.textRange.paragraphFormat.horizontalAlignment = al;
    } catch (e) {}
  }

  async function collectTextShapes(context, allSlides) {
    const raw = await collectTargetShapes(context, allSlides);
    const expanded = await expandShapesRecursive(context, raw, 0);

    const eligible = [];
    for (const sh of expanded) {
      if (!sh) continue;
      if (!sh.isTableCell) {
        const st = String(sh.type || "");
        if (NON_TEXT_SHAPE_TYPES.has(st)) continue;
      }
      eligible.push(sh);
    }

    const loaded = [];
    const BATCH = 35;
    for (let i = 0; i < eligible.length; i += BATCH) {
      const slice = eligible.slice(i, i + BATCH);
      const queued = [];
      for (const sh of slice) {
        try {
          if (sh.isTableCell) {
            sh.cell.load("text");
            try { sh.cell.font.load("size,name,color,bold,italic"); } catch (e) {}
            queued.push(sh);
          } else {
            sh.textFrame.load("hasText,leftMargin,rightMargin,topMargin,bottomMargin");
            sh.textFrame.textRange.load("text");
            sh.textFrame.textRange.font.load("size,name,color,bold,italic");
            queued.push(sh);
          }
        } catch (e) { /* skip non-text shape */ }
      }
      if (queued.length === 0) continue;
      try {
        await context.sync();
        for (const sh of queued) {
          if (sh.isTableCell) {
            if ((sh.cell.text || "").trim().length > 0) loaded.push(sh);
          } else if (sh.textFrame && sh.textFrame.hasText) {
            loaded.push(sh);
          }
        }
      } catch (batchErr) {
        // One exotic shape/Placeholder/older TableCell API in the batch failed -> probe individually with minimal required props first!
        for (const sh of queued) {
          try {
            if (sh.isTableCell) {
              sh.cell.load("text");
              await context.sync();
              if ((sh.cell.text || "").trim().length > 0) {
                try { sh.cell.font.load("size,name,color,bold,italic"); await context.sync(); } catch (e) {}
                loaded.push(sh);
              }
            } else {
              sh.textFrame.load("hasText");
              sh.textFrame.textRange.load("text");
              await context.sync();
              if (sh.textFrame && sh.textFrame.hasText) {
                try {
                  sh.textFrame.load("leftMargin,rightMargin,topMargin,bottomMargin");
                  sh.textFrame.textRange.font.load("size,name,color,bold,italic");
                  await context.sync();
                } catch (e) {}
                loaded.push(sh);
              }
            }
          } catch (singleErr) { /* skip non-text shape */ }
        }
      }
    }

    // Best-effort load horizontalAlignment so we NEVER distort centered titles / right-aligned headers / centered table columns!
    for (let i = 0; i < loaded.length; i += BATCH) {
      const slice = loaded.slice(i, i + BATCH);
      for (const sh of slice) {
        try {
          if (sh.isTableCell) sh.cell.load("horizontalAlignment");
          else sh.textFrame.textRange.paragraphFormat.load("horizontalAlignment");
        } catch (e) {}
      }
      try { await context.sync(); } catch (e) { /* ignore if API build lacks horizontalAlignment read */ }
    }

    return loaded;
  }

  function cleanAndJustifyString(rawText, cleanAi) {
    const preClean = String(rawText || "").replace(/[\u200C\u200D\u200E\u200F\uFEFF\u00AD\u2060]/g, "");
    const repaired = cleanAi
      ? VthoeurnOoxml.cleanAITextString(preClean)
      : VthoeurnOoxml.repairKhmerPdfText(preClean);
    const lines = repaired.replace(/\u000B/g, "\n").split("\n");
    return lines.map(ln => {
      const cleaned = ln
        .replace(/[ ]{2,}/g, " ")
        .replace(/[ ]+([។៕៖ៗ៚,.;:?!)\]\u00BB])/g, "$1")
        .replace(/([(\[\u00AB])[ ]+/g, "$1")
        .trim();
      const seg = VthoeurnOoxml.segmentKhmerText(cleaned);
      return typeof VthoeurnOoxml.applyAntiStretchKhmerSpaces === "function"
        ? VthoeurnOoxml.applyAntiStretchKhmerSpaces(seg)
        : seg;
    }).join("\r");
  }

  function shouldPreserveShapeAlignment(sh, origText, totalShapes) {
    const curAl = getItemHorizAlign(sh).toLowerCase();
    const isCenterOrRight = (curAl === "center" || curAl === "centered" || curAl === "right");
    const plain = String(origText || "").replace(/\u200B/g, "").trim();
    const isShortSingleLine = plain.length < 32 && plain.indexOf("\r") === -1 && plain.indexOf("\n") === -1;
    if (isCenterOrRight && (totalShapes > 1 || isShortSingleLine)) return true;
    if (sh.isTableCell && !sh.isSingleCell && sh.rowIndex === 0) return true;
    return false;
  }

  function insertKhmerZwspInPlaceIfSupported(tr, origText) {
    // For mixed-color / mixed-bold PowerPoint shapes where `tr.text = ...` would flatten per-run styling:
    // insert \u200B word breaks via getSubstring(idx - 1, 1) in reverse order so EVERY run color, bold, italic & size stays 100% intact!
    if (!tr || typeof tr.getSubstring !== "function" || !origText) return false;
    const stripped = origText.replace(/\u200B/g, "");
    const segmented = VthoeurnOoxml.segmentKhmerText(stripped);
    if (segmented === stripped) return true;

    // Map break positions in `stripped` back to indices in `origText`
    const mapStrippedToOrig = [];
    for (let i = 0; i < origText.length; i++) {
      if (origText[i] !== "\u200B") mapStrippedToOrig.push(i);
    }
    const insertAtOrig = [];
    let sPos = 0;
    for (let i = 0; i < segmented.length; i++) {
      if (segmented[i] === "\u200B") {
        if (sPos > 0 && sPos < mapStrippedToOrig.length) {
          const origIdx = mapStrippedToOrig[sPos];
          if (origIdx > 0 && origText[origIdx - 1] !== "\u200B") {
            insertAtOrig.push(origIdx);
          }
        }
      } else {
        sPos++;
      }
    }
    if (insertAtOrig.length === 0) return true;
    // Queue in reverse order so earlier indices never shift!
    for (let k = insertAtOrig.length - 1; k >= 0; k--) {
      const idx = insertAtOrig[k];
      const prevCh = origText[idx - 1];
      if (!prevCh || prevCh === "\r" || prevCh === "\n" || prevCh === "\u000B") continue;
      const sub = tr.getSubstring(idx - 1, 1);
      sub.text = prevCh + "\u200B";
    }
    return true;
  }

  async function runCharSpacing(deltaPt, absPt) {
    // PRIMARY ENGINE: Real OOXML Character Spacing (<a:rPr spc="..."/> in hundredths of a point — 100% parity with Windows PowerPoint Font2.Spacing!)
    // Works across Shapes, TextBoxes, Placeholders, Groups, Tables, SmartArt & 1-500 Slides — NEVER fails with "សូមជ្រើសរើស TextBox..."!
    try {
      const valStr = (absPt === 0)
        ? "reset"
        : (absPt !== null && absPt !== undefined ? ("abs:" + String(absPt)) : String(deltaPt));
      const oxRes = await tryCleanSlidesViaOoxmlEngine(false, "charspc", { val: valStr });
      if (oxRes && oxRes.cleanedSlides > 0) {
        const disp = (absPt !== null && absPt !== undefined) ? absPt : deltaPt;
        return absPt === 0
          ? ("បានកំណត់គម្លាតអក្សរត្រឡប់ធម្មតា (0pt) លើ " + oxRes.cleanedSlides + " Slide(s) រួចរាល់!")
          : ("បានកែគម្លាតអក្សរ (" + (Number(disp) > 0 ? "+" : "") + disp + "pt) លើ " + oxRes.cleanedSlides + " Slide(s) រួចរាល់!");
      }
    } catch (oxErr) { /* graceful fallback for Cloud-only mode */ }

    await PowerPoint.run(async (context) => {
      const shapes = await collectTextShapes(context, false);
      if (shapes.length === 0) throw new Error("សូមជ្រើសរើស TextBox, Table ឬ Shape ជាមុនសិន");
      for (const sh of shapes) {
        const font = getItemFont(sh);
        if (sh.isTableCell) {
          if (absPt !== 0 && font && typeof font.size === "number" && font.size > 6) {
            const step = absPt !== null && absPt !== undefined ? absPt : deltaPt;
            try { font.size = Math.max(8, Math.round((font.size + step * 0.5) * 10) / 10); } catch (e) {}
          }
          continue;
        }
        const tf = sh.textFrame;
        if (absPt === 0) {
          try { tf.leftMargin = 7.2; tf.rightMargin = 7.2; } catch (e) {}
        } else {
          const step = absPt !== null && absPt !== undefined ? absPt : deltaPt;
          try {
            const curLeft = typeof tf.leftMargin === "number" ? tf.leftMargin : 7.2;
            const nextMargin = Math.max(0, Math.min(28, curLeft + step * 3));
            tf.leftMargin = nextMargin;
            tf.rightMargin = nextMargin;
          } catch (e) {}
          if (font && typeof font.size === "number" && font.size > 6) {
            try { font.size = Math.max(8, Math.round((font.size + step * 0.5) * 10) / 10); } catch (e) {}
          }
        }
      }
      await context.sync();
    });
    return "បានកែគម្លាតតួអក្សរ/ប្រអប់អក្សរលើ Slide រួចរាល់";
  }

  async function runParagraphSpacing(beforeDelta, afterDelta, reset) {
    // PRIMARY ENGINE: Real OOXML Paragraph Before/After Spacing (<a:spcBef>/<a:spcAft><a:spcPts val="..."/>) across Shapes, Tables, SmartArt & 1-500 Slides!
    try {
      const valStr = reset ? "reset" : (String(beforeDelta || 0) + "," + String(afterDelta || 0));
      const oxRes = await tryCleanSlidesViaOoxmlEngine(false, "paraspc", { val: valStr });
      if (oxRes && oxRes.cleanedSlides > 0) {
        return "បានកែគម្លាតកថាខណ្ឌលើ " + oxRes.cleanedSlides + " Slide(s) រួចរាល់!";
      }
    } catch (oxErr) { /* graceful fallback for Cloud-only mode */ }

    await PowerPoint.run(async (context) => {
      const shapes = await collectTextShapes(context, false);
      if (shapes.length === 0) throw new Error("សូមជ្រើសរើស TextBox, Table ឬ Shape ជាមុនសិន");
      for (const sh of shapes) {
        if (sh.isTableCell) {
          try {
            if (reset) { sh.cell.margins.top = 3.6; sh.cell.margins.bottom = 3.6; }
            else {
              if (beforeDelta !== 0) sh.cell.margins.top = Math.max(0, 3.6 + beforeDelta);
              if (afterDelta !== 0) sh.cell.margins.bottom = Math.max(0, 3.6 + afterDelta);
            }
          } catch (e) {}
          continue;
        }
        const tf = sh.textFrame;
        try {
          if (reset) {
            tf.topMargin = 3.6;
            tf.bottomMargin = 3.6;
          } else {
            if (beforeDelta !== 0) tf.topMargin = Math.max(0, (tf.topMargin || 3.6) + beforeDelta);
            if (afterDelta !== 0) tf.bottomMargin = Math.max(0, (tf.bottomMargin || 3.6) + afterDelta);
          }
        } catch (e) {}
      }
      await context.sync();
    });
    return "បានកែគម្លាតកថាខណ្ឌលើ Slide រួចរាល់";
  }

  async function runLineSpacing(multiplier) {
    // PRIMARY ENGINE: Real OOXML <a:lnSpc><a:spcPct val="..."/></a:lnSpc> across Shapes, TextBoxes, Groups, Tables, SmartArt & 1-500 Slides!
    // (Office.js PowerPoint.ParagraphFormat does NOT expose .lineSpacing natively on Mac — OOXML applies real 1.0 / 1.15 / 1.25 / 1.5 / 2.0 spacing!)
    try {
      const oxRes = await tryCleanSlidesViaOoxmlEngine(false, "linespc", { val: multiplier });
      if (oxRes && oxRes.cleanedSlides > 0) {
        return "បានកំណត់គម្លាតបន្ទាត់ " + multiplier + " លើ " + oxRes.cleanedSlides + " Slide(s) រួចរាល់!";
      }
    } catch (oxErr) { /* fallback for Cloud-only mode */ }

    await PowerPoint.run(async (context) => {
      const shapes = await collectTextShapes(context, false);
      if (shapes.length === 0) throw new Error("សូមជ្រើសរើស TextBox, Table ឬ Shape ជាមុនសិន");
      for (const sh of shapes) {
        if (sh.isTableCell) {
          const pad = Math.max(2, Math.round((multiplier - 1.0) * 10 + 3.6));
          try { sh.cell.margins.top = pad; sh.cell.margins.bottom = pad; } catch (e) {}
          continue;
        }
        const tf = sh.textFrame;
        const tr = tf.textRange;
        let applied = false;
        try {
          if ("lineSpacing" in tr.paragraphFormat) {
            tr.paragraphFormat.lineSpacing = multiplier;
            applied = true;
          }
        } catch (e) { /* fallback */ }
        if (!applied) {
          const pad = Math.max(2, Math.round((multiplier - 1.0) * 14 + 3.6));
          tf.topMargin = pad;
          tf.bottomMargin = pad;
        }
      }
      await context.sync();
    });
    return "បានកំណត់គម្លាតបន្ទាត់ " + multiplier + " រួចរាល់";
  }

  async function runAlignOrJustify(mode) {
    let usedFallbackJustify = false;
    let handledCount = 0;

    // PRIMARY ENGINE FOR SMART JUSTIFY & REMOVE DOUBLE SPACES ON MAC POWERPOINT:
    // Uses C-speed local Python OOXML engine across ALL Shapes, Nested Groups, Tables & SmartArt + permanent noProof="1" err="0" lang="km-KH"!
    if (mode === "justify") {
      try {
        const oxRes = await tryCleanSlidesViaOoxmlEngine(false, "justify");
        if (oxRes && oxRes.cleanedSlides > 0) {
          return "បានតម្រឹមសងខាងស្អាត & លុបបន្ទាត់ក្រហម ១០០% លើ " + oxRes.cleanedSlides + " Slide(s) រួចរាល់!";
        }
      } catch (e) { /* graceful fallback to native PowerPoint.js engine for Cloud-only mode */ }
    }
    if (mode === "fixSpaces") {
      try {
        const oxRes = await tryCleanSlidesViaOoxmlEngine(false, "dedupspaces");
        if (oxRes && oxRes.cleanedSlides > 0) {
          return "បានលុបដកឃ្លាស្ទួន & បន្ទាត់ក្រហម ១០០% (គ្រប់ Shape/Table/Group) លើ " + oxRes.cleanedSlides + " Slide(s) រួចរាល់!";
        }
      } catch (e) { /* graceful fallback */ }
    }

    await PowerPoint.run(async (context) => {
      const shapes = await collectTextShapes(context, false);
      if (shapes.length === 0) {
        handledCount = 0;
        return;
      }
      handledCount = shapes.length;
      const BATCH = 45;
      const allowSlowInPlace = shapes.length <= 30;
      const alignLeftVal = (PowerPoint.ParagraphHorizontalAlignment && PowerPoint.ParagraphHorizontalAlignment.left) || "Left";
      // CRITICAL MAC FIX: Always use standard Justify (NEVER thaiDistributed, which stretches character spacing to Expanded on macOS!)
      const alignJustVal = (PowerPoint.ParagraphHorizontalAlignment && PowerPoint.ParagraphHorizontalAlignment.justify) || "Justify";
      const alignJustFallbackVal = alignJustVal;

      for (let i = 0; i < shapes.length; i += BATCH) {
        const slice = shapes.slice(i, i + BATCH);
        if (mode === "alignLeft" || mode === "fixLineBreaks" || mode === "fixSpaces") {
          for (const sh of slice) {
            const orig = getItemText(sh);
            if (mode === "alignLeft") setItemHorizAlign(sh, alignLeftVal);
            else if (mode === "fixLineBreaks") {
              const fixed = orig.replace(/\u000B/g, "\r").replace(/\r?\n/g, "\r");
              if (fixed !== orig) setItemText(sh, fixed);
            } else if (mode === "fixSpaces") {
              // Surgical Remove Double Spaces: normalize NBSP/Unicode spaces and collapse 2+ spaces -> 1 space without altering line breaks or alignment!
              const fixed = orig
                .replace(/[\u00A0\u2000-\u200A\u202F\u205F\u3000]/g, " ")
                .replace(/[ ]{2,}/g, " ");
              if (fixed !== orig) setItemText(sh, fixed);
            }
          }
          await context.sync();
          continue;
        }

        // Step 1: Apply Khmer ZWSP word segmentation + font preservation FIRST in its own sync so alignment errors NEVER roll back text!
        for (const sh of slice) {
          const orig = getItemText(sh);
          const font = getItemFont(sh);
          const savedColor = font ? font.color : null;
          const savedBold = font ? font.bold : null;
          const savedItalic = font ? font.italic : null;
          const savedSize = font ? font.size : null;
          const savedFont = font ? font.name : null;
          const isMuol = /muol|moul|khmer m1|khmer m2/i.test(String(savedFont || ""));
          const normOrig = orig.replace(/\r\n?/g, "\r");
          const next = cleanAndJustifyString(orig, false);

          if (next !== normOrig) {
            const strippedOrigClean = normOrig.replace(/\u200B/g, "").replace(/\u2005/g, " ");
            const strippedNextClean = next.replace(/\u200B/g, "");
            let didInPlace = false;
            if (!sh.isTableCell && allowSlowInPlace && strippedOrigClean === strippedNextClean) {
              try {
                didInPlace = insertKhmerZwspInPlaceIfSupported(sh.textFrame.textRange, orig);
              } catch (e) { didInPlace = false; }
            }
            if (!didInPlace) {
              setItemText(sh, next);
              if (font) {
                try { if (savedFont) font.name = savedFont; } catch (e) {}
                try { if (typeof savedSize === "number" && savedSize > 0) font.size = savedSize; } catch (e) {}
                try { if (typeof savedColor === "string" && /^#[0-9A-Fa-f]{6}$/.test(savedColor)) font.color = savedColor; } catch (e) {}
                try { if (isMuol) font.bold = false; else if (typeof savedBold === "boolean") font.bold = savedBold; } catch (e) {}
                try { if (typeof savedItalic === "boolean") font.italic = savedItalic; } catch (e) {}
              }
            }
          } else if (isMuol && font) {
            try { font.bold = false; } catch (e) {}
          }
        }
        try { await context.sync(); } catch (textErr) { /* continue to alignment */ }

        // Step 2: Apply standard Justify (Normal letter spacing — NEVER Expanded!) + 1.5 line spacing
        const forceAll = (shapes.length === 1);
        for (const sh of slice) {
          if (forceAll || !shouldPreserveShapeAlignment(sh, getItemText(sh), shapes.length)) {
            setItemHorizAlign(sh, alignJustVal);
          }
          if (!sh.isTableCell) {
            try { if (typeof sh.textFrame.textRange.paragraphFormat.lineSpacing !== "undefined") sh.textFrame.textRange.paragraphFormat.lineSpacing = 1.5; } catch (e) {}
          }
        }
        try {
          await context.sync();
        } catch (alignErr) {
          usedFallbackJustify = true;
          for (const sh of slice) {
            if (forceAll || !shouldPreserveShapeAlignment(sh, getItemText(sh), shapes.length)) {
              setItemHorizAlign(sh, alignJustFallbackVal);
            }
          }
          await context.sync();
        }
      }
    });

    // If native PowerPoint.js found 0 text objects (e.g. older Mac build lacking TableCell API or SmartArt selected!), run OOXML Smart Justify seamlessly!
    if (handledCount === 0) {
      if (mode === "justify") {
        try {
          const oxRes = await tryCleanSlidesViaOoxmlEngine(false, "justify");
          if (oxRes && oxRes.cleanedSlides > 0) {
            return "បានតម្រឹមសងខាងស្មើស្អាត (Table/Shape/SmartArt) លើ " + oxRes.cleanedSlides + " Slide(s)!";
          }
        } catch (e) {}
      }
      throw new Error("សូមជ្រើសរើស TextBox, Table ឬ Shape ជាមុនសិន");
    }

    if (mode === "alignLeft") return "បានតម្រឹមខាងឆ្វេងរួចរាល់ (" + handledCount + ")";
    if (mode === "fixLineBreaks") return "បានបំបែកបន្ទាត់ត្រឹមត្រូវ (" + handledCount + ")!";
    if (mode === "fixSpaces") return "បានលុបដកឃ្លាលើសរួចរាល់ (" + handledCount + ")!";
    return usedFallbackJustify
      ? "បានតម្រឹមសងខាង និងកាត់ពាក្យខ្មែរស្អាត (" + handledCount + " ប្រអប់/ក្រឡា)!"
      : "បានតម្រឹមសងខាងស្មើស្អាត (" + handledCount + " ប្រអប់/ក្រឡា — Smart Justify)!";
  }

  function cleanSingleStringInPlace(rawText) {
    if (!rawText) return rawText;
    const norm = rawText.replace(/\r\n?/g, "\n");
    const repaired = VthoeurnOoxml.cleanAITextString(norm);
    return repaired.replace(/\n/g, "\r").replace(/[ ]{2,}/g, " ");
  }

  function readCurrentPptxBytes() {
    const readWithSliceSize = (sliceSize) => new Promise((resolve, reject) => {
      if (
        typeof Office === "undefined" ||
        !Office.context ||
        !Office.context.document ||
        typeof Office.context.document.getFileAsync !== "function"
      ) {
        return reject(new Error("getFileAsync unavailable"));
      }
      Office.context.document.getFileAsync(
        Office.FileType.Compressed,
        { sliceSize },
        (res) => {
          if (res.status !== Office.AsyncResultStatus.Succeeded || !res.value) {
            return reject(new Error((res.error && res.error.message) || "getFileAsync failed"));
          }
          const file = res.value;
          const total = file.sliceCount || 0;
          if (total <= 0) {
            try { file.closeAsync(); } catch (e) {}
            return reject(new Error("Empty PPTX file"));
          }
          const chunks = new Array(total);
          let totalLen = 0;
          let completed = 0;
          let nextIdx = 0;
          let failed = false;
          const CONCURRENCY = Math.min(4, total);

          const finishErr = (err) => {
            if (failed) return;
            failed = true;
            try { file.closeAsync(); } catch (e) {}
            reject(err);
          };

          const pump = () => {
            while (!failed && nextIdx < total && (nextIdx - completed) < CONCURRENCY) {
              const idx = nextIdx++;
              file.getSliceAsync(idx, (sres) => {
                if (failed) return;
                if (sres.status !== Office.AsyncResultStatus.Succeeded || !sres.value) {
                  return finishErr(new Error((sres.error && sres.error.message) || "getSliceAsync failed"));
                }
                const raw = sres.value.data;
                const u8 = raw instanceof Uint8Array ? raw : new Uint8Array(raw);
                chunks[idx] = u8;
                totalLen += u8.length;
                completed++;
                if (completed >= total) {
                  try { file.closeAsync(); } catch (e) {}
                  const merged = new Uint8Array(totalLen);
                  let off = 0;
                  for (let k = 0; k < chunks.length; k++) {
                    merged.set(chunks[k], off);
                    off += chunks[k].length;
                  }
                  resolve(merged);
                } else {
                  pump();
                }
              });
            }
          };
          pump();
        }
      );
    });
    // 256 KB slices with 4-way pipelining = 4x-8x faster on MacBook; automatic fallback to proven 64 KB if Mac build rejects 256 KB!
    return readWithSliceSize(262144).catch(() => readWithSliceSize(65536));
  }

  async function tryCleanSlidesViaOoxmlEngine(allSlides, mode, extraOpts) {
    if (typeof fetch !== "function") return null;
    const isLocalHost =
      typeof window !== "undefined" &&
      (window.location.hostname === "localhost" || window.location.hostname === "127.0.0.1");
    const apiBase = isLocalHost ? "" : "https://localhost:47821";

    // 1. Inspect presentation slide IDs, selected slides (handles Cmd+A 100-500 slides!), & optional single-slide selected Shapes!
    let totalSlides = 0;
    let targetIndices = [];
    let selectedShapeNames = [];
    let isWholeDeck = !!allSlides;
    await PowerPoint.run(async (context) => {
      const pres = context.presentation;
      if (typeof pres.insertSlidesFromBase64 !== "function") {
        throw new Error("insertSlidesFromBase64 unsupported");
      }
      const slides = pres.slides;
      slides.load("items/id");
      const selSlides = pres.getSelectedSlides();
      selSlides.load("items/id");
      await context.sync();

      totalSlides = slides.items.length;
      if (totalSlides === 0) return;

      if (allSlides || (selSlides.items && selSlides.items.length >= totalSlides)) {
        isWholeDeck = true;
        targetIndices = slides.items.map((_, i) => i);
      } else if (selSlides.items && selSlides.items.length > 0) {
        const selIdSet = new Set(selSlides.items.map((s) => s.id));
        for (let i = 0; i < totalSlides; i++) {
          if (selIdSet.has(slides.items[i].id)) targetIndices.push(i);
        }
        if (targetIndices.length === 0) targetIndices = [0];
      } else {
        targetIndices = [0];
      }

      // If targeting a single slide, check whether user explicitly selected specific shape(s) on that slide!
      if (!isWholeDeck && targetIndices.length === 1) {
        try {
          const selSh = pres.getSelectedShapes();
          selSh.load("items/name,items/type");
          await context.sync();
          if (selSh.items && selSh.items.length > 0) {
            const hasSmartArt = selSh.items.some((s) => String(s.type || "") === "SmartArt");
            if (!hasSmartArt) {
              selectedShapeNames = selSh.items.map((s) => String(s.name || "").trim()).filter(Boolean);
            }
          }
        } catch (e) {}
      }
    });

    if (totalSlides === 0 || targetIndices.length === 0) return null;

    // 2. Read live .pptx binary package (64KB slices — Mac Error 5001 proof!) & process via C-speed local Python OOXML cleaner!
    //    Server returns slim standalone 25-slide .pptx batches -> ZERO sourceSlideIds needed (0% SlideNotFound risk!)
    const pptxBytes = await readCurrentPptxBytes();
    const idxParam = isWholeDeck ? "all" : targetIndices.join(",");
    const shapesParam = selectedShapeNames.length > 0 ? ("&shapes=" + encodeURIComponent(selectedShapeNames.join("||"))) : "";
    const valParam = (extraOpts && extraOpts.val !== undefined && extraOpts.val !== null)
      ? ("&val=" + encodeURIComponent(String(extraOpts.val)))
      : "";
    const reqTimeoutMs = targetIndices.length > 40 ? 60000 : 28000;
    // Fast health probe when running from online GitHub Pages so we fail-fast (<1.2s) if local Mac server isn't running,
    // while giving full 28s-60s processing headroom whenever the local Mac server IS running!
    if (!isLocalHost) {
      let hCtrl = null, hTimer = null;
      try {
        const hOpts = { method: "GET" };
        if (typeof AbortController !== "undefined") {
          hCtrl = new AbortController();
          hOpts.signal = hCtrl.signal;
          hTimer = setTimeout(() => { try { hCtrl.abort(); } catch (e) {} }, 1200);
        }
        const hr = await fetch(apiBase + "/api/health?t=" + Date.now(), hOpts);
        if (!hr || !hr.ok) return null;
      } catch (hErr) {
        return null;
      } finally {
        if (hTimer) clearTimeout(hTimer);
      }
    }
    let ctrl = null;
    let timer = null;
    const fetchOpts = {
      method: "POST",
      headers: { "Content-Type": "application/octet-stream" },
      body: pptxBytes
    };
    if (typeof AbortController !== "undefined") {
      ctrl = new AbortController();
      fetchOpts.signal = ctrl.signal;
      timer = setTimeout(() => { try { ctrl.abort(); } catch (e) {} }, reqTimeoutMs);
    }
    let resp = null;
    try {
      resp = await fetch(
        apiBase + "/api/ppt-clean-ooxml?indices=" + encodeURIComponent(idxParam) + "&mode=" + encodeURIComponent(mode || "cleanai") + shapesParam + valParam + "&batchSize=25&t=" + Date.now(),
        fetchOpts
      );
    } finally {
      if (timer) clearTimeout(timer);
    }
    if (!resp || !resp.ok) throw new Error("OOXML cleaner HTTP " + (resp ? resp.status : "ERR"));
    const data = await resp.json();
    if (!data || !data.ok || !Array.isArray(data.runs) || data.runs.length === 0) {
      throw new Error((data && data.error) || "Invalid OOXML clean response");
    }

    // 3. ATOMIC ZERO-DATA-LOSS REPLACEMENT:
    //    Insert EVERY slim standalone cleaned batch (with permanent noProof="1" err="0" on rPr/endParaRPr/defRPr/Layouts/Masters/SmartArt/Charts)
    //    FIRST (no sourceSlideIds needed!), verify sync succeeds, THEN delete old dirty slides!
    const keepFmt =
      (PowerPoint.InsertSlideFormatting && PowerPoint.InsertSlideFormatting.keepSourceFormatting) ||
      "KeepSourceFormatting";
    const DELETE_BATCH = 40;

    await PowerPoint.run(async (context) => {
      const pres = context.presentation;
      const slides = pres.slides;
      slides.load("items/id");
      await context.sync();
      const origSlides = slides.items.slice();
      if (origSlides.length !== totalSlides) {
        throw new Error("Slide count changed during clean");
      }

      // Process runs from LAST to FIRST so earlier slide indices never shift!
      for (let r = data.runs.length - 1; r >= 0; r--) {
        const run = data.runs[r];
        const oldRunSlides = origSlides.slice(run.start, run.end + 1);
        const batches = run.batches || [];
        if (batches.length === 0 || oldRunSlides.length === 0) continue;

        let anchorId = oldRunSlides[oldRunSlides.length - 1].id;
        let expectedAnchorPos = run.end;

        for (let b = 0; b < batches.length; b++) {
          const batch = batches[b];
          try {
            pres.insertSlidesFromBase64(batch.pptxBase64, {
              targetSlideId: anchorId,
              formatting: keepFmt
            });
            await context.sync();
          } catch (insErr) {
            pres.insertSlidesFromBase64(batch.pptxBase64, {
              targetSlideId: anchorId
            });
            await context.sync();
          }

          if (b + 1 < batches.length) {
            slides.load("items/id");
            await context.sync();
            expectedAnchorPos += (batch.count || 0);
            if (slides.items[expectedAnchorPos]) {
              anchorId = slides.items[expectedAnchorPos].id;
            }
          }
        }

        // All cleaned batches inserted 100% -> now safely delete old dirty slides in batches
        for (let d = 0; d < oldRunSlides.length; d += DELETE_BATCH) {
          const delSlice = oldRunSlides.slice(d, d + DELETE_BATCH);
          for (const oldSl of delSlice) oldSl.delete();
          await context.sync();
        }
      }
    });

    return {
      cleanedSlides: data.cleanedSlides || targetIndices.length,
      totalSlides
    };
  }

  async function runCleanAI(allSlides) {
    // PRIMARY ENGINE: Permanent OOXML Clean + 100% Red-Underline Removal (noProof="1" err="0" on rPr/endParaRPr/defRPr/Layouts/Masters)
    // Supports 1 to 500 slides + Cmd+A Select All Slides — stays 100% clean even when user edits text later!
    try {
      const oxRes = await tryCleanSlidesViaOoxmlEngine(!!allSlides, "cleanai");
      if (oxRes && oxRes.cleanedSlides > 0) {
        return allSlides || oxRes.cleanedSlides >= oxRes.totalSlides
          ? "បានសម្អាត Format AI & លុបបន្ទាត់ក្រហម ១០០% ទាំង " + oxRes.cleanedSlides + " Slides ដោយរក្សាទ្រង់ទ្រាយដើម!"
          : "បានលុប Format AI & បន្ទាត់ក្រហម ១០០% លើ " + oxRes.cleanedSlides + " Slide(s) ដោយរក្សាទ្រង់ទ្រាយដើម!";
      }
    } catch (oxErr) {
      // Graceful fallback for unsaved blank decks or Cloud-only mode (still supports Cmd+A multi-slide selection!)
      try { console.warn("[VthoeurnPptMac OOXML fallback]", oxErr && oxErr.message ? oxErr.message : oxErr); } catch (e) {}
    }

    let cleanedCount = 0;
    await PowerPoint.run(async (context) => {
      const shapes = await collectTextShapes(context, !!allSlides);
      if (shapes.length === 0) throw new Error("រកមិនឃើញ TextBox ឬ Shape លើ Slide នេះទេ");
      const BATCH = 45;
      const allowSlowInPlace = shapes.length <= 30;
      for (let i = 0; i < shapes.length; i += BATCH) {
        const slice = shapes.slice(i, i + BATCH);
        for (const sh of slice) {
          const orig = getItemText(sh);
          const normOrig = orig.replace(/\r\n?/g, "\r").replace(/\u000B/g, "\r");
          const font = getItemFont(sh);
          const savedColor = font ? font.color : null;
          const savedBold = font ? font.bold : null;
          const savedItalic = font ? font.italic : null;
          const savedSize = font ? font.size : null;
          const savedFont = (font && font.name) ? String(font.name) : "";
          const isMuolRole = /muol|moul|khmer m1|khmer m2/i.test(savedFont);
          const targetFont = isMuolRole ? "Khmer OS Muol Light" : "Khmer OS Siemreap";
          const hasMixedStyle = (savedColor === null || savedBold === null || savedSize === null);

          const next = cleanAndJustifyString(orig, true);
          if (next !== normOrig) {
            const strippedOrigClean = normOrig.replace(/\u200B/g, "").replace(/\u2005/g, " ");
            const strippedNextClean = next.replace(/\u200B/g, "");
            let didInPlace = false;
            if (!sh.isTableCell && allowSlowInPlace && hasMixedStyle && strippedOrigClean === strippedNextClean) {
              try { didInPlace = insertKhmerZwspInPlaceIfSupported(sh.textFrame.textRange, orig); } catch (e) { didInPlace = false; }
            }
            if (!didInPlace) {
              setItemText(sh, next);
              if (font) {
                try { if (typeof savedSize === "number" && savedSize > 0) font.size = savedSize; } catch (e) {}
                try { if (typeof savedColor === "string" && /^#[0-9A-Fa-f]{6}$/.test(savedColor)) font.color = savedColor; } catch (e) {}
                try { if (typeof savedBold === "boolean" && !isMuolRole) font.bold = savedBold; } catch (e) {}
                try { if (typeof savedItalic === "boolean") font.italic = savedItalic; } catch (e) {}
              }
            }
            cleanedCount++;
          }
          if (font) {
            try { font.name = targetFont; } catch (e) {}
            try { if (isMuolRole) font.bold = false; } catch (e) {}
            try {
              const noUl = (PowerPoint.ShapeFontUnderlineStyle && PowerPoint.ShapeFontUnderlineStyle.none) ? PowerPoint.ShapeFontUnderlineStyle.none : "None";
              font.underline = noUl;
            } catch (e) {}
            try { font.strikethrough = false; } catch (e) {}
            try { font.doubleStrikethrough = false; } catch (e) {}
          }
          if (!shouldPreserveShapeAlignment(sh, orig, shapes.length)) {
            const pAlign = (PowerPoint.ParagraphHorizontalAlignment && PowerPoint.ParagraphHorizontalAlignment.justify) || "Justify";
            setItemHorizAlign(sh, pAlign);
          }
          if (!sh.isTableCell) {
            try { if (typeof sh.textFrame.textRange.paragraphFormat.lineSpacing !== "undefined") sh.textFrame.textRange.paragraphFormat.lineSpacing = 1.5; } catch (e) {}
          }
        }
        await context.sync();
      }
    });
    return allSlides
      ? "បានសម្អាត Format AI ទាំង Presentation/Table/Group (" + cleanedCount + ") ដោយរក្សាទ្រង់ទ្រាយដើម!"
      : "បានលុប Format AI (" + cleanedCount + " ប្រអប់) ដោយរក្សាទ្រង់ទ្រាយដើម!";
  }

  async function insertCleanMergedText(rawText) {
    const merged = VthoeurnOoxml.mergePdfBrokenLinesText(rawText, true);
    const finalTxt = merged.split("\n").map(ln => VthoeurnOoxml.applyAntiStretchKhmerSpaces(VthoeurnOoxml.segmentKhmerText(ln))).join("\r");

    await PowerPoint.run(async (context) => {
      let insertedIntoSel = false;
      try {
        const selTr = context.presentation.getSelectedTextRange();
        selTr.load("text");
        await context.sync();
        selTr.text = finalTxt;
        selTr.font.name = "Khmer OS Siemreap";
        selTr.paragraphFormat.horizontalAlignment = PowerPoint.ParagraphHorizontalAlignment.justify;
        insertedIntoSel = true;
      } catch (e) { /* no text cursor active */ }

      if (!insertedIntoSel) {
        const shapes = await collectTextShapes(context, false);
        let usedSelectedShape = false;
        try {
          const selSh = context.presentation.getSelectedShapes();
          selSh.load("items");
          await context.sync();
          if (selSh.items.length > 0 && shapes.length > 0) {
            const tr = shapes[0].textFrame.textRange;
            tr.text = finalTxt;
            tr.font.name = "Khmer OS Siemreap";
            tr.paragraphFormat.horizontalAlignment = PowerPoint.ParagraphHorizontalAlignment.justify;
            usedSelectedShape = true;
          }
        } catch (e) { /* ignore */ }

        if (!usedSelectedShape) {
          const slide = await getActiveSlide(context);
          if (!slide) throw new Error("រកមិនឃើញ Slide ទេ");
          const tb = slide.shapes.addTextBox(finalTxt, { left: 56, top: 90, width: 848, height: 380 });
          tb.textFrame.textRange.font.name = "Khmer OS Siemreap";
          tb.textFrame.textRange.font.size = 16;
          tb.textFrame.textRange.font.color = "#1E293B";
          tb.textFrame.textRange.paragraphFormat.horizontalAlignment = PowerPoint.ParagraphHorizontalAlignment.justify;
        }
      }
      await context.sync();
    });
    return "បាន Paste ស្អាត (ជួសជុលដៃជើងខ្មែរ) រួចរាល់!";
  }

  async function runMergePdfLines() {
    let count = 0;
    await PowerPoint.run(async (context) => {
      const shapes = await collectTextShapes(context, false);
      if (shapes.length === 0) throw new Error("រកមិនឃើញ TextBox ឬ Table លើ Slide នេះទេ");
      for (const sh of shapes) {
        const orig = getItemText(sh);
        if (!orig.trim()) continue;
        const merged = VthoeurnOoxml.mergePdfBrokenLinesText(orig, false);
        setItemText(sh, merged.split("\n").map(ln => VthoeurnOoxml.applyAntiStretchKhmerSpaces(VthoeurnOoxml.segmentKhmerText(ln))).join("\r"));
        if (!shouldPreserveShapeAlignment(sh, orig, shapes.length)) {
          setItemHorizAlign(sh, (PowerPoint.ParagraphHorizontalAlignment && PowerPoint.ParagraphHorizontalAlignment.justify) || "Justify");
        }
        count++;
      }
      await context.sync();
    });
    return "បានតភ្ជាប់បន្ទាត់ដាច់លើ " + count + " ប្រអប់អក្សរ/ក្រឡារួចរាល់";
  }

  async function runMathConvert(allOnSlide) {
    let total = 0;
    await PowerPoint.run(async (context) => {
      const shapes = await collectTextShapes(context, allOnSlide);
      for (const sh of shapes) {
        const res = convertLatexSpansInText(getItemText(sh));
        if (res.count > 0) {
          setItemText(sh, res.text);
          total += res.count;
        }
      }
      await context.sync();
    });
    if (total === 0) return "រកមិនឃើញកូដរូបមន្ត LaTeX ($...$, \\frac...) ទេ";
    return "បានបម្លែងរូបមន្តគណិតចំនួន " + total + " ទៅជា Unicode Math រួចរាល់!";
  }

  async function runAgendaOrToc(updateOnly) {
    let count = 0;
    let pagesCreated = 0;
    await PowerPoint.run(async (context) => {
      const slides = context.presentation.slides;
      slides.load("items");
      await context.sync();

      // Chunked slide shape loading so large decks (200-500+ slides) never freeze
      const agendaSlides = [];
      const titles = [];
      for (let start = 0; start < slides.items.length; start += 25) {
        const batch = slides.items.slice(start, start + 25);
        for (const sl of batch) sl.shapes.load("items");
        await context.sync();

        for (const sl of batch) {
          for (const sh of sl.shapes.items) {
            try {
              sh.textFrame.load("hasText");
              sh.textFrame.textRange.load("text");
            } catch (e) { /* skip */ }
          }
        }
        await context.sync();

        for (let bIdx = 0; bIdx < batch.length; bIdx++) {
          const sl = batch[bIdx];
          const globalIdx = start + bIdx;
          let firstText = "";
          for (const sh of sl.shapes.items) {
            try {
              if (sh.textFrame.hasText) {
                const t = (sh.textFrame.textRange.text || "").replace(/[\r\n]+/g, " ").trim();
                if (t) { firstText = t; break; }
              }
            } catch (e) { /* skip */ }
          }
          if (firstText.includes("មាតិកាបទបង្ហាញ (Agenda)")) {
            agendaSlides.push(sl);
            continue;
          }
          titles.push((titles.length + 1) + ". " + (firstText ? firstText.slice(0, 74) : "Slide " + (globalIdx + 1)));
        }
      }

      if (updateOnly && agendaSlides.length === 0) {
        throw new Error("មិនទាន់មាន Slide មាតិកាទេ សូមចុច «បង្កើតមាតិកាស្វ័យប្រវត្តិ»");
      }

      const itemsPerPage = 14;
      const neededPages = Math.max(1, Math.ceil(titles.length / itemsPerPage));

      while (agendaSlides.length < neededPages) {
        slides.add();
        await context.sync();
        slides.load("items");
        await context.sync();
        agendaSlides.push(slides.items[slides.items.length - 1]);
      }

      for (let p = 0; p < neededPages; p++) {
        const targetSl = agendaSlides[p];
        targetSl.shapes.load("items");
        await context.sync();
        for (const old of targetSl.shapes.items) old.delete();
        await context.sync();

        const headerText = neededPages > 1
          ? "មាតិកាបទបង្ហាញ (Agenda - " + (p + 1) + "/" + neededPages + ")"
          : "មាតិកាបទបង្ហាញ (Agenda)";

        const hdr = targetSl.shapes.addGeometricShape(PowerPoint.GeometricShapeType.rectangle, { left: 0, top: 0, width: 960, height: 74 });
        hdr.fill.setSolidColor("#183E76");
        hdr.lineFormat.visible = false;
        hdr.textFrame.textRange.text = headerText;
        hdr.textFrame.textRange.font.name = "Khmer OS Muol Light";
        hdr.textFrame.textRange.font.size = 22;
        hdr.textFrame.textRange.font.color = "#FFFFFF";
        hdr.textFrame.textRange.paragraphFormat.horizontalAlignment = PowerPoint.ParagraphHorizontalAlignment.center;

        const slice = titles.slice(p * itemsPerPage, (p + 1) * itemsPerPage);
        const body = targetSl.shapes.addTextBox(slice.join("\r") || "មិនទាន់មាន Slides ទេ", { left: 56, top: 96, width: 848, height: 416 });
        body.textFrame.textRange.font.name = "Khmer OS Siemreap";
        body.textFrame.textRange.font.size = 15;
        body.textFrame.textRange.font.color = "#1E293B";
        await context.sync();
      }
      count = titles.length;
      pagesCreated = neededPages;
    });
    return "បានបង្កើត/Update មាតិកា Slide (" + count + " ចំណុច / " + pagesCreated + " ទំព័រ) រួចរាល់!";
  }

  async function runHeadingLevel(level) {
    const sizes = { 1: 28, 2: 22, 3: 18, 4: 16, 10: 14 };
    const colors = { 1: "#183E76", 2: "#1E6CD4", 3: "#0E888A", 4: "#334155", 10: "#1E293B" };
    await PowerPoint.run(async (context) => {
      const shapes = await collectTextShapes(context, false);
      if (shapes.length === 0) throw new Error("សូមជ្រើសរើស TextBox ឬ Table ជាមុនសិន");
      for (const sh of shapes) {
        const f = getItemFont(sh);
        if (!f) continue;
        f.name = level <= 2 ? "Khmer OS Muol Light" : "Khmer OS Siemreap";
        f.size = sizes[level] || 14;
        f.color = colors[level] || "#1E293B";
        f.bold = level > 2 && level <= 4;
      }
      await context.sync();
    });
    return level <= 4 ? "បានកំណត់កម្រិតចំណងជើង H" + level + " រួចរាល់" : "បានប្តូរទៅជា Body Text រួចរាល់";
  }

  async function runListHelper(mode) {
    await PowerPoint.run(async (context) => {
      const shapes = await collectTextShapes(context, false);
      if (shapes.length === 0) throw new Error("សូមជ្រើសរើស TextBox ឬ Table ជាមុនសិន");
      for (const sh of shapes) {
        const txt = getItemText(sh);
        if (mode === "restart") {
          const lines = txt.split(/\r?\n|\r/).map(s => s.replace(/^\s*(\d+[\.\)]\s*|•\s*)/, "").trim()).filter(Boolean);
          setItemText(sh, lines.map((ln, idx) => (idx + 1) + ". " + ln).join("\r"));
        } else {
          if (!sh.isTableCell) {
            try {
              sh.textFrame.textRange.paragraphFormat.bulletFormat.visible = true;
              continue;
            } catch (e) {}
          }
          const lines = txt.split(/\r?\n|\r/).map(s => s.trim()).filter(Boolean);
          setItemText(sh, lines.map(ln => ln.startsWith("•") ? ln : "• " + ln).join("\r"));
        }
      }
      await context.sync();
    });
    return "បានរៀបចំលេខរៀង/Indent រួចរាល់!";
  }

  async function runSlideNumbers(fmt) {
    await PowerPoint.run(async (context) => {
      const toRoman = (num) => {
        const map = [[100, "c"], [90, "xc"], [50, "l"], [40, "xl"], [10, "x"], [9, "ix"], [5, "v"], [4, "iv"], [1, "i"]];
        let n = num, out = "";
        for (const [v, sym] of map) { while (n >= v) { out += sym; n -= v; } }
        return out || "i";
      };
      if (fmt === "none") {
        const sl = await getActiveSlide(context);
        if (!sl) return;
        sl.shapes.load("items");
        await context.sync();
        for (const sh of sl.shapes.items) sh.load("top,left,width");
        await context.sync();
        for (const sh of sl.shapes.items) {
          if (sh.top > 470 && sh.left > 780 && sh.width < 160) sh.delete();
        }
        await context.sync();
        return;
      }

      const toKhmer = (num) => String(num).replace(/[0-9]/g, d => String.fromCharCode(0x17E0 + parseInt(d, 10)));
      const slides = context.presentation.slides;
      slides.load("items");
      await context.sync();
      for (let i = 1; i < slides.items.length; i++) {
        const sl = slides.items[i];
        const label = fmt === "lowerRoman" ? toRoman(i) : (fmt === "khmer" ? toKhmer(i) : String(i));
        const tb = sl.shapes.addTextBox(label, { left: 860, top: 495, width: 70, height: 30 });
        tb.textFrame.textRange.font.name = fmt === "khmer" ? "Khmer OS Siemreap" : "Times New Roman";
        tb.textFrame.textRange.font.size = 12;
        tb.textFrame.textRange.font.color = "#475569";
        tb.textFrame.textRange.paragraphFormat.horizontalAlignment = PowerPoint.ParagraphHorizontalAlignment.right;
      }
      await context.sync();
    });
    return fmt === "none"
      ? "បានលុបលេខ Slide បច្ចុប្បន្នរួចរាល់"
      : "បានដាក់លេខ Slide (" + (fmt === "lowerRoman" ? "i, ii" : (fmt === "khmer" ? "១, ២, ៣" : "1, 2")) + ") លើកលែងគម្រប!";
  }

  async function runInsertSectionSlide() {
    await PowerPoint.run(async (context) => {
      const slides = context.presentation.slides;
      slides.add();
      await context.sync();
      slides.load("items");
      await context.sync();
      const sl = slides.items[slides.items.length - 1];
      const bg = sl.shapes.addGeometricShape(PowerPoint.GeometricShapeType.rectangle, { left: 0, top: 0, width: 960, height: 540 });
      bg.fill.setSolidColor("#183E76");
      bg.lineFormat.visible = false;
      const bar = sl.shapes.addGeometricShape(PowerPoint.GeometricShapeType.rectangle, { left: 0, top: 225, width: 14, height: 110 });
      bar.fill.setSolidColor("#F5A623");
      bar.lineFormat.visible = false;
      const tb = sl.shapes.addTextBox("ផ្នែកថ្មី (Section)\rសូមវាយបញ្ចូលចំណងជើងផ្នែកនៅទីនេះ", { left: 56, top: 215, width: 840, height: 130 });
      tb.textFrame.textRange.font.name = "Khmer OS Muol Light";
      tb.textFrame.textRange.font.size = 28;
      tb.textFrame.textRange.font.color = "#FFFFFF";
      await context.sync();
    });
    return "បានបង្កើត Section Slide ថ្មីរួចរាល់!";
  }

  async function runFixImages(mode, allSlides) {
    let count = 0;
    await PowerPoint.run(async (context) => {
      const shapes = await collectTargetShapes(context, allSlides);
      for (const sh of shapes) sh.load("type,left,top,width,height");
      await context.sync();
      const imgs = shapes.filter(sh => sh.type === PowerPoint.ShapeType.image || sh.type === "Image");
      for (const im of imgs) {
        const maxW = mode === "square" ? 420 : 820;
        const maxH = 420;
        if (im.width > maxW || im.height > maxH || mode === "fitPage" || mode === "fixAll") {
          const sc = Math.min(maxW / Math.max(1, im.width), maxH / Math.max(1, im.height));
          im.width = Math.round(im.width * sc);
          im.height = Math.round(im.height * sc);
        }
        if (mode === "square") {
          im.left = 56;
          im.top = Math.round((540 - im.height) / 2);
        } else {
          im.left = Math.round((960 - im.width) / 2);
          im.top = Math.round((540 - im.height) / 2);
        }
        count++;
      }
      await context.sync();
    });
    return "បានសម្រួលរូបភាពចំនួន " + count + " សមទំហំ Slide រួចរាល់!";
  }

  async function runFixTables(mode, allSlides) {
    let count = 0;
    await PowerPoint.run(async (context) => {
      const shapes = await collectTargetShapes(context, allSlides);
      for (const sh of shapes) sh.load("type,left,top,width,height");
      await context.sync();
      const tbls = shapes.filter(sh => sh.type === PowerPoint.ShapeType.table || sh.type === "Table");
      for (const sh of tbls) {
        sh.left = 48;
        sh.width = 864;
        try {
          const tbl = sh.getTable();
          tbl.load("rowCount,columnCount");
          await context.sync();
          const hdrRows = mode === "fix2" ? Math.min(2, tbl.rowCount) : 1;
          for (let r = 0; r < tbl.rowCount; r++) {
            for (let c = 0; c < tbl.columnCount; c++) {
              const cell = tbl.getCellOrNullObject(r, c);
              try { cell.fill.setSolidColor(r < hdrRows ? "#183E76" : (r % 2 === 1 ? "#F8FAFC" : "#FFFFFF")); } catch (e) {}
              try {
                cell.font.name = "Khmer OS Siemreap";
                cell.font.color = r < hdrRows ? "#FFFFFF" : "#1E293B";
                cell.font.bold = r < hdrRows;
              } catch (e) {}
            }
          }
        } catch (e) { /* older PowerPointApi without getTable() */ }
        count++;
      }
      await context.sync();
    });
    if (count === 0) throw new Error("រកមិនឃើញតារាងលើ Slide នេះទេ");
    return "បានរចនា និងតម្រឹមតារាងចំនួន " + count + " សម Slide រួចរាល់!";
  }

  async function runFontSync(opts, allSlides) {
    let count = 0;
    await PowerPoint.run(async (context) => {
      const shapes = await collectTextShapes(context, allSlides);
      for (const sh of shapes) {
        const font = getItemFont(sh);
        if (!font) continue;
        const hasKh = /[\u1780-\u17FF]/.test(getItemText(sh));
        font.name = hasKh ? opts.khFont : opts.enFont;
        font.size = hasKh ? opts.khSize : opts.enSize;
        count++;
      }
      await context.sync();
    });
    return "បានផ្គូផ្គង Font លើ " + count + " ប្រអប់អក្សររួចរាល់!";
  }

  async function runOptimize() {
    let count = 0;
    await PowerPoint.run(async (context) => {
      const shapes = await collectTextShapes(context, true);
      for (const sh of shapes) {
        const tr = sh.textFrame.textRange;
        tr.text = VthoeurnOoxml.repairKhmerPdfText(tr.text || "").replace(/\n/g, "\r");
        count++;
      }
      await context.sync();
    });
    return "បានសម្អាត និងបង្កើនល្បឿនលើ " + count + " ប្រអប់អក្សរគ្រប់ Slides!";
  }

  global.VthoeurnPptMac = {
    runCharSpacing,
    runParagraphSpacing,
    runLineSpacing,
    runAlignOrJustify,
    runCleanAI,
    insertCleanMergedText,
    runMergePdfLines,
    runMathConvert,
    runAgendaOrToc,
    runHeadingLevel,
    runListHelper,
    runSlideNumbers,
    runInsertSectionSlide,
    runFixImages,
    runFixTables,
    runFontSync,
    runOptimize
  };
})(window);

// === VTHOEURN_AUTO_SLIDE_MAC_FALLBACK_V32 ===
if (typeof window !== 'undefined' && !window.VthoeurnAutoSlideMac) {
/* global Office, PowerPoint, VthoeurnKhmerTemplates, VthoeurnChartEditor */
(function (global) {
  "use strict";

  const CLEAN_ICONS = ["\u2605", "\u2713", "\u25C6", "\u25CE", "\u279C", "\u2726", "\u2756", "\u25B6"];
  const RX_HEADING_PREFIX = /^(#{1,4}\s+|ជំពូកទី?\s*[០-៩0-9]+[\s:\u17D6.\-]*|ផ្នែកទី?\s*[០-៩0-9]+[\s:\u17D6.\-]*|មាត្រា\s*[០-៩0-9]+[\s:\u17D6.\-]*|CHAPTER\s+\d+[\s:.\-]*|PART\s+\d+[\s:.\-]*|ARTICLE\s+\d+[\s:.\-]*|[IVX]+\.\s+|[០-៩]+\.\s+|[0-9]+[.)]\s+)/i;
  const RX_ARTICLE_LINE = /^(មាត្រា\s*[០-៩0-9]+(?:\s*ថ្មី)?|Article\s*\d+|Section\s*\d+)/i;
  const RX_BULLET_PREFIX = /^([\u2022\u25CF\u25CB\u25AA\u25A0\u2713\u2714\u2605\u25C6\-*+>])\s+/;
  const RX_MD_NOISE = /(\*\*|__|~~|`)/g;
  const RX_NUMBER_METRIC = /(\d+(?:[.,]\d+)?\s*(?:%|\$|USD|KHR|លាន|ពាន់|រយ|ដុល្លារ|ភាគរយ|x|X|K|M|B)|[០-៩]+(?:[.,][០-៩]+)?\s*(?:%|ភាគរយ|លាន|ពាន់|នាក់))/gi;
  const RX_YEAR_OR_QUARTER = /(?:20[1-3][0-9]|19[5-9][0-9]|២០[១-៣][០-៩]|១៩[៥-៩][០-៩]|Q[1-4]|ត្រីមាសទី?\s*[១-៤1-4]|ឆ្នាំ\s*[១២12][០៩09]|ដំណាក់កាលទី?\s*[១-៩1-9]|Phase\s*\d+)/gi;

  function escXml(s) {
    return String(s == null ? "" : s)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  }

  function stripHash(hex, fb) {
    const c = String(hex || fb || "102A54").replace("#", "").trim();
    return /^[0-9A-Fa-f]{6}$/.test(c) ? c.toUpperCase() : String(fb || "102A54").toUpperCase();
  }

  function ptE(pt) { return Math.round(pt * 12700); }
  function ptPosE(pt) { return Math.max(1, Math.round(pt * 12700)); }

  function countKeywords(lower, kws) {
    let score = 0;
    for (let i = 0; i < kws.length; i++) {
      if (lower.indexOf(kws[i]) !== -1) score++;
    }
    return score;
  }

  function buildCustomModernTheme() {
    return {
      id: "custom_modern",
      cat: "custom",
      label: "Custom Modern Executive (រចនាថ្មីទំនើប)",
      dk: "#0F294A",
      dk2: "#164E63",
      lt: "#F8FAFC",
      acc: "#D4A738",
      accSoft: "#F5DD8F",
      acc2: "#0E8A72",
      titleLt: "#0F294A",
      pat: 0,
      pal5: ["0F294A", "0E8A72", "D4A738", "1D4ED8", "6D28D9"]
    };
  }

  function getCatalogThemes() {
    if (global.VthoeurnKhmerTemplates && Array.isArray(global.VthoeurnKhmerTemplates.SLIDE_THEMES) && global.VthoeurnKhmerTemplates.SLIDE_THEMES.length > 0) {
      return global.VthoeurnKhmerTemplates.SLIDE_THEMES;
    }
    return [
      { id: "st_01", cat: "admin", label: "១. ហូលឈាមជ្រូក-មាស (UME Classic)", dk: "#4A141D", dk2: "#330B12", lt: "#FAF6EE", acc: "#C99A2E", accSoft: "#E6C973", acc2: "#1B6B5A", titleLt: "#6B1E2A", pat: 0 },
      { id: "st_16", cat: "econ", label: "១៦. ហូលខៀវរាជវង្ស-មាស (Royal Navy Gold)", dk: "#102A54", dk2: "#091A36", lt: "#F4F7FC", acc: "#D4A024", accSoft: "#F0CA6C", acc2: "#0E7C66", titleLt: "#102A54", pat: 0 },
      { id: "st_31", cat: "acad", label: "៣១. ហូលបៃតងមរកត-មាស (Emerald Gold)", dk: "#0E402D", dk2: "#08271B", lt: "#F3FAF6", acc: "#D4A738", accSoft: "#EED07A", acc2: "#1D4ED8", titleLt: "#0E402D", pat: 0 },
      { id: "st_46", cat: "tech", label: "៤៦. ហូលស្វាយព្រះរាជ-មាស (Imperial Plum Gold)", dk: "#3B164A", dk2: "#240C2E", lt: "#F9F5FC", acc: "#D9A73B", accSoft: "#F2CD78", acc2: "#1F6E4A", titleLt: "#3B164A", pat: 0 },
      { id: "st_61", cat: "royal", label: "៦១. ហូលមាសបុរាណ-សូកូឡា (Temple Gold)", dk: "#4B310B", dk2: "#2E1D06", lt: "#FDF9EE", acc: "#E0AF3E", accSoft: "#F5D27B", acc2: "#8B2635", titleLt: "#4B310B", pat: 3 },
      { id: "st_77", cat: "kbach", label: "៧៧. ក្បាច់ភ្ញីពេជ្រមាស-ឈាមជ្រូក (Kbach Diamond Maroon)", dk: "#4E141E", dk2: "#2F0910", lt: "#FDF9F3", acc: "#D4A438", accSoft: "#F0D27C", acc2: "#102A54", titleLt: "#4E141E", pat: 1, tex: 1 }
    ];
  }

  const CURATED_TEMPLATE_CYCLE = [
    "st_01", "st_16", "st_31", "st_46", "st_61", "st_77",
    "st_06", "st_21", "st_36", "st_51", "st_66", "st_82",
    "st_11", "st_26", "st_41", "st_90"
  ];

  function detectDomainAndTheme(fullText, themeChoice, templateVariant) {
    const choice = String(themeChoice || "auto").trim().toLowerCase();
    const low = String(fullText || "").toLowerCase();

    const sAdmin = countKeywords(low, [
      "រដ្ឋធម្មនុញ្ញ", "មាត្រា", "ច្បាប់", "រដ្ឋបាល", "ក្រសួង", "គោលនយោបាយ", "រដ្ឋាភិបាល", "ព្រះមហាក្សត្រ",
      "រាជបល្ល័ង្ក", "រាជសម្បត្តិ", "នីតិ", "តុលាការ", "សាធារណៈ", "អភិបាលកិច្ច", "ក្រុមប្រឹក្សា", "ប្លាតុង", "ទស្សនវិជ្ជា",
      "law", "legal", "constitution", "government", "policy", "ministry", "public", "administration", "regulation", "plato", "article"
    ]);
    const sEcon = countKeywords(low, [
      "សេដ្ឋកិច្ច", "អាជីវកម្ម", "ទីផ្សារ", "ហិរញ្ញវត្ថុ", "ធនាគារ", "ប្រាក់ចំណូល", "ចំណាយ", "វិនិយោគ",
      "ពាណិជ្ជកម្ម", "អតិថិជន", "គ្រប់គ្រង", "ធុរកិច្ច", "យុទ្ធសាស្ត្រ", "សហគ្រាស",
      "business", "finance", "market", "economy", "bank", "revenue", "profit", "sales", "strategy", "management", "kpi"
    ]);
    const sAcad = countKeywords(low, [
      "ស្រាវជ្រាវ", "សារណា", "សាកលវិទ្យាល័យ", "និស្សិត", "អប់រំ", "វិទ្យាសាស្ត្រ", "សម្មតិកម្ម", "វិធីសាស្ត្រ",
      "លទ្ធផលសិក្សា", "បរិស្ថាន", "សុខាភិបាល", "វេជ្ជសាស្ត្រ", "កសិកម្ម", "ជីវវិទ្យា",
      "thesis", "research", "study", "academic", "education", "university", "science", "hypothesis", "methodology", "health", "medical"
    ]);
    const sTech = countKeywords(low, [
      "បច្ចេកវិទ្យា", "ឌីជីថល", "ប្រព័ន្ធ", "កម្មវិធី", "ទិន្នន័យ", "បញ្ញាសិប្បនិម្មិត", "អ៊ីនធឺណិត", "សុវត្ថិភាព",
      "ស្វ័យប្រវត្តិ", "កុំព្យូទ័រ", "software", "digital", "system", "data", "ai", "cloud", "app", "network", "cyber", "automation", "technology"
    ]);
    const sRoyal = countKeywords(low, [
      "វប្បធម៌", "ប្រពៃណី", "ប្រវត្តិសាស្ត្រ", "អង្គរ", "ប្រាសាទ", "សិល្បៈ", "ទេសចរណ៍", "បេតិកភណ្ឌ", "ព្រះពុទ្ធ", "សាសនា",
      "culture", "heritage", "angkor", "history", "tourism", "art", "tradition", "temple"
    ]);

    let domainKey = "econ";
    let domainKh = "សេដ្ឋកិច្ច & គ្រប់គ្រងអាជីវកម្ម";
    let domainEn = "Economics & Business";
    let bestScore = sEcon;

    if (sAdmin > bestScore) { bestScore = sAdmin; domainKey = "admin"; domainKh = "រដ្ឋបាលសាធារណៈ & ច្បាប់"; domainEn = "Law & Public Administration"; }
    if (sAcad > bestScore) { bestScore = sAcad; domainKey = "acad"; domainKh = "សិក្សា & ស្រាវជ្រាវ"; domainEn = "Academic & Research"; }
    if (sTech > bestScore) { bestScore = sTech; domainKey = "tech"; domainKh = "បច្ចេកវិទ្យា & ឌីជីថល"; domainEn = "Technology & Digital"; }
    if (sRoyal > bestScore) { bestScore = sRoyal; domainKey = "royal"; domainKh = "វប្បធម៌ & បេតិកភណ្ឌ"; domainEn = "Culture & Heritage"; }

    const tv = Math.max(0, parseInt(templateVariant || 0, 10) || 0);
    if (tv > 0) {
      let baseSlot = 1;
      if (domainKey === "admin" || choice === "admin") baseSlot = 0;
      else if (domainKey === "econ" || choice === "econ") baseSlot = 1;
      else if (domainKey === "acad" || choice === "acad") baseSlot = 2;
      else if (domainKey === "tech" || choice === "tech") baseSlot = 3;
      else if (domainKey === "royal" || choice === "royal") baseSlot = 4;
      else if (choice === "kbach") baseSlot = 5;

      const totalSlots = CURATED_TEMPLATE_CYCLE.length + 1;
      const slot = (baseSlot + tv) % totalSlots;
      if (slot === CURATED_TEMPLATE_CYCLE.length) {
        return { domainKey, domainKh, domainEn, isCustom: true, spec: buildCustomModernTheme() };
      }
      const catalog = getCatalogThemes();
      const targetId = CURATED_TEMPLATE_CYCLE[slot];
      const chosen = catalog.find((t) => t.id === targetId) || catalog[slot % catalog.length] || buildCustomModernTheme();
      const dk = stripHash(chosen.dk, "102A54");
      const dk2 = stripHash(chosen.dk2, "091A36");
      const acc = stripHash(chosen.acc, "D4A024");
      const acc2 = stripHash(chosen.acc2 || (chosen.cat === "admin" ? "1B6B5A" : "0E7C66"), "0E7C66");
      const titleLt = stripHash(chosen.titleLt || chosen.dk, "102A54");
      const spec = Object.assign({}, chosen, {
        acc2: "#" + acc2,
        pal5: (chosen.pal5 && chosen.pal5.length >= 4) ? chosen.pal5 : [dk2, dk, acc, acc2, titleLt]
      });
      return { domainKey, domainKh, domainEn, isCustom: false, spec };
    }

    if (choice === "custom") {
      return { domainKey, domainKh, domainEn, isCustom: true, spec: buildCustomModernTheme() };
    }

    const targetCat = (choice && choice !== "auto") ? choice : (bestScore === 0 ? "custom" : domainKey);
    if (targetCat === "custom") {
      return { domainKey, domainKh, domainEn, isCustom: true, spec: buildCustomModernTheme() };
    }

    const prefMap = { admin: "st_01", econ: "st_16", acad: "st_31", tech: "st_46", royal: "st_61", kbach: "st_77" };
    const prefId = prefMap[targetCat] || "st_16";
    const catalog = getCatalogThemes();
    let chosen = catalog.find((t) => t.id === prefId) || catalog.find((t) => t.cat === targetCat) || catalog[0] || buildCustomModernTheme();

    const dk = stripHash(chosen.dk, "102A54");
    const dk2 = stripHash(chosen.dk2, "091A36");
    const acc = stripHash(chosen.acc, "D4A024");
    const acc2 = stripHash(chosen.acc2 || (chosen.cat === "admin" ? "1B6B5A" : "0E7C66"), "0E7C66");
    const titleLt = stripHash(chosen.titleLt || chosen.dk, "102A54");
    const spec = Object.assign({}, chosen, {
      acc2: "#" + acc2,
      pal5: (chosen.pal5 && chosen.pal5.length >= 4) ? chosen.pal5 : [dk2, dk, acc, acc2, titleLt]
    });
    return { domainKey, domainKh, domainEn, isCustom: false, spec };
  }

  function cleanRawLine(s) {
    return String(s || "").replace(RX_MD_NOISE, "").replace(/\t/g, " ").replace(/\s{2,}/g, " ").trim();
  }

  function isLikelyHeading(line, nextLine) {
    if (!line || !line.trim() || line.length > 98) return false;
    if (line.charAt(0) === "#") return true;
    if ((line.endsWith(":") || line.endsWith("៖")) && line.length <= 82) return true;
    if (RX_HEADING_PREFIX.test(line)) {
      if (line.endsWith("។") || line.endsWith(".")) return false;
      if (line.length <= 74) return true;
    }
    const endsSentence = /[។.!?]$/.test(line);
    if (!endsSentence && line.length <= 58 && nextLine && (RX_BULLET_PREFIX.test(nextLine) || nextLine.length > line.length * 1.45)) {
      return true;
    }
    return false;
  }

  function extractCleanTopicHeading(text, idx) {
    let colon = text.indexOf("៖");
    if (colon < 0) colon = text.indexOf(":");
    if (colon > 4 && colon <= 52) return text.slice(0, colon).trim();
    const mAbout = /(?:ស្តីពី|អំពី|regarding|about)\s+([^។.]{6,48})/i.exec(text);
    if (mAbout) return mAbout[1].trim();
    const words = text.split(/\s+/).filter(Boolean);
    if (words.length >= 2) {
      const take = words.slice(0, Math.min(4, words.length)).join(" ").replace(/[។.,;]+$/, "");
      if (take.length >= 6 && take.length <= 48) return take;
    }
    return "ចំណុចសំខាន់ទី " + idx;
  }

  function splitLongProsePreservingAll(text, maxChunkLen) {
    const out = [];
    const parts = text.split(/(?<=[។.!?])\s*/);
    let cur = "";
    for (let i = 0; i < parts.length; i++) {
      const seg = parts[i].trim();
      if (!seg) continue;
      if (cur && (cur.length + seg.length + 1 > maxChunkLen)) {
        out.push(cur.trim());
        cur = "";
      }
      cur = cur ? (cur + " " + seg) : seg;
    }
    if (cur) out.push(cur.trim());
    return out.length ? out : [text];
  }

  function addTextPreservingAll(target, pt, maxLen) {
    if (!pt || !pt.trim()) return;
    if (pt.length <= maxLen) { target.push(pt); return; }
    const chunks = splitLongProsePreservingAll(pt, maxLen - 15);
    for (let c = 0; c < chunks.length; c++) target.push(chunks[c]);
  }

  function parseSectionsSmart(rawText) {
    const cleaned = String(rawText || "").replace(/\r\n/g, "\n").replace(/\r/g, "\n").trim();
    if (!cleaned) {
      return {
        detectedTitle: "បទបង្ហាញប្រធានបទ",
        sections: [{ heading: "សេចក្តីផ្តើម", points: ["សូមបញ្ចូលអត្ថបទ ឬ Copy/Paste ខ្លឹមសារដើម្បីបង្កើតស្លាយស្វ័យប្រវត្តិ។"] }]
      };
    }

    const lines = cleaned.split("\n").map(cleanRawLine).filter(Boolean);
    let detectedTitle = "";
    let startIdx = 0;
    if (lines.length >= 2 && lines[0].length <= 96 && !RX_BULLET_PREFIX.test(lines[0]) && !RX_ARTICLE_LINE.test(lines[0])) {
      const firstIsTitle = lines[0].charAt(0) === "#" || (!RX_HEADING_PREFIX.test(lines[0]) && !/[។.]$/.test(lines[0]));
      if (firstIsTitle && (RX_HEADING_PREFIX.test(lines[1]) || lines[1].charAt(0) === "#" || lines.length >= 4)) {
        detectedTitle = lines[0].replace(/^#+\s*/, "").trim();
        startIdx = 1;
      }
    }

    const sections = [];
    let cur = null;
    for (let i = startIdx; i < lines.length; i++) {
      const ln = lines[i];
      const nextLn = (i + 1 < lines.length) ? lines[i + 1] : "";
      const isBullet = RX_BULLET_PREFIX.test(ln);
      const isArticle = RX_ARTICLE_LINE.test(ln);

      if (isArticle && ln.length > 28 && (ln.indexOf("៖") > 0 || ln.indexOf(":") > 0 || ln.indexOf(" ") > 4)) {
        if (!cur || (cur.heading.indexOf("មាត្រា") === -1 && cur.heading.indexOf("បទប្បញ្ញត្តិ") === -1 && cur.points.length >= 3)) {
          cur = { heading: "ខ្លឹមសារ និងបទប្បញ្ញត្តិតាមមាត្រា", points: [] };
          sections.push(cur);
        }
        addTextPreservingAll(cur.points, ln, 210);
        continue;
      }

      const isHead = !isBullet && isLikelyHeading(ln, nextLn);
      if (isHead) {
        let h = ln.replace(RX_HEADING_PREFIX, "").trim().replace(/[:៖]+$/, "");
        if (!h) h = ln;
        cur = { heading: h, points: [] };
        sections.push(cur);
      } else {
        const pt = isBullet ? ln.replace(RX_BULLET_PREFIX, "").trim() : ln;
        if (!cur) {
          cur = { heading: extractCleanTopicHeading(pt, sections.length + 1), points: [] };
          sections.push(cur);
        }
        addTextPreservingAll(cur.points, pt, 195);
      }
    }

    const nonEmpty = [];
    for (let i = 0; i < sections.length; i++) {
      const s = sections[i];
      if (s.points.length === 0) {
        if (i + 1 < sections.length && sections[i + 1].points.length > 0) {
          sections[i + 1].heading = s.heading + " — " + sections[i + 1].heading;
          continue;
        }
        s.points.push(s.heading);
      }
      nonEmpty.push(s);
    }

    const paginated = [];
    for (let i = 0; i < nonEmpty.length; i++) {
      const s = nonEmpty[i];
      const batches = [];
      let curBatch = [];
      let curChars = 0;
      for (let p = 0; p < s.points.length; p++) {
        const pt = s.points[p];
        if (curBatch.length > 0 && (curBatch.length >= 4 || (curChars + pt.length > 420 && curBatch.length >= 2))) {
          batches.push(curBatch);
          curBatch = [];
          curChars = 0;
        }
        curBatch.push(pt);
        curChars += pt.length;
      }
      if (curBatch.length > 0) batches.push(curBatch);

      for (let b = 0; b < batches.length; b++) {
        const title = batches.length > 1 ? (s.heading + " (ត " + (b + 1) + "/" + batches.length + ")") : s.heading;
        paginated.push({ heading: title, points: batches[b], visual: "icon_cards", visualBadge: "ចំណុចសំខាន់", keyTakeaway: "" });
      }
    }

    if (!detectedTitle && paginated.length > 0) detectedTitle = paginated[0].heading;
    return { detectedTitle, sections: paginated };
  }

  function classifySlideVisual(sec, idx, prev, allowSmart, layoutVariant) {
    if (!allowSmart) return "split_narrative";
    const baseKind = classifySlideVisualBase(sec, idx, prev);
    const lv = Math.max(0, parseInt(layoutVariant || 0, 10) || 0);
    if (lv <= 0) return baseKind;

    const n = sec.points.length;
    const pool = [baseKind];
    const addOpt = (k) => { if (pool.indexOf(k) === -1) pool.push(k); };
    if (n >= 2 && n <= 4) {
      addOpt("icon_cards");
      addOpt("split_narrative");
      addOpt("process_flow");
      addOpt("article_clauses");
      addOpt("comparison_2col");
      if (n >= 3) addOpt("matrix_2x2");
      addOpt("timeline");
      addOpt("kpi_dashboard");
    } else if (n >= 2) {
      addOpt("comparison_2col");
      addOpt("split_narrative");
    } else {
      addOpt("split_narrative");
    }
    let pick = pool[(lv + idx) % pool.length];
    if (prev && pick === prev && pool.length > 1) pick = pool[(lv + idx + 1) % pool.length];
    return pick;
  }

  function classifySlideVisualBase(sec, idx, prev) {
    const all = (sec.heading + " " + sec.points.join(" ")).toLowerCase();
    const n = sec.points.length;

    let artHits = 0;
    for (let i = 0; i < n; i++) if (RX_ARTICLE_LINE.test(sec.points[i])) artHits++;
    if ((artHits >= 2 || (artHits >= 1 && all.indexOf("មាត្រា") !== -1)) && n >= 2 && n <= 4 && prev !== "article_clauses") {
      return "article_clauses";
    }

    const timeHits = (all.match(RX_YEAR_OR_QUARTER) || []).length;
    const timeKw = countKeywords(all, ["កាលវិភាគ", "ផែនការ", "ដំណាក់កាល", "ប្រវត្តិ", "timeline", "roadmap", "milestone", "schedule", "quarter", "ត្រីមាស"]) > 0;
    if (((timeHits >= 2 && timeKw) || timeHits >= 3) && n >= 2 && n <= 4 && prev !== "timeline") {
      return "timeline";
    }

    const metricHits = (all.match(RX_NUMBER_METRIC) || []).length;
    const kpiKw = countKeywords(all, ["លទ្ធផល", "ស្ថិតិ", "កំណើន", "ភាគរយ", "ចំណូល", "kpi", "growth", "metric", "result", "revenue", "rate"]) > 0;
    if ((metricHits >= 2 && n >= 2 && n <= 4) || (metricHits >= 1 && kpiKw && n <= 4)) {
      return "kpi_dashboard";
    }

    const compKw = countKeywords(all, ["ប្រៀបធៀប", "ទល់នឹង", "ភាពខុសគ្នា", "ភាពដូចគ្នា", "គុណសម្បត្តិ", "គុណវិបត្តិ", "បញ្ហា", "ដំណោះស្រាយ", "មុន", "ក្រោយ", "vs", "compare", "contrast", "pros", "cons", "problem", "solution"]) >= 1;
    if (compKw && n >= 2 && prev !== "comparison_2col") {
      return "comparison_2col";
    }

    const procKw = countKeywords(all, ["ជំហាន", "ដំណើរការ", "វិធីសាស្ត្រ", "លំហូរ", "របៀប", "អនុវត្ត", "step", "process", "workflow", "method", "procedure", "pipeline", "stage"]) > 0;
    if (procKw && n >= 2 && n <= 4 && prev !== "process_flow") {
      return "process_flow";
    }

    const matKw = countKeywords(all, ["swot", "ចំណុចខ្លាំង", "ចំណុចខ្សោយ", "ឱកាស", "ការគំរាមកំហែង", "សសរស្តម្ភ", "matrix", "pillar"]) > 0;
    if ((matKw || n === 4) && n >= 3 && n <= 4 && prev !== "matrix_2x2") {
      return "matrix_2x2";
    }

    const avgChars = n > 0 ? sec.points.reduce((s, p) => s + p.length, 0) / n : 0;
    if (avgChars > 115) return "split_narrative";
    if (n >= 2 && n <= 3 && prev !== "icon_cards") return "icon_cards";

    const cycle = ["split_narrative", "icon_cards", "matrix_2x2"];
    let pick = cycle[idx % cycle.length];
    if (prev && pick === prev) pick = cycle[(idx + 1) % cycle.length];
    if (pick === "matrix_2x2" && n < 3) pick = "split_narrative";
    return pick;
  }

  function badgeForVisual(v) {
    switch (v) {
      case "article_clauses": return "មាត្រាច្បាប់";
      case "process_flow": return "ដំណើរការ";
      case "timeline": return "កាលវិភាគ";
      case "kpi_dashboard": return "ទិន្នន័យ KPI";
      case "comparison_2col": return "ប្រៀបធៀប";
      case "matrix_2x2": return "ម៉ាទ្រីស 2×2";
      case "icon_cards": return "ចំណុចសំខាន់";
      default: return "ខ្លឹមសារស្នូល";
    }
  }

  function buildSlideTakeaway(sec) {
    if (!sec || !sec.points.length) return "";
    if (sec.visual === "comparison_2col") return "សំយោគ៖ ការប្រៀបធៀបចំណុចទាំងពីរជួយបង្ហាញភាពខុសគ្នា និងតុល្យភាពនៃខ្លឹមសារស្នូល។";
    if (sec.visual === "article_clauses") return "ខ្លឹមសារស្នូល៖ គោលការណ៍គតិយុត្ត និងបទប្បញ្ញត្តិសំខាន់ៗដែលបានកំណត់ក្នុងមាត្រាខាងលើ។";
    if (sec.visual === "process_flow") return "លទ្ធផលរំពឹងទុក៖ ការអនុវត្តតាមលំដាប់ជំហានទាំង " + sec.points.length + " ធានាបានប្រសិទ្ធភាព និងភាពច្បាស់លាស់។";
    return "";
  }

  function analyzeAndPlan(opts) {
    const o = opts || {};
    const parsed = parseSectionsSmart(o.rawText || "");
    const title = (o.title || "").trim() || parsed.detectedTitle || "បទបង្ហាញប្រធានបទ";
    const fullText = title + " " + (o.subtitle || "") + " " + (o.rawText || "");
    const layoutVariant = Math.max(0, parseInt(o.layoutVariant || 0, 10) || 0);
    const templateVariant = Math.max(0, parseInt(o.templateVariant || 0, 10) || 0);
    const det = detectDomainAndTheme(fullText, o.themeChoice || "auto", templateVariant);
    const allowSmart = o.smartDiagrams !== false;

    let prev = null;
    for (let i = 0; i < parsed.sections.length; i++) {
      const v = classifySlideVisual(parsed.sections[i], i, prev, allowSmart, layoutVariant);
      parsed.sections[i].visual = v;
      parsed.sections[i].visualBadge = badgeForVisual(v);
      parsed.sections[i].keyTakeaway = buildSlideTakeaway(parsed.sections[i]);
      prev = v;
    }

    const incCov = o.includeCover !== false;
    const incAg = o.includeAgenda !== false && parsed.sections.length >= 2;
    const incSum = o.includeSummary !== false;
    const total = parsed.sections.length + (incCov ? 1 : 0) + (incAg ? 1 : 0) + (incSum ? 1 : 0);

    return {
      presentationTitle: title,
      subtitle: (o.subtitle || "").trim() || ("កិច្ចការស្រាវជ្រាវ៖ " + det.domainKh),
      domainKey: det.domainKey,
      domainLabelKh: det.domainKh,
      domainLabelEn: det.domainEn,
      matchedTemplateId: det.spec.id,
      isCustomDesign: det.isCustom,
      themeSpec: det.spec,
      sections: parsed.sections,
      estimatedTotalSlides: total,
      layoutVariant,
      templateVariant
    };
  }

  // ==================== LOGO PARSER (DUAL LOGOS — LEFT & RIGHT) ====================

  function decodeBase64ToBytes(b64) {
    if (typeof Buffer !== "undefined") return new Uint8Array(Buffer.from(b64, "base64"));
    const bin = atob(b64);
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  }

  function sniffImageDimensions(bytes, ext) {
    if (!bytes || bytes.length < 24) return { w: 1, h: 1 };
    if (ext === "png" && bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4E && bytes[3] === 0x47) {
      const w = ((bytes[16] << 24) | (bytes[17] << 16) | (bytes[18] << 8) | bytes[19]) >>> 0;
      const h = ((bytes[20] << 24) | (bytes[21] << 16) | (bytes[22] << 8) | bytes[23]) >>> 0;
      if (w > 0 && h > 0) return { w, h };
    }
    if (ext === "jpg" && bytes[0] === 0xFF && bytes[1] === 0xD8) {
      let off = 2;
      while (off + 9 < bytes.length) {
        if (bytes[off] !== 0xFF) { off++; continue; }
        const marker = bytes[off + 1];
        if (marker === 0xC0 || marker === 0xC1 || marker === 0xC2) {
          const h = (bytes[off + 5] << 8) | bytes[off + 6];
          const w = (bytes[off + 7] << 8) | bytes[off + 8];
          if (w > 0 && h > 0) return { w, h };
          break;
        }
        const segLen = (bytes[off + 2] << 8) | bytes[off + 3];
        if (segLen < 2) break;
        off += 2 + segLen;
      }
    }
    return { w: 1, h: 1 };
  }

  function parseOneLogo(dataUrl, wHint, hHint) {
    const raw = String(dataUrl || "").trim();
    if (!raw) return null;
    const m = /^data:image\/(png|jpeg|jpg);base64,([A-Za-z0-9+/=\s]+)$/i.exec(raw);
    if (!m) return null;
    const ext = m[1].toLowerCase() === "png" ? "png" : "jpg";
    const bytes = decodeBase64ToBytes(m[2].replace(/\s+/g, ""));
    if (!bytes || bytes.length < 32) return null;
    const dims = (wHint > 0 && hHint > 0) ? { w: Number(wHint), h: Number(hHint) } : sniffImageDimensions(bytes, ext);
    return { ext, bytes, width: dims.w, height: dims.h };
  }

  // ==================== DRAWINGML HELPERS ====================

  function splitPointTitleBody(pt) {
    const s = String(pt || "");
    let sep = s.indexOf("៖");
    if (sep < 0) sep = s.indexOf(":");
    if (sep > 2 && sep <= 48 && sep < s.length - 2) return { head: s.slice(0, sep).trim(), body: s.slice(sep + 1).trim() };
    let dash = s.indexOf(" — ");
    if (dash < 0) dash = s.indexOf(" - ");
    if (dash > 2 && dash <= 44 && dash < s.length - 4) return { head: s.slice(0, dash).trim(), body: s.slice(dash + 3).trim() };
    return { head: "", body: s };
  }

  function autoFitBodySize(txt, maxSz, minSz, softChars) {
    if (!txt) return maxSz;
    const len = txt.length;
    if (len <= softChars) return maxSz;
    let sz = maxSz * (0.55 + 0.45 * (softChars / len));
    if (sz < minSz) sz = minSz;
    if (sz > maxSz) sz = maxSz;
    return Math.round(sz * 10) / 10;
  }

  function pShapeXml(id, name, prst, x, y, w, h, fillHex, alphaPct, lineHex, linePt, roundAdj) {
    const fillXml = fillHex
      ? `<a:solidFill><a:srgbClr val="${stripHash(fillHex)}">${(alphaPct > 0 && alphaPct < 100) ? `<a:alpha val="${Math.round(alphaPct * 1000)}"/>` : ""}</a:srgbClr></a:solidFill>`
      : `<a:noFill/>`;
    const lnXml = (lineHex && linePt > 0)
      ? `<a:ln w="${ptPosE(linePt)}"><a:solidFill><a:srgbClr val="${stripHash(lineHex)}"/></a:solidFill></a:ln>`
      : `<a:ln><a:noFill/></a:ln>`;
    const avLst = (prst === "roundRect" && typeof roundAdj === "number")
      ? `<a:avLst><a:gd name="adj" fmla="val ${Math.round(roundAdj * 100000)}"/></a:avLst>`
      : `<a:avLst/>`;
    return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${escXml(name)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${ptE(x)}" y="${ptE(y)}"/><a:ext cx="${ptPosE(w)}" cy="${ptPosE(h)}"/></a:xfrm><a:prstGeom prst="${prst}">${avLst}</a:prstGeom>${fillXml}${lnXml}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="km-KH" noProof="1" err="0"/></a:p></p:txBody></p:sp>`;
  }

  function pTextBoxXml(id, name, x, y, w, h, text, font, szPt, colorHex, align, bold, vAnchor, spcAftPt) {
    const col = stripHash(colorHex, "1E293B");
    const sz = Math.max(700, Math.round(szPt * 100));
    const anchor = vAnchor === "ctr" ? "ctr" : (vAnchor === "b" ? "b" : "t");
    const spcAft = Math.round((spcAftPt != null ? spcAftPt : 2) * 100);
    const lines = String(text == null ? "" : text).replace(/\r\n/g, "\n").replace(/\r/g, "\n").split("\n");
    const pXml = lines.map((ln) => {
      if (!ln) return `<a:p><a:pPr algn="${align || "l"}"><a:spcAft><a:spcPts val="${spcAft}"/></a:spcAft></a:pPr><a:endParaRPr lang="km-KH" sz="${sz}" noProof="1" err="0"/></a:p>`;
      return `<a:p><a:pPr algn="${align || "l"}"><a:spcAft><a:spcPts val="${spcAft}"/></a:spcAft></a:pPr><a:r><a:rPr lang="km-KH" sz="${sz}"${bold ? ' b="1"' : ''} noProof="1" err="0"><a:solidFill><a:srgbClr val="${col}"/></a:solidFill><a:latin typeface="${escXml(font)}"/><a:ea typeface="${escXml(font)}"/><a:cs typeface="${escXml(font)}"/></a:rPr><a:t>${escXml(ln)}</a:t></a:r></a:p>`;
    }).join("");
    return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${escXml(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${ptE(x)}" y="${ptE(y)}"/><a:ext cx="${ptPosE(w)}" cy="${ptPosE(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr wrap="square" anchor="${anchor}" lIns="50800" tIns="38100" rIns="50800" bIns="38100"><a:noAutofit/></a:bodyPr><a:lstStyle/>${pXml}</p:txBody></p:sp>`;
  }

  function pDualColorBoxXml(id, name, x, y, w, h, lblPart, valPart, font, szPt, lblHex, valHex) {
    const sz = Math.max(800, Math.round(szPt * 100));
    const r1 = `<a:r><a:rPr lang="km-KH" sz="${sz}" noProof="1" err="0"><a:solidFill><a:srgbClr val="${stripHash(lblHex, "FFFFFF")}"/></a:solidFill><a:latin typeface="${escXml(font)}"/><a:ea typeface="${escXml(font)}"/><a:cs typeface="${escXml(font)}"/></a:rPr><a:t>${escXml(lblPart || "")}</a:t></a:r>`;
    const r2 = `<a:r><a:rPr lang="km-KH" sz="${sz}" b="1" noProof="1" err="0"><a:solidFill><a:srgbClr val="${stripHash(valHex, "D4A738")}"/></a:solidFill><a:latin typeface="${escXml(font)}"/><a:ea typeface="${escXml(font)}"/><a:cs typeface="${escXml(font)}"/></a:rPr><a:t>${escXml(valPart || "")}</a:t></a:r>`;
    return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${escXml(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${ptE(x)}" y="${ptE(y)}"/><a:ext cx="${ptPosE(w)}" cy="${ptPosE(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr wrap="square" anchor="ctr" lIns="50800" tIns="38100" rIns="50800" bIns="38100"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:pPr algn="l"/>${r1}${r2}</a:p></p:txBody></p:sp>`;
  }

  function pIconCircleXml(id, name, cx, cy, diam, bgHex, txtHex, glyph) {
    const sz = Math.max(800, Math.round(diam * 0.45 * 100));
    return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${escXml(name)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${ptE(cx)}" y="${ptE(cy)}"/><a:ext cx="${ptPosE(diam)}" cy="${ptPosE(diam)}"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${stripHash(bgHex)}"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr wrap="none" anchor="ctr" lIns="0" tIns="0" rIns="0" bIns="0"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="${sz}" b="1" noProof="1" err="0"><a:solidFill><a:srgbClr val="${stripHash(txtHex, "FFFFFF")}"/></a:solidFill><a:latin typeface="Segoe UI Symbol"/><a:cs typeface="Segoe UI Symbol"/></a:rPr><a:t>${escXml(glyph)}</a:t></a:r></a:p></p:txBody></p:sp>`;
  }

  function pLogoInBadgeXml(nextId, badgeName, picName, rId, logo, bx, by, diam, ringHex, fbGlyph, fbHex) {
    let sh = pShapeXml(nextId(), badgeName, "ellipse", bx, by, diam, diam, "FFFFFF", 100, ringHex, 2.2);
    if (logo && rId) {
      const maxW = diam - 16, maxH = diam - 16;
      const ratio = Math.min(maxW / Math.max(1, logo.width), maxH / Math.max(1, logo.height));
      const imgW = logo.width * ratio, imgH = logo.height * ratio;
      const px = bx + 8 + (maxW - imgW) / 2, py = by + 8 + (maxH - imgH) / 2;
      sh += `<p:pic><p:nvPicPr><p:cNvPr id="${nextId()}" name="${escXml(picName)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="${ptE(px)}" y="${ptE(py)}"/><a:ext cx="${ptPosE(imgW)}" cy="${ptPosE(imgH)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
    } else if (fbGlyph) {
      sh += pTextBoxXml(nextId(), picName, bx + 6, by + 6, diam - 12, diam - 12, fbGlyph, "Segoe UI Symbol", diam * 0.44, fbHex, "ctr", true, "ctr", 0);
    }
    return sh;
  }

  // ==================== FULL DECK PPTX BUILDER (EXACT IMAGE 1 COVER + 8 SEMANTIC LAYOUTS) ====================

  function buildAutoSlideDeckPptxBase64(opts) {
    const o = opts || {};
    const plan = analyzeAndPlan(o);
    const spec = plan.themeSpec;
    const logoL = parseOneLogo(o.logoDataUrl, o.logoWidth, o.logoHeight);
    const logoR = parseOneLogo(o.logoRightDataUrl, o.logoRightWidth, o.logoRightHeight);
    const W = 960, H = 540;
    const headFont = "Khmer OS Muol Light";
    const bodyFont = "Khmer OS Siemreap";

    const dk = stripHash(spec.dk, "4A141D");
    const dk2 = stripHash(spec.dk2, "330B12");
    const lt = stripHash(spec.lt, "FAF6EE");
    const acc = stripHash(spec.acc, "C99A2E");
    const accSoft = stripHash(spec.accSoft, "F2D99B");
    const acc2 = stripHash(spec.acc2 || "1B6B5A", "1B6B5A");
    const titleLt = stripHash(spec.titleLt || spec.dk, "4A141D");
    const bodyHex = "1E293B";
    const whiteHex = "FFFFFF";
    const mutedHex = "64748B";
    const borderHex = "D8E2EE";
    const tintHex = "F8FAFC";
    const pal = (spec.pal5 && spec.pal5.length >= 4) ? spec.pal5.map((c) => stripHash(c)) : [dk2, dk, acc, acc2, titleLt];

    let covJpg = null, cntJpg = null;
    if (!plan.isCustomDesign && typeof document !== "undefined" && global.VthoeurnKhmerTemplates && typeof global.VthoeurnKhmerTemplates.renderSlideBgJpegBytes === "function") {
      try {
        covJpg = global.VthoeurnKhmerTemplates.renderSlideBgJpegBytes(spec, true);
        cntJpg = global.VthoeurnKhmerTemplates.renderSlideBgJpegBytes(spec, false);
      } catch (e) { covJpg = null; cntJpg = null; }
    }
    const useBgImages = !!(covJpg && cntJpg);

    const grpSpPrXml = `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`;
    const slides = [];
    const layoutSummaryList = [];
    let pageNum = 0;

    function pushSlide(shapesXml, isDarkBg, useLogoL, useLogoR) {
      const bgXml = useBgImages
        ? `<p:bg><p:bgPr><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>`
        : `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="${isDarkBg ? dk : lt}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`;

      let rels = `  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>\n`;
      if (useBgImages) rels += `  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${isDarkBg ? "cover_hol.jpg" : "content_hol.jpg"}"/>\n`;
      if (useLogoL && logoL) rels += `  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/user_logo_l.${logoL.ext}"/>\n`;
      if (useLogoR && logoR) rels += `  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/user_logo_r.${logoR.ext}"/>\n`;

      slides.push({
        xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" showMasterSp="0">
  <p:cSld>
    ${bgXml}
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>${grpSpPrXml}
      ${shapesXml}
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>`,
        rels: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
${rels}</Relationships>`
      });
    }

    const layoutStyleMode = (plan.layoutVariant || 0) % 3;

    function drawHeaderFooterChrome(nextId, title, badgeTxt, curPage) {
      let sh = "";
      if (layoutStyleMode === 1) {
        sh += pShapeXml(nextId(), "AS_HDR_BAR", "rect", 0, 0, W, 68, whiteHex, 96, null, 0);
        sh += pShapeXml(nextId(), "AS_HDR_PIL", "rect", 0, 0, 10, 68, dk, 100, null, 0);
        sh += pShapeXml(nextId(), "AS_HDR_ACC", "rect", 0, 67, W, 2.5, acc, 100, null, 0);
        sh += pShapeXml(nextId(), "AS_BADGE", "roundRect", 28, 18, 114, 30, dk, 100, null, 0, 0.45);
        sh += pTextBoxXml(nextId(), "AS_BADGE_T", 28, 18, 114, 30, badgeTxt, bodyFont, 10, accSoft, "ctr", true, "ctr", 0);
        const maxTitleW = logoL ? (W - 230) : (W - 180);
        sh += pTextBoxXml(nextId(), "AS_TITLE", 154, 11, maxTitleW, 46, title, headFont, autoFitBodySize(title, 19.5, 14, 44), titleLt, "l", false, "ctr", 0);
      } else {
        sh += pShapeXml(nextId(), "AS_HDR_BAR", "rect", 0, 0, W, 66, dk, 98, null, 0);
        sh += pShapeXml(nextId(), "AS_HDR_ACC", "rect", 0, 66, W, 3.5, acc, 100, null, 0);
        if (layoutStyleMode === 2) {
          sh += pShapeXml(nextId(), "AS_HDR_TOP", "rect", 0, 0, W, 4, acc, 100, null, 0);
        }
        sh += pShapeXml(nextId(), "AS_BADGE", "roundRect", 30, 17, 114, 30, acc, 100, null, 0, 0.45);
        sh += pTextBoxXml(nextId(), "AS_BADGE_T", 30, 17, 114, 30, badgeTxt, bodyFont, 10, dk, "ctr", true, "ctr", 0);
        const maxTitleW = logoL ? (W - 230) : (W - 180);
        sh += pTextBoxXml(nextId(), "AS_TITLE", 156, 10, maxTitleW, 46, title, headFont, autoFitBodySize(title, 19.5, 14, 44), whiteHex, "l", false, "ctr", 0);
      }

      if (logoL) {
        sh += pLogoInBadgeXml(nextId, "AS_ML_BG", "AS_MINI_LOGO", "rId3", logoL, W - 66, 9, 48, acc, "", dk);
      }

      sh += pShapeXml(nextId(), "AS_FTR_LN", "rect", 32, H - 28, W - 64, 1, borderHex, 100, null, 0);
      let ftrTxt = ((o.organization || "").trim() || plan.presentationTitle) + "  •  " + plan.presentationTitle;
      if (ftrTxt.length > 76) ftrTxt = ftrTxt.slice(0, 74) + "...";
      sh += pTextBoxXml(nextId(), "AS_FTR_L", 32, H - 25, W - 140, 20, ftrTxt, bodyFont, 9.5, mutedHex, "l", false, "ctr", 0);
      sh += pTextBoxXml(nextId(), "AS_FTR_PG", W - 82, H - 25, 50, 20, String(curPage), "Segoe UI", 10, titleLt, "r", true, "ctr", 0);
      return sh;
    }

    // ==================== 1. EXECUTIVE DUAL-LOGO COVER SLIDE (EXACT IMAGE 1 STANDARD + ADAPTIVE COLOR!) ====================
    if (o.includeCover !== false) {
      pageNum++;
      let sid = 2;
      const nextId = () => sid++;
      let sh = "";

      if (layoutStyleMode === 0) {
        // Classic Executive Right Arc
        sh += pShapeXml(nextId(), "AS_COV_ARC", "ellipse", W * 0.66, -95, 450, 450, whiteHex, 7, null, 0);
      } else if (layoutStyleMode === 1) {
        // Royal Gold Outer Frame + Balanced Orbs
        sh += pShapeXml(nextId(), "AS_COV_FRM", "roundRect", 16, 14, W - 32, H - 28, whiteHex, 4, acc, 1.5, 0.03);
        sh += pShapeXml(nextId(), "AS_COV_ORB1", "ellipse", -110, H - 230, 340, 340, acc, 12, null, 0);
        sh += pShapeXml(nextId(), "AS_COV_ORB2", "ellipse", W - 230, -120, 340, 340, whiteHex, 8, null, 0);
      } else {
        // Executive Double Gold Bars + Center Right Glow
        sh += pShapeXml(nextId(), "AS_COV_TOPB", "rect", 0, 0, W, 8, acc, 100, null, 0);
        sh += pShapeXml(nextId(), "AS_COV_BOTB", "rect", 0, H - 8, W, 8, acc, 100, null, 0);
        sh += pShapeXml(nextId(), "AS_COV_ORB3", "ellipse", W * 0.52, -140, 520, 520, acc, 10, null, 0);
      }

      // Left & Right Circular Logo Badges
      sh += pLogoInBadgeXml(nextId, "AS_COV_BL", "AS_COV_LOGO_L", logoL ? "rId3" : null, logoL, 46, 26, 124, acc, logoL ? "" : "\u2605", dk);
      if (logoR) {
        sh += pLogoInBadgeXml(nextId, "AS_COV_BR", "AS_COV_LOGO_R", "rId4", logoR, W - 170, 26, 124, acc, "", acc);
      } else if (logoL) {
        sh += pLogoInBadgeXml(nextId, "AS_COV_BR", "AS_COV_LOGO_R", null, null, W - 170, 26, 124, acc, "\u2726", acc);
      }

      // Top Center Organization KH + EN
      const orgKh = (o.organization || "").trim() || "សាកលវិទ្យាល័យគ្រប់គ្រង និងសេដ្ឋកិច្ច";
      const orgEn = ((o.organizationEn || "").trim() || "UNIVERSITY OF MANAGEMENT AND ECONOMICS").toUpperCase();
      sh += pTextBoxXml(nextId(), "AS_COV_ORG_KH", 184, 34, W - 368, 48, orgKh, headFont, autoFitBodySize(orgKh, 22, 15.5, 38), whiteHex, "ctr", false, "ctr", 0);
      sh += pTextBoxXml(nextId(), "AS_COV_ORG_EN", 184, 84, W - 368, 30, orgEn, "Segoe UI", autoFitBodySize(orgEn, 13.5, 10, 46), acc, "ctr", true, "ctr", 0);

      // Center Gold Divider + Subtitle + Main Title
      sh += pShapeXml(nextId(), "AS_COV_DIV", "rect", (W - 360) / 2, 186, 360, 2, acc, 100, null, 0);
      sh += pTextBoxXml(nextId(), "AS_COV_SUB", 74, 198, W - 148, 44, plan.subtitle, headFont, autoFitBodySize(plan.subtitle, 16.5, 12.5, 52), acc, "ctr", false, "ctr", 0);
      sh += pTextBoxXml(nextId(), "AS_COV_TITLE", 56, 248, W - 112, 84, plan.presentationTitle, headFont, autoFitBodySize(plan.presentationTitle, 25, 17, 48), whiteHex, "ctr", false, "ctr", 0);

      // Bottom Translucent Rounded Info Box with Gold Border
      sh += pShapeXml(nextId(), "AS_COV_MBOX", "roundRect", 54, 356, W - 108, 134, whiteHex, 10, acc, 1.2, 0.08);
      const presVal = (o.presenter || "").trim() || "ក្រុមនិស្សិតស្រាវជ្រាវ";
      const degVal = (o.degree || "").trim() || ("ឆ្នាំសិក្សា " + ((o.dateText || "").trim() || String(new Date().getFullYear())));
      const profVal = (o.professor || "").trim() || plan.domainLabelKh;
      const majVal = (o.major || "").trim() || plan.domainLabelEn;
      const rightPfx = (o.professor || "").trim() ? "បង្រៀនដោយ៖ " : "វិស័យសិក្សា៖ ";

      sh += pDualColorBoxXml(nextId(), "AS_COV_L1", 84, 376, 365, 42, "និស្សិត៖ ", presVal, headFont, 15, whiteHex, acc);
      sh += pTextBoxXml(nextId(), "AS_COV_L2", 84, 422, 365, 42, degVal, bodyFont, 14.5, whiteHex, "l", false, "ctr", 0);
      sh += pDualColorBoxXml(nextId(), "AS_COV_R1", 464, 376, 415, 42, rightPfx, profVal, headFont, 15, whiteHex, acc);
      sh += pTextBoxXml(nextId(), "AS_COV_R2", 464, 422, 415, 42, majVal, bodyFont, 14.5, whiteHex, "l", false, "ctr", 0);

      pushSlide(sh, true, !!logoL, !!logoR);
    }

    // ==================== 2. AGENDA SLIDE ====================
    if (o.includeAgenda !== false && plan.sections.length >= 2) {
      pageNum++;
      let sid = 2;
      const nextId = () => sid++;
      let sh = drawHeaderFooterChrome(nextId, "មាតិកាបទបង្ហាញ (Agenda)", "មាតិកា", pageNum);

      const showN = Math.min(8, plan.sections.length);
      const cols = showN <= 4 ? 1 : 2;
      const rows = Math.ceil(showN / cols);
      const areaX = 48, areaY = 92, areaW = W - 96, areaH = H - 144;
      const gapX = 22, gapY = 14;
      const cardW = (areaW - (cols - 1) * gapX) / cols;
      const cardH = Math.min(78, (areaH - (rows - 1) * gapY) / rows);
      const totalH = rows * cardH + (rows - 1) * gapY;
      const startY = areaY + (areaH - totalH) / 2;

      for (let i = 0; i < showN; i++) {
        const col = cols === 1 ? 0 : Math.floor(i / rows);
        const row = cols === 1 ? i : (i % rows);
        const cx = areaX + col * (cardW + gapX);
        const cy = startY + row * (cardH + gapY);
        const cHex = pal[i % pal.length];
        const badgeW = cols === 1 ? 104 : 84;

        sh += pShapeXml(nextId(), "AS_AG_C" + i, "roundRect", cx, cy, cardW, cardH, whiteHex, 100, borderHex, 1, 0.14);
        sh += pShapeXml(nextId(), "AS_AG_L" + i, "rect", cx, cy + 8, 6, cardH - 16, cHex, 100, null, 0);
        sh += pIconCircleXml(nextId(), "AS_AG_N" + i, cx + 18, cy + (cardH - 36) / 2, 36, cHex, whiteHex, String(i + 1).padStart(2, "0"));
        sh += pTextBoxXml(nextId(), "AS_AG_T" + i, cx + 64, cy + 6, cardW - 76 - badgeW - 12, cardH - 12, plan.sections[i].heading, bodyFont, autoFitBodySize(plan.sections[i].heading, 13.5, 10.5, 44), titleLt, "l", true, "ctr", 0);
        sh += pShapeXml(nextId(), "AS_AG_B" + i, "roundRect", cx + cardW - badgeW - 14, cy + (cardH - 24) / 2, badgeW, 24, cHex, 14, cHex, 0.8, 0.45);
        sh += pTextBoxXml(nextId(), "AS_AG_BT" + i, cx + cardW - badgeW - 14, cy + (cardH - 24) / 2, badgeW, 24, plan.sections[i].visualBadge, bodyFont, 8.8, cHex, "ctr", true, "ctr", 0);
      }

      pushSlide(sh, false, !!logoL, false);
    }

    // ==================== 3. EXECUTIVE VISUAL CONTENT SLIDES (8 SEMANTIC LAYOUTS) ====================
    for (let si = 0; si < plan.sections.length; si++) {
      const sec = plan.sections[si];
      pageNum++;
      let sid = 2;
      const nextId = () => sid++;
      layoutSummaryList.push(sec.visualBadge);
      let sh = drawHeaderFooterChrome(nextId, sec.heading, sec.visualBadge, pageNum);

      const x0 = 38, y0 = 88, aW = W - 76, aH = H - 134;
      const n = sec.points.length;

      if (sec.visual === "article_clauses" && n >= 2) {
        const hasTake = !!sec.keyTakeaway;
        const footH = hasTake ? 46 : 0;
        const usableH = aH - footH - (hasTake ? 12 : 0);
        const gap = 12;
        const cardH = (usableH - (n - 1) * gap) / n;

        for (let i = 0; i < n; i++) {
          const cy = y0 + i * (cardH + gap);
          const cHex = pal[i % pal.length];
          sh += pShapeXml(nextId(), "AS_AR_C" + i, "roundRect", x0, cy, aW, cardH, whiteHex, 100, borderHex, 1.1, 0.08);
          sh += pShapeXml(nextId(), "AS_AR_L" + i, "rect", x0, cy + 6, 7, cardH - 12, cHex, 100, null, 0);

          let sp = splitPointTitleBody(sec.points[i]);
          let ph = sp.head, pb = sp.body;
          if (!ph) {
            const ma = RX_ARTICLE_LINE.exec(sec.points[i]);
            if (ma) { ph = ma[0].trim(); pb = sec.points[i].slice(ma[0].length).replace(/^[:៖\s\-]+/, ""); }
            else { ph = "ចំណុចទី " + (i + 1); pb = sec.points[i]; }
          }
          sh += pShapeXml(nextId(), "AS_AR_P" + i, "roundRect", x0 + 18, cy + (cardH - 34) / 2, 136, 34, cHex, 100, null, 0, 0.25);
          sh += pTextBoxXml(nextId(), "AS_AR_H" + i, x0 + 22, cy + (cardH - 34) / 2, 128, 34, ph, headFont, autoFitBodySize(ph, 12, 9.5, 18), whiteHex, "ctr", false, "ctr", 0);
          sh += pTextBoxXml(nextId(), "AS_AR_B" + i, x0 + 168, cy + 6, aW - 182, cardH - 12, pb, bodyFont, autoFitBodySize(pb, 12.8, 9.8, 165), bodyHex, "l", false, "ctr", 2);
        }
        if (hasTake) {
          const fy = y0 + usableH + 12;
          sh += pShapeXml(nextId(), "AS_AR_FT", "roundRect", x0, fy, aW, footH, dk, 94, acc, 1.2, 0.18);
          sh += pTextBoxXml(nextId(), "AS_AR_FTT", x0 + 18, fy + 4, aW - 36, footH - 8, sec.keyTakeaway, bodyFont, 11.5, accSoft, "ctr", true, "ctr", 0);
        }
      } else if (sec.visual === "process_flow" && n >= 2) {
        const cnt = Math.min(4, n);
        const arrowW = 24;
        const cardW = (aW - (cnt - 1) * (arrowW + 8)) / cnt;
        const footH = 48;
        const cardH = Math.min(260, aH - footH - 34);
        const cy = y0 + 14;

        for (let i = 0; i < cnt; i++) {
          const cx = x0 + i * (cardW + arrowW + 8);
          const cHex = pal[i % pal.length];
          sh += pShapeXml(nextId(), "AS_PF_C" + i, "roundRect", cx, cy + 22, cardW, cardH - 22, whiteHex, 100, borderHex, 1.2, 0.08);
          sh += pShapeXml(nextId(), "AS_PF_T" + i, "rect", cx + 8, cy + 22, cardW - 16, 6, cHex, 100, null, 0);
          sh += pIconCircleXml(nextId(), "AS_PF_N" + i, cx + (cardW - 44) / 2, cy, 44, cHex, whiteHex, String(i + 1));

          const sp = splitPointTitleBody(sec.points[i]);
          if (sp.head) {
            sh += pTextBoxXml(nextId(), "AS_PF_H" + i, cx + 10, cy + 52, cardW - 20, 40, sp.head, headFont, autoFitBodySize(sp.head, 12.5, 10, 24), cHex, "ctr", false, "ctr", 0);
            sh += pShapeXml(nextId(), "AS_PF_LN" + i, "rect", cx + cardW * 0.25, cy + 94, cardW * 0.5, 2, acc, 100, null, 0);
            sh += pTextBoxXml(nextId(), "AS_PF_B" + i, cx + 12, cy + 102, cardW - 24, cardH - 114, sp.body, bodyFont, autoFitBodySize(sp.body, 12, 9.5, 115), bodyHex, "l", false, "t", 2);
          } else {
            sh += pTextBoxXml(nextId(), "AS_PF_B" + i, cx + 12, cy + 58, cardW - 24, cardH - 70, sec.points[i], bodyFont, autoFitBodySize(sec.points[i], 12.5, 9.5, 125), bodyHex, "ctr", false, "ctr", 2);
          }
          if (i < cnt - 1) sh += pShapeXml(nextId(), "AS_PF_A" + i, "rightArrow", cx + cardW + 4, cy + cardH / 2 - 4, arrowW, 20, acc, 100, null, 0);
        }
        const fy = cy + cardH + 18;
        sh += pShapeXml(nextId(), "AS_PF_FT", "roundRect", x0, fy, aW, footH, dk, 94, acc, 1.2, 0.18);
        sh += pTextBoxXml(nextId(), "AS_PF_FTT", x0 + 20, fy + 4, aW - 40, footH - 8, sec.keyTakeaway, bodyFont, 11.8, accSoft, "ctr", true, "ctr", 0);
      } else if (sec.visual === "timeline" && n >= 2) {
        const cnt = Math.min(4, n);
        const midY = y0 + aH / 2;
        sh += pShapeXml(nextId(), "AS_TL_RAIL", "rect", x0 + 20, midY - 3, aW - 40, 6, dk, 100, null, 0);
        const stepW = aW / cnt;

        for (let i = 0; i < cnt; i++) {
          const centerX = x0 + stepW * i + stepW / 2;
          const cHex = pal[i % pal.length];
          const isTop = (i % 2 === 0);
          sh += pShapeXml(nextId(), "AS_TL_ST" + i, "rect", centerX - 1.5, isTop ? (midY - 30) : (midY + 14), 3, 18, cHex, 100, null, 0);
          sh += pIconCircleXml(nextId(), "AS_TL_DOT" + i, centerX - 19, midY - 19, 38, cHex, whiteHex, String(i + 1));
          const cardW = Math.min(230, stepW + 34), cardH = 148;
          const cx = Math.max(x0, Math.min(x0 + aW - cardW, centerX - cardW / 2));
          const cy = isTop ? (midY - 30 - cardH) : (midY + 30);

          sh += pShapeXml(nextId(), "AS_TL_C" + i, "roundRect", cx, cy, cardW, cardH, whiteHex, 100, cHex, 1.4, 0.08);
          sh += pShapeXml(nextId(), "AS_TL_B" + i, "rect", cx + 4, isTop ? (cy + cardH - 5) : cy, cardW - 8, 5, cHex, 100, null, 0);
          const innerTop = isTop ? (cy + 10) : (cy + 14), innerH = cardH - 24;
          const sp = splitPointTitleBody(sec.points[i]);
          if (sp.head) {
            sh += pTextBoxXml(nextId(), "AS_TL_H" + i, cx + 10, innerTop, cardW - 20, 36, sp.head, headFont, autoFitBodySize(sp.head, 11.5, 9.5, 24), cHex, "l", false, "t", 1);
            sh += pTextBoxXml(nextId(), "AS_TL_T" + i, cx + 10, innerTop + 36, cardW - 20, innerH - 36, sp.body, bodyFont, autoFitBodySize(sp.body, 11.5, 9.2, 95), bodyHex, "l", false, "t", 1);
          } else {
            sh += pTextBoxXml(nextId(), "AS_TL_T" + i, cx + 10, innerTop, cardW - 20, innerH, sec.points[i], bodyFont, autoFitBodySize(sec.points[i], 11.8, 9.2, 115), bodyHex, "l", false, "ctr", 1);
          }
        }
      } else if (sec.visual === "kpi_dashboard" && n >= 2) {
        const kpiCnt = Math.min(4, n);
        const gap = 16, tileW = (aW - (kpiCnt - 1) * gap) / kpiCnt, tileH = 148;
        for (let i = 0; i < kpiCnt; i++) {
          const cx = x0 + i * (tileW + gap);
          const cHex = pal[i % pal.length];
          const m = sec.points[i].match(RX_NUMBER_METRIC);
          const bigNum = (m && m[0]) ? m[0].trim() : ("0" + (i + 1));

          sh += pShapeXml(nextId(), "AS_KPI_T" + i, "roundRect", cx, y0 + 6, tileW, tileH, cHex, 100, null, 0, 0.1);
          sh += pTextBoxXml(nextId(), "AS_KPI_N" + i, cx + 10, y0 + 18, tileW - 20, 52, bigNum, "Segoe UI", autoFitBodySize(bigNum, 28, 18, 8), whiteHex, "ctr", true, "ctr", 0);
          sh += pShapeXml(nextId(), "AS_KPI_L" + i, "rect", cx + tileW * 0.25, y0 + 76, tileW * 0.5, 2.5, acc, 100, null, 0);
          const sp = splitPointTitleBody(sec.points[i]);
          const shortLbl = sp.head || (sec.points[i].length > 48 ? sec.points[i].slice(0, 46) + "..." : sec.points[i]);
          sh += pTextBoxXml(nextId(), "AS_KPI_S" + i, cx + 10, y0 + 84, tileW - 20, 54, shortLbl, bodyFont, 11, "F1F5F9", "ctr", false, "ctr", 0);
        }
        const detY = y0 + tileH + 20, detH = aH - tileH - 26;
        sh += pShapeXml(nextId(), "AS_KPI_DET", "roundRect", x0, detY, aW, detH, whiteHex, 100, borderHex, 1.1, 0.06);
        sh += pShapeXml(nextId(), "AS_KPI_DL", "rect", x0, detY + 12, 6, detH - 24, acc, 100, null, 0);
        const detTxt = sec.points.map((pt) => "▸  " + pt).join("\n");
        sh += pTextBoxXml(nextId(), "AS_KPI_DT", x0 + 20, detY + 12, aW - 36, detH - 24, detTxt, bodyFont, autoFitBodySize(detTxt, 12.2, 9.8, 260), bodyHex, "l", false, "ctr", 3);
      } else if (sec.visual === "comparison_2col" && n >= 2) {
        const mid = Math.floor((n + 1) / 2);
        const gap = 36, colW = (aW - gap) / 2, footH = 44, panelH = aH - footH - 18;
        const hdrCols = [dk, acc2];
        const hdrIcons = ["\u25C6", "\u2713"];

        for (let c = 0; c < 2; c++) {
          const cx = x0 + c * (colW + gap);
          const startP = c === 0 ? 0 : mid, endP = c === 0 ? mid : n;
          sh += pShapeXml(nextId(), "AS_CP_P" + c, "roundRect", cx, y0 + 4, colW, panelH, whiteHex, 100, borderHex, 1.2, 0.05);
          sh += pShapeXml(nextId(), "AS_CP_H" + c, "rect", cx, y0 + 4, colW, 46, hdrCols[c], 100, null, 0);
          sh += pIconCircleXml(nextId(), "AS_CP_I" + c, cx + 14, y0 + 12, 30, whiteHex, hdrCols[c], hdrIcons[c]);
          let colTitle = c === 0 ? "ទស្សនៈ / ផ្នែកទី ១" : "ទស្សនៈ / ផ្នែកទី ២";
          if (startP < endP) {
            const sp = splitPointTitleBody(sec.points[startP]);
            if (sp.head) colTitle = sp.head;
          }
          sh += pTextBoxXml(nextId(), "AS_CP_HT" + c, cx + 52, y0 + 10, colW - 64, 34, colTitle, headFont, autoFitBodySize(colTitle, 13.5, 10.5, 28), whiteHex, "l", false, "ctr", 0);

          const itemCount = Math.max(1, endP - startP);
          const subAreaY = y0 + 62, subAreaH = panelH - 72, subGap = 10;
          const subH = Math.min(115, (subAreaH - (itemCount - 1) * subGap) / itemCount);
          for (let k = startP; k < endP; k++) {
            const ki = k - startP, sy = subAreaY + ki * (subH + subGap);
            const sp = splitPointTitleBody(sec.points[k]);
            const displayTxt = (sp.head && sp.head === colTitle) ? sp.body : sec.points[k];
            sh += pShapeXml(nextId(), "AS_CP_S" + c + "_" + ki, "roundRect", cx + 14, sy, colW - 28, subH, tintHex, 100, borderHex, 0.8, 0.08);
            sh += pShapeXml(nextId(), "AS_CP_SL" + c + "_" + ki, "rect", cx + 14, sy + 8, 4, subH - 16, hdrCols[c], 100, null, 0);
            sh += pTextBoxXml(nextId(), "AS_CP_B" + c + "_" + ki, cx + 26, sy + 6, colW - 46, subH - 12, displayTxt, bodyFont, autoFitBodySize(displayTxt, 12.5, 9.8, 130), bodyHex, "l", false, "ctr", 2);
          }
        }
        sh += pIconCircleXml(nextId(), "AS_CP_VS", x0 + colW + (gap - 38) / 2, y0 + 4 + panelH / 2 - 19, 38, acc, dk, "VS");
        const fy = y0 + panelH + 16;
        sh += pShapeXml(nextId(), "AS_CP_FT", "roundRect", x0, fy, aW, footH, dk, 94, acc, 1.2, 0.18);
        sh += pTextBoxXml(nextId(), "AS_CP_FTT", x0 + 20, fy + 4, aW - 40, footH - 8, sec.keyTakeaway, bodyFont, 11.5, accSoft, "ctr", true, "ctr", 0);
      } else if (sec.visual === "matrix_2x2" && n >= 3) {
        const gapX = 20, gapY = 16, cw = (aW - gapX) / 2, ch = (aH - gapY - 8) / 2;
        const cnt = Math.min(4, n);
        for (let i = 0; i < cnt; i++) {
          const cx = x0 + (i % 2) * (cw + gapX), cy = y0 + 4 + Math.floor(i / 2) * (ch + gapY);
          const cHex = pal[i % pal.length];
          sh += pShapeXml(nextId(), "AS_MX_C" + i, "roundRect", cx, cy, cw, ch, whiteHex, 100, borderHex, 1.1, 0.08);
          sh += pShapeXml(nextId(), "AS_MX_B" + i, "rect", cx, cy + 12, 7, ch - 24, cHex, 100, null, 0);
          sh += pIconCircleXml(nextId(), "AS_MX_I" + i, cx + 20, cy + 16, 36, cHex, whiteHex, CLEAN_ICONS[i % CLEAN_ICONS.length]);
          const sp = splitPointTitleBody(sec.points[i]);
          if (sp.head) {
            sh += pTextBoxXml(nextId(), "AS_MX_H" + i, cx + 66, cy + 14, cw - 80, 36, sp.head, headFont, autoFitBodySize(sp.head, 13, 10.5, 32), cHex, "l", false, "ctr", 0);
            sh += pTextBoxXml(nextId(), "AS_MX_T" + i, cx + 22, cy + 58, cw - 36, ch - 68, sp.body, bodyFont, autoFitBodySize(sp.body, 12.2, 9.5, 145), bodyHex, "l", false, "t", 2);
          } else {
            sh += pTextBoxXml(nextId(), "AS_MX_T" + i, cx + 66, cy + 14, cw - 80, ch - 26, sec.points[i], bodyFont, autoFitBodySize(sec.points[i], 12.5, 9.8, 145), bodyHex, "l", false, "ctr", 2);
          }
        }
        sh += pShapeXml(nextId(), "AS_MX_HUB", "diamond", x0 + cw + (gapX - 28) / 2, y0 + 4 + ch + (gapY - 28) / 2, 28, 28, acc, 100, whiteHex, 2);
      } else if (sec.visual === "icon_cards" && n >= 2 && n <= 4) {
        const gap = 16, cw = (aW - (n - 1) * gap) / n, ch = Math.min(330, aH - 28), cy = y0 + (aH - ch) / 2;
        for (let i = 0; i < n; i++) {
          const cx = x0 + i * (cw + gap), cHex = pal[i % pal.length];
          sh += pShapeXml(nextId(), "AS_IC_C" + i, "roundRect", cx, cy, cw, ch, whiteHex, 100, borderHex, 1.2, 0.06);
          sh += pShapeXml(nextId(), "AS_IC_TOP" + i, "rect", cx, cy, cw, 10, cHex, 100, null, 0);
          sh += pIconCircleXml(nextId(), "AS_IC_ICO" + i, cx + (cw - 50) / 2, cy + 26, 50, cHex, whiteHex, CLEAN_ICONS[i % CLEAN_ICONS.length]);
          const sp = splitPointTitleBody(sec.points[i]);
          if (sp.head) {
            sh += pTextBoxXml(nextId(), "AS_IC_H" + i, cx + 14, cy + 88, cw - 28, 44, sp.head, headFont, autoFitBodySize(sp.head, 13.5, 10.5, 28), cHex, "ctr", false, "ctr", 0);
            sh += pShapeXml(nextId(), "AS_IC_LN" + i, "rect", cx + cw * 0.3, cy + 136, cw * 0.4, 2, acc, 100, null, 0);
            sh += pTextBoxXml(nextId(), "AS_IC_B" + i, cx + 14, cy + 146, cw - 28, ch - 160, sp.body, bodyFont, autoFitBodySize(sp.body, 12.5, 9.8, 155), bodyHex, "l", false, "t", 2);
          } else {
            sh += pTextBoxXml(nextId(), "AS_IC_B" + i, cx + 14, cy + 92, cw - 28, ch - 108, sec.points[i], bodyFont, autoFitBodySize(sec.points[i], 13, 10, 170), bodyHex, "l", false, "ctr", 2);
          }
        }
      } else {
        const leftW = aW * 0.31, rightX = x0 + leftW + 18, rightW = aW - leftW - 18;
        sh += pShapeXml(nextId(), "AS_SP_L", "roundRect", x0, y0 + 6, leftW, aH - 12, dk, 100, acc, 1.5, 0.06);
        sh += pTextBoxXml(nextId(), "AS_SP_NUM", x0 + 18, y0 + 22, leftW - 36, 54, String(si + 1).padStart(2, "0"), "Segoe UI", 36, acc, "ctr", true, "ctr", 0);
        sh += pShapeXml(nextId(), "AS_SP_LD", "rect", x0 + leftW * 0.25, y0 + 82, leftW * 0.5, 3, acc, 100, null, 0);
        sh += pTextBoxXml(nextId(), "AS_SP_LT", x0 + 16, y0 + 98, leftW - 32, 145, sec.heading, headFont, autoFitBodySize(sec.heading, 15.5, 12, 38), whiteHex, "ctr", false, "ctr", 2);
        sh += pTextBoxXml(nextId(), "AS_SP_LS", x0 + 16, y0 + 260, leftW - 32, 100, plan.domainLabelKh + "\n• " + n + " ចំណុចសំខាន់ •", bodyFont, 11.5, accSoft, "ctr", false, "t", 2);

        const stripGap = 12;
        const stripH = Math.min(126, (aH - 12 - (n - 1) * stripGap) / Math.max(1, n));
        const totalStripsH = n * stripH + Math.max(0, n - 1) * stripGap;
        const startSY = y0 + 6 + ((aH - 12) - totalStripsH) / 2;
        for (let i = 0; i < n; i++) {
          const sy = startSY + i * (stripH + stripGap), cHex = pal[i % pal.length];
          sh += pShapeXml(nextId(), "AS_SP_R" + i, "roundRect", rightX, sy, rightW, stripH, whiteHex, 100, borderHex, 1.1, 0.1);
          sh += pShapeXml(nextId(), "AS_SP_RL" + i, "rect", rightX, sy + 8, 6, stripH - 16, cHex, 100, null, 0);
          sh += pIconCircleXml(nextId(), "AS_SP_RN" + i, rightX + 16, sy + (stripH - 32) / 2, 32, cHex, whiteHex, String(i + 1));
          sh += pTextBoxXml(nextId(), "AS_SP_RT" + i, rightX + 58, sy + 6, rightW - 70, stripH - 12, sec.points[i], bodyFont, autoFitBodySize(sec.points[i], 13, 9.8, 155), bodyHex, "l", false, "ctr", 1);
        }
      }

      pushSlide(sh, false, !!logoL, false);
    }

    // ==================== 4. SUMMARY & THANK YOU SLIDE ====================
    if (o.includeSummary !== false) {
      pageNum++;
      let sid = 2;
      const nextId = () => sid++;
      let sh = "";
      sh += pShapeXml(nextId(), "AS_THX_ARC", "ellipse", W * 0.66, -95, 450, 450, whiteHex, 7, null, 0);
      sh += pShapeXml(nextId(), "AS_THX_G", "roundRect", 82, 76, W - 164, H - 152, whiteHex, 8, acc, 1.5, 0.06);
      if (logoL) {
        sh += pLogoInBadgeXml(nextId, "AS_THX_BG", "AS_THX_LOGO", "rId3", logoL, (W - 96) / 2, 96, 96, acc, "", dk);
      }
      const ty = logoL ? 206 : 158;
      sh += pTextBoxXml(nextId(), "AS_THX_H", 100, ty, W - 200, 72, "សូមអរគុណ! • Thank You", headFont, 31, whiteHex, "ctr", false, "ctr", 0);
      sh += pShapeXml(nextId(), "AS_THX_LN", "rect", (W - 220) / 2, ty + 78, 220, 3, acc, 100, null, 0);
      let subThx = "សំណួរ និងពិភាក្សា (Q & A)";
      if ((o.presenter || "").trim()) subThx += "\nនិស្សិត៖ " + o.presenter.trim();
      if ((o.organization || "").trim()) subThx += ((o.presenter || "").trim() ? "  •  " : "\n") + o.organization.trim();
      sh += pTextBoxXml(nextId(), "AS_THX_S", 110, ty + 94, W - 220, 110, subThx, bodyFont, 14.5, accSoft, "ctr", false, "t", 4);

      pushSlide(sh, true, !!logoL, false);
    }

    // ==================== PACKAGE AS VALID OOXML .PPTX ARCHIVE ====================
    const pageCount = slides.length;
    let slideOverrides = "", slideIdLst = "", slideRelsXml = "";
    for (let i = 1; i <= pageCount; i++) {
      slideOverrides += `  <Override PartName="/ppt/slides/slide${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>\n`;
      slideIdLst += `<p:sldId id="${255 + i}" r:id="rId${1 + i}"/>`;
      slideRelsXml += `  <Relationship Id="rId${1 + i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i}.xml"/>\n`;
    }

    const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="jpg" ContentType="image/jpeg"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
${slideOverrides}  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
</Types>`;

    const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`;

    const presXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst>${slideIdLst}</p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000" type="screen16x9"/>
  <p:notesSz cx="6858000" cy="9144000"/>
  <p:defaultTextStyle><a:defPPr/></p:defaultTextStyle>
</p:presentation>`;

    const presRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
${slideRelsXml}</Relationships>`;

    const layout1Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" showMasterSp="0">
  <p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>${grpSpPrXml}</p:spTree></p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>`;

    const layout1Rels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>`;

    const masterXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgPr><a:solidFill><a:srgbClr val="${lt}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>
    <p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>${grpSpPrXml}</p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
  <p:txStyles><p:titleStyle><a:defPPr/></p:titleStyle><p:bodyStyle><a:defPPr/></p:bodyStyle><p:otherStyle><a:defPPr/></p:otherStyle></p:txStyles>
</p:sldMaster>`;

    const masterRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>`;

    const themeXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="ECThoeurnAutoSlide">
  <a:themeElements>
    <a:clrScheme name="ECThoeurnAutoSlide">
      <a:dk1><a:srgbClr val="1E293B"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="${titleLt}"/></a:dk2><a:lt2><a:srgbClr val="${lt}"/></a:lt2>
      <a:accent1><a:srgbClr val="${dk}"/></a:accent1><a:accent2><a:srgbClr val="${acc}"/></a:accent2>
      <a:accent3><a:srgbClr val="${acc2}"/></a:accent3><a:accent4><a:srgbClr val="${dk2}"/></a:accent4>
      <a:accent5><a:srgbClr val="743EB8"/></a:accent5><a:accent6><a:srgbClr val="D97706"/></a:accent6>
      <a:hlink><a:srgbClr val="1E6CD4"/></a:hlink><a:folHlink><a:srgbClr val="743EB8"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="ECThoeurnAutoSlide">
      <a:majorFont><a:latin typeface="Times New Roman"/><a:ea typeface=""/><a:cs typeface="Khmer OS Muol Light"/></a:majorFont>
      <a:minorFont><a:latin typeface="Times New Roman"/><a:ea typeface=""/><a:cs typeface="Khmer OS Siemreap"/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="ECThoeurnAutoSlide"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>
  </a:themeElements>
</a:theme>`;

    const entries = [
      { name: "[Content_Types].xml", data: contentTypes },
      { name: "_rels/.rels", data: rootRels },
      { name: "ppt/presentation.xml", data: presXml },
      { name: "ppt/_rels/presentation.xml.rels", data: presRels }
    ];
    for (let i = 1; i <= pageCount; i++) {
      entries.push({ name: `ppt/slides/slide${i}.xml`, data: slides[i - 1].xml });
      entries.push({ name: `ppt/slides/_rels/slide${i}.xml.rels`, data: slides[i - 1].rels });
    }
    entries.push(
      { name: "ppt/slideLayouts/slideLayout1.xml", data: layout1Xml },
      { name: "ppt/slideLayouts/_rels/slideLayout1.xml.rels", data: layout1Rels },
      { name: "ppt/slideMasters/slideMaster1.xml", data: masterXml },
      { name: "ppt/slideMasters/_rels/slideMaster1.xml.rels", data: masterRels },
      { name: "ppt/theme/theme1.xml", data: themeXml }
    );
    if (useBgImages) {
      entries.push({ name: "ppt/media/cover_hol.jpg", data: covJpg });
      entries.push({ name: "ppt/media/content_hol.jpg", data: cntJpg });
    }
    if (logoL) entries.push({ name: `ppt/media/user_logo_l.${logoL.ext}`, data: logoL.bytes });
    if (logoR) entries.push({ name: `ppt/media/user_logo_r.${logoR.ext}`, data: logoR.bytes });

    const zipBytes = (global.VthoeurnChartEditor && global.VthoeurnChartEditor.buildZipBytes)
      ? global.VthoeurnChartEditor.buildZipBytes(entries)
      : buildStoreZipFallback(entries);
    const b64 = (global.VthoeurnChartEditor && global.VthoeurnChartEditor.bytesToBase64)
      ? global.VthoeurnChartEditor.bytesToBase64(zipBytes)
      : bytesToBase64Fallback(zipBytes);

    return {
      base64: b64,
      totalSlides: pageCount,
      contentSlides: plan.sections.length,
      domainLabelKh: plan.domainLabelKh,
      matchedTemplateLabel: plan.themeSpec.label,
      isCustomDesign: plan.isCustomDesign,
      layoutSummary: layoutSummaryList.join(", "),
      layoutVariant: plan.layoutVariant,
      templateVariant: plan.templateVariant
    };
  }

  function buildStoreZipFallback(entries) {
    const enc = typeof TextEncoder !== "undefined" ? new TextEncoder() : null;
    const toBytes = (d) => {
      if (d instanceof Uint8Array) return d;
      if (typeof Buffer !== "undefined") return new Uint8Array(Buffer.from(String(d), "utf8"));
      return enc.encode(String(d));
    };
    const crcTable = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      crcTable[n] = c >>> 0;
    }
    const crc32 = (b) => {
      let c = 0xFFFFFFFF;
      for (let i = 0; i < b.length; i++) c = crcTable[(c ^ b[i]) & 0xFF] ^ (c >>> 8);
      return (c ^ 0xFFFFFFFF) >>> 0;
    };
    const localParts = [], centralParts = [];
    let offset = 0;
    for (let i = 0; i < entries.length; i++) {
      const nameBytes = toBytes(entries[i].name);
      const dataBytes = toBytes(entries[i].data);
      const crc = crc32(dataBytes);
      const lh = new Uint8Array(30 + nameBytes.length);
      const ldv = new DataView(lh.buffer);
      ldv.setUint32(0, 0x04034b50, true); ldv.setUint16(4, 20, true); ldv.setUint16(6, 0x0800, true);
      ldv.setUint32(14, crc, true); ldv.setUint32(18, dataBytes.length, true); ldv.setUint32(22, dataBytes.length, true);
      ldv.setUint16(26, nameBytes.length, true);
      lh.set(nameBytes, 30);
      localParts.push(lh, dataBytes);

      const ch = new Uint8Array(46 + nameBytes.length);
      const cdv = new DataView(ch.buffer);
      cdv.setUint32(0, 0x02014b50, true); cdv.setUint16(4, 20, true); cdv.setUint16(6, 20, true); cdv.setUint16(8, 0x0800, true);
      cdv.setUint32(16, crc, true); cdv.setUint32(20, dataBytes.length, true); cdv.setUint32(24, dataBytes.length, true);
      cdv.setUint16(28, nameBytes.length, true); cdv.setUint32(42, offset, true);
      ch.set(nameBytes, 46);
      centralParts.push(ch);
      offset += lh.length + dataBytes.length;
    }
    const cdSize = centralParts.reduce((s, a) => s + a.length, 0);
    const eocd = new Uint8Array(22);
    const edv = new DataView(eocd.buffer);
    edv.setUint32(0, 0x06054b50, true); edv.setUint16(8, entries.length, true); edv.setUint16(10, entries.length, true);
    edv.setUint32(12, cdSize, true); edv.setUint32(16, offset, true);
    const out = new Uint8Array(offset + cdSize + 22);
    let pos = 0;
    for (const p of localParts) { out.set(p, pos); pos += p.length; }
    for (const p of centralParts) { out.set(p, pos); pos += p.length; }
    out.set(eocd, pos);
    return out;
  }

  function bytesToBase64Fallback(bytes) {
    if (typeof Buffer !== "undefined") return Buffer.from(bytes).toString("base64");
    let bin = "";
    for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    return btoa(bin);
  }

  const STORAGE_KEY = "vthoeurn_last_autoslide_v32";
  let lastOptsCache = null;

  function saveLastAutoSlideOpts(o) {
    if (!o || !String(o.rawText || "").trim()) return;
    lastOptsCache = Object.assign({}, o);
    try {
      if (typeof localStorage !== "undefined") {
        localStorage.setItem(STORAGE_KEY, JSON.stringify(lastOptsCache));
      }
    } catch (e) {
      // If logos exceed localStorage quota, still persist all text/settings cleanly!
      try {
        const slim = Object.assign({}, lastOptsCache, { logoDataUrl: "", logoRightDataUrl: "" });
        if (typeof localStorage !== "undefined") localStorage.setItem(STORAGE_KEY, JSON.stringify(slim));
      } catch (e2) { /* ignore */ }
    }
  }

  function loadLastAutoSlideOpts() {
    if (lastOptsCache && String(lastOptsCache.rawText || "").trim()) return Object.assign({}, lastOptsCache);
    try {
      if (typeof localStorage !== "undefined") {
        const raw = localStorage.getItem(STORAGE_KEY);
        if (raw) {
          const parsed = JSON.parse(raw);
          if (parsed && String(parsed.rawText || "").trim()) {
            lastOptsCache = parsed;
            return Object.assign({}, parsed);
          }
        }
      }
    } catch (e) { /* ignore */ }
    return null;
  }

  async function generateAutoSlidesMac(opts) {
    if (typeof PowerPoint === "undefined" || typeof PowerPoint.run !== "function") {
      throw new Error("មុខងារបង្កើតស្លាយស្វ័យប្រវត្តិ ប្រើបានតែក្នុង Microsoft PowerPoint ប៉ុណ្ណោះ!");
    }
    const o = Object.assign({}, opts || {});
    if (!String(o.rawText || "").trim()) {
      throw new Error("សូម Copy/Paste ឬទម្លាក់អត្ថបទចូលប្រអប់ខ្លឹមសារជាមុនសិន!");
    }
    saveLastAutoSlideOpts(o);

    const previewPlan = analyzeAndPlan(o);
    if (previewPlan.themeSpec && previewPlan.themeSpec.tex > 0 && global.VthoeurnKbachTextures && global.VthoeurnKbachTextures.ensureTextureLoaded) {
      try { await global.VthoeurnKbachTextures.ensureTextureLoaded(previewPlan.themeSpec.tex); } catch (e) { /* ignore */ }
    }

    const built = buildAutoSlideDeckPptxBase64(o);

    if (o.clearExisting) {
      try {
        await PowerPoint.run(async (context) => {
          const sls = context.presentation.slides;
          sls.load("items");
          await context.sync();
          for (let i = sls.items.length - 1; i >= 0; i--) {
            try { sls.items[i].delete(); } catch (e) { /* ignore */ }
          }
          await context.sync();
        });
      } catch (e) { /* ignore */ }
    }

    if (global.VthoeurnKhmerTemplates && typeof global.VthoeurnKhmerTemplates.insertPptxBase64Safe === "function") {
      await global.VthoeurnKhmerTemplates.insertPptxBase64Safe(built.base64);
    } else {
      await PowerPoint.run(async (context) => {
        context.presentation.insertSlidesFromBase64(built.base64);
        await context.sync();
      });
    }

    return `បានបង្កើត & រចនាស្លាយស្វ័យប្រវត្តិ ${built.totalSlides} ស្លាយ! (Layout #${built.layoutVariant} • Tpl #${built.templateVariant} • ${built.matchedTemplateLabel} • ${built.layoutSummary})`;
  }

  async function updateLastAutoSlidesMac(cycleTemplate) {
    const last = loadLastAutoSlideOpts();
    if (!last || !String(last.rawText || "").trim()) {
      throw new Error("សូមបង្កើតស្លាយស្វ័យប្រវត្តិម្តងជាមុនសិន រួចអាចចុច Update បានរហូត!");
    }
    if (cycleTemplate) last.templateVariant = (parseInt(last.templateVariant || 0, 10) || 0) + 1;
    else last.layoutVariant = (parseInt(last.layoutVariant || 0, 10) || 0) + 1;
    last.clearExisting = true;
    saveLastAutoSlideOpts(last);
    return await generateAutoSlidesMac(last);
  }

  const api = { analyzeAndPlan, buildAutoSlideDeckPptxBase64, generateAutoSlidesMac, updateLastAutoSlidesMac, saveLastAutoSlideOpts, loadLastAutoSlideOpts };
  global.VthoeurnAutoSlideMac = api;
  if (typeof module !== "undefined" && module.exports) module.exports = api;
})(typeof window !== "undefined" ? window : globalThis);

}
