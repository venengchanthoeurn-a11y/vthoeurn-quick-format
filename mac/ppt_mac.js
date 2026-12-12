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

  async function getActiveSlide(context) {
    const selSlides = context.presentation.getSelectedSlides();
    selSlides.load("items");
    await context.sync();
    if (selSlides.items.length > 0) return selSlides.items[0];
    const all = context.presentation.slides;
    all.load("items");
    await context.sync();
    return all.items[0] || null;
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

    try {
      const selSh = context.presentation.getSelectedShapes();
      selSh.load("items");
      await context.sync();
      if (selSh.items.length > 0) return selSh.items;
    } catch (e) { /* fallback to active slide */ }

    const slide = await getActiveSlide(context);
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
        for (let r = 0; r < rows; r++) {
          for (let c = 0; c < cols; c++) {
            try {
              const cell = tbl.getCellOrNullObject(r, c);
              cell.load("isNullObject");
              cells.push(cell);
            } catch (e) { /* skip */ }
          }
        }
      }
      if (cells.length > 0) {
        await context.sync();
        for (const cell of cells) {
          if (!cell.isNullObject) {
            try {
              result.push({ textFrame: cell.textFrame, isTableCell: true });
            } catch (e) { /* skip */ }
          }
        }
      }
    }

    return result;
  }

  async function collectTextShapes(context, allSlides) {
    const raw = await collectTargetShapes(context, allSlides);
    const expanded = await expandShapesRecursive(context, raw, 0);

    const candidates = [];
    for (const sh of expanded) {
      try {
        sh.textFrame.load("hasText,leftMargin,rightMargin,topMargin,bottomMargin");
        sh.textFrame.textRange.load("text");
        sh.textFrame.textRange.font.load("size,name,color,bold,italic");
        candidates.push(sh);
      } catch (e) { /* skip non-text shape */ }
    }
    if (candidates.length > 0) {
      for (let i = 0; i < candidates.length; i += 60) {
        await context.sync();
        break; // single sync loads queued batch
      }
    }
    return candidates.filter(sh => {
      try { return sh.textFrame && sh.textFrame.hasText; } catch (e) { return false; }
    });
  }

  function cleanAndJustifyString(rawText, cleanAi) {
    const repaired = cleanAi
      ? VthoeurnOoxml.cleanAITextString(rawText)
      : VthoeurnOoxml.repairKhmerPdfText(rawText);
    const lines = repaired.replace(/\u000B/g, "\n").split("\n");
    return lines.map(ln => {
      const cleaned = ln
        .replace(/[ ]{2,}/g, " ")
        .replace(/[ ]+([។៕៖ៗ៚,.;:?!)\]\u00BB])/g, "$1")
        .replace(/([(\[\u00AB])[ ]+/g, "$1")
        .trim();
      return VthoeurnOoxml.segmentKhmerText(cleaned);
    }).join("\r");
  }

  async function runCharSpacing(deltaPt, absPt) {
    await PowerPoint.run(async (context) => {
      const shapes = await collectTextShapes(context, false);
      if (shapes.length === 0) throw new Error("សូមជ្រើសរើស TextBox ឬ Shape ជាមុនសិន");
      for (const sh of shapes) {
        const tf = sh.textFrame;
        const tr = tf.textRange;
        if (absPt === 0) {
          tf.leftMargin = 7.2;
          tf.rightMargin = 7.2;
        } else {
          const step = absPt !== null && absPt !== undefined ? absPt : deltaPt;
          const curLeft = typeof tf.leftMargin === "number" ? tf.leftMargin : 7.2;
          const nextMargin = Math.max(0, Math.min(28, curLeft + step * 3));
          tf.leftMargin = nextMargin;
          tf.rightMargin = nextMargin;
          if (typeof tr.font.size === "number" && tr.font.size > 6) {
            tr.font.size = Math.max(8, Math.round((tr.font.size + step * 0.5) * 10) / 10);
          }
        }
      }
      await context.sync();
    });
    return "បានកែគម្លាតតួអក្សរ/ប្រអប់អក្សរលើ Slide រួចរាល់";
  }

  async function runParagraphSpacing(beforeDelta, afterDelta, reset) {
    await PowerPoint.run(async (context) => {
      const shapes = await collectTextShapes(context, false);
      if (shapes.length === 0) throw new Error("សូមជ្រើសរើស TextBox ឬ Shape ជាមុនសិន");
      for (const sh of shapes) {
        const tf = sh.textFrame;
        if (reset) {
          tf.topMargin = 3.6;
          tf.bottomMargin = 3.6;
        } else {
          if (beforeDelta !== 0) tf.topMargin = Math.max(0, (tf.topMargin || 3.6) + beforeDelta);
          if (afterDelta !== 0) tf.bottomMargin = Math.max(0, (tf.bottomMargin || 3.6) + afterDelta);
        }
      }
      await context.sync();
    });
    return "បានកែគម្លាតកថាខណ្ឌលើ Slide រួចរាល់";
  }

  async function runLineSpacing(multiplier) {
    await PowerPoint.run(async (context) => {
      const shapes = await collectTextShapes(context, false);
      if (shapes.length === 0) throw new Error("សូមជ្រើសរើស TextBox ឬ Shape ជាមុនសិន");
      for (const sh of shapes) {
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
    await PowerPoint.run(async (context) => {
      const shapes = await collectTextShapes(context, false);
      if (shapes.length === 0) throw new Error("សូមជ្រើសរើស TextBox ឬ Shape ជាមុនសិន");
      for (const sh of shapes) {
        const tr = sh.textFrame.textRange;
        if (mode === "alignLeft") {
          tr.paragraphFormat.horizontalAlignment = PowerPoint.ParagraphHorizontalAlignment.left;
        } else if (mode === "fixLineBreaks") {
          const orig = tr.text || "";
          const fixed = orig.replace(/\u000B/g, "\r").replace(/\r?\n/g, "\r");
          if (fixed !== orig) tr.text = fixed;
        } else if (mode === "fixSpaces") {
          const orig = tr.text || "";
          const fixed = VthoeurnOoxml.repairKhmerPdfText(orig).replace(/\n/g, "\r").replace(/[ ]{2,}/g, " ");
          if (fixed !== orig) tr.text = fixed;
        } else {
          const orig = tr.text || "";
          const next = cleanAndJustifyString(orig, false);
          if (next !== orig) tr.text = next;
          // Standard justify aligns Khmer + English cleanly without blowing up inter-word spaces around English tokens
          tr.paragraphFormat.horizontalAlignment = PowerPoint.ParagraphHorizontalAlignment.justify;
        }
      }
      try {
        await context.sync();
      } catch (syncErr) {
        if (mode !== "alignLeft" && mode !== "fixLineBreaks" && mode !== "fixSpaces") {
          usedFallbackJustify = true;
          for (const sh of shapes) {
            sh.textFrame.textRange.paragraphFormat.horizontalAlignment = PowerPoint.ParagraphHorizontalAlignment.justify;
          }
          await context.sync();
        } else {
          throw syncErr;
        }
      }
    });
    if (mode === "alignLeft") return "បានតម្រឹមខាងឆ្វេងរួចរាល់";
    if (mode === "fixLineBreaks") return "បានបំបែកបន្ទាត់ត្រឹមត្រូវ!";
    if (mode === "fixSpaces") return "បានលុបដកឃ្លាលើសរួចរាល់!";
    return usedFallbackJustify
      ? "បានតម្រឹមសងខាង និងកាត់ពាក្យខ្មែរស្អាត!"
      : "បានតម្រឹមសងខាងស្មើគ្មានចន្លោះធំ (Smart Justify)!";
  }

  function cleanSingleStringInPlace(rawText) {
    if (!rawText) return rawText;
    const norm = rawText.replace(/\r\n?/g, "\n");
    const repaired = VthoeurnOoxml.cleanAITextString(norm);
    return repaired.replace(/\n/g, "\r").replace(/[ ]{2,}/g, " ");
  }

  async function runCleanAI(allShapesOnSlide) {
    let cleanedCount = 0;
    await PowerPoint.run(async (context) => {
      const shapes = await collectTextShapes(context, false);
      if (shapes.length === 0) throw new Error("រកមិនឃើញ TextBox ឬ Shape លើ Slide នេះទេ");
      for (const sh of shapes) {
        const tr = sh.textFrame.textRange;
        const orig = tr.text || "";
        const normOrig = orig.replace(/\r\n?/g, "\r").replace(/\u000B/g, "\r");
        const next = cleanSingleStringInPlace(orig);
        // Only overwrite text if AI noise/invisible chars/markdown/broken Khmer vowels changed, keeping alignments & designs 100% intact
        if (next !== normOrig) {
          tr.text = next;
          cleanedCount++;
        }
        try {
          if (typeof tr.font.noProof !== "undefined") tr.font.noProof = true;
        } catch (e) { /* host API dependent */ }
      }
      await context.sync();
    });
    return allShapesOnSlide
      ? "បានសម្អាត Format AI ទាំង Slide/Table/Group (" + cleanedCount + ") ដោយរក្សាទ្រង់ទ្រាយដើម!"
      : "បានលុប Format AI (" + cleanedCount + " ប្រអប់) ដោយរក្សាទ្រង់ទ្រាយដើម!";
  }

  async function insertCleanMergedText(rawText) {
    const merged = VthoeurnOoxml.mergePdfBrokenLinesText(rawText, true);
    const finalTxt = merged.split("\n").map(ln => VthoeurnOoxml.segmentKhmerText(ln)).join("\r");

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
      if (shapes.length === 0) throw new Error("រកមិនឃើញ TextBox លើ Slide នេះទេ");
      for (const sh of shapes) {
        const tr = sh.textFrame.textRange;
        const orig = tr.text || "";
        if (!orig.trim()) continue;
        const merged = VthoeurnOoxml.mergePdfBrokenLinesText(orig, false);
        tr.text = merged.split("\n").map(ln => VthoeurnOoxml.segmentKhmerText(ln)).join("\r");
        tr.paragraphFormat.horizontalAlignment = PowerPoint.ParagraphHorizontalAlignment.justify;
        count++;
      }
      await context.sync();
    });
    return "បានតភ្ជាប់បន្ទាត់ដាច់លើ " + count + " ប្រអប់អក្សររួចរាល់";
  }

  async function runMathConvert(allOnSlide) {
    let total = 0;
    await PowerPoint.run(async (context) => {
      const shapes = await collectTextShapes(context, allOnSlide);
      for (const sh of shapes) {
        const tr = sh.textFrame.textRange;
        const res = convertLatexSpansInText(tr.text || "");
        if (res.count > 0) {
          tr.text = res.text;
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
      if (shapes.length === 0) throw new Error("សូមជ្រើសរើស TextBox ជាមុនសិន");
      for (const sh of shapes) {
        const f = sh.textFrame.textRange.font;
        f.name = level <= 2 ? "Khmer OS Muol Light" : "Khmer OS Siemreap";
        f.size = sizes[level] || 14;
        f.color = colors[level] || "#1E293B";
        f.bold = level <= 4;
      }
      await context.sync();
    });
    return level <= 4 ? "បានកំណត់កម្រិតចំណងជើង H" + level + " រួចរាល់" : "បានប្តូរទៅជា Body Text រួចរាល់";
  }

  async function runListHelper(mode) {
    await PowerPoint.run(async (context) => {
      const shapes = await collectTextShapes(context, false);
      if (shapes.length === 0) throw new Error("សូមជ្រើសរើស TextBox ជាមុនសិន");
      for (const sh of shapes) {
        const tr = sh.textFrame.textRange;
        if (mode === "restart") {
          const lines = (tr.text || "").split(/\r?\n|\r/).map(s => s.replace(/^\s*(\d+[\.\)]\s*|•\s*)/, "").trim()).filter(Boolean);
          tr.text = lines.map((ln, idx) => (idx + 1) + ". " + ln).join("\r");
        } else {
          try {
            tr.paragraphFormat.bulletFormat.visible = true;
          } catch (e) {
            const lines = (tr.text || "").split(/\r?\n|\r/).map(s => s.trim()).filter(Boolean);
            tr.text = lines.map(ln => ln.startsWith("•") ? ln : "• " + ln).join("\r");
          }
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

      const slides = context.presentation.slides;
      slides.load("items");
      await context.sync();
      for (let i = 1; i < slides.items.length; i++) {
        const sl = slides.items[i];
        const label = fmt === "lowerRoman" ? toRoman(i) : String(i);
        const tb = sl.shapes.addTextBox(label, { left: 860, top: 495, width: 70, height: 30 });
        tb.textFrame.textRange.font.name = "Times New Roman";
        tb.textFrame.textRange.font.size = 12;
        tb.textFrame.textRange.font.color = "#475569";
        tb.textFrame.textRange.paragraphFormat.horizontalAlignment = PowerPoint.ParagraphHorizontalAlignment.right;
      }
      await context.sync();
    });
    return fmt === "none" ? "បានលុបលេខ Slide បច្ចុប្បន្នរួចរាល់" : "បានដាក់លេខ Slide (" + (fmt === "lowerRoman" ? "i, ii" : "1, 2") + ") លើកលែងគម្រប!";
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
              cell.fill.setSolidColor(r < hdrRows ? "#183E76" : (r % 2 === 1 ? "#F8FAFC" : "#FFFFFF"));
              cell.textFrame.textRange.font.name = "Khmer OS Siemreap";
              cell.textFrame.textRange.font.color = r < hdrRows ? "#FFFFFF" : "#1E293B";
              cell.textFrame.textRange.font.bold = r < hdrRows;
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
        const tr = sh.textFrame.textRange;
        const hasKh = /[\u1780-\u17FF]/.test(tr.text || "");
        tr.font.name = hasKh ? opts.khFont : opts.enFont;
        tr.font.size = hasKh ? opts.khSize : opts.enSize;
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


// === VTHOEURN_AUTO_SLIDE_MAC_FALLBACK_V30 ===
if (typeof window !== "undefined" && !window.VthoeurnAutoSlideMac) {
/* global Office, PowerPoint, VthoeurnKhmerTemplates, VthoeurnChartEditor */
(function (global) {
  "use strict";

  const CLEAN_ICONS = ["\u2605", "\u2713", "\u25C6", "\u25CE", "\u279C", "\u2726", "\u2756", "\u25B6"];
  const RX_HEADING_PREFIX = /^(#{1,4}\s+|ជំពូកទី?\s*[០-៩0-9]+[\s:\u17D6.\-]*|ផ្នែកទី?\s*[០-៩0-9]+[\s:\u17D6.\-]*|CHAPTER\s+\d+[\s:.\-]*|PART\s+\d+[\s:.\-]*|[IVX]+\.\s+|[០-៩]+\.\s+|[0-9]+[.)]\s+)/i;
  const RX_BULLET_PREFIX = /^([\u2022\u25CF\u25CB\u25AA\u25A0\u2713\u2714\u2605\u25C6\-*+>])\s+/;
  const RX_NUMBER_METRIC = /(\d+(?:[.,]\d+)?\s*(?:%|\$|USD|KHR|លាន|ពាន់|រយ|ដុល្លារ|ភាគរយ|x|X|K|M|B)|[០-៩]+(?:[.,][០-៩]+)?\s*(?:%|ភាគរយ|លាន|ពាន់|នាក់|ឆ្នាំ))/gi;
  const RX_YEAR_OR_QUARTER = /(?:20[1-3][0-9]|២០[១-៣][០-៩]|Q[1-4]|ត្រីមាសទី?\s*[១-៤1-4]|ឆ្នាំ\s*[២2][០0]|ដំណាក់កាលទី?\s*[១-៩1-9]|Phase\s*\d+)/gi;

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
      acc: "#0E9F7E",
      accSoft: "#E0F2FE",
      acc2: "#D97706",
      titleLt: "#0F294A",
      pat: 0,
      pal5: ["0F294A", "0E9F7E", "1D4ED8", "D97706", "7C3AED"]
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
      { id: "st_76", cat: "kbach", label: "៧៦. ក្បាច់ភ្ញីពេជ្រមាស-ភ្លុក (Kbach Diamond Ivory)", dk: "#5C3D18", dk2: "#38230B", lt: "#FFFDF8", acc: "#C99A2E", accSoft: "#ECD07E", acc2: "#102A54", titleLt: "#5C3D18", pat: 0, tex: 1 }
    ];
  }

  function detectDomainAndTheme(fullText, themeChoice) {
    const choice = String(themeChoice || "auto").trim().toLowerCase();
    const low = String(fullText || "").toLowerCase();

    const sAdmin = countKeywords(low, ["ច្បាប់", "រដ្ឋបាល", "ក្រសួង", "គោលនយោបាយ", "រដ្ឋាភិបាល", "ព្រះរាជក្រឹត្យ", "នីតិ", "តុលាការ", "សាធារណៈ", "អភិបាលកិច្ច", "law", "legal", "government", "policy", "ministry", "public", "administration", "regulation"]);
    const sEcon = countKeywords(low, ["សេដ្ឋកិច្ច", "អាជីវកម្ម", "ទីផ្សារ", "ហិរញ្ញវត្ថុ", "ធនាគារ", "ប្រាក់ចំណូល", "ចំណាយ", "វិនិយោគ", "ពាណិជ្ជកម្ម", "អតិថិជន", "គ្រប់គ្រង", "ធុរកិច្ច", "យុទ្ធសាស្ត្រ", "business", "finance", "market", "economy", "bank", "revenue", "profit", "sales", "strategy", "management", "kpi"]);
    const sAcad = countKeywords(low, ["ស្រាវជ្រាវ", "សារណា", "សាកលវិទ្យាល័យ", "និស្សិត", "អប់រំ", "វិទ្យាសាស្ត្រ", "សម្មតិកម្ម", "វិធីសាស្ត្រ", "លទ្ធផលសិក្សា", "សន្និដ្ឋាន", "បរិស្ថាន", "សុខាភិបាល", "វេជ្ជសាស្ត្រ", "thesis", "research", "study", "academic", "education", "university", "science", "hypothesis", "methodology", "health", "medical"]);
    const sTech = countKeywords(low, ["បច្ចេកវិទ្យា", "ឌីជីថល", "ប្រព័ន្ធ", "កម្មវិធី", "ទិន្នន័យ", "បញ្ញាសិប្បនិម្មិត", "អ៊ីនធឺណិត", "សុវត្ថិភាព", "ស្វ័យប្រវត្តិ", "កុំព្យូទ័រ", "software", "digital", "system", "data", "ai", "artificial intelligence", "cloud", "app", "network", "cyber", "automation", "technology", "algorithm"]);
    const sRoyal = countKeywords(low, ["វប្បធម៌", "ប្រពៃណី", "ប្រវត្តិសាស្ត្រ", "អង្គរ", "ប្រាសាទ", "សិល្បៈ", "ទេសចរណ៍", "បេតិកភណ្ឌ", "ព្រះពុទ្ធ", "សាសនា", "culture", "heritage", "angkor", "history", "tourism", "art", "tradition", "temple", "khmer"]);

    let domainKey = "econ";
    let domainKh = "សេដ្ឋកិច្ច & គ្រប់គ្រងអាជីវកម្ម";
    let domainEn = "Economics & Business";
    let bestScore = sEcon;

    if (sAdmin > bestScore) { bestScore = sAdmin; domainKey = "admin"; domainKh = "រដ្ឋបាល & ច្បាប់"; domainEn = "Administration & Law"; }
    if (sAcad > bestScore) { bestScore = sAcad; domainKey = "acad"; domainKh = "សិក្សា & ស្រាវជ្រាវ"; domainEn = "Academic & Research"; }
    if (sTech > bestScore) { bestScore = sTech; domainKey = "tech"; domainKh = "បច្ចេកវិទ្យា & ឌីជីថល"; domainEn = "Technology & Digital"; }
    if (sRoyal > bestScore) { bestScore = sRoyal; domainKey = "royal"; domainKh = "វប្បធម៌ & បេតិកភណ្ឌ"; domainEn = "Culture & Heritage"; }

    if (choice === "custom") {
      return { domainKey, domainKh, domainEn, isCustom: true, spec: buildCustomModernTheme() };
    }

    const targetCat = (choice && choice !== "auto") ? choice : (bestScore === 0 ? "custom" : domainKey);
    if (targetCat === "custom") {
      return { domainKey, domainKh, domainEn, isCustom: true, spec: buildCustomModernTheme() };
    }

    const catalog = getCatalogThemes();
    const candidates = catalog.filter((t) => t.cat === targetCat);
    let chosen = null;
    if (candidates.length > 0) {
      let hash = 0;
      const sample = low.slice(0, 120);
      for (let i = 0; i < sample.length; i++) hash = ((hash * 31) + sample.charCodeAt(i)) & 0x7fffffff;
      chosen = candidates[hash % candidates.length];
    }
    if (!chosen) chosen = catalog[15] || catalog[0] || buildCustomModernTheme();

    // Ensure rich 5-color palette on spec
    const dk = stripHash(chosen.dk, "102A54");
    const dk2 = stripHash(chosen.dk2, "091A36");
    const acc = stripHash(chosen.acc, "D4A024");
    const acc2 = stripHash(chosen.acc2 || (chosen.cat === "tech" ? "1F6E4A" : "0E7C66"), "0E7C66");
    const titleLt = stripHash(chosen.titleLt || chosen.dk, "102A54");
    const spec = Object.assign({}, chosen, {
      acc2: "#" + acc2,
      pal5: chosen.pal5 && chosen.pal5.length >= 4 ? chosen.pal5 : [dk2, dk, acc, acc2, titleLt]
    });
    return { domainKey, domainKh, domainEn, isCustom: false, spec };
  }

  function isLikelyHeading(line, nextLine) {
    if (!line || !line.trim()) return false;
    if (line.length > 105) return false;
    if (line.charAt(0) === "#") return true;
    if (line.endsWith(":") || line.endsWith("៖")) return line.length <= 88;
    if (RX_HEADING_PREFIX.test(line)) {
      if (line.endsWith("។") || line.endsWith(".")) return false;
      if (line.length <= 76) return true;
    }
    const endsSentence = /[។.!?]$/.test(line);
    if (!endsSentence && line.length <= 62 && nextLine && (RX_BULLET_PREFIX.test(nextLine) || nextLine.length > line.length * 1.4)) {
      return true;
    }
    return false;
  }

  function extractShortHeadingFromProse(text, idx) {
    let colon = text.indexOf("៖");
    if (colon < 0) colon = text.indexOf(":");
    if (colon > 4 && colon <= 55) return text.slice(0, colon).trim();
    const words = text.split(/\s+/).filter(Boolean);
    if (words.length >= 2) {
      const take = words.slice(0, Math.min(5, words.length)).join(" ");
      if (take.length <= 56) return take;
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

  function parseSectionsZeroLoss(rawText) {
    const cleaned = String(rawText || "").replace(/\r\n/g, "\n").replace(/\r/g, "\n").trim();
    if (!cleaned) {
      return {
        detectedTitle: "បទបង្ហាញប្រធានបទ",
        sections: [{ heading: "សេចក្តីផ្តើម", points: ["សូមបញ្ចូលអត្ថបទ ឬ Copy/Paste ខ្លឹមសារដើម្បីបង្កើតស្លាយស្វ័យប្រវត្តិ។"] }]
      };
    }

    const lines = cleaned.split("\n").map((l) => l.trim()).filter(Boolean);
    let detectedTitle = "";
    let startIdx = 0;
    if (lines.length >= 2 && lines[0].length <= 92 && !RX_BULLET_PREFIX.test(lines[0])) {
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
      const isHead = !isBullet && isLikelyHeading(ln, nextLn);

      if (isHead) {
        let h = ln.replace(RX_HEADING_PREFIX, "").trim().replace(/[:៖]+$/, "");
        if (!h) h = ln;
        cur = { heading: h, points: [] };
        sections.push(cur);
      } else {
        const pt = isBullet ? ln.replace(RX_BULLET_PREFIX, "").trim() : ln;
        if (!cur) {
          cur = { heading: extractShortHeadingFromProse(pt, sections.length + 1), points: [] };
          sections.push(cur);
        }
        if (pt.length > 240) {
          const chunks = splitLongProsePreservingAll(pt, 185);
          for (let c = 0; c < chunks.length; c++) cur.points.push(chunks[c]);
        } else {
          cur.points.push(pt);
        }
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
        if (curBatch.length > 0 && (curBatch.length >= 5 || (curChars + pt.length > 520 && curBatch.length >= 2))) {
          batches.push(curBatch);
          curBatch = [];
          curChars = 0;
        }
        curBatch.push(pt);
        curChars += pt.length;
      }
      if (curBatch.length > 0) batches.push(curBatch);

      for (let b = 0; b < batches.length; b++) {
        const title = batches.length > 1 ? (s.heading + " (" + (b + 1) + "/" + batches.length + ")") : s.heading;
        paginated.push({ heading: title, points: batches[b], visual: "icon_cards", visualBadge: "CARDS" });
      }
    }

    if (!detectedTitle && paginated.length > 0) detectedTitle = paginated[0].heading;
    return { detectedTitle, sections: paginated };
  }

  function classifySlideVisual(sec, idx, prev, allowSmart) {
    if (!allowSmart) return "split_narrative";
    const all = (sec.heading + " " + sec.points.join(" ")).toLowerCase();
    const n = sec.points.length;

    const timeHits = (all.match(RX_YEAR_OR_QUARTER) || []).length;
    const timeKw = countKeywords(all, ["កាលវិភាគ", "ផែនការ", "ដំណាក់កាល", "ប្រវត្តិ", "timeline", "roadmap", "milestone", "schedule", "quarter", "ត្រីមាស"]) > 0;
    if (((timeHits >= 2 && timeKw) || timeHits >= 3) && n >= 2 && n <= 5 && prev !== "timeline") {
      return "timeline";
    }

    const metricHits = (all.match(RX_NUMBER_METRIC) || []).length;
    const kpiKw = countKeywords(all, ["លទ្ធផល", "ស្ថិតិ", "កំណើន", "ភាគរយ", "ចំណូល", "kpi", "growth", "metric", "result", "revenue", "rate"]) > 0;
    if ((metricHits >= 2 && n >= 2 && n <= 5) || (metricHits >= 1 && kpiKw && n <= 4)) {
      return "kpi_dashboard";
    }

    const compKw = countKeywords(all, ["ប្រៀបធៀប", "គុណសម្បត្តិ", "គុណវិបត្តិ", "បញ្ហា", "ដំណោះស្រាយ", "មុន", "ក្រោយ", "vs", "compare", "pros", "cons", "problem", "solution", "before", "after", "advantage", "disadvantage"]) >= 1;
    if (compKw && n >= 2 && prev !== "comparison_2col") {
      return "comparison_2col";
    }

    const procKw = countKeywords(all, ["ជំហាន", "ដំណើរការ", "វិធីសាស្ត្រ", "លំហូរ", "របៀប", "អនុវត្ត", "step", "process", "workflow", "method", "procedure", "pipeline", "stage"]) > 0;
    if (procKw && n >= 2 && n <= 5 && prev !== "process_flow") {
      return "process_flow";
    }

    const matKw = countKeywords(all, ["swot", "ចំណុចខ្លាំង", "ចំណុចខ្សោយ", "ឱកាស", "ការគំរាមកំហែង", "សសរស្តម្ភ", "matrix", "pillar"]) > 0;
    if ((matKw || n === 4) && n >= 3 && n <= 4 && prev !== "matrix_2x2") {
      return "matrix_2x2";
    }

    if (n >= 2 && n <= 4 && prev !== "icon_cards") {
      return "icon_cards";
    }

    const cycle = ["split_narrative", "icon_cards", "process_flow", "matrix_2x2"];
    let pick = cycle[idx % cycle.length];
    if (prev && pick === prev) pick = cycle[(idx + 1) % cycle.length];
    if (pick === "matrix_2x2" && n < 3) pick = "split_narrative";
    return pick;
  }

  function badgeForVisual(v) {
    switch (v) {
      case "process_flow": return "FLOWCHART";
      case "timeline": return "TIMELINE";
      case "kpi_dashboard": return "KPI DATA";
      case "comparison_2col": return "COMPARE";
      case "matrix_2x2": return "MATRIX 2×2";
      case "icon_cards": return "CARDS";
      default: return "INSIGHTS";
    }
  }

  function analyzeAndPlan(opts) {
    const o = opts || {};
    const parsed = parseSectionsZeroLoss(o.rawText || "");
    const title = (o.title || "").trim() || parsed.detectedTitle || "បទបង្ហាញប្រធានបទ";
    const fullText = title + " " + (o.subtitle || "") + " " + (o.rawText || "");
    const det = detectDomainAndTheme(fullText, o.themeChoice || "auto");
    const allowSmart = o.smartDiagrams !== false;

    let prev = null;
    for (let i = 0; i < parsed.sections.length; i++) {
      const v = classifySlideVisual(parsed.sections[i], i, prev, allowSmart);
      parsed.sections[i].visual = v;
      parsed.sections[i].visualBadge = badgeForVisual(v);
      prev = v;
    }

    const incCov = o.includeCover !== false;
    const incAg = o.includeAgenda !== false && parsed.sections.length >= 2;
    const incSum = o.includeSummary !== false;
    const total = parsed.sections.length + (incCov ? 1 : 0) + (incAg ? 1 : 0) + (incSum ? 1 : 0);

    return {
      presentationTitle: title,
      subtitle: (o.subtitle || "").trim() || (det.domainKh + " • " + det.domainEn),
      domainKey: det.domainKey,
      domainLabelKh: det.domainKh,
      domainLabelEn: det.domainEn,
      matchedTemplateId: det.spec.id,
      isCustomDesign: det.isCustom,
      themeSpec: det.spec,
      sections: parsed.sections,
      estimatedTotalSlides: total
    };
  }

  // ==================== LOGO PARSER (DATA URL -> BYTES + EXACT ASPECT RATIO) ====================

  function decodeBase64ToBytes(b64) {
    if (typeof Buffer !== "undefined") {
      return new Uint8Array(Buffer.from(b64, "base64"));
    }
    const bin = atob(b64);
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  }

  function sniffImageDimensions(bytes, ext) {
    if (!bytes || bytes.length < 24) return { w: 1, h: 1 };
    // PNG IHDR at bytes 16..23
    if (ext === "png" && bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4E && bytes[3] === 0x47) {
      const w = ((bytes[16] << 24) | (bytes[17] << 16) | (bytes[18] << 8) | bytes[19]) >>> 0;
      const h = ((bytes[20] << 24) | (bytes[21] << 16) | (bytes[22] << 8) | bytes[23]) >>> 0;
      if (w > 0 && h > 0) return { w, h };
    }
    // JPEG SOF0/SOF2 markers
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

  function parseLogoPayload(opts) {
    const raw = (opts && opts.logoDataUrl) ? String(opts.logoDataUrl).trim() : "";
    if (!raw) return null;
    const m = /^data:image\/(png|jpeg|jpg);base64,([A-Za-z0-9+/=\s]+)$/i.exec(raw);
    if (!m) return null;
    const ext = m[1].toLowerCase() === "png" ? "png" : "jpg";
    const bytes = decodeBase64ToBytes(m[2].replace(/\s+/g, ""));
    if (!bytes || bytes.length < 32) return null;
    const dims = (opts.logoWidth > 0 && opts.logoHeight > 0)
      ? { w: Number(opts.logoWidth), h: Number(opts.logoHeight) }
      : sniffImageDimensions(bytes, ext);
    return { ext, bytes, width: dims.w, height: dims.h };
  }

  // ==================== DRAWINGML SHAPE HELPERS (ZERO-CLIPPING, STRICT NO-AUTOFIT) ====================

  function splitPointTitleBody(pt) {
    const s = String(pt || "");
    let sep = s.indexOf("៖");
    if (sep < 0) sep = s.indexOf(":");
    if (sep > 2 && sep <= 48 && sep < s.length - 2) {
      return { head: s.slice(0, sep).trim(), body: s.slice(sep + 1).trim() };
    }
    let dash = s.indexOf(" — ");
    if (dash < 0) dash = s.indexOf(" - ");
    if (dash > 2 && dash <= 44 && dash < s.length - 4) {
      return { head: s.slice(0, dash).trim(), body: s.slice(dash + 3).trim() };
    }
    return { head: "", body: s };
  }

  function autoFitBodySize(txt, maxSz, minSz, softChars) {
    if (!txt) return maxSz;
    const len = txt.length;
    if (len <= softChars) return maxSz;
    const ratio = softChars / len;
    let sz = maxSz * (0.55 + 0.45 * ratio);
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
    return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${escXml(name)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${ptE(x)}" y="${ptE(y)}"/><a:ext cx="${ptPosE(w)}" cy="${ptPosE(h)}"/></a:xfrm><a:prstGeom prst="${prst}">${avLst}</a:prstGeom>${fillXml}${lnXml}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="km-KH"/></a:p></p:txBody></p:sp>`;
  }

  function pTextBoxXml(id, name, x, y, w, h, text, font, szPt, colorHex, align, bold, vAnchor, spcAftPt) {
    const col = stripHash(colorHex, "1E293B");
    const sz = Math.max(700, Math.round(szPt * 100));
    const anchor = vAnchor === "ctr" ? "ctr" : (vAnchor === "b" ? "b" : "t");
    const spcAft = Math.round((spcAftPt != null ? spcAftPt : 2) * 100);
    const lines = String(text == null ? "" : text).replace(/\r\n/g, "\n").replace(/\r/g, "\n").split("\n");
    const pXml = lines.map((ln) => {
      if (!ln) {
        return `<a:p><a:pPr algn="${align || "l"}"><a:spcAft><a:spcPts val="${spcAft}"/></a:spcAft></a:pPr><a:endParaRPr lang="km-KH" sz="${sz}"/></a:p>`;
      }
      return `<a:p><a:pPr algn="${align || "l"}"><a:spcAft><a:spcPts val="${spcAft}"/></a:spcAft></a:pPr><a:r><a:rPr lang="km-KH" sz="${sz}"${bold ? ' b="1"' : ''}><a:solidFill><a:srgbClr val="${col}"/></a:solidFill><a:latin typeface="${escXml(font)}"/><a:ea typeface="${escXml(font)}"/><a:cs typeface="${escXml(font)}"/></a:rPr><a:t>${escXml(ln)}</a:t></a:r></a:p>`;
    }).join("");
    return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${escXml(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${ptE(x)}" y="${ptE(y)}"/><a:ext cx="${ptPosE(w)}" cy="${ptPosE(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr wrap="square" anchor="${anchor}" lIns="50800" tIns="38100" rIns="50800" bIns="38100"><a:noAutofit/></a:bodyPr><a:lstStyle/>${pXml}</p:txBody></p:sp>`;
  }

  function pIconCircleXml(id, name, cx, cy, diam, bgHex, txtHex, glyph) {
    const bg = stripHash(bgHex);
    const fg = stripHash(txtHex, "FFFFFF");
    const sz = Math.max(800, Math.round(diam * 0.46 * 100));
    return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${escXml(name)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${ptE(cx)}" y="${ptE(cy)}"/><a:ext cx="${ptPosE(diam)}" cy="${ptPosE(diam)}"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${bg}"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr wrap="none" anchor="ctr" lIns="0" tIns="0" rIns="0" bIns="0"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="${sz}" b="1"><a:solidFill><a:srgbClr val="${fg}"/></a:solidFill><a:latin typeface="Segoe UI Symbol"/><a:cs typeface="Segoe UI Symbol"/></a:rPr><a:t>${escXml(glyph)}</a:t></a:r></a:p></p:txBody></p:sp>`;
  }

  function pLogoPicXml(id, name, rId, logo, boxX, boxY, maxW, maxH, rightAlign) {
    if (!logo) return "";
    const ratio = Math.min(maxW / Math.max(1, logo.width), maxH / Math.max(1, logo.height));
    const imgW = logo.width * ratio;
    const imgH = logo.height * ratio;
    const px = rightAlign ? (boxX + maxW - imgW) : (boxX + (maxW - imgW) / 2);
    const py = boxY + (maxH - imgH) / 2;
    return `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="${escXml(name)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="${ptE(px)}" y="${ptE(py)}"/><a:ext cx="${ptPosE(imgW)}" cy="${ptPosE(imgH)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
  }

  // ==================== FULL DECK PPTX BUILDER (16:9 WIDESCREEN) ====================

  function buildAutoSlideDeckPptxBase64(opts) {
    const o = opts || {};
    const plan = analyzeAndPlan(o);
    const spec = plan.themeSpec;
    const logo = parseLogoPayload(o);
    const W = 960, H = 540;
    const headFont = "Khmer OS Muol Light";
    const bodyFont = "Khmer OS Siemreap";

    const dk = stripHash(spec.dk, "102A54");
    const dk2 = stripHash(spec.dk2, "091A36");
    const lt = stripHash(spec.lt, "F8FAFC");
    const acc = stripHash(spec.acc, "D4A024");
    const acc2 = stripHash(spec.acc2 || "0E7C66", "0E7C66");
    const titleLt = stripHash(spec.titleLt || spec.dk, "102A54");
    const bodyHex = "1E293B";
    const whiteHex = "FFFFFF";
    const mutedHex = "64748B";
    const borderHex = "D8E2EE";
    const pal = (spec.pal5 && spec.pal5.length >= 4) ? spec.pal5.map((c) => stripHash(c)) : [dk2, dk, acc, acc2, titleLt];

    // Render Khmer Hol/Kbach background JPEGs when canvas is available in browser/Mac PowerPoint
    let covJpg = null;
    let cntJpg = null;
    if (!plan.isCustomDesign && typeof document !== "undefined" && global.VthoeurnKhmerTemplates && typeof global.VthoeurnKhmerTemplates.renderSlideBgJpegBytes === "function") {
      try {
        covJpg = global.VthoeurnKhmerTemplates.renderSlideBgJpegBytes(spec, true);
        cntJpg = global.VthoeurnKhmerTemplates.renderSlideBgJpegBytes(spec, false);
      } catch (e) {
        covJpg = null; cntJpg = null;
      }
    }
    const useBgImages = !!(covJpg && cntJpg);

    const grpSpPrXml = `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`;
    const slides = [];
    const layoutSummaryList = [];
    let pageNum = 0;

    function pushSlide(shapesXml, isDarkBg, hasLogoOnSlide) {
      const bgXml = useBgImages
        ? `<p:bg><p:bgPr><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>`
        : `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="${isDarkBg ? dk : lt}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`;

      let rels = `  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>\n`;
      if (useBgImages) {
        rels += `  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${isDarkBg ? "cover_hol.jpg" : "content_hol.jpg"}"/>\n`;
      }
      if (hasLogoOnSlide && logo) {
        rels += `  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/user_logo.${logo.ext}"/>\n`;
      }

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

    function drawHeaderFooterChrome(nextId, title, badgeTxt, curPage) {
      let sh = "";
      sh += pShapeXml(nextId(), "AS_HDR_BAR", "rect", 0, 0, W, 68, dk, 96, null, 0);
      sh += pShapeXml(nextId(), "AS_HDR_ACC", "rect", 0, 68, W, 3.5, acc, 100, null, 0);

      sh += pShapeXml(nextId(), "AS_BADGE", "roundRect", 34, 18, 86, 28, acc, 100, null, 0, 0.45);
      sh += pTextBoxXml(nextId(), "AS_BADGE_T", 34, 18, 86, 28, badgeTxt, "Segoe UI", 9.5, dk, "ctr", true, "ctr", 0);

      const maxTitleW = logo ? (W - 214) : (W - 154);
      const hSz = autoFitBodySize(title, 20, 14.5, 44);
      sh += pTextBoxXml(nextId(), "AS_TITLE", 130, 10, maxTitleW, 48, title, headFont, hSz, whiteHex, "l", false, "ctr", 0);

      if (logo) {
        sh += pLogoPicXml(nextId(), "AS_MINI_LOGO", "rId3", logo, W - 74, 10, 48, 48, true);
      }

      sh += pShapeXml(nextId(), "AS_FTR_LN", "rect", 34, H - 30, W - 68, 1, borderHex, 100, null, 0);
      let ftrTxt = ((o.organization || "").trim() || plan.presentationTitle) + "  •  " + plan.presentationTitle;
      if (ftrTxt.length > 76) ftrTxt = ftrTxt.slice(0, 74) + "...";
      sh += pTextBoxXml(nextId(), "AS_FTR_L", 34, H - 27, W - 140, 20, ftrTxt, bodyFont, 9.5, mutedHex, "l", false, "ctr", 0);
      sh += pTextBoxXml(nextId(), "AS_FTR_PG", W - 84, H - 27, 50, 20, String(curPage), "Segoe UI", 10, titleLt, "r", true, "ctr", 0);
      return sh;
    }

    // ==================== 1. EXECUTIVE TITLE COVER SLIDE ====================
    if (o.includeCover !== false) {
      pageNum++;
      let sid = 2;
      const nextId = () => sid++;
      let sh = "";

      if (plan.isCustomDesign) {
        sh += pShapeXml(nextId(), "AS_COV_SIDE", "rect", 0, 0, W * 0.03, H, acc, 100, null, 0);
        sh += pShapeXml(nextId(), "AS_COV_GLOW", "ellipse", W * 0.62, -120, 440, 440, dk2, 65, null, 0);
        sh += pShapeXml(nextId(), "AS_COV_BAR", "rect", 60, H * 0.72, 180, 4, acc, 100, null, 0);
      } else {
        sh += pShapeXml(nextId(), "AS_COV_GLASS", "roundRect", 52, 64, W - 104, H - 128, dk, 76, acc, 1.5, 0.05);
      }

      if (logo) {
        sh += pLogoPicXml(nextId(), "AS_COV_LOGO", "rId3", logo, W - 188, 82, 114, 114, true);
      }

      const org = (o.organization || "").trim() || "E.C.THOEURN-Q-FORMAT";
      const pillW = Math.min(460, Math.max(220, org.length * 9.5 + 36));
      sh += pShapeXml(nextId(), "AS_COV_ORG", "roundRect", 76, 88, pillW, 32, acc, 88, acc, 1.2, 0.45);
      sh += pTextBoxXml(nextId(), "AS_COV_ORG_T", 86, 90, pillW - 20, 28, org, bodyFont, 11.5, whiteHex, "l", true, "ctr", 0);

      const titleW = logo ? (W - 290) : (W - 156);
      const titleSz = autoFitBodySize(plan.presentationTitle, 30, 20, 42);
      sh += pTextBoxXml(nextId(), "AS_COV_TITLE", 76, 148, titleW, 138, plan.presentationTitle, headFont, titleSz, whiteHex, "l", false, "ctr", 2);

      sh += pShapeXml(nextId(), "AS_COV_DIV", "rect", 76, 298, 150, 4, acc, 100, null, 0);
      sh += pTextBoxXml(nextId(), "AS_COV_SUB", 76, 314, W - 160, 64, plan.subtitle, bodyFont, 15, "E2E8F0", "l", false, "t", 2);

      let metaLine = "";
      if ((o.presenter || "").trim()) metaLine += "រៀបរៀងដោយ៖ " + o.presenter.trim();
      if ((o.dateText || "").trim()) metaLine += (metaLine ? "    •    " : "") + o.dateText.trim();
      if (!metaLine) metaLine = plan.domainLabelKh + "   •   " + new Date().getFullYear();
      sh += pTextBoxXml(nextId(), "AS_COV_META", 76, H - 118, W - 156, 36, metaLine, bodyFont, 12.5, acc, "l", false, "ctr", 0);

      pushSlide(sh, true, !!logo);
    }

    // ==================== 2. AGENDA SLIDE ====================
    if (o.includeAgenda !== false && plan.sections.length >= 2) {
      pageNum++;
      let sid = 2;
      const nextId = () => sid++;
      let sh = drawHeaderFooterChrome(nextId, "មាតិកាបទបង្ហាញ (Agenda)", "AGENDA", pageNum);

      const showN = Math.min(8, plan.sections.length);
      const cols = showN <= 4 ? 1 : 2;
      const rows = Math.ceil(showN / cols);
      const areaX = 48, areaY = 96, areaW = W - 96, areaH = H - 148;
      const gapX = 24, gapY = 14;
      const cardW = (areaW - (cols - 1) * gapX) / cols;
      const cardH = Math.min(78, (areaH - (rows - 1) * gapY) / rows);

      for (let i = 0; i < showN; i++) {
        const col = cols === 1 ? 0 : Math.floor(i / rows);
        const row = cols === 1 ? i : (i % rows);
        const cx = areaX + col * (cardW + gapX);
        const cy = areaY + row * (cardH + gapY);
        const cHex = pal[i % pal.length];
        const badgeW = cols === 1 ? 92 : 74;

        sh += pShapeXml(nextId(), "AS_AG_C" + i, "roundRect", cx, cy, cardW, cardH, whiteHex, 100, borderHex, 1, 0.14);
        sh += pShapeXml(nextId(), "AS_AG_L" + i, "rect", cx, cy + 8, 6, cardH - 16, cHex, 100, null, 0);
        sh += pIconCircleXml(nextId(), "AS_AG_N" + i, cx + 18, cy + (cardH - 36) / 2, 36, cHex, whiteHex, String(i + 1).padStart(2, "0"));
        sh += pTextBoxXml(nextId(), "AS_AG_T" + i, cx + 64, cy + 6, cardW - 76 - badgeW - 12, cardH - 12, plan.sections[i].heading, bodyFont, autoFitBodySize(plan.sections[i].heading, 13.5, 10.5, 44), titleLt, "l", true, "ctr", 0);
        sh += pShapeXml(nextId(), "AS_AG_B" + i, "roundRect", cx + cardW - badgeW - 14, cy + (cardH - 24) / 2, badgeW, 24, cHex, 14, cHex, 0.8, 0.45);
        sh += pTextBoxXml(nextId(), "AS_AG_BT" + i, cx + cardW - badgeW - 14, cy + (cardH - 24) / 2, badgeW, 24, plan.sections[i].visualBadge, "Segoe UI", 8.5, cHex, "ctr", true, "ctr", 0);
      }

      pushSlide(sh, false, !!logo);
    }

    // ==================== 3. SEMANTIC VISUAL CONTENT SLIDES ====================
    for (let si = 0; si < plan.sections.length; si++) {
      const sec = plan.sections[si];
      pageNum++;
      let sid = 2;
      const nextId = () => sid++;
      layoutSummaryList.push(sec.visualBadge);
      let sh = drawHeaderFooterChrome(nextId, sec.heading, sec.visualBadge, pageNum);

      const x0 = 40, y0 = 92, aW = W - 80, aH = H - 140;
      const n = sec.points.length;

      if (sec.visual === "process_flow" && n >= 2) {
        const cnt = Math.min(5, n);
        const arrowW = 24;
        const cardW = (aW - (cnt - 1) * (arrowW + 8)) / cnt;
        const cardH = Math.min(320, aH - 20);
        const cy = y0 + (aH - cardH) / 2;

        for (let i = 0; i < cnt; i++) {
          const cx = x0 + i * (cardW + arrowW + 8);
          const cHex = pal[i % pal.length];
          sh += pShapeXml(nextId(), "AS_PF_C" + i, "roundRect", cx, cy + 22, cardW, cardH - 22, whiteHex, 100, borderHex, 1.2, 0.08);
          sh += pShapeXml(nextId(), "AS_PF_T" + i, "rect", cx + 8, cy + 22, cardW - 16, 6, cHex, 100, null, 0);
          sh += pIconCircleXml(nextId(), "AS_PF_N" + i, cx + (cardW - 44) / 2, cy, 44, cHex, whiteHex, String(i + 1));

          const sp = splitPointTitleBody(sec.points[i]);
          if (sp.head) {
            sh += pTextBoxXml(nextId(), "AS_PF_H" + i, cx + 10, cy + 52, cardW - 20, 44, sp.head, headFont, autoFitBodySize(sp.head, 12.5, 10, 26), cHex, "ctr", false, "ctr", 0);
            sh += pTextBoxXml(nextId(), "AS_PF_B" + i, cx + 10, cy + 98, cardW - 20, cardH - 110, sp.body, bodyFont, autoFitBodySize(sp.body, 12, 9.5, 110), bodyHex, "l", false, "t", 2);
          } else {
            sh += pTextBoxXml(nextId(), "AS_PF_B" + i, cx + 10, cy + 58, cardW - 20, cardH - 72, sec.points[i], bodyFont, autoFitBodySize(sec.points[i], 12.5, 9.5, 125), bodyHex, "ctr", false, "t", 2);
          }
          if (i < cnt - 1) {
            sh += pShapeXml(nextId(), "AS_PF_A" + i, "rightArrow", cx + cardW + 4, cy + cardH / 2 - 10, arrowW, 20, acc, 100, null, 0);
          }
        }
      } else if (sec.visual === "timeline" && n >= 2) {
        const cnt = Math.min(5, n);
        const midY = y0 + aH / 2;
        sh += pShapeXml(nextId(), "AS_TL_RAIL", "rect", x0 + 20, midY - 3, aW - 40, 6, dk, 100, null, 0);
        const stepW = aW / cnt;

        for (let i = 0; i < cnt; i++) {
          const centerX = x0 + stepW * i + stepW / 2;
          const cHex = pal[i % pal.length];
          const isTop = (i % 2 === 0);
          sh += pIconCircleXml(nextId(), "AS_TL_DOT" + i, centerX - 18, midY - 18, 36, cHex, whiteHex, String(i + 1));
          const cardW = Math.min(215, stepW + 30);
          const cardH = 148;
          const cx = Math.max(x0, Math.min(x0 + aW - cardW, centerX - cardW / 2));
          const cy = isTop ? (midY - 28 - cardH) : (midY + 28);

          sh += pShapeXml(nextId(), "AS_TL_C" + i, "roundRect", cx, cy, cardW, cardH, whiteHex, 100, cHex, 1.4, 0.08);
          sh += pShapeXml(nextId(), "AS_TL_B" + i, "rect", cx + 4, isTop ? (cy + cardH - 5) : cy, cardW - 8, 5, cHex, 100, null, 0);

          const innerTop = isTop ? (cy + 10) : (cy + 14);
          const innerH = cardH - 24;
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
        const gap = 16;
        const tileW = (aW - (kpiCnt - 1) * gap) / kpiCnt;
        const tileH = 145;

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

        const detY = y0 + tileH + 22;
        const detH = aH - tileH - 28;
        sh += pShapeXml(nextId(), "AS_KPI_DET", "roundRect", x0, detY, aW, detH, whiteHex, 100, borderHex, 1.1, 0.06);
        sh += pShapeXml(nextId(), "AS_KPI_DL", "rect", x0, detY + 12, 6, detH - 24, acc, 100, null, 0);
        const detTxt = sec.points.map((pt) => "▸  " + pt).join("\n");
        sh += pTextBoxXml(nextId(), "AS_KPI_DT", x0 + 20, detY + 12, aW - 36, detH - 24, detTxt, bodyFont, autoFitBodySize(detTxt, 12.2, 9.8, 260), bodyHex, "l", false, "ctr", 3);
      } else if (sec.visual === "comparison_2col" && n >= 2) {
        const mid = Math.floor((n + 1) / 2);
        const gap = 24;
        const colW = (aW - gap) / 2;
        const hdrCols = [dk, acc2];
        const hdrIcons = ["\u25C6", "\u2713"];

        for (let c = 0; c < 2; c++) {
          const cx = x0 + c * (colW + gap);
          const startP = c === 0 ? 0 : mid;
          const endP = c === 0 ? mid : n;
          sh += pShapeXml(nextId(), "AS_CP_P" + c, "roundRect", cx, y0 + 8, colW, aH - 16, whiteHex, 100, borderHex, 1.2, 0.05);
          sh += pShapeXml(nextId(), "AS_CP_H" + c, "rect", cx, y0 + 8, colW, 46, hdrCols[c], 100, null, 0);
          sh += pIconCircleXml(nextId(), "AS_CP_I" + c, cx + 14, y0 + 16, 30, whiteHex, hdrCols[c], hdrIcons[c]);
          let colTitle = c === 0 ? "ផ្នែកទី ១ / ចំណុចសំខាន់" : "ផ្នែកទី ២ / ដំណោះស្រាយ";
          if (startP < endP) {
            const sp = splitPointTitleBody(sec.points[startP]);
            if (sp.head) colTitle = sp.head;
          }
          sh += pTextBoxXml(nextId(), "AS_CP_HT" + c, cx + 52, y0 + 14, colW - 64, 34, colTitle, headFont, 13.5, whiteHex, "l", false, "ctr", 0);

          const bodyStr = sec.points.slice(startP, endP).map((p) => "●  " + p).join("\n\n");
          sh += pTextBoxXml(nextId(), "AS_CP_B" + c, cx + 18, y0 + 66, colW - 36, aH - 92, bodyStr, bodyFont, autoFitBodySize(bodyStr, 13, 10, 220), bodyHex, "l", false, "t", 4);
        }
      } else if (sec.visual === "matrix_2x2" && n >= 3) {
        const gapX = 18, gapY = 16;
        const cw = (aW - gapX) / 2;
        const ch = (aH - gapY - 8) / 2;
        const cnt = Math.min(4, n);
        for (let i = 0; i < cnt; i++) {
          const col = i % 2;
          const row = Math.floor(i / 2);
          const cx = x0 + col * (cw + gapX);
          const cy = y0 + 4 + row * (ch + gapY);
          const cHex = pal[i % pal.length];
          sh += pShapeXml(nextId(), "AS_MX_C" + i, "roundRect", cx, cy, cw, ch, whiteHex, 100, borderHex, 1.1, 0.08);
          sh += pShapeXml(nextId(), "AS_MX_B" + i, "rect", cx, cy + 12, 7, ch - 24, cHex, 100, null, 0);
          sh += pIconCircleXml(nextId(), "AS_MX_I" + i, cx + 20, cy + 16, 36, cHex, whiteHex, CLEAN_ICONS[i % CLEAN_ICONS.length]);
          const sp = splitPointTitleBody(sec.points[i]);
          if (sp.head) {
            sh += pTextBoxXml(nextId(), "AS_MX_H" + i, cx + 66, cy + 14, cw - 80, 36, sp.head, headFont, autoFitBodySize(sp.head, 13, 10.5, 32), cHex, "l", false, "ctr", 0);
            sh += pTextBoxXml(nextId(), "AS_MX_T" + i, cx + 22, cy + 60, cw - 36, ch - 72, sp.body, bodyFont, autoFitBodySize(sp.body, 12.2, 9.5, 150), bodyHex, "l", false, "t", 2);
          } else {
            sh += pTextBoxXml(nextId(), "AS_MX_T" + i, cx + 66, cy + 14, cw - 80, ch - 26, sec.points[i], bodyFont, autoFitBodySize(sec.points[i], 12.5, 9.8, 150), bodyHex, "l", false, "ctr", 2);
          }
        }
      } else if (sec.visual === "icon_cards" && n >= 2 && n <= 4) {
        const gap = 16;
        const cw = (aW - (n - 1) * gap) / n;
        const ch = aH - 18;
        const cy = y0 + 10;
        for (let i = 0; i < n; i++) {
          const cx = x0 + i * (cw + gap);
          const cHex = pal[i % pal.length];
          sh += pShapeXml(nextId(), "AS_IC_C" + i, "roundRect", cx, cy, cw, ch, whiteHex, 100, borderHex, 1.2, 0.06);
          sh += pShapeXml(nextId(), "AS_IC_TOP" + i, "rect", cx, cy, cw, 10, cHex, 100, null, 0);
          sh += pIconCircleXml(nextId(), "AS_IC_ICO" + i, cx + (cw - 50) / 2, cy + 26, 50, cHex, whiteHex, CLEAN_ICONS[i % CLEAN_ICONS.length]);
          const sp = splitPointTitleBody(sec.points[i]);
          if (sp.head) {
            sh += pTextBoxXml(nextId(), "AS_IC_H" + i, cx + 14, cy + 88, cw - 28, 44, sp.head, headFont, autoFitBodySize(sp.head, 13.5, 10.5, 28), cHex, "ctr", false, "ctr", 0);
            sh += pShapeXml(nextId(), "AS_IC_LN" + i, "rect", cx + cw * 0.3, cy + 136, cw * 0.4, 2, acc, 100, null, 0);
            sh += pTextBoxXml(nextId(), "AS_IC_B" + i, cx + 14, cy + 146, cw - 28, ch - 160, sp.body, bodyFont, autoFitBodySize(sp.body, 12.5, 9.8, 155), bodyHex, "l", false, "t", 2);
          } else {
            sh += pTextBoxXml(nextId(), "AS_IC_B" + i, cx + 14, cy + 92, cw - 28, ch - 108, sec.points[i], bodyFont, autoFitBodySize(sec.points[i], 13, 10, 170), bodyHex, "l", false, "t", 2);
          }
        }
      } else {
        const leftW = aW * 0.32;
        const rightX = x0 + leftW + 20;
        const rightW = aW - leftW - 20;
        sh += pShapeXml(nextId(), "AS_SP_L", "roundRect", x0, y0 + 8, leftW, aH - 16, dk, 100, acc, 1.5, 0.06);
        sh += pIconCircleXml(nextId(), "AS_SP_ICO", x0 + (leftW - 56) / 2, y0 + 36, 56, acc, dk, CLEAN_ICONS[si % CLEAN_ICONS.length]);
        sh += pTextBoxXml(nextId(), "AS_SP_LT", x0 + 18, y0 + 110, leftW - 36, 110, sec.heading, headFont, autoFitBodySize(sec.heading, 16, 12, 38), whiteHex, "ctr", false, "ctr", 2);
        sh += pShapeXml(nextId(), "AS_SP_LD", "rect", x0 + leftW * 0.25, y0 + 230, leftW * 0.5, 3, acc, 100, null, 0);
        sh += pTextBoxXml(nextId(), "AS_SP_LS", x0 + 18, y0 + 246, leftW - 36, 110, plan.domainLabelKh + "\n" + n + " ចំណុចសំខាន់", bodyFont, 12, "CBD5E1", "ctr", false, "t", 2);

        const stripGap = 12;
        const stripH = Math.min(110, (aH - 16 - (n - 1) * stripGap) / Math.max(1, n));
        for (let i = 0; i < n; i++) {
          const sy = y0 + 8 + i * (stripH + stripGap);
          const cHex = pal[i % pal.length];
          sh += pShapeXml(nextId(), "AS_SP_R" + i, "roundRect", rightX, sy, rightW, stripH, whiteHex, 100, borderHex, 1.1, 0.12);
          sh += pShapeXml(nextId(), "AS_SP_RL" + i, "rect", rightX, sy + 8, 6, stripH - 16, cHex, 100, null, 0);
          sh += pIconCircleXml(nextId(), "AS_SP_RN" + i, rightX + 16, sy + (stripH - 32) / 2, 32, cHex, whiteHex, String(i + 1));
          sh += pTextBoxXml(nextId(), "AS_SP_RT" + i, rightX + 58, sy + 6, rightW - 70, stripH - 12, sec.points[i], bodyFont, autoFitBodySize(sec.points[i], 13, 9.8, 155), bodyHex, "l", false, "ctr", 1);
        }
      }

      pushSlide(sh, false, !!logo);
    }

    // ==================== 4. SUMMARY & THANK YOU SLIDE ====================
    if (o.includeSummary !== false) {
      pageNum++;
      let sid = 2;
      const nextId = () => sid++;
      let sh = "";
      if (!plan.isCustomDesign) {
        sh += pShapeXml(nextId(), "AS_THX_G", "roundRect", 86, 82, W - 172, H - 164, dk, 78, acc, 1.5, 0.06);
      } else {
        sh += pShapeXml(nextId(), "AS_THX_B", "roundRect", 86, 82, W - 172, H - 164, dk2, 85, acc, 1.5, 0.06);
      }
      if (logo) {
        sh += pLogoPicXml(nextId(), "AS_THX_LOGO", "rId3", logo, (W - 96) / 2, 98, 96, 96, false);
      }
      const ty = logo ? 210 : 158;
      sh += pTextBoxXml(nextId(), "AS_THX_H", 100, ty, W - 200, 76, "សូមអរគុណ! • Thank You", headFont, 32, whiteHex, "ctr", false, "ctr", 0);
      sh += pShapeXml(nextId(), "AS_THX_LN", "rect", (W - 180) / 2, ty + 82, 180, 4, acc, 100, null, 0);
      let subThx = "សំណួរ និងពិភាក្សា (Q & A)";
      if ((o.presenter || "").trim()) subThx += "\n" + o.presenter.trim();
      if ((o.organization || "").trim()) subThx += ((o.presenter || "").trim() ? "  •  " : "\n") + o.organization.trim();
      sh += pTextBoxXml(nextId(), "AS_THX_S", 120, ty + 98, W - 240, 110, subThx, bodyFont, 14.5, "E2E8F0", "ctr", false, "t", 4);

      pushSlide(sh, true, !!logo);
    }

    // ==================== PACKAGE AS VALID OOXML .PPTX ARCHIVE ====================
    const pageCount = slides.length;
    let slideOverrides = "";
    let slideIdLst = "";
    let slideRelsXml = "";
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
      <a:dk1><a:srgbClr val="1E293B"/></a:dk1>
      <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="${titleLt}"/></a:dk2>
      <a:lt2><a:srgbClr val="${lt}"/></a:lt2>
      <a:accent1><a:srgbClr val="${dk}"/></a:accent1>
      <a:accent2><a:srgbClr val="${acc}"/></a:accent2>
      <a:accent3><a:srgbClr val="${acc2}"/></a:accent3>
      <a:accent4><a:srgbClr val="${dk2}"/></a:accent4>
      <a:accent5><a:srgbClr val="743EB8"/></a:accent5>
      <a:accent6><a:srgbClr val="D97706"/></a:accent6>
      <a:hlink><a:srgbClr val="1E6CD4"/></a:hlink>
      <a:folHlink><a:srgbClr val="743EB8"/></a:folHlink>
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
    if (logo) {
      entries.push({ name: `ppt/media/user_logo.${logo.ext}`, data: logo.bytes });
    }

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
      layoutSummary: layoutSummaryList.join(", ")
    };
  }

  // Pure-JS STORE ZIP fallback (so buildAutoSlideDeckPptxBase64 also works standalone in Node.js tests)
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
    const localParts = [];
    const centralParts = [];
    let offset = 0;
    for (let i = 0; i < entries.length; i++) {
      const nameBytes = toBytes(entries[i].name);
      const dataBytes = toBytes(entries[i].data);
      const crc = crc32(dataBytes);
      const lh = new Uint8Array(30 + nameBytes.length);
      const ldv = new DataView(lh.buffer);
      ldv.setUint32(0, 0x04034b50, true);
      ldv.setUint16(4, 20, true);
      ldv.setUint16(6, 0x0800, true);
      ldv.setUint16(8, 0, true);
      ldv.setUint32(14, crc, true);
      ldv.setUint32(18, dataBytes.length, true);
      ldv.setUint32(22, dataBytes.length, true);
      ldv.setUint16(26, nameBytes.length, true);
      lh.set(nameBytes, 30);
      localParts.push(lh, dataBytes);

      const ch = new Uint8Array(46 + nameBytes.length);
      const cdv = new DataView(ch.buffer);
      cdv.setUint32(0, 0x02014b50, true);
      cdv.setUint16(4, 20, true);
      cdv.setUint16(6, 20, true);
      cdv.setUint16(8, 0x0800, true);
      cdv.setUint16(10, 0, true);
      cdv.setUint32(16, crc, true);
      cdv.setUint32(20, dataBytes.length, true);
      cdv.setUint32(24, dataBytes.length, true);
      cdv.setUint16(28, nameBytes.length, true);
      cdv.setUint32(42, offset, true);
      ch.set(nameBytes, 46);
      centralParts.push(ch);
      offset += lh.length + dataBytes.length;
    }
    const cdSize = centralParts.reduce((s, a) => s + a.length, 0);
    const eocd = new Uint8Array(22);
    const edv = new DataView(eocd.buffer);
    edv.setUint32(0, 0x06054b50, true);
    edv.setUint16(8, entries.length, true);
    edv.setUint16(10, entries.length, true);
    edv.setUint32(12, cdSize, true);
    edv.setUint32(16, offset, true);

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
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
      bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    return btoa(bin);
  }

  async function generateAutoSlidesMac(opts) {
    if (typeof PowerPoint === "undefined" || typeof PowerPoint.run !== "function") {
      throw new Error("មុខងារបង្កើតស្លាយស្វ័យប្រវត្តិ ប្រើបានតែក្នុង Microsoft PowerPoint ប៉ុណ្ណោះ!");
    }
    const o = opts || {};
    if (!String(o.rawText || "").trim()) {
      throw new Error("សូម Copy/Paste ឬទម្លាក់អត្ថបទចូលប្រអប់ខ្លឹមសារជាមុនសិន!");
    }

    // Ensure Kbach texture image is preloaded if matched theme uses tex > 0
    const previewPlan = analyzeAndPlan(o);
    if (previewPlan.themeSpec && previewPlan.themeSpec.tex > 0 && global.VthoeurnKbachTextures && global.VthoeurnKbachTextures.ensureTextureLoaded) {
      try { await global.VthoeurnKbachTextures.ensureTextureLoaded(previewPlan.themeSpec.tex); } catch (e) { /* ignore */ }
    }

    const built = buildAutoSlideDeckPptxBase64(o);

    // Optional: clear existing slides if user checked "ជំនួសស្លាយចាស់"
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
      } catch (e) { /* ignore if host restricts deleting all slides */ }
    }

    if (global.VthoeurnKhmerTemplates && typeof global.VthoeurnKhmerTemplates.insertPptxBase64Safe === "function") {
      await global.VthoeurnKhmerTemplates.insertPptxBase64Safe(built.base64);
    } else {
      await PowerPoint.run(async (context) => {
        context.presentation.insertSlidesFromBase64(built.base64);
        await context.sync();
      });
    }

    return `បានបង្កើត & រចនាស្លាយស្វ័យប្រវត្តិ ${built.totalSlides} ស្លាយជោគជ័យ! (${built.domainLabelKh} • ${built.matchedTemplateLabel} • ${built.layoutSummary})`;
  }

  const api = {
    analyzeAndPlan,
    buildAutoSlideDeckPptxBase64,
    generateAutoSlidesMac
  };

  global.VthoeurnAutoSlideMac = api;
  if (typeof module !== "undefined" && module.exports) {
    module.exports = api;
  }
})(typeof window !== "undefined" ? window : globalThis);

}
