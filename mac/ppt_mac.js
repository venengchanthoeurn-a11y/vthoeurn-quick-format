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
