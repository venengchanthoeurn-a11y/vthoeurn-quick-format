(function (global) {
  "use strict";

  const M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math";
  const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

  const SYMBOLS = {
    times: "\u00D7", div: "\u00F7", pm: "\u00B1", mp: "\u2213", cdot: "\u22C5", ast: "\u2217",
    neq: "\u2260", ne: "\u2260", leq: "\u2264", le: "\u2264", geq: "\u2265", ge: "\u2265",
    approx: "\u2248", equiv: "\u2261", sim: "\u223C", simeq: "\u2243", cong: "\u2245", propto: "\u221D",
    ll: "\u226A", gg: "\u226B", circ: "\u2218", bullet: "\u2022", star: "\u22C6",
    rightarrow: "\u2192", to: "\u2192", leftarrow: "\u2190", leftrightarrow: "\u2194",
    Rightarrow: "\u21D2", Leftarrow: "\u21D0", Leftrightarrow: "\u21D4", iff: "\u21D4", implies: "\u21D2", mapsto: "\u21A6",
    rightleftharpoons: "\u21CC",
    forall: "\u2200", exists: "\u2203", nexists: "\u2204", in: "\u2208", notin: "\u2209", ni: "\u220B",
    subset: "\u2282", subseteq: "\u2286", supset: "\u2283", supseteq: "\u2287",
    cup: "\u222A", cap: "\u2229", emptyset: "\u2205", varnothing: "\u2205",
    land: "\u2227", lor: "\u2228", lnot: "\u00AC", neg: "\u00AC", therefore: "\u2234", because: "\u2235",
    angle: "\u2220", measuredangle: "\u2221", triangle: "\u25B3", perp: "\u22A5", parallel: "\u2225",
    degree: "\u00B0", infty: "\u221E", partial: "\u2202", nabla: "\u2207",
    dots: "\u22EF", ldots: "\u2026", cdots: "\u22EF", vdots: "\u22EE", ddots: "\u22F1", prime: "\u2032",
    sum: "\u2211", prod: "\u220F", int: "\u222B", iint: "\u222C", oint: "\u222E", bigcup: "\u22C3", bigcap: "\u22C2",
    alpha: "\u03B1", beta: "\u03B2", gamma: "\u03B3", delta: "\u03B4", epsilon: "\u03B5", varepsilon: "\u03B5",
    zeta: "\u03B6", eta: "\u03B7", theta: "\u03B8", vartheta: "\u03D1", iota: "\u03B9", kappa: "\u03BA",
    lambda: "\u03BB", mu: "\u03BC", nu: "\u03BD", xi: "\u03BE", pi: "\u03C0", rho: "\u03C1",
    sigma: "\u03C3", tau: "\u03C4", upsilon: "\u03C5", phi: "\u03C6", varphi: "\u03C6", chi: "\u03C7", psi: "\u03C8", omega: "\u03C9",
    Gamma: "\u0393", Delta: "\u0394", Theta: "\u0398", Lambda: "\u039B", Xi: "\u039E", Pi: "\u03A0", Sigma: "\u03A3", Phi: "\u03A6", Psi: "\u03A8", Omega: "\u03A9"
  };

  const FUNCTIONS = new Set([
    "sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan",
    "sinh", "cosh", "tanh", "log", "ln", "exp", "lim", "max", "min", "sup", "inf", "det", "gcd", "deg", "mod"
  ]);

  const NARY_OPS = {
    sum: "\u2211", prod: "\u220F", int: "\u222B", iint: "\u222C", oint: "\u222E", bigcup: "\u22C3", bigcap: "\u22C2"
  };

  function escXml(s) {
    return String(s)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function mRun(text, isNormalText) {
    if (!text) return "";
    const rPr = isNormalText
      ? `<m:rPr><m:nor/></m:rPr><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math" w:cs="Khmer OS Siemreap"/></w:rPr>`
      : `<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math" w:cs="Khmer OS Siemreap"/></w:rPr>`;
    return `<m:r>${rPr}<m:t xml:space="preserve">${escXml(text)}</m:t></m:r>`;
  }

  function skipSpaces(s, st) {
    while (st.i < s.length && /\s/.test(s[st.i])) st.i++;
  }

  function readRawBraced(s, st) {
    skipSpaces(s, st);
    if (st.i >= s.length) return "";
    if (s[st.i] !== "{") return s[st.i++];
    st.i++;
    let depth = 1;
    const start = st.i;
    while (st.i < s.length && depth > 0) {
      if (s[st.i] === "{" && (st.i === 0 || s[st.i - 1] !== "\\")) depth++;
      else if (s[st.i] === "}" && (st.i === 0 || s[st.i - 1] !== "\\")) depth--;
      if (depth > 0) st.i++;
    }
    const inner = s.slice(start, st.i);
    if (st.i < s.length && s[st.i] === "}") st.i++;
    return inner;
  }

  function readOptionalBracket(s, st) {
    skipSpaces(s, st);
    if (st.i < s.length && s[st.i] === "[") {
      st.i++;
      return parseNodes(s, st, "]");
    }
    return null;
  }

  function readAtom(s, st) {
    skipSpaces(s, st);
    if (st.i >= s.length) return "";
    if (s[st.i] === "{") {
      st.i++;
      return parseNodes(s, st, "}");
    }
    if (s[st.i] === "(") {
      st.i++;
      const inner = parseNodes(s, st, ")");
      return mRun("(") + inner + mRun(")");
    }
    if (s[st.i] === "\\") {
      return readCommand(s, st);
    }
    return mRun(s[st.i++]);
  }

  function readCommand(s, st) {
    st.i++; // skip '\'
    if (st.i >= s.length) return "";
    if (!/[A-Za-z]/.test(s[st.i])) {
      const c = s[st.i++];
      if (c === "," || c === ":" || c === ";" || c === " ") return mRun(" ");
      if (c === "!") return "";
      if (c === "\\") return mRun(" ");
      return mRun(c);
    }
    const start = st.i;
    while (st.i < s.length && /[A-Za-z]/.test(s[st.i])) st.i++;
    const cmd = s.slice(start, st.i);

    if (cmd === "frac" || cmd === "dfrac" || cmd === "tfrac") {
      const num = readAtom(s, st);
      const den = readAtom(s, st);
      return `<m:f><m:num>${num}</m:num><m:den>${den}</m:den></m:f>`;
    }
    if (cmd === "sqrt") {
      const deg = readOptionalBracket(s, st);
      const rad = readAtom(s, st);
      if (deg !== null) {
        return `<m:rad><m:deg>${deg}</m:deg><m:e>${rad}</m:e></m:rad>`;
      }
      return `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${rad}</m:e></m:rad>`;
    }
    if (cmd === "underbrace") {
      const body = readAtom(s, st);
      const grp = `<m:groupChr><m:groupChrPr><m:chr m:val="\u23DF"/><m:pos m:val="bot"/></m:groupChrPr><m:e>${body}</m:e></m:groupChr>`;
      skipSpaces(s, st);
      if (st.i < s.length && s[st.i] === "_") {
        st.i++;
        const sub = readAtom(s, st);
        return `<m:limLow><m:e>${grp}</m:e><m:lim>${sub}</m:lim></m:limLow>`;
      }
      return grp;
    }
    if (cmd === "overbrace") {
      const body = readAtom(s, st);
      const grp = `<m:groupChr><m:groupChrPr><m:chr m:val="\u23DE"/><m:pos m:val="top"/></m:groupChrPr><m:e>${body}</m:e></m:groupChr>`;
      skipSpaces(s, st);
      if (st.i < s.length && s[st.i] === "^") {
        st.i++;
        const sup = readAtom(s, st);
        return `<m:limUpp><m:e>${grp}</m:e><m:lim>${sup}</m:lim></m:limUpp>`;
      }
      return grp;
    }
    if (cmd === "binom") {
      const n = readAtom(s, st);
      const k = readAtom(s, st);
      return `<m:d><m:dPr><m:begChr m:val="("/><m:endChr m:val=")"/></m:dPr><m:e><m:f><m:fPr><m:type m:val="noBar"/></m:fPr><m:num>${n}</m:num><m:den>${k}</m:den></m:f></m:e></m:d>`;
    }
    if (cmd === "text" || cmd === "mathrm" || cmd === "textbf" || cmd === "mathbf" || cmd === "operatorname") {
      const txt = readRawBraced(s, st);
      return mRun(txt, true);
    }
    if (cmd === "ce") {
      let chem = readRawBraced(s, st);
      chem = chem.replace(/->/g, " \\rightarrow ").replace(/<=>/g, " \\rightleftharpoons ");
      return parseNodes(chem, { i: 0 }, null);
    }
    if (cmd === "mathbb") {
      const ch = readRawBraced(s, st).trim();
      const map = { R: "\u211D", N: "\u2115", Z: "\u2124", Q: "\u211A", C: "\u2102" };
      return mRun(map[ch] || ch, true);
    }
    if (cmd === "vec" || cmd === "bar" || cmd === "overline" || cmd === "hat" || cmd === "tilde" || cmd === "dot") {
      const body = readAtom(s, st);
      const accMap = { vec: "\u20D7", bar: "\u0304", overline: "\u0304", hat: "\u0302", tilde: "\u0303", dot: "\u0307" };
      return `<m:acc><m:accPr><m:chr m:val="${accMap[cmd]}"/></m:accPr><m:e>${body}</m:e></m:acc>`;
    }
    if (cmd === "begin") {
      const env = readRawBraced(s, st).trim();
      const endTag = `\\end{${env}}`;
      const endIdx = s.indexOf(endTag, st.i);
      const raw = endIdx < 0 ? s.slice(st.i) : s.slice(st.i, endIdx);
      st.i = endIdx < 0 ? s.length : endIdx + endTag.length;
      const rows = raw.split("\\\\").filter(r => r.trim().length > 0);
      let matXml = "<m:m>";
      for (const row of rows) {
        matXml += "<m:mr>";
        for (const col of row.split("&")) {
          matXml += `<m:e>${parseNodes(col.trim(), { i: 0 }, null)}</m:e>`;
        }
        matXml += "</m:mr>";
      }
      matXml += "</m:m>";
      if (env === "pmatrix") return `<m:d><m:dPr><m:begChr m:val="("/><m:endChr m:val=")"/></m:dPr><m:e>${matXml}</m:e></m:d>`;
      if (env === "bmatrix") return `<m:d><m:dPr><m:begChr m:val="["/><m:endChr m:val="]"/></m:dPr><m:e>${matXml}</m:e></m:d>`;
      if (env === "vmatrix") return `<m:d><m:dPr><m:begChr m:val="|"/><m:endChr m:val="|"/></m:dPr><m:e>${matXml}</m:e></m:d>`;
      if (env === "cases") return `<m:d><m:dPr><m:begChr m:val="{"/><m:endChr m:val=""/></m:dPr><m:e>${matXml}</m:e></m:d>`;
      return matXml;
    }
    if (cmd === "left" || cmd === "right") {
      skipSpaces(s, st);
      if (st.i < s.length && s[st.i] === ".") { st.i++; return ""; }
      return "";
    }
    if (cmd === "quad" || cmd === "qquad") return mRun(" ");

    if (NARY_OPS[cmd]) {
      const chr = NARY_OPS[cmd];
      let sub = "";
      let sup = "";
      for (let pass = 0; pass < 2; pass++) {
        skipSpaces(s, st);
        if (st.i < s.length && s[st.i] === "_" && !sub) {
          st.i++; sub = readAtom(s, st);
        } else if (st.i < s.length && s[st.i] === "^" && !sup) {
          st.i++; sup = readAtom(s, st);
        }
      }
      const naryPr = `<m:naryPr><m:chr m:val="${chr}"/>${sub ? "" : '<m:subHide m:val="1"/>'}${sup ? "" : '<m:supHide m:val="1"/>'}</m:naryPr>`;
      return `<m:nary>${naryPr}<m:sub>${sub}</m:sub><m:sup>${sup}</m:sup><m:e/></m:nary>`;
    }

    if (SYMBOLS[cmd]) return mRun(SYMBOLS[cmd]);
    if (FUNCTIONS.has(cmd)) return mRun(cmd + " ", true);
    return mRun(cmd);
  }

  function parseNodes(s, st, stopChar) {
    const items = [];
    while (st.i < s.length) {
      if (stopChar && s[st.i] === stopChar) {
        st.i++;
        break;
      }
      if (s[st.i] === "^" || s[st.i] === "_") {
        const base = items.length > 0 ? items.pop() : mRun("");
        let sub = "";
        let sup = "";
        while (st.i < s.length && (s[st.i] === "^" || s[st.i] === "_")) {
          const op = s[st.i++];
          const arg = readAtom(s, st);
          if (op === "_") sub = arg;
          else sup = arg;
          skipSpaces(s, st);
        }
        if (sub && sup) items.push(`<m:sSubSup><m:e>${base}</m:e><m:sub>${sub}</m:sub><m:sup>${sup}</m:sup></m:sSubSup>`);
        else if (sup) items.push(`<m:sSup><m:e>${base}</m:e><m:sup>${sup}</m:sup></m:sSup>`);
        else items.push(`<m:sSub><m:e>${base}</m:e><m:sub>${sub}</m:sub></m:sSub>`);
        continue;
      }
      if (s[st.i] === "\\") {
        items.push(readCommand(s, st));
      } else if (s[st.i] === "{") {
        st.i++;
        items.push(parseNodes(s, st, "}"));
      } else if (s[st.i] === "(") {
        st.i++;
        const inner = parseNodes(s, st, ")");
        items.push(mRun("(") + inner + mRun(")"));
      } else {
        // Group consecutive plain text characters into one <m:r>
        let txt = "";
        while (
          st.i < s.length &&
          s[st.i] !== "\\" &&
          s[st.i] !== "{" &&
          s[st.i] !== "}" &&
          s[st.i] !== "(" &&
          s[st.i] !== ")" &&
          s[st.i] !== "^" &&
          s[st.i] !== "_" &&
          (!stopChar || s[st.i] !== stopChar)
        ) {
          txt += s[st.i++];
        }
        if (txt.length > 0) items.push(mRun(txt));
      }
    }
    return items.join("");
  }

  function latexToOmmlNodeXml(latex, isDisplay) {
    const inner = parseNodes(String(latex || "").trim(), { i: 0 }, null);
    const oMath = `<m:oMath xmlns:m="${M_NS}" xmlns:w="${W_NS}">${inner}</m:oMath>`;
    if (isDisplay) {
      return `<m:oMathPara xmlns:m="${M_NS}" xmlns:w="${W_NS}">${oMath}</m:oMathPara>`;
    }
    return oMath;
  }

  function findMathSpans(text) {
    const spans = [];
    if (!text) return spans;
    let i = 0;
    while (i < text.length) {
      if (text.startsWith("$$", i) && (i === 0 || text[i - 1] !== "\\")) {
        const close = findClosing(text, i + 2, "$$");
        if (close > i + 2) {
          spans.push({ start: i, length: close + 2 - i, latex: text.slice(i + 2, close), isDisplay: true });
          i = close + 2; continue;
        }
      }
      if (text.startsWith("\\[", i)) {
        const close = text.indexOf("\\]", i + 2);
        if (close > i + 2) {
          spans.push({ start: i, length: close + 2 - i, latex: text.slice(i + 2, close), isDisplay: true });
          i = close + 2; continue;
        }
      }
      if (text.startsWith("\\(", i)) {
        const close = text.indexOf("\\)", i + 2);
        if (close > i + 2) {
          spans.push({ start: i, length: close + 2 - i, latex: text.slice(i + 2, close), isDisplay: false });
          i = close + 2; continue;
        }
      }
      if (text[i] === "$" && (i === 0 || text[i - 1] !== "\\") && text[i + 1] !== "$") {
        const close = findClosing(text, i + 1, "$");
        if (close > i + 1) {
          const inner = text.slice(i + 1, close);
          if (looksLikeMath(inner)) {
            spans.push({ start: i, length: close + 1 - i, latex: inner, isDisplay: false });
            i = close + 1; continue;
          }
        }
      }
      i++;
    }
    return spans;
  }

  function findClosing(text, startIdx, delim) {
    let idx = startIdx;
    while (idx < text.length) {
      const found = text.indexOf(delim, idx);
      if (found < 0) return -1;
      if (found > 0 && text[found - 1] === "\\") { idx = found + delim.length; continue; }
      if (delim === "$" && text[found + 1] === "$") { idx = found + 2; continue; }
      return found;
    }
    return -1;
  }

  function looksLikeMath(inner) {
    if (!inner || !inner.trim() || /[\r\n]/.test(inner)) return false;
    if (/^\s|\s$/.test(inner)) return false;
    return /[\\^_=+\-*/<>{}A-Za-z]/.test(inner);
  }

  global.VthoeurnMath = {
    latexToOmmlNodeXml,
    findMathSpans
  };
})(window);
