(function (global) {
  "use strict";

  const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math";
  const XML_NS = "http://www.w3.org/XML/1998/namespace";
  const PKG_NS = "http://schemas.openxmlformats.org/office/2006/xmlPackage";

  const COMMON_KHMER_WORDS = [
    "សាកលវិទ្យាល័យ", "គណៈកម្មាធិការ", "អធិបតេយ្យភាព", "រដ្ឋធម្មនុញ្ញ", "ប្រជាពលរដ្ឋ",
    "ប្រវត្តិសាស្ត្រ", "ប្រជាធិបតេយ្យ", "សិក្សាស្រាវជ្រាវ", "សេចក្ដីសន្និដ្ឋាន", "សេចក្តីសន្និដ្ឋាន",
    "បច្ចេកវិទ្យា", "គោលនយោបាយ", "ព្រះមហាក្សត្រ", "ឧត្តមសិក្សា", "សាធារណរដ្ឋ",
    "សេចក្ដីផ្ដើម", "សេចក្តីផ្តើម", "ឆ្លុះបញ្ចាំង", "ម្យ៉ាងវិញទៀត", "ទស្សនវិជ្ជា",
    "វិធីសាស្ត្រ", "ភូមិសាស្ត្រ", "ទំនាក់ទំនង", "សន្និដ្ឋាន", "ប្រៀបធៀប",
    "ក្របខ័ណ្ឌ", "ទស្សនវិទូ", "អភិវឌ្ឍន៍", "សេដ្ឋកិច្ច", "ស្រាវជ្រាវ",
    "អន្តរជាតិ", "សាធារណៈ", "គោលការណ៍", "គោលបំណង", "កែសម្រួល",
    "វាយតម្លៃ", "ស្ថិរភាព", "យុត្តិធម៌", "ឯករាជ្យ", "បូរណភាព",
    "សកម្មភាព", "ស័ក្តិសម", "គ្រប់គ្រង", "នយោបាយ", "វិទ្យាល័យ",
    "សហគមន៍", "សេចក្ដី", "សេចក្តី", "សមាជិក", "ប្រជាជន",
    "ព្រមទាំង", "ក៏ដូចជា", "ដោយឡែក", "ខាងក្រោម", "ខាងក្រោយ",
    "ខាងស្ដាំ", "ខាងឆ្វេង", "លទ្ធផល", "អរិយធម៌", "រដ្ឋបាល",
    "ប្រព័ន្ធ", "ស្ថាប័ន", "នីតិរដ្ឋ", "ទស្សនៈ", "ប្លាតុង",
    "ថេស៊ីស", "ប្រាជ្ញា", "ទ្រឹស្ដី", "ទ្រឹស្តី", "អនុវត្ត",
    "ខាងលើ", "ខាងមុខ", "បរិបទ", "នីមួយៗ", "សំណួរ",
    "ដើម្បី", "សម្រាប់", "ជាមួយ", "ចំពោះ", "ប៉ុន្តែ",
    "ទោះបី", "ដូច្នេះ", "ក្រសួង", "សង្គម", "វប្បធម៌",
    "មាត្រា", "ប្រការ", "ជំពូក", "ផ្នែក", "ច្បាប់",
    "អំពី", "រវាង", "ក្រោម", "សាលា", "កម្រិត",
    "វិធី", "ស្តីពី", "ស្ដីពី", "ដោយ", "ក្នុង",
    "ក្រៅ", "តាម", "ដល់", "ដែល", "របស់",
    "ភ្ជាប់", "សង្ខេប", "សរុប", "ជាតិ", "ទៅជា",
    "ដូចជា", "សាមញ្ញ", "ម្ដង", "ម្តង", "រីឯ",
    "នេះ", "នោះ", "ទាំង", "អស់", "មួយ",
    "ត្រូវ", "បាន", "មាន", "នឹង", "និង",
    "នៃ", "លើ", "នៅ", "ពី", "ទៅ",
    "មក", "ឱ្យ", "ជា", "គឺ", "មិន",
    "ការ", "ភាព"
  ];

  function isKhmerLetter(c) {
    const code = c.charCodeAt(0);
    return (code >= 0x1780 && code <= 0x17D3) || code === 0x17D7 || code === 0x17DC || code === 0x17DD;
  }
  function isConsonantOrIndep(c) {
    return c >= "\u1780" && c <= "\u17B3";
  }
  function isKhmerDigit(c) {
    return c >= "\u17E0" && c <= "\u17E9";
  }
  function isAsciiAlphaNum(c) {
    return (c >= "a" && c <= "z") || (c >= "A" && c <= "Z") || (c >= "0" && c <= "9");
  }
  function isClosingPunct(c) {
    return "។៕៖ៗ៚៙,.;:?!)]}»\u201D\u2019\"'%-–—/".indexOf(c) !== -1;
  }
  function isOpeningPunct(c) {
    return "([{«\u201C\u2018$".indexOf(c) !== -1;
  }
  function isDependentVowelOrSign(c) {
    const code = c.charCodeAt(0);
    return (code >= 0x17B6 && code <= 0x17D1) || code === 0x17D3 || code === 0x17D6 || code === 0x17DD;
  }
  function isValidBreakPosition(text, pos) {
    if (!text || pos <= 0 || pos >= text.length) return false;
    const prev = text[pos - 1];
    const curr = text[pos];
    if (/\s/.test(prev) || /\s/.test(curr) || prev === "\u200B" || curr === "\u200B") return false;
    if (prev === "\u17D2" || curr === "\u17D2" || isDependentVowelOrSign(curr)) return false;
    if (isClosingPunct(curr) || isOpeningPunct(prev)) return false;
    if (isAsciiAlphaNum(prev) && isAsciiAlphaNum(curr)) return false;
    if (isKhmerDigit(prev) && isKhmerDigit(curr)) return false;

    if (isKhmerLetter(prev) && isConsonantOrIndep(curr)) return true;
    if (isKhmerLetter(prev) && (isKhmerDigit(curr) || isAsciiAlphaNum(curr) || isOpeningPunct(curr))) return true;
    if ((isKhmerDigit(prev) || isAsciiAlphaNum(prev) || prev === ")" || prev === "]" || prev === "»") &&
        (isConsonantOrIndep(curr) || isKhmerDigit(curr))) return true;
    return false;
  }
  function repairKhmerPdfText(raw) {
    if (!raw) return "";
    let s = String(raw)
      .replace(/[\u25CC\uFFFD\u200B\u200C\u200D\uFEFF\u2060\u00AD\u200E\u200F\u202A-\u202E\u2028\u2029]/g, "")
      .replace(/[\u00A0\u2000-\u200A\u202F\u205F\u3000]/g, " ")
      .replace(/\r\n?/g, "\n");

    // 1. Fix visual-order pre-base Coeng Ro and pre-base vowels at boundaries first
    s = s.replace(/(^|[^\u1780-\u17D3\u17DD])(\u17D2\u179A)([\u1780-\u17A2])/g, "$1$3$2");
    s = s.replace(/(^|[\n.\?!:៖,\-\(\)\[\]0-9\u17E0-\u17E9][ \t]*)([\u17C1-\u17C5])([\u1780-\u17B3](?:\u17D2[\u1780-\u17B3])*)/g, "$1$3$2");

    // 2. Reattach combining vowels, coeng, and signs separated by spaces/newlines from PDF copy
    s = s.replace(/[ \t]*\n[ \t]*(?=[\u17B6-\u17D3\u17DD])/g, "");
    s = s.replace(/(?<=\u17D2)[ \t]*\n[ \t]*(?=[\u1780-\u17B3])/g, "");
    s = s.replace(/[ \t]+(?=[\u17B6-\u17D3\u17DD])/g, "");
    s = s.replace(/\u17D2[ \t]+(?=[\u1780-\u17B3])/g, "\u17D2");

    const mergeVowels = (str) => str
      .replace(/\u17C1\u17B6|\u17B6\u17C1/g, "\u17C4")
      .replace(/\u17C1\u17B8|\u17B8\u17C1/g, "\u17BE")
      .replace(/\u17C1\u17B9/g, "\u17BF")
      .replace(/\u17C1\u17BA/g, "\u17C0")
      .replace(/\u17C1\u17C4/g, "\u17C4")
      .replace(/\u17C1\u17C5/g, "\u17C5");

    s = mergeVowels(s);

    // 3. Canonical Khmer cluster order: Base + Coeng* + Shifter? + Vowel* + Sign*
    for (let pass = 0; pass < 3; pass++) {
      let next = s
        .replace(/([\u17B6-\u17C5])(\u17D2[\u1780-\u17B3])/g, "$2$1")
        .replace(/([\u17B6-\u17C5])([\u17C9\u17CA])/g, "$2$1")
        .replace(/([\u17C6-\u17C8\u17CB-\u17D1\u17D3\u17DD])([\u17B6-\u17C5])/g, "$2$1");
      next = mergeVowels(next);
      if (next === s) break;
      s = next;
    }

    s = s.replace(/[ \t]{2,}/g, " ");
    s = s.replace(/[ \t]+([។៕៖ៗ៚\?!.,;:)\]\u00BB])/g, "$1");
    s = s.replace(/([(\[\u00AB])[ \t]+/g, "$1");
    return s;
  }

  function cleanAITextString(raw) {
    if (!raw) return "";
    let s = repairKhmerPdfText(raw);
    s = s.replace(/ \u2014 /g, " - ").replace(/[\u2014\u2013]/g, "-");
    s = s.replace(/[\u201C\u201D]/g, '"').replace(/[\u2018\u2019]/g, "'");
    s = s.replace(/\*\*/g, "").replace(/`/g, "");
    const lines = s.split("\n").map(ln => ln.replace(/^#{1,6}\s+/, "").trim()).filter(ln => ln !== "---");
    return lines.join("\n");
  }

  function containsKhmer(text) {
    return /[\u1780-\u17FF]/.test(text);
  }
  function hasVowelAfterConsonant(s, idx) {
    let j = idx + 1;
    while (j + 1 < s.length && s[j] === "\u17D2" && isConsonantOrIndep(s[j + 1])) {
      j += 2;
    }
    return j < s.length && isDependentVowelOrSign(s[j]);
  }
  function skipKhmerCluster(s, idx) {
    if (idx >= s.length) return idx;
    let j = idx + 1;
    while (j < s.length) {
      if (s[j] === "\u17D2" && j + 1 < s.length && isConsonantOrIndep(s[j + 1])) {
        j += 2;
        continue;
      }
      if (isDependentVowelOrSign(s[j])) {
        j++;
        continue;
      }
      break;
    }
    return j;
  }
  function splitLongUnbrokenSegment(text, start, end, breakSet) {
    const len = end - start;
    if (len < 10) return;

    let pos = start;
    let matchedAny = false;
    while (pos < end) {
      let matched = null;
      for (let w = 0; w < COMMON_KHMER_WORDS.length; w++) {
        const word = COMMON_KHMER_WORDS[w];
        if (pos + word.length <= end && text.startsWith(word, pos)) {
          const after = pos + word.length;
          if (after >= end || (!isDependentVowelOrSign(text[after]) && text[after] !== "\u17D2")) {
            matched = word;
            break;
          }
        }
      }
      if (matched) {
        if (pos > start && isValidBreakPosition(text, pos)) breakSet.add(pos);
        pos += matched.length;
        if (pos < end && isValidBreakPosition(text, pos)) breakSet.add(pos);
        matchedAny = true;
      } else {
        pos = skipKhmerCluster(text, pos);
      }
    }

    if (!matchedAny && len >= 14) {
      let cur = start;
      let lastSplit = start;
      while (cur < end) {
        const next = skipKhmerCluster(text, cur);
        if (cur - lastSplit >= 6 && next < end && isValidBreakPosition(text, cur)) {
          const curHasVowel = hasVowelAfterConsonant(text, cur);
          const curHasCoeng = (cur + 2 < end && text[cur + 1] === "\u17D2");
          if (curHasVowel || curHasCoeng) {
            breakSet.add(cur);
            lastSplit = cur;
          }
        }
        cur = next;
      }
    }
  }

  function segmentKhmerText(text) {
    if (!text || !containsKhmer(text)) return text;
    const clean = text.replace(/\u200B/g, "");
    const breakSet = new Set();
    let usedSeg = false;

    // Atomic dictionary scan: lock interiors of known words so segmenter never splits mid-word
    const locked = new Uint8Array(clean.length);
    let scanPos = 0;
    while (scanPos < clean.length) {
      if (!isKhmerLetter(clean[scanPos])) { scanPos++; continue; }
      let hit = null;
      for (const word of COMMON_KHMER_WORDS) {
        if (scanPos + word.length <= clean.length && clean.startsWith(word, scanPos)) {
          const after = scanPos + word.length;
          if (after >= clean.length || (!isDependentVowelOrSign(clean[after]) && clean[after] !== "\u17D2")) {
            hit = word;
            break;
          }
        }
      }
      if (hit) {
        if (isValidBreakPosition(clean, scanPos)) breakSet.add(scanPos);
        for (let k = scanPos + 1; k < scanPos + hit.length; k++) locked[k] = 1;
        scanPos += hit.length;
        if (scanPos < clean.length && isValidBreakPosition(clean, scanPos)) breakSet.add(scanPos);
      } else {
        scanPos = skipKhmerCluster(clean, scanPos);
      }
    }

    if (typeof Intl !== "undefined" && typeof Intl.Segmenter === "function") {
      try {
        const WARM = "ការ ";
        const padded = WARM + clean;
        const seg = new Intl.Segmenter("km", { granularity: "word" });
        usedSeg = true;
        for (const part of seg.segment(padded)) {
          const origPrev = part.index - WARM.length;
          const origPos = origPrev + part.segment.length;
          if (origPos > 0 && origPos < clean.length && !locked[origPos] && isValidBreakPosition(clean, origPos)) {
            breakSet.add(origPos);
          }
          if (origPrev >= 0 && origPos <= clean.length && (origPos - origPrev >= 12) && containsKhmer(part.segment)) {
            splitLongUnbrokenSegment(clean, origPrev, origPos, breakSet);
          }
        }
      } catch (e) {
        usedSeg = false;
      }
    }

    if (!usedSeg || (breakSet.size === 0 && clean.length >= 10)) {
      splitLongUnbrokenSegment(clean, 0, clean.length, breakSet);
    }

    for (let i = 1; i < clean.length; i++) {
      const prev = clean[i - 1];
      const curr = clean[i];
      const boundary =
        (isKhmerLetter(prev) && (isKhmerDigit(curr) || isAsciiAlphaNum(curr) || isOpeningPunct(curr))) ||
        ((isKhmerDigit(prev) || isAsciiAlphaNum(prev) || prev === ")" || prev === "]" || prev === "»") && isConsonantOrIndep(curr));
      if (boundary && !locked[i] && isValidBreakPosition(clean, i)) {
        breakSet.add(i);
      }
    }

    if (breakSet.size === 0) return clean;
    const indices = Array.from(breakSet).filter(idx => !locked[idx]).sort((a, b) => a - b);
    let out = "";
    let last = 0;
    for (const idx of indices) {
      if (idx > last && idx < clean.length) {
        out += clean.slice(last, idx) + "\u200B";
        last = idx;
      }
    }
    out += clean.slice(last);
    return out;
  }

  function parsePackage(oxml) {
    const parser = new DOMParser();
    const doc = parser.parseFromString(oxml, "application/xml");
    const parts = doc.getElementsByTagNameNS(PKG_NS, "part");
    let body = null;
    for (let i = 0; i < parts.length; i++) {
      const name = parts[i].getAttribute("pkg:name") || parts[i].getAttribute("name");
      if (name === "/word/document.xml") {
        const bodies = parts[i].getElementsByTagNameNS(W_NS, "body");
        if (bodies.length > 0) {
          body = bodies[0];
          break;
        }
      }
    }
    if (!body) {
      const bodies = doc.getElementsByTagNameNS(W_NS, "body");
      if (bodies.length > 0) body = bodies[0];
    }
    return { doc, body };
  }

  function serializePackage(doc) {
    return new XMLSerializer().serializeToString(doc);
  }

  function ensureChild(doc, parent, ns, localName, insertFirst) {
    for (let i = 0; i < parent.childNodes.length; i++) {
      const c = parent.childNodes[i];
      if (c.nodeType === 1 && c.localName === localName && c.namespaceURI === ns) {
        return c;
      }
    }
    const el = doc.createElementNS(ns, (ns === M_NS ? "m:" : "w:") + localName);
    if (insertFirst && parent.firstChild) parent.insertBefore(el, parent.firstChild);
    else parent.appendChild(el);
    return el;
  }

  function removeDirectChild(parent, ns, localName) {
    for (let i = parent.childNodes.length - 1; i >= 0; i--) {
      const c = parent.childNodes[i];
      if (c.nodeType === 1 && c.localName === localName && c.namespaceURI === ns) {
        parent.removeChild(c);
      }
    }
  }

  function isInsideMath(node) {
    let cur = node.parentNode;
    while (cur && cur.nodeType === 1) {
      if (cur.namespaceURI === M_NS) return true;
      if (cur.localName === "body") break;
      cur = cur.parentNode;
    }
    return false;
  }

  function isInsideShapeTextbox(node) {
    let cur = node.parentNode;
    while (cur && cur.nodeType === 1) {
      if (cur.localName === "txbxContent" || cur.localName === "textbox") return true;
      if (cur.localName === "body") break;
      cur = cur.parentNode;
    }
    return false;
  }

  function stripProofErrNodes(root) {
    if (!root) return;
    const errs = Array.from(root.getElementsByTagNameNS(W_NS, "proofErr"));
    for (const err of errs) {
      if (err.parentNode) err.parentNode.removeChild(err);
    }
  }

  function isInsideMathOrDrawing(node) {
    let cur = node.parentNode;
    while (cur && cur.nodeType === 1) {
      if (cur.namespaceURI === M_NS || cur.localName === "drawing" || cur.localName === "pict" || cur.localName === "AlternateContent") {
        return true;
      }
      if (cur.localName === "body") break;
      cur = cur.parentNode;
    }
    return false;
  }

  function isInsideTable(pNode) {
    let cur = pNode.parentNode;
    while (cur && cur.nodeType === 1) {
      if (cur.localName === "tc" && cur.namespaceURI === W_NS) return true;
      if (cur.localName === "body") break;
      cur = cur.parentNode;
    }
    return false;
  }

  function paragraphHasVisualObject(pNode) {
    const tags = ["drawing", "AlternateContent", "pict", "oMath", "oMathPara"];
    for (const tag of tags) {
      if (pNode.getElementsByTagName(tag).length > 0) return true;
      if (pNode.getElementsByTagNameNS(W_NS, tag).length > 0) return true;
      if (pNode.getElementsByTagNameNS(M_NS, tag).length > 0) return true;
    }
    return false;
  }

  function splitLineBreaksInBody(doc, body) {
    const paragraphs = Array.from(body.getElementsByTagNameNS(W_NS, "p"));
    for (const p of paragraphs) {
      const brs = Array.from(p.getElementsByTagNameNS(W_NS, "br"));
      const lineBrs = brs.filter(br => {
        const tp = br.getAttributeNS(W_NS, "type") || br.getAttribute("w:type");
        return !tp || tp === "textWrapping";
      });
      if (lineBrs.length === 0) continue;

      // Split runs containing soft breaks into separate paragraphs
      const pPr = Array.from(p.childNodes).find(c => c.nodeType === 1 && c.localName === "pPr" && c.namespaceURI === W_NS);
      const children = Array.from(p.childNodes).filter(c => !(c.nodeType === 1 && c.localName === "pPr" && c.namespaceURI === W_NS));

      let currentP = doc.createElementNS(W_NS, "w:p");
      if (pPr) currentP.appendChild(pPr.cloneNode(true));
      const newParas = [currentP];

      for (const child of children) {
        if (child.nodeType === 1 && child.localName === "r" && child.namespaceURI === W_NS) {
          const rPr = Array.from(child.childNodes).find(c => c.nodeType === 1 && c.localName === "rPr");
          const rKids = Array.from(child.childNodes).filter(c => !(c.nodeType === 1 && c.localName === "rPr"));
          let curRun = doc.createElementNS(W_NS, "w:r");
          if (rPr) curRun.appendChild(rPr.cloneNode(true));

          for (const rk of rKids) {
            if (rk.nodeType === 1 && rk.localName === "br" && (!rk.getAttribute("w:type") || rk.getAttribute("w:type") === "textWrapping")) {
              if (curRun.childNodes.length > (rPr ? 1 : 0)) currentP.appendChild(curRun);
              currentP = doc.createElementNS(W_NS, "w:p");
              if (pPr) currentP.appendChild(pPr.cloneNode(true));
              newParas.push(currentP);
              curRun = doc.createElementNS(W_NS, "w:r");
              if (rPr) curRun.appendChild(rPr.cloneNode(true));
            } else {
              curRun.appendChild(rk.cloneNode(true));
            }
          }
          if (curRun.childNodes.length > (rPr ? 1 : 0)) currentP.appendChild(curRun);
        } else {
          currentP.appendChild(child.cloneNode(true));
        }
      }

      const parent = p.parentNode;
      for (const np of newParas) {
        parent.insertBefore(np, p);
      }
      parent.removeChild(p);
    }
  }

  function justifyBody(doc, body) {
    splitLineBreaksInBody(doc, body);
    stripProofErrNodes(doc.documentElement || body);

    const paragraphs = Array.from(body.getElementsByTagNameNS(W_NS, "p"));
    for (const p of paragraphs) {
      if (isInsideMathOrDrawing(p)) continue;

      const pPr = ensureChild(doc, p, W_NS, "pPr", true);
      const jc = ensureChild(doc, pPr, W_NS, "jc", false);
      jc.setAttributeNS(W_NS, "w:val", "both");

      const wordWrap = ensureChild(doc, pPr, W_NS, "wordWrap", false);
      wordWrap.setAttributeNS(W_NS, "w:val", "1");
      const kinsoku = ensureChild(doc, pPr, W_NS, "kinsoku", false);
      kinsoku.setAttributeNS(W_NS, "w:val", "1");
      const autoDE = ensureChild(doc, pPr, W_NS, "autoSpaceDE", false);
      autoDE.setAttributeNS(W_NS, "w:val", "0");
      const autoDN = ensureChild(doc, pPr, W_NS, "autoSpaceDN", false);
      autoDN.setAttributeNS(W_NS, "w:val", "0");
      const snap = ensureChild(doc, pPr, W_NS, "snapToGrid", false);
      snap.setAttributeNS(W_NS, "w:val", "0");
      const adjRight = ensureChild(doc, pPr, W_NS, "adjustRightInd", false);
      adjRight.setAttributeNS(W_NS, "w:val", "0");

      // Strip uneven character spacing/width distortion and ensure noProof on all runs
      const runs = Array.from(p.getElementsByTagNameNS(W_NS, "r"));
      for (const r of runs) {
        if (isInsideMathOrDrawing(r)) continue;
        const rPr = ensureChild(doc, r, W_NS, "rPr", true);
        ensureChild(doc, rPr, W_NS, "noProof", false);
        removeDirectChild(rPr, W_NS, "spacing");
        removeDirectChild(rPr, W_NS, "w");
      }

      // Segment across ALL <w:t> runs of the paragraph as a single unified string so words split across runs never break wrongly
      const allTs = Array.from(p.getElementsByTagNameNS(W_NS, "t")).filter(t => !isInsideMathOrDrawing(t));
      if (allTs.length > 0) {
        const cleanedChunks = allTs.map(t => repairKhmerPdfText(t.textContent || ""));
        let joined = cleanedChunks.join("");
        joined = joined.replace(/[ ]{2,}/g, " ");
        joined = joined.replace(/[ ]+([។៕៖ៗ៚,.;:?!)\]\u00BB])/g, "$1");
        joined = joined.replace(/([(\[\u00AB])[ ]+/g, "$1");
        joined = joined.replace(/^ +| +$/g, "");

        if (allTs.length === 1) {
          allTs[0].textContent = segmentKhmerText(joined);
          allTs[0].setAttributeNS(XML_NS, "xml:space", "preserve");
        } else {
          // Map boundaries across runs using unique run-marker tokens or cumulative length ratio
          const rawTotal = cleanedChunks.reduce((acc, s) => acc + s.length, 0) || 1;
          const segmented = segmentKhmerText(joined);
          let cursor = 0;
          let accRaw = 0;
          for (let i = 0; i < allTs.length; i++) {
            if (i === allTs.length - 1) {
              allTs[i].textContent = segmented.slice(cursor);
            } else {
              accRaw += cleanedChunks[i].length;
              let targetEnd = Math.round((accRaw / rawTotal) * segmented.length);
              if (targetEnd < cursor) targetEnd = cursor;
              if (targetEnd > segmented.length) targetEnd = segmented.length;
              // Advance targetEnd out of any combining Khmer cluster so runs never split inside a cluster
              while (targetEnd < segmented.length && (segmented[targetEnd] === "\u17D2" || isDependentVowelOrSign(segmented[targetEnd]) || segmented[targetEnd] === "\u200B" || (targetEnd > 0 && segmented[targetEnd - 1] === "\u17D2"))) {
                targetEnd++;
              }
              allTs[i].textContent = segmented.slice(cursor, targetEnd);
              cursor = targetEnd;
            }
            allTs[i].setAttributeNS(XML_NS, "xml:space", "preserve");
          }
        }
      }
    }
  }

  function adjustCharSpacingInOoxml(oxml, deltaTwips, absoluteTwips) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return oxml;

    const runs = Array.from(body.getElementsByTagNameNS(W_NS, "r"));
    for (const r of runs) {
      if (isInsideMathOrDrawing(r)) continue;
      const rPr = ensureChild(doc, r, W_NS, "rPr", true);
      let sp = null;
      for (let i = 0; i < rPr.childNodes.length; i++) {
        const c = rPr.childNodes[i];
        if (c.nodeType === 1 && c.localName === "spacing" && c.namespaceURI === W_NS) {
          sp = c; break;
        }
      }
      if (absoluteTwips !== null && absoluteTwips !== undefined) {
        if (absoluteTwips === 0) {
          if (sp) rPr.removeChild(sp);
        } else {
          if (!sp) sp = ensureChild(doc, rPr, W_NS, "spacing", false);
          sp.setAttributeNS(W_NS, "w:val", String(Math.round(absoluteTwips)));
        }
      } else {
        const cur = sp ? parseInt(sp.getAttributeNS(W_NS, "val") || sp.getAttribute("w:val") || "0", 10) || 0 : 0;
        const next = cur + Math.round(deltaTwips);
        if (next === 0) {
          if (sp) rPr.removeChild(sp);
        } else {
          if (!sp) sp = ensureChild(doc, rPr, W_NS, "spacing", false);
          sp.setAttributeNS(W_NS, "w:val", String(next));
        }
      }
    }
    return serializePackage(doc);
  }

  function justifyKhmerOoxml(oxml) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return oxml;
    justifyBody(doc, body);
    return serializePackage(doc);
  }

  function cleanAIOoxml(oxml) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return oxml;

    // 1. Unwrap hyperlinks while keeping runs & colors intact
    const links = Array.from(body.getElementsByTagNameNS(W_NS, "hyperlink"));
    for (const hl of links) {
      if (isInsideMathOrDrawing(hl)) continue;
      const parent = hl.parentNode;
      while (hl.firstChild) {
        const ch = hl.firstChild;
        if (ch.nodeType === 1 && ch.localName === "r") {
          const rPr = Array.from(ch.childNodes).find(c => c.nodeType === 1 && c.localName === "rPr");
          if (rPr) {
            const rStyle = Array.from(rPr.childNodes).find(c => c.nodeType === 1 && c.localName === "rStyle");
            if (rStyle && (rStyle.getAttribute("w:val") === "Hyperlink" || rStyle.getAttributeNS(W_NS, "val") === "Hyperlink")) {
              rPr.removeChild(rStyle);
            }
          }
        }
        parent.insertBefore(ch, hl);
      }
      parent.removeChild(hl);
    }

    // 2. Strip ALL <w:proofErr/> nodes across body, tables, shapes, and drawings to eliminate red lines
    stripProofErrNodes(doc.documentElement || body);

    // 3. Clean run & paragraph AI shading/highlights/spacing/invisible chars/markdown across body, tables & shapes WITHOUT breaking alignment, fonts, colors, or designs
    const runs = Array.from(body.getElementsByTagNameNS(W_NS, "r"));
    for (const r of runs) {
      if (isInsideMath(r)) continue;
      const inShape = isInsideShapeTextbox(r);
      const inTable = isInsideTable(r);
      if (isInsideMathOrDrawing(r) && !inShape) continue;

      const rPr = ensureChild(doc, r, W_NS, "rPr", true);
      ensureChild(doc, rPr, W_NS, "noProof", false);
      removeDirectChild(rPr, W_NS, "highlight");
      removeDirectChild(rPr, W_NS, "spacing");
      if (!inShape && !inTable) {
        removeDirectChild(rPr, W_NS, "shd");
      }

      const ts = Array.from(r.getElementsByTagNameNS(W_NS, "t"));
      for (const t of ts) {
        let s = repairKhmerPdfText(t.textContent || "");
        s = s.replace(/ \u2014 /g, " - ").replace(/[\u2014\u2013]/g, "-");
        s = s.replace(/[\u201C\u201D]/g, '"').replace(/[\u2018\u2019]/g, "'");
        s = s.replace(/\*\*/g, "").replace(/`/g, "");
        t.textContent = s;
        t.setAttributeNS(XML_NS, "xml:space", "preserve");
      }
    }

    const paragraphs = Array.from(body.getElementsByTagNameNS(W_NS, "p"));
    for (const p of paragraphs) {
      if (isInsideMath(p)) continue;
      const inShape = isInsideShapeTextbox(p);
      if (isInsideMathOrDrawing(p) && !inShape) continue;

      if (!isInsideTable(p) && !inShape && !paragraphHasVisualObject(p)) {
        const pPr = Array.from(p.childNodes).find(c => c.nodeType === 1 && c.localName === "pPr" && c.namespaceURI === W_NS);
        if (pPr) {
          removeDirectChild(pPr, W_NS, "shd");
          removeDirectChild(pPr, W_NS, "pBdr");
        }
      }
      // Strip leading Markdown heading hashes like "### "
      const ts = Array.from(p.getElementsByTagNameNS(W_NS, "t")).filter(t => !isInsideMath(t));
      if (ts.length > 0) {
        ts[0].textContent = (ts[0].textContent || "").replace(/^#{1,6}\s+/, "");
      }
    }

    // 4. Remove consecutive blank paragraphs safely (never deleting Shape/Chart/Math anchors)
    const afterParas = Array.from(body.children).filter(c => c.nodeType === 1 && c.localName === "p");
    for (let i = afterParas.length - 1; i >= 1; i--) {
      const cur = afterParas[i];
      const prev = afterParas[i - 1];
      if (paragraphHasVisualObject(cur)) continue;
      const curTxt = (cur.textContent || "").trim();
      const prevTxt = (prev.textContent || "").trim();
      if (curTxt === "---" || (curTxt.length === 0 && prevTxt.length === 0)) {
        cur.parentNode.removeChild(cur);
      }
    }

    // Preserve user/document alignments and designs (do not force justifyBody here)
    return serializePackage(doc);
  }

  function convertMathInOoxml(oxml) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return { oxml, count: 0 };

    let converted = 0;
    const parser = new DOMParser();
    const paragraphs = Array.from(body.getElementsByTagNameNS(W_NS, "p"));

    for (const p of paragraphs) {
      if (isInsideMathOrDrawing(p) || paragraphHasVisualObject(p)) continue;
      const rawAll = p.textContent || "";
      if (!rawAll.includes("$") && !rawAll.includes("\\(") && !rawAll.includes("\\[")) continue;

      // Flatten direct runs into character-level segments carrying rPr clone
      const pPr = Array.from(p.childNodes).find(c => c.nodeType === 1 && c.localName === "pPr" && c.namespaceURI === W_NS);
      const runs = Array.from(p.childNodes).filter(c => c.nodeType === 1 && c.localName === "r" && c.namespaceURI === W_NS);
      if (runs.length === 0) continue;

      let fullText = "";
      const charRprs = [];
      let unsupportedRun = false;
      for (const r of runs) {
        const rPr = Array.from(r.childNodes).find(c => c.nodeType === 1 && c.localName === "rPr");
        for (const rk of Array.from(r.childNodes)) {
          if (rk.nodeType === 1 && rk.localName === "t") {
            const txt = rk.textContent || "";
            for (let k = 0; k < txt.length; k++) {
              fullText += txt[k];
              charRprs.push(rPr || null);
            }
          } else if (rk.nodeType === 1 && rk.localName !== "rPr") {
            unsupportedRun = true;
          }
        }
      }
      if (unsupportedRun) continue;

      const spans = global.VthoeurnMath.findMathSpans(fullText);
      if (spans.length === 0) continue;

      // Rebuild paragraph children with <m:oMath> replacing math spans
      while (p.firstChild) p.removeChild(p.firstChild);
      if (pPr) p.appendChild(pPr);

      let cursor = 0;
      const appendTextSlice = (startIdx, endIdx) => {
        if (endIdx <= startIdx) return;
        let segStart = startIdx;
        while (segStart < endIdx) {
          const refRpr = charRprs[segStart];
          let segEnd = segStart + 1;
          while (segEnd < endIdx && charRprs[segEnd] === refRpr) segEnd++;
          const r = doc.createElementNS(W_NS, "w:r");
          const rPr = refRpr ? refRpr.cloneNode(true) : doc.createElementNS(W_NS, "w:rPr");
          ensureChild(doc, rPr, W_NS, "noProof", false);
          r.appendChild(rPr);
          const t = doc.createElementNS(W_NS, "w:t");
          t.setAttributeNS(XML_NS, "xml:space", "preserve");
          t.textContent = fullText.slice(segStart, segEnd);
          r.appendChild(t);
          p.appendChild(r);
          segStart = segEnd;
        }
      };

      for (const sp of spans) {
        appendTextSlice(cursor, sp.start);
        const omXml = global.VthoeurnMath.latexToOmmlNodeXml(sp.latex, sp.isDisplay);
        const omDoc = parser.parseFromString(omXml, "application/xml");
        if (omDoc.documentElement && omDoc.documentElement.localName !== "parsererror") {
          p.appendChild(doc.importNode(omDoc.documentElement, true));
          converted++;
        } else {
          appendTextSlice(sp.start, sp.start + sp.length);
        }
        cursor = sp.start + sp.length;
      }
      appendTextSlice(cursor, fullText.length);
    }

    return { oxml: serializePackage(doc), count: converted };
  }

  function detectKhmerHeadingLevel(rawText, isBoldOrHeadingFont) {
    if (!rawText) return 0;
    const t = rawText.replace(/[\u200B\uFEFF\u00A0\r\n\u0007]/g, "").trim();
    if (!t || t.length > 130) return 0;

    if (/^(ជំពូក(?:ទី)?|ផ្នែក(?:ទី)?|មេរៀន(?:ទី)?|ឧបសម្ព័ន្ធ|CHAPTER\b|PART\b)/i.test(t)) return 1;

    const frontBack = [
      "សេចក្តីផ្តើម", "អារម្ភកថា", "សេចក្តីថ្លែងអំណរគុណ", "មូលន័យសង្ខេប", "សង្ខេបប្រតិបត្តិ",
      "សេចក្តីសន្និដ្ឋាន", "អនុសាសន៍", "សំណូមពរ", "ឯកសារយោង", "បញ្ជីឯកសារយោង",
      "ឧបសម្ព័ន្ធ", "បញ្ជីតារាង", "បញ្ជីរូបភាព", "មាតិកា",
      "abstract", "executive summary", "introduction", "conclusion", "recommendations",
      "references", "bibliography", "appendix", "acknowledgments", "acknowledgements", "table of contents"
    ];
    const lower = t.toLowerCase();
    if (t.length <= 65) {
      for (const title of frontBack) {
        if (lower === title || lower.startsWith(title + " ") || lower.startsWith(title + "៖") || lower.startsWith(title + ":")) {
          return 1;
        }
      }
    }

    if (/^[\u17E0-\u17E90-9]{1,2}[\.\-\u2013][\u17E0-\u17E90-9]{1,2}[\.\-\u2013][\u17E0-\u17E90-9]{1,2}[\.\-\u2013][\u17E0-\u17E90-9]{1,2}\.?\s+\S/.test(t)) return 4;
    if (/^[\u17E0-\u17E90-9]{1,2}[\.\-\u2013][\u17E0-\u17E90-9]{1,2}[\.\-\u2013][\u17E0-\u17E90-9]{1,2}\.?(?!\s*[\.\-\u2013\u17E0-\u17E90-9])\s+\S/.test(t)) return 3;
    if (/^[\u17E0-\u17E90-9]{1,2}[\.\-\u2013][\u17E0-\u17E90-9]{1,2}\.?(?!\s*[\.\-\u2013\u17E0-\u17E90-9])\s+\S/.test(t)) return 2;
    if (/^(មាត្រា|ប្រការ|SECTION|ARTICLE)\s+[\u17E0-\u17E90-9]+/i.test(t)) return 2;
    if (t.length <= 80 && !t.endsWith("។") && /^(I|II|III|IV|V|VI|VII|VIII|IX|X|XI|XII)\.\s+\S/.test(t)) return 2;

    if (isBoldOrHeadingFont && t.length <= 85 && !t.endsWith("។") && !t.endsWith(".") &&
        /^(?:[\u17E0-\u17E90-9]{1,2}|[\u1780-\u17A2])[\.\)]\s+\S/.test(t)) {
      return 2;
    }
    return 0;
  }

  function setOutlineLevelInOoxml(oxml, level1Based) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return oxml;
    const paragraphs = Array.from(body.getElementsByTagNameNS(W_NS, "p"));
    for (const p of paragraphs) {
      if (isInsideMathOrDrawing(p)) continue;
      const pPr = ensureChild(doc, p, W_NS, "pPr", true);
      removeDirectChild(pPr, W_NS, "outlineLvl");
      if (level1Based >= 1 && level1Based <= 4) {
        const ol = ensureChild(doc, pPr, W_NS, "outlineLvl", false);
        ol.setAttributeNS(W_NS, "w:val", String(level1Based - 1)); // OOXML is 0-based
      }
    }
    return serializePackage(doc);
  }

  function buildTocInsertOoxml(headings) {
    // Build a clean native Word TOC field + immediate visual heading preview entries
    // Word updates exact page numbers automatically when opened/printed or via F9/Update Table
    let itemsXml = "";
    for (const h of headings) {
      const indent = (h.level - 1) * 280;
      const bold = h.level === 1 ? "<w:b/>" : "";
      itemsXml += `
        <w:p>
          <w:pPr>
            <w:ind w:left="${indent}"/>
            <w:spacing w:before="40" w:after="40" w:line="276" w:lineRule="auto"/>
            <w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9026"/></w:tabs>
          </w:pPr>
          <w:r>
            <w:rPr><w:rFonts w:ascii="Khmer OS Siemreap" w:hAnsi="Khmer OS Siemreap" w:cs="Khmer OS Siemreap"/>${bold}<w:noProof/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr>
            <w:t xml:space="preserve">${escapeXml(h.text)}</w:t>
          </w:r>
          <w:r>
            <w:rPr><w:rFonts w:ascii="Khmer OS Siemreap" w:hAnsi="Khmer OS Siemreap" w:cs="Khmer OS Siemreap"/><w:noProof/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr>
            <w:tab/><w:t>...</w:t>
          </w:r>
        </w:p>`;
    }
    if (!itemsXml) {
      itemsXml = `<w:p><w:r><w:rPr><w:rFonts w:cs="Khmer OS Siemreap"/><w:noProof/></w:rPr><w:t xml:space="preserve">សូមជ្រើសរើសក្បាល់ៗ រួចចុច «បន្ថែមចូលមាតិកា»</w:t></w:r></w:p>`;
    }

    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
  <pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">
    <pkg:xmlData>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
      </Relationships>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">
    <pkg:xmlData>
      <w:document xmlns:w="${W_NS}">
        <w:body>
          <w:p>
            <w:pPr><w:jc w:val="center"/><w:spacing w:before="0" w:after="160"/></w:pPr>
            <w:r>
              <w:rPr><w:rFonts w:ascii="Khmer OS Muol Light" w:hAnsi="Khmer OS Muol Light" w:cs="Khmer OS Muol Light"/><w:b/><w:noProof/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr>
              <w:t>មាតិកា</w:t>
            </w:r>
          </w:p>
          <w:sdt>
            <w:sdtPr>
              <w:alias w:val="V-thoeurn TOC"/>
              <w:tag w:val="VTHOEURN_TOC"/>
              <w:docPartObj><w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/></w:docPartObj>
            </w:sdtPr>
            <w:sdtContent>
              <w:p>
                <w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r>
                <w:r><w:instrText xml:space="preserve"> TOC \\o "1-4" \\h \\z \\u </w:instrText></w:r>
                <w:r><w:fldChar w:fldCharType="separate"/></w:r>
              </w:p>
              ${itemsXml}
              <w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>
            </w:sdtContent>
          </w:sdt>
          <w:p/>
        </w:body>
      </w:document>
    </pkg:xmlData>
  </pkg:part>
</pkg:package>`;
  }

  function escapeXml(s) {
    return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }

  // ==================== PDF LINE MERGE & CLEAN PASTE ====================

  const RX_LIST_PREFIX = /^([\u2022\u25CF\u25CB\u25AA\-\*\+]|\(?\d+[\.\)]|\(?[\u17E0-\u17E9]+[\.\)]|[a-zA-Z][\.\)]|[កខគឃងចឆជឈញដឋឌឍណតថទធនបផពភមយរលវសហឡអ][\.\)])\s+/;

  function shouldKeepLineBreakAfter(line) {
    if (!line || !line.trim()) return true;
    const t = line.trim();
    const last = t[t.length - 1];
    if ("។.?!:៖»\"\u201D".includes(last)) return true;
    return detectKhmerHeadingLevel(t) > 0;
  }

  function mergePdfBrokenLinesText(rawText, stripAi) {
    if (!rawText) return "";
    const repaired = stripAi ? cleanAITextString(rawText) : repairKhmerPdfText(rawText);
    const lines = repaired.split("\n");
    const out = [];
    let cur = "";
    for (const raw of lines) {
      const line = raw.trim();
      if (!line) {
        if (cur) { out.push(cur); cur = ""; }
        continue;
      }
      const startsNew = RX_LIST_PREFIX.test(line) || detectKhmerHeadingLevel(line) > 0;
      if (!cur) {
        cur = line;
      } else if (startsNew || shouldKeepLineBreakAfter(cur)) {
        out.push(cur);
        cur = line;
      } else {
        const prevLast = cur[cur.length - 1];
        const nextFirst = line[0];
        const bothKhmer = (prevLast >= "\u1780" && prevLast <= "\u17FF") && (nextFirst >= "\u1780" && nextFirst <= "\u17FF");
        cur += (bothKhmer ? "" : " ") + line;
      }
    }
    if (cur) out.push(cur);
    return out.join("\n");
  }

  function mergeBrokenPdfLinesInOoxml(oxml) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return { oxml, mergedCount: 0 };

    const paras = Array.from(body.children).filter(c => c.nodeType === 1 && c.localName === "p" && c.namespaceURI === W_NS);
    let mergedCount = 0;
    for (let i = paras.length - 1; i >= 1; i--) {
      const curr = paras[i];
      const prev = paras[i - 1];
      if (paragraphHasVisualObject(curr) || paragraphHasVisualObject(prev)) continue;
      if (isInsideTable(curr) || isInsideTable(prev)) continue;

      const currTxt = (curr.textContent || "").replace(/[\r\n]/g, "").trim();
      const prevTxt = (prev.textContent || "").replace(/[\r\n]/g, "").trim();
      if (!currTxt || !prevTxt) continue;
      if (RX_LIST_PREFIX.test(currTxt) || detectKhmerHeadingLevel(currTxt) > 0) continue;
      if (shouldKeepLineBreakAfter(prevTxt)) continue;

      const prevLast = prevTxt[prevTxt.length - 1];
      const nextFirst = currTxt[0];
      const bothKhmer = (prevLast >= "\u1780" && prevLast <= "\u17FF") && (nextFirst >= "\u1780" && nextFirst <= "\u17FF");
      if (!bothKhmer) {
        const spRun = doc.createElementNS(W_NS, "w:r");
        const spT = doc.createElementNS(W_NS, "w:t");
        spT.setAttributeNS(XML_NS, "xml:space", "preserve");
        spT.textContent = " ";
        spRun.appendChild(spT);
        prev.appendChild(spRun);
      }

      const currKids = Array.from(curr.childNodes);
      for (const ch of currKids) {
        if (ch.nodeType === 1 && ch.localName === "pPr" && ch.namespaceURI === W_NS) continue;
        prev.appendChild(ch);
      }
      curr.parentNode.removeChild(curr);
      mergedCount++;
    }

    justifyBody(doc, body);
    return { oxml: serializePackage(doc), mergedCount };
  }

  // ==================== PAGE NUMBERS & LANDSCAPE SECTION ====================

  function buildPageNumberFooterOoxml(fmt) {
    const instr = fmt === "lowerRoman" ? " PAGE \\* roman " : " PAGE ";
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
  <pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">
    <pkg:xmlData>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
      </Relationships>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">
    <pkg:xmlData>
      <w:document xmlns:w="${W_NS}">
        <w:body>
          <w:p>
            <w:pPr><w:jc w:val="center"/></w:pPr>
            <w:r><w:fldChar w:fldCharType="begin"/></w:r>
            <w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Khmer OS Siemreap"/><w:noProof/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:instrText xml:space="preserve">${instr}</w:instrText></w:r>
            <w:r><w:fldChar w:fldCharType="separate"/></w:r>
            <w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Khmer OS Siemreap"/><w:noProof/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${fmt === "lowerRoman" ? "i" : "1"}</w:t></w:r>
            <w:r><w:fldChar w:fldCharType="end"/></w:r>
          </w:p>
        </w:body>
      </w:document>
    </pkg:xmlData>
  </pkg:part>
</pkg:package>`;
  }

  function wrapContentAsLandscapeOoxml(oxml, isEmptySelection) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return oxml;

    // Create Portrait break before & Landscape section break after
    const pBefore = doc.createElementNS(W_NS, "w:p");
    const pPrBefore = doc.createElementNS(W_NS, "w:pPr");
    const sectBefore = doc.createElementNS(W_NS, "w:sectPr");
    const typeBefore = doc.createElementNS(W_NS, "w:type");
    typeBefore.setAttributeNS(W_NS, "w:val", "nextPage");
    const pgSzBefore = doc.createElementNS(W_NS, "w:pgSz");
    pgSzBefore.setAttributeNS(W_NS, "w:w", "11906");
    pgSzBefore.setAttributeNS(W_NS, "w:h", "16838");
    sectBefore.appendChild(typeBefore);
    sectBefore.appendChild(pgSzBefore);
    pPrBefore.appendChild(sectBefore);
    pBefore.appendChild(pPrBefore);

    const pAfter = doc.createElementNS(W_NS, "w:p");
    const pPrAfter = doc.createElementNS(W_NS, "w:pPr");
    const sectAfter = doc.createElementNS(W_NS, "w:sectPr");
    const typeAfter = doc.createElementNS(W_NS, "w:type");
    typeAfter.setAttributeNS(W_NS, "w:val", "nextPage");
    const pgSzAfter = doc.createElementNS(W_NS, "w:pgSz");
    pgSzAfter.setAttributeNS(W_NS, "w:w", "16838");
    pgSzAfter.setAttributeNS(W_NS, "w:h", "11906");
    pgSzAfter.setAttributeNS(W_NS, "w:orient", "landscape");
    sectAfter.appendChild(typeAfter);
    sectAfter.appendChild(pgSzAfter);
    pPrAfter.appendChild(sectAfter);
    pAfter.appendChild(pPrAfter);

    const existingSectPr = Array.from(body.childNodes).find(c => c.nodeType === 1 && c.localName === "sectPr");
    if (existingSectPr) body.removeChild(existingSectPr);

    body.insertBefore(pBefore, body.firstChild);
    if (isEmptySelection) {
      const pMid = doc.createElementNS(W_NS, "w:p");
      body.appendChild(pMid);
    }
    body.appendChild(pAfter);
    return serializePackage(doc);
  }

  // ==================== IMAGES & TABLES ====================

  const WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
  const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";

  function fixImagesInOoxml(oxml, mode) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return { oxml, count: 0 };

    const drawings = Array.from(body.getElementsByTagNameNS(W_NS, "drawing"));
    let count = 0;
    const maxEmu = 5669280; // ~6.2 inches

    for (const drw of drawings) {
      const anchor = drw.getElementsByTagNameNS(WP_NS, "anchor")[0];
      const inline = drw.getElementsByTagNameNS(WP_NS, "inline")[0];

      if (mode === "inline" || mode === "fixAll") {
        if (anchor) {
          const newInline = doc.createElementNS(WP_NS, "wp:inline");
          newInline.setAttribute("distT", "0");
          newInline.setAttribute("distB", "0");
          newInline.setAttribute("distL", "0");
          newInline.setAttribute("distR", "0");
          for (const tag of ["extent", "effectExtent", "docPr", "cNvGraphicFramePr", "graphic"]) {
            const el = Array.from(anchor.childNodes).find(c => c.nodeType === 1 && c.localName === tag);
            if (el) newInline.appendChild(el.cloneNode(true));
          }
          drw.replaceChild(newInline, anchor);
          count++;
        }
        // Center containing paragraph
        let curP = drw.parentNode;
        while (curP && !(curP.nodeType === 1 && curP.localName === "p" && curP.namespaceURI === W_NS)) {
          curP = curP.parentNode;
        }
        if (curP) {
          const pPr = ensureChild(doc, curP, W_NS, "pPr", true);
          const jc = ensureChild(doc, pPr, W_NS, "jc", false);
          jc.setAttributeNS(W_NS, "w:val", "center");
        }
      }

      if (mode === "topBottom" || mode === "square") {
        const targetNode = anchor || inline;
        if (targetNode && inline && !anchor) {
          // Convert inline to locked anchor
          const newAnc = doc.createElementNS(WP_NS, "wp:anchor");
          newAnc.setAttribute("distT", "68580");
          newAnc.setAttribute("distB", "68580");
          newAnc.setAttribute("distL", "114300");
          newAnc.setAttribute("distR", "114300");
          newAnc.setAttribute("simplePos", "0");
          newAnc.setAttribute("relativeHeight", "251658240");
          newAnc.setAttribute("behindDoc", "0");
          newAnc.setAttribute("locked", "1");
          newAnc.setAttribute("layoutInCell", "1");
          newAnc.setAttribute("allowOverlap", "1");

          const sp = doc.createElementNS(WP_NS, "wp:simplePos");
          sp.setAttribute("x", "0"); sp.setAttribute("y", "0");
          newAnc.appendChild(sp);

          const ph = doc.createElementNS(WP_NS, "wp:positionH");
          ph.setAttribute("relativeFrom", "margin");
          const al = doc.createElementNS(WP_NS, "wp:align");
          al.textContent = "center";
          ph.appendChild(al);
          newAnc.appendChild(ph);

          const pv = doc.createElementNS(WP_NS, "wp:positionV");
          pv.setAttribute("relativeFrom", "paragraph");
          const po = doc.createElementNS(WP_NS, "wp:posOffset");
          po.textContent = "0";
          pv.appendChild(po);
          newAnc.appendChild(pv);

          for (const tag of ["extent", "effectExtent"]) {
            const el = Array.from(inline.childNodes).find(c => c.nodeType === 1 && c.localName === tag);
            if (el) newAnc.appendChild(el.cloneNode(true));
          }
          const wrapEl = doc.createElementNS(WP_NS, mode === "topBottom" ? "wp:wrapTopAndBottom" : "wp:wrapSquare");
          if (mode === "square") wrapEl.setAttribute("wrapText", "bothSides");
          newAnc.appendChild(wrapEl);
          for (const tag of ["docPr", "cNvGraphicFramePr", "graphic"]) {
            const el = Array.from(inline.childNodes).find(c => c.nodeType === 1 && c.localName === tag);
            if (el) newAnc.appendChild(el.cloneNode(true));
          }
          drw.replaceChild(newAnc, inline);
          count++;
        } else if (anchor) {
          anchor.setAttribute("locked", "1");
          for (const tag of ["wrapNone", "wrapSquare", "wrapTight", "wrapThrough", "wrapTopAndBottom"]) {
            removeDirectChild(anchor, WP_NS, tag);
          }
          const wrapEl = doc.createElementNS(WP_NS, mode === "topBottom" ? "wp:wrapTopAndBottom" : "wp:wrapSquare");
          if (mode === "square") wrapEl.setAttribute("wrapText", "bothSides");
          const docPr = Array.from(anchor.childNodes).find(c => c.nodeType === 1 && c.localName === "docPr");
          if (docPr) anchor.insertBefore(wrapEl, docPr);
          else anchor.appendChild(wrapEl);
          count++;
        }
      }

      if (mode === "fitPage" || mode === "fixAll") {
        const ext = drw.getElementsByTagNameNS(WP_NS, "extent")[0];
        if (ext) {
          const cx = parseInt(ext.getAttribute("cx") || "0", 10);
          const cy = parseInt(ext.getAttribute("cy") || "0", 10);
          if (cx > maxEmu && cx > 0) {
            const scale = maxEmu / cx;
            const newCx = Math.round(maxEmu);
            const newCy = Math.round(cy * scale);
            ext.setAttribute("cx", String(newCx));
            ext.setAttribute("cy", String(newCy));
            const aExt = drw.getElementsByTagNameNS(A_NS, "ext")[0];
            if (aExt) {
              aExt.setAttribute("cx", String(newCx));
              aExt.setAttribute("cy", String(newCy));
            }
            count++;
          }
        }
      }
    }
    return { oxml: serializePackage(doc), count };
  }

  function fixTablesInOoxml(oxml, mode) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return { oxml, count: 0 };

    const tables = Array.from(body.getElementsByTagNameNS(W_NS, "tbl"));
    for (const tbl of tables) {
      if (mode === "fitWindow") {
        const tblPr = ensureChild(doc, tbl, W_NS, "tblPr", true);
        const tblW = ensureChild(doc, tblPr, W_NS, "tblW", false);
        tblW.setAttributeNS(W_NS, "w:w", "5000");
        tblW.setAttributeNS(W_NS, "w:type", "pct");
      }

      const rows = Array.from(tbl.childNodes).filter(c => c.nodeType === 1 && c.localName === "tr" && c.namespaceURI === W_NS);
      const hdrCount = mode === "fix2" ? Math.min(2, rows.length) : Math.min(1, rows.length);
      for (let r = 0; r < rows.length; r++) {
        const tr = rows[r];
        const trPr = ensureChild(doc, tr, W_NS, "trPr", true);
        ensureChild(doc, trPr, W_NS, "cantSplit", false);
        if (r < hdrCount && mode !== "fitWindow") {
          ensureChild(doc, trPr, W_NS, "tblHeader", false);
          const ps = Array.from(tr.getElementsByTagNameNS(W_NS, "p"));
          for (const p of ps) {
            const pPr = ensureChild(doc, p, W_NS, "pPr", true);
            ensureChild(doc, pPr, W_NS, "keepNext", false);
          }
        }
      }
    }
    return { oxml: serializePackage(doc), count: tables.length };
  }

  // ==================== MULTILEVEL LIST INDENT & FONT SYNC ====================

  function fixListIndentInOoxml(oxml) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return { oxml, count: 0 };

    const paragraphs = Array.from(body.getElementsByTagNameNS(W_NS, "p"));
    let count = 0;
    for (const p of paragraphs) {
      const pPr = Array.from(p.childNodes).find(c => c.nodeType === 1 && c.localName === "pPr" && c.namespaceURI === W_NS);
      if (!pPr) continue;
      const numPr = Array.from(pPr.childNodes).find(c => c.nodeType === 1 && c.localName === "numPr");
      if (!numPr) continue;
      const ilvlEl = Array.from(numPr.childNodes).find(c => c.nodeType === 1 && c.localName === "ilvl");
      const lvl = ilvlEl ? (parseInt(ilvlEl.getAttributeNS(W_NS, "val") || ilvlEl.getAttribute("w:val") || "0", 10) || 0) : 0;

      const leftTwips = (lvl + 1) * 360;
      const ind = ensureChild(doc, pPr, W_NS, "ind", false);
      ind.setAttributeNS(W_NS, "w:left", String(leftTwips));
      ind.setAttributeNS(W_NS, "w:hanging", "360");
      count++;
    }
    return { oxml: serializePackage(doc), count };
  }

  function syncKhmerEnglishFontsInOoxml(oxml, opts) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return oxml;

    const halfEn = String(Math.round(opts.enSize * 2));
    const halfKh = String(Math.round(opts.khSize * 2));

    const runs = Array.from(body.getElementsByTagNameNS(W_NS, "r"));
    for (const r of runs) {
      if (isInsideMathOrDrawing(r)) continue;
      const rPr = ensureChild(doc, r, W_NS, "rPr", true);
      const rFonts = ensureChild(doc, rPr, W_NS, "rFonts", false);
      if (opts.enFont) {
        rFonts.setAttributeNS(W_NS, "w:ascii", opts.enFont);
        rFonts.setAttributeNS(W_NS, "w:hAnsi", opts.enFont);
      }
      if (opts.khFont) {
        rFonts.setAttributeNS(W_NS, "w:cs", opts.khFont);
      }
      const sz = ensureChild(doc, rPr, W_NS, "sz", false);
      sz.setAttributeNS(W_NS, "w:val", halfEn);
      const szCs = ensureChild(doc, rPr, W_NS, "szCs", false);
      szCs.setAttributeNS(W_NS, "w:val", halfKh);
      ensureChild(doc, rPr, W_NS, "noProof", false);
    }

    if (opts.lineOpt && opts.lineOpt !== "keep") {
      const paras = Array.from(body.getElementsByTagNameNS(W_NS, "p"));
      for (const p of paras) {
        if (isInsideMathOrDrawing(p)) continue;
        const pPr = ensureChild(doc, p, W_NS, "pPr", true);
        const sp = ensureChild(doc, pPr, W_NS, "spacing", false);
        if (opts.lineOpt === "exact18") {
          sp.setAttributeNS(W_NS, "w:line", "360");
          sp.setAttributeNS(W_NS, "w:lineRule", "exact");
        } else if (opts.lineOpt === "exact20") {
          sp.setAttributeNS(W_NS, "w:line", "400");
          sp.setAttributeNS(W_NS, "w:lineRule", "exact");
        } else if (opts.lineOpt === "mult115") {
          sp.setAttributeNS(W_NS, "w:line", "276");
          sp.setAttributeNS(W_NS, "w:lineRule", "auto");
        } else if (opts.lineOpt === "mult15") {
          sp.setAttributeNS(W_NS, "w:line", "360");
          sp.setAttributeNS(W_NS, "w:lineRule", "auto");
        }
      }
    }
    return serializePackage(doc);
  }

  function optimizeDocInOoxml(oxml) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return oxml;
    const proofErrs = Array.from(body.getElementsByTagNameNS(W_NS, "proofErr"));
    for (const pe of proofErrs) pe.parentNode.removeChild(pe);
    const runs = Array.from(body.getElementsByTagNameNS(W_NS, "r"));
    for (const r of runs) {
      if (isInsideMathOrDrawing(r)) continue;
      const rPr = ensureChild(doc, r, W_NS, "rPr", true);
      ensureChild(doc, rPr, W_NS, "noProof", false);
    }
    return serializePackage(doc);
  }

  async function compressImagesInOoxml(oxml) {
    const parser = new DOMParser();
    const doc = parser.parseFromString(oxml, "application/xml");
    const parts = Array.from(doc.getElementsByTagNameNS(PKG_NS, "part"));
    let compressedCount = 0;
    let savedBytes = 0;

    for (const part of parts) {
      const cType = part.getAttribute("pkg:contentType") || part.getAttribute("contentType") || "";
      if (!cType.startsWith("image/") || cType.includes("svg")) continue;
      const binEl = part.getElementsByTagNameNS(PKG_NS, "binaryData")[0];
      if (!binEl || !binEl.textContent) continue;

      const rawB64 = binEl.textContent.replace(/\s+/g, "");
      const approxOrigBytes = Math.floor((rawB64.length * 3) / 4);
      if (approxOrigBytes < 40 * 1024) continue; // skip already tiny icons

      try {
        const imgUrl = `data:${cType};base64,${rawB64}`;
        const img = await new Promise((resolve, reject) => {
          const im = new Image();
          im.onload = () => resolve(im);
          im.onerror = reject;
          im.src = imgUrl;
        });

        const maxDim = 1600;
        let w = img.naturalWidth || img.width;
        let h = img.naturalHeight || img.height;
        if (w > maxDim || h > maxDim) {
          const sc = Math.min(maxDim / w, maxDim / h);
          w = Math.max(1, Math.round(w * sc));
          h = Math.max(1, Math.round(h * sc));
        }

        const canvas = document.createElement("canvas");
        canvas.width = w;
        canvas.height = h;
        const ctx = canvas.getContext("2d");
        ctx.drawImage(img, 0, 0, w, h);

        // Detect transparency on sampled pixels
        let hasAlpha = false;
        if (cType === "image/png") {
          const px = ctx.getImageData(0, 0, w, h).data;
          const step = Math.max(4, Math.floor(px.length / 1600) * 4);
          for (let i = 3; i < px.length; i += step) {
            if (px[i] < 250) { hasAlpha = true; break; }
          }
        }

        const targetMime = hasAlpha ? "image/png" : "image/jpeg";
        const dataUrl = hasAlpha ? canvas.toDataURL("image/png") : canvas.toDataURL("image/jpeg", 0.82);
        const newB64 = dataUrl.split(",")[1] || "";
        const newBytes = Math.floor((newB64.length * 3) / 4);

        if (newB64 && newBytes < approxOrigBytes * 0.85) {
          binEl.textContent = newB64;
          part.setAttribute("pkg:contentType", targetMime);
          savedBytes += (approxOrigBytes - newBytes);
          compressedCount++;
        }
      } catch (e) {
        // skip unsupported image codecs like EMF/WMF
      }
    }

    return { oxml: serializePackage(doc), compressedCount, savedBytes };
  }

  // ==================== DYNAMIC VISUAL PRO OOXML BUILDERS (WORD MAC) ====================

  const WPG_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";
  const WPS_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
  const A14_NS = "http://schemas.microsoft.com/office/drawing/2010/main";
  const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const EMU_PER_PT = 12700;

  function bgrToHex(bgr) {
    const r = (bgr & 0xFF).toString(16).padStart(2, "0");
    const g = ((bgr >> 8) & 0xFF).toString(16).padStart(2, "0");
    const b = ((bgr >> 16) & 0xFF).toString(16).padStart(2, "0");
    return (r + g + b).toUpperCase();
  }

  function wrapDrawingPackage(drawingInnerXml, wEmu, hEmu) {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
  <pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">
    <pkg:xmlData>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
      </Relationships>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">
    <pkg:xmlData>
      <w:document xmlns:w="${W_NS}" xmlns:wp="${WP_NS}" xmlns:a="${A_NS}" xmlns:wps="${WPS_NS}" xmlns:wpg="${WPG_NS}" xmlns:a14="${A14_NS}" xmlns:r="${R_NS}">
        <w:body>
          <w:p>
            <w:pPr><w:jc w:val="center"/></w:pPr>
            <w:r>
              <w:drawing>
                <wp:inline distT="0" distB="0" distL="0" distR="0">
                  <wp:extent cx="${wEmu}" cy="${hEmu}"/>
                  <wp:effectExtent l="0" t="0" r="0" b="0"/>
                  <wp:docPr id="${Math.floor(Math.random() * 90000) + 1000}" name="VthoeurnGraphic"/>
                  <wp:cNvGraphicFramePr/>
                  <a:graphic>
                    ${drawingInnerXml}
                  </a:graphic>
                </wp:inline>
              </w:drawing>
            </w:r>
          </w:p>
        </w:body>
      </w:document>
    </pkg:xmlData>
  </pkg:part>
</pkg:package>`;
  }

  function buildWpsShapeXml(opts) {
    const id = opts.id || 1;
    const x = Math.round((opts.x || 0) * EMU_PER_PT);
    const y = Math.round((opts.y || 0) * EMU_PER_PT);
    const w = Math.round((opts.w || 100) * EMU_PER_PT);
    const h = Math.round((opts.h || 40) * EMU_PER_PT);
    const prst = opts.prst || "roundRect";
    const fillHex = opts.fillHex;
    const lineHex = opts.lineHex;
    const lineW = Math.round((opts.lineW || 1.2) * EMU_PER_PT);
    const textColor = opts.textColor || "FFFFFF";
    const fontName = opts.fontName || "Khmer OS Siemreap";
    const fontSize = Math.round((opts.fontSize || 10) * 100);
    const bold = opts.bold ? ' b="1"' : "";
    const align = opts.align || "ctr";
    const lines = String(opts.text || "").split(/\r?\n/);

    const fillXml = fillHex
      ? `<a:solidFill><a:srgbClr val="${fillHex}"/></a:solidFill>`
      : `<a:noFill/>`;
    const lineXml = lineHex
      ? `<a:ln w="${lineW}"><a:solidFill><a:srgbClr val="${lineHex}"/></a:solidFill>${opts.dashed ? '<a:prstDash val="dash"/>' : ""}</a:ln>`
      : `<a:ln><a:noFill/></a:ln>`;

    const parasXml = lines.map((ln, idx) => {
      const sz = (idx === 0 && opts.titleSize) ? Math.round(opts.titleSize * 100) : fontSize;
      const clr = (idx === 0 && opts.titleColor) ? opts.titleColor : textColor;
      const bAttr = (idx === 0 && opts.titleBold) ? ' b="1"' : bold;
      return `<w:p><w:pPr><w:jc w:val="${align === "ctr" ? "center" : "left"}"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="${escapeXml(fontName)}" w:hAnsi="${escapeXml(fontName)}" w:cs="${escapeXml(fontName)}"/>${bAttr ? "<w:b/>" : ""}<w:noProof/><w:color w:val="${clr}"/><w:sz w:val="${Math.round(sz / 50)}"/><w:szCs w:val="${Math.round(sz / 50)}"/></w:rPr><w:t xml:space="preserve">${escapeXml(ln)}</w:t></w:r></w:p>`;
    }).join("");

    return `<wps:wsp>
      <wps:cNvSpPr${opts.isTextBox ? ' txBox="1"' : ""}/>
      <wps:spPr>
        <a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm>
        <a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>
        ${fillXml}
        ${lineXml}
      </wps:spPr>
      ${opts.text !== undefined && opts.text !== null ? `<wps:txbx><w:txbxContent>${parasXml}</w:txbxContent></wps:txbx>` : ""}
      <wps:bodyPr rot="0" vert="horz" wrap="square" lIns="63500" tIns="38100" rIns="63500" bIns="38100" anchor="ctr"/>
    </wps:wsp>`;
  }

  function buildGroupOoxml(wPt, hPt, items) {
    const wEmu = Math.round(wPt * EMU_PER_PT);
    const hEmu = Math.round(hPt * EMU_PER_PT);
    const shapesXml = items.map((it, idx) => buildWpsShapeXml(Object.assign({ id: idx + 1 }, it))).join("\n");
    const inner = `<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">
      <wpg:wgp>
        <wpg:cNvGrpSpPr/>
        <wpg:grpSpPr>
          <a:xfrm><a:off x="0" y="0"/><a:ext cx="${wEmu}" cy="${hEmu}"/><a:chOff x="0" y="0"/><a:chExt cx="${wEmu}" cy="${hEmu}"/></a:xfrm>
        </wpg:grpSpPr>
        ${shapesXml}
      </wpg:wgp>
    </a:graphicData>`;
    return wrapDrawingPackage(inner, wEmu, hEmu);
  }

  function buildEditableWordArtOoxml(spec, customText) {
    const wPt = 450;
    const hPt = 68;
    const wEmu = Math.round(wPt * EMU_PER_PT);
    const hEmu = Math.round(hPt * EMU_PER_PT);
    const txt = (customText && customText.trim()) ? customText.trim() : (spec.title || "ចំណងជើងទំនើប");
    const fillHex = bgrToHex(spec.c1);
    const accHex = bgrToHex(spec.c2 || spec.c1);
    const darkBg = (spec.id === "wa_darkPill" || spec.id === "wa_slant" || spec.id === "wa_neonBlue" || spec.id === "wa_neonGreen" || spec.id === "wa_neonPink");
    const boxFill = darkBg
      ? `<a:solidFill><a:srgbClr val="${spec.id === "wa_darkPill" ? "1B4A8B" : (spec.id === "wa_slant" ? "1F8D43" : "141B28")}"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="${accHex}"/></a:solidFill></a:ln>`
      : ((spec.id === "wa_framedTitle" || spec.id === "wa_khmerDouble")
        ? `<a:solidFill><a:srgbClr val="F0F6FA"/></a:solidFill><a:ln w="25400"><a:solidFill><a:srgbClr val="${accHex}"/></a:solidFill></a:ln>`
        : `<a:noFill/><a:ln><a:noFill/></a:ln>`);
    const warpPrst = spec.warp === 9 ? "textArchUp" : (spec.warp === 10 ? "textArchDown" : (spec.warp === 21 ? "textWave1" : "textNoShape"));

    const inner = `<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
      <wps:wsp>
        <wps:cNvSpPr txBox="1"/>
        <wps:spPr>
          <a:xfrm><a:off x="0" y="0"/><a:ext cx="${wEmu}" cy="${hEmu}"/></a:xfrm>
          <a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>
          ${boxFill}
        </wps:spPr>
        <wps:txbx>
          <w:txbxContent>
            <w:p>
              <w:pPr><w:jc w:val="center"/></w:pPr>
              <w:r>
                <w:rPr>
                  <w:rFonts w:ascii="Khmer OS Muol Light" w:hAnsi="Khmer OS Muol Light" w:cs="Khmer OS Muol Light"/>
                  <w:b/><w:noProof/>
                  <w:color w:val="${fillHex}"/>
                  <w:sz w:val="48"/><w:szCs w:val="48"/>
                  ${spec.outline ? `<a14:textOutline w="14000"><a14:solidFill><a14:srgbClr val="${accHex}"/></a14:solidFill></a14:textOutline>` : ""}
                  ${spec.glow ? `<a14:glow rad="76200"><a14:srgbClr val="${accHex}"/></a14:glow>` : ""}
                </w:rPr>
                <w:t xml:space="preserve">${escapeXml(txt)}</w:t>
              </w:r>
            </w:p>
          </w:txbxContent>
        </wps:txbx>
        <wps:bodyPr rot="0" vert="horz" wrap="square" anchor="ctr">
          <a:prstTxWarp prst="${warpPrst}"><a:avLst/></a:prstTxWarp>
        </wps:bodyPr>
      </wps:wsp>
    </a:graphicData>`;
    return wrapDrawingPackage(inner, wEmu, hEmu);
  }

  function buildIconOoxml(spec) {
    const items = [{
      x: 1, y: 1, w: 22, h: 22, prst: "ellipse",
      fillHex: bgrToHex(spec.c1), text: spec.glyph || "★",
      fontName: "Segoe UI Symbol", fontSize: 11, bold: true, align: "ctr", textColor: "FFFFFF"
    }];
    return buildGroupOoxml(24, 24, items);
  }

  function buildShapeOoxml(spec) {
    const ly = spec.layout || "callout";
    const c1 = bgrToHex(spec.c1);
    const c2 = bgrToHex(spec.c2 || spec.c1);
    const c3 = bgrToHex(spec.c3 || 0x222222);
    if (ly === "badge" || ly === "star" || ly === "hex") {
      const bw = ly === "badge" ? 140 : 72;
      const bh = ly === "badge" ? 28 : 72;
      const prst = ly === "star" ? "star8" : (ly === "hex" ? "hexagon" : "roundRect");
      return buildGroupOoxml(bw, bh, [{
        x: 0, y: 0, w: bw, h: bh, prst, fillHex: c1,
        lineHex: c2 !== c1 ? c2 : null, text: spec.title,
        fontName: "Khmer OS Siemreap", fontSize: 10, bold: true, align: "ctr", textColor: c3
      }]);
    }
    const cw = 468;
    const ch = (ly === "banner" || ly === "split" || ly === "chevron") ? 76 : ((ly === "stat" || ly === "frame") ? 88 : 68);
    const items = [];
    if (ly === "banner" || ly === "chevron") {
      items.push({ x: 0, y: 0, w: cw, h: ch, prst: ly === "chevron" ? "homePlate" : "rect", fillHex: c1 });
      items.push({ x: 0, y: 0, w: 8, h: ch, prst: "rect", fillHex: c2 });
      items.push({ x: 16, y: 6, w: cw - 24, h: ch - 12, isTextBox: true, prst: "rect", text: spec.title + "\n" + spec.body, fontName: "Khmer OS Muol Light", titleSize: 12.5, fontSize: 10, titleBold: true, align: "l", textColor: c3 });
    } else if (ly === "split") {
      items.push({ x: 0, y: 0, w: 160, h: ch, prst: "rect", fillHex: c1, text: spec.title, fontName: "Khmer OS Muol Light", fontSize: 11.5, bold: true, align: "ctr", textColor: "FFFFFF" });
      items.push({ x: 160, y: 0, w: cw - 160, h: ch, prst: "rect", fillHex: c2, text: spec.body, fontName: "Khmer OS Siemreap", fontSize: 10.5, align: "l", textColor: "FFFFFF" });
    } else if (ly === "underline") {
      items.push({ x: 4, y: 4, w: cw - 8, h: ch - 12, isTextBox: true, prst: "rect", text: spec.title + "\n" + spec.body, fontName: "Khmer OS Muol Light", titleSize: 12.5, fontSize: 10, titleBold: true, align: "l", textColor: c3 });
      items.push({ x: 4, y: ch - 6, w: cw - 8, h: 4, prst: "rect", fillHex: c2 });
    } else if (ly === "stat") {
      items.push({ x: 0, y: 0, w: cw, h: ch, prst: "roundRect", fillHex: c1, lineHex: c2 });
      items.push({ x: 14, y: 6, w: 150, h: ch - 12, isTextBox: true, prst: "rect", text: spec.title, fontName: "Segoe UI", fontSize: 22, bold: true, align: "ctr", textColor: c3 });
      items.push({ x: 170, y: 12, w: cw - 184, h: ch - 24, isTextBox: true, prst: "rect", text: spec.body, fontName: "Khmer OS Siemreap", fontSize: 11, align: "l", textColor: c3 });
    } else if (ly === "bubbleLeft" || ly === "bubbleRight" || ly === "cloud" || ly === "calloutUp" || ly === "calloutDown") {
      const prst = ly === "cloud" ? "cloudCallout" : "wedgeRoundRectCallout";
      items.push({ x: 0, y: 0, w: cw, h: ch, prst, fillHex: c1, lineHex: c2, text: spec.title + "\n" + spec.body, fontName: "Khmer OS Siemreap", titleSize: 11, fontSize: 10, titleBold: true, titleColor: c3, textColor: "222222", align: "l" });
    } else if (ly === "frame" || ly === "dashed") {
      items.push({ x: 0, y: 0, w: cw, h: ch, prst: "rect", fillHex: c1, lineHex: c2, lineW: 2.2, dashed: ly === "dashed", text: spec.title + "\n" + spec.body, fontName: "Khmer OS Muol Light", titleSize: 12, fontSize: 10, titleBold: true, align: "ctr", textColor: c3 });
    } else {
      const prst = ly === "folded" ? "foldedCorner" : (ly === "arrowTag" ? "homePlate" : "roundRect");
      items.push({ x: 0, y: 0, w: cw, h: ch, prst, fillHex: c1, lineHex: (ly === "card" || ly === "sticky") ? c2 : null });
      if (ly !== "arrowTag" && ly !== "folded") {
        items.push({ x: 0, y: 0, w: 7, h: ch, prst: "rect", fillHex: c2 });
      }
      items.push({ x: 14, y: 5, w: cw - 24, h: ch - 10, isTextBox: true, prst: "rect", text: spec.title + "\n" + spec.body, fontName: "Khmer OS Siemreap", titleSize: 11, fontSize: 10, titleBold: true, titleColor: ly === "arrowTag" ? "FFFFFF" : c3, textColor: ly === "arrowTag" ? "FFFFFF" : "222222", align: "l" });
    }
    return buildGroupOoxml(cw, ch, items);
  }

  function buildSmartArtOoxml(spec) {
    const ly = spec.layout || "chevron3";
    const items = spec.items || ["១", "២", "៣", "៤"];
    const cols = [bgrToHex(spec.c1), bgrToHex(spec.c2), bgrToHex(spec.c3), bgrToHex(spec.c4 || spec.c1), "743EB8", "0E888A"];
    const cw = 468;
    const tall = ["vertFlow4", "vTimeline5", "funnel5", "invPyramid", "gantt4", "orgExt", "hubSpoke", "cycle5", "onion4"].includes(ly);
    const ch = tall ? 210 : 165;
    const shapes = [];

    if (ly === "chevron3" || ly === "chevron5" || ly === "ipo") {
      const n = items.length, gap = 6, bw = (cw - gap * (n - 1)) / n;
      const prst = ly === "ipo" ? "roundRect" : "chevron";
      for (let i = 0; i < n; i++) {
        shapes.push({ x: i * (bw + gap), y: 38, w: bw, h: 84, prst, fillHex: cols[i % cols.length], text: items[i], fontSize: 9.5, bold: true, align: "ctr" });
      }
    } else if (ly === "vertFlow4" || ly === "vTimeline5") {
      const n = items.length, rh = (ch - 10 - (n - 1) * 10) / n;
      for (let i = 0; i < n; i++) {
        const y = 5 + i * (rh + 10);
        const c = cols[i % cols.length];
        shapes.push({ x: 12, y: y + (rh - 26) / 2, w: 26, h: 26, prst: "ellipse", fillHex: c, text: String(i + 1), fontName: "Segoe UI", fontSize: 10, bold: true, align: "ctr" });
        shapes.push({ x: 48, y, w: cw - 58, h: rh, prst: "roundRect", fillHex: c, text: items[i], fontSize: 9.5, bold: true, align: "l" });
      }
    } else if (ly === "swot" || ly === "priorityMatrix" || ly === "pdca") {
      const bw = 226, bh = 74;
      for (let i = 0; i < Math.min(4, items.length); i++) {
        shapes.push({ x: i % 2 === 0 ? 4 : 238, y: i < 2 ? 6 : 86, w: bw, h: bh, prst: "roundRect", fillHex: cols[i % cols.length], text: items[i] + "\n• ចំណុចសំខាន់...", fontSize: 9.5, bold: true, align: "ctr" });
      }
    } else if (ly === "compare3" || ly === "prosCons") {
      const bw = 148;
      for (let i = 0; i < Math.min(3, items.length); i++) {
        const x = 6 + i * 156, c = cols[i % cols.length];
        shapes.push({ x, y: 8, w: bw, h: 148, prst: "roundRect", fillHex: "F7F8FA", lineHex: c });
        shapes.push({ x, y: 8, w: bw, h: 34, prst: "rect", fillHex: c, text: items[i], fontSize: 9.5, bold: true, align: "ctr" });
        shapes.push({ x: x + 6, y: 46, w: bw - 12, h: 102, isTextBox: true, prst: "rect", text: "• ចំណុចទី ១\n• ចំណុចទី ២\n• ចំណុចទី ៣", fontSize: 9, textColor: "222222", align: "l" });
      }
    } else if (ly === "funnel5" || ly === "invPyramid") {
      const n = items.length, rh = (ch - 12) / n - 4;
      for (let i = 0; i < n; i++) {
        const w = Math.max(130, cw - 30 - i * 54);
        shapes.push({ x: (cw - w) / 2, y: 6 + i * (rh + 4), w, h: rh, prst: "roundRect", fillHex: cols[i % cols.length], text: items[i], fontSize: 9, bold: true, align: "ctr" });
      }
    } else if (ly === "venn2" || ly === "venn3") {
      const n = ly === "venn2" ? 2 : 3, r = 112;
      const pos = n === 2 ? [[115, 24], [235, 24]] : [[178, 6], [116, 52], [240, 52]];
      for (let i = 0; i < n; i++) {
        shapes.push({ x: pos[i][0], y: pos[i][1], w: r, h: r, prst: "ellipse", fillHex: cols[i % cols.length], lineHex: "FFFFFF", text: items[i], fontSize: 9.5, bold: true, align: "ctr" });
      }
    } else if (ly === "onion4") {
      for (let i = 0; i < 4; i++) {
        const sz = 196 - i * 42;
        shapes.push({ x: (cw - sz) / 2, y: (ch - sz) / 2, w: sz, h: sz, prst: "ellipse", fillHex: cols[i % cols.length], lineHex: "FFFFFF", text: i === 3 ? items[3] : "", fontSize: 8.5, bold: true, align: "ctr" });
      }
    } else if (ly === "staircase4") {
      for (let i = 0; i < 4; i++) {
        const h = 38 + i * 28;
        shapes.push({ x: 14 + i * 112, y: ch - h - 8, w: 104, h, prst: "roundRect", fillHex: cols[i % cols.length], text: items[i], fontSize: 9.5, bold: true, align: "ctr" });
      }
    } else if (ly === "orgExt" || ly === "dualDecision") {
      shapes.push({ x: 154, y: 6, w: 160, h: 44, prst: "roundRect", fillHex: cols[0], text: spec.title, fontSize: 10, bold: true, align: "ctr" });
      shapes.push({ x: 44, y: 74, w: 170, h: 40, prst: "roundRect", fillHex: cols[1], text: items[0], fontSize: 9.5, bold: true, align: "ctr" });
      shapes.push({ x: 254, y: 74, w: 170, h: 40, prst: "roundRect", fillHex: cols[2], text: items[1] || "ផ្នែកទី ២", fontSize: 9.5, bold: true, align: "ctr" });
      for (let i = 0; i < 4 && (i + 2) < items.length; i++) {
        shapes.push({ x: 8 + i * 115, y: 138, w: 106, h: 42, prst: "roundRect", fillHex: cols[(i + 2) % cols.length], text: items[i + 2], fontSize: 8.5, bold: true, align: "ctr" });
      }
    } else if (ly === "hubSpoke" || ly === "cycle5") {
      shapes.push({ x: 184, y: 68, w: 100, h: 74, prst: "ellipse", fillHex: cols[0], text: spec.title, fontSize: 9.5, bold: true, align: "ctr" });
      const n = items.length;
      for (let i = 0; i < n; i++) {
        const ang = (2 * Math.PI * i / n) - Math.PI / 2;
        const cx = 234 + Math.cos(ang) * 155 - 52;
        const cy = 105 + Math.sin(ang) * 74 - 20;
        shapes.push({ x: cx, y: cy, w: 104, h: 40, prst: "roundRect", fillHex: cols[(i + 1) % cols.length], text: items[i], fontSize: 8.8, bold: true, align: "ctr" });
      }
    } else {
      const n = Math.min(items.length, 4), gap = 8, bw = (cw - gap * (n + 1)) / n;
      for (let i = 0; i < n; i++) {
        const x = gap + i * (bw + gap), c = cols[i % cols.length];
        shapes.push({ x, y: 14, w: bw, h: 42, prst: "roundRect", fillHex: c, text: items[i], fontSize: 9.2, bold: true, align: "ctr" });
        shapes.push({ x, y: 62, w: bw, h: 88, prst: "roundRect", fillHex: "F5F7FA", lineHex: c, text: "សរសេរខ្លឹមសារ\n• ចំណុច ១\n• ចំណុច ២", fontSize: 8.5, textColor: "222222", align: "l" });
      }
    }
    return buildGroupOoxml(cw, ch, shapes);
  }

  function buildChartOoxmlFromTemplate(baseOoxml, spec) {
    if (!baseOoxml) return null;
    const parser = new DOMParser();
    const doc = parser.parseFromString(baseOoxml, "application/xml");
    const C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    const parts = Array.from(doc.getElementsByTagNameNS(PKG_NS, "part"));
    const c1 = bgrToHex(spec.c1), c2 = bgrToHex(spec.c2), c3 = bgrToHex(spec.c3);

    for (const part of parts) {
      const name = part.getAttribute("pkg:name") || part.getAttribute("name") || "";
      if (name === "/word/charts/chart1.xml") {
        // Update chart title text
        const titleTs = Array.from(part.getElementsByTagNameNS(A_NS, "t"));
        if (titleTs.length > 0 && spec.title) {
          titleTs[0].textContent = spec.title;
        }
        // Update grouping if stacked/percentStacked
        const groupings = Array.from(part.getElementsByTagNameNS(C_NS, "grouping"));
        if (groupings.length > 0) {
          if (spec.id.includes("Stacked") || spec.id.includes("stacked")) {
            groupings[0].setAttribute("val", spec.id.includes("Pct100") ? "percentStacked" : "stacked");
          }
        }
        // Update holeSize for thin donut
        if (spec.id === "ch_donutThin") {
          const holes = Array.from(part.getElementsByTagNameNS(C_NS, "holeSize"));
          if (holes.length > 0) holes[0].setAttribute("val", "75");
        }
        // Update radarStyle for filled radar
        if (spec.id === "ch_radarFilled") {
          const rStyles = Array.from(part.getElementsByTagNameNS(C_NS, "radarStyle"));
          if (rStyles.length > 0) rStyles[0].setAttribute("val", "filled");
        }
      } else if (name === "/word/charts/colors1.xml") {
        const clrs = Array.from(part.getElementsByTagNameNS(A_NS, "srgbClr"));
        const pal = [c1, c2, c3, "0E888A", "743EB8", "DA9414"];
        clrs.forEach((el, idx) => {
          el.setAttribute("val", pal[idx % pal.length]);
        });
      }
    }
    return serializePackage(doc);
  }

  global.VthoeurnOoxml = {
    repairKhmerPdfText,
    cleanAITextString,
    segmentKhmerText,
    adjustCharSpacingInOoxml,
    justifyKhmerOoxml,
    cleanAIOoxml,
    convertMathInOoxml,
    detectKhmerHeadingLevel,
    setOutlineLevelInOoxml,
    buildTocInsertOoxml,
    mergePdfBrokenLinesText,
    mergeBrokenPdfLinesInOoxml,
    buildPageNumberFooterOoxml,
    wrapContentAsLandscapeOoxml,
    fixImagesInOoxml,
    fixTablesInOoxml,
    fixListIndentInOoxml,
    syncKhmerEnglishFontsInOoxml,
    optimizeDocInOoxml,
    compressImagesInOoxml,
    buildEditableWordArtOoxml,
    buildIconOoxml,
    buildShapeOoxml,
    buildSmartArtOoxml,
    buildChartOoxmlFromTemplate
  };
})(window);
