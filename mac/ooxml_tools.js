(function (global) {
  "use strict";

  const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math";
  const XML_NS = "http://www.w3.org/XML/1998/namespace";
  const PKG_NS = "http://schemas.openxmlformats.org/office/2006/xmlPackage";

  function isKhmerLetter(c) {
    return c >= "\u1780" && c <= "\u17DD";
  }
  function isConsonantOrIndep(c) {
    return c >= "\u1780" && c <= "\u17B3";
  }
  function isDependentVowelOrSign(c) {
    const code = c.charCodeAt(0);
    return (code >= 0x17B6 && code <= 0x17D1) || code === 0x17CC || code === 0x17D3 || code === 0x17DD;
  }
  function isValidBreakPosition(text, pos) {
    if (pos <= 0 || pos >= text.length) return false;
    const prev = text[pos - 1];
    const curr = text[pos];
    if (prev === "\u17D2" || curr === "\u17D2" || isDependentVowelOrSign(curr)) return false;
    return isKhmerLetter(prev) && isConsonantOrIndep(curr);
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

  function segmentKhmerText(text) {
    if (!text || !containsKhmer(text)) return text;
    const clean = text.replace(/\u200B/g, "");
    const breakSet = new Set();

    if (typeof Intl !== "undefined" && typeof Intl.Segmenter === "function") {
      try {
        const seg = new Intl.Segmenter("km", { granularity: "word" });
        for (const part of seg.segment(clean)) {
          const prev = part.index;
          const pos = prev + part.segment.length;
          if (pos - prev >= 6 && containsKhmer(part.segment)) {
            let seenVowel = false;
            for (let k = prev; k < pos; k++) {
              if (isDependentVowelOrSign(clean[k])) {
                seenVowel = true;
                continue;
              }
              if (k > prev && seenVowel && isValidBreakPosition(clean, k)) {
                if (hasVowelAfterConsonant(clean, k)) {
                  breakSet.add(k);
                  seenVowel = false;
                }
              }
            }
          }
          if (isValidBreakPosition(clean, pos)) {
            breakSet.add(pos);
          }
        }
      } catch (e) {
        // Fallback below
      }
    }

    if (breakSet.size === 0) {
      let seenVowel = false;
      for (let k = 0; k < clean.length; k++) {
        if (isDependentVowelOrSign(clean[k])) {
          seenVowel = true;
          continue;
        }
        if (k > 0 && seenVowel && isValidBreakPosition(clean, k)) {
          if (hasVowelAfterConsonant(clean, k)) {
            breakSet.add(k);
            seenVowel = false;
          }
        }
      }
    }

    if (breakSet.size === 0) return clean;
    const indices = Array.from(breakSet).sort((a, b) => a - b);
    let out = "";
    let last = 0;
    for (const idx of indices) {
      out += clean.slice(last, idx) + "\u200B";
      last = idx;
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

    const paragraphs = Array.from(body.getElementsByTagNameNS(W_NS, "p"));
    for (const p of paragraphs) {
      if (isInsideMathOrDrawing(p)) continue;

      const pPr = ensureChild(doc, p, W_NS, "pPr", true);
      const jc = ensureChild(doc, pPr, W_NS, "jc", false);
      jc.setAttributeNS(W_NS, "w:val", "both");

      // Clean spaces and segment Khmer runs
      const runs = Array.from(p.getElementsByTagNameNS(W_NS, "r"));
      for (const r of runs) {
        if (isInsideMathOrDrawing(r)) continue;
        const rPr = ensureChild(doc, r, W_NS, "rPr", true);
        ensureChild(doc, rPr, W_NS, "noProof", false);

        const ts = Array.from(r.getElementsByTagNameNS(W_NS, "t"));
        for (const t of ts) {
          let s = t.textContent || "";
          s = s.replace(/\u200B/g, "");
          s = s.replace(/[\u00A0\u2000-\u200A\u202F\u205F\u3000]/g, " ");
          s = s.replace(/ {2,}/g, " ");
          s = segmentKhmerText(s);
          t.textContent = s;
          t.setAttributeNS(XML_NS, "xml:space", "preserve");
        }
      }

      // Trim trailing space on last text node of paragraph
      const allTs = Array.from(p.getElementsByTagNameNS(W_NS, "t")).filter(t => !isInsideMathOrDrawing(t));
      if (allTs.length > 0) {
        allTs[0].textContent = (allTs[0].textContent || "").replace(/^ +/, "");
        const lastT = allTs[allTs.length - 1];
        lastT.textContent = (lastT.textContent || "").replace(/ +$/, "");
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

    // 2. Clean run & paragraph AI shading/highlights/spacing/invisible chars/markdown while keeping colors & shapes
    const runs = Array.from(body.getElementsByTagNameNS(W_NS, "r"));
    for (const r of runs) {
      if (isInsideMathOrDrawing(r)) continue;
      const rPr = Array.from(r.childNodes).find(c => c.nodeType === 1 && c.localName === "rPr" && c.namespaceURI === W_NS);
      if (rPr) {
        removeDirectChild(rPr, W_NS, "highlight");
        removeDirectChild(rPr, W_NS, "shd");
        removeDirectChild(rPr, W_NS, "spacing");
      }
      const ts = Array.from(r.getElementsByTagNameNS(W_NS, "t"));
      for (const t of ts) {
        let s = t.textContent || "";
        s = s.replace(/[\u200B\uFEFF\u2060\u00AD\u200E\u200F\u202A-\u202E\u2028\u2029]/g, "");
        s = s.replace(/ \u2014 /g, " - ").replace(/[\u2014\u2013]/g, "-");
        s = s.replace(/[\u201C\u201D]/g, '"').replace(/[\u2018\u2019]/g, "'");
        s = s.replace(/\*\*/g, "").replace(/`/g, "");
        t.textContent = s;
        t.setAttributeNS(XML_NS, "xml:space", "preserve");
      }
    }

    const paragraphs = Array.from(body.getElementsByTagNameNS(W_NS, "p"));
    for (const p of paragraphs) {
      if (isInsideMathOrDrawing(p)) continue;
      if (!isInsideTable(p) && !paragraphHasVisualObject(p)) {
        const pPr = Array.from(p.childNodes).find(c => c.nodeType === 1 && c.localName === "pPr" && c.namespaceURI === W_NS);
        if (pPr) {
          removeDirectChild(pPr, W_NS, "shd");
          removeDirectChild(pPr, W_NS, "pBdr");
        }
      }
      // Strip leading Markdown heading hashes like "### "
      const ts = Array.from(p.getElementsByTagNameNS(W_NS, "t")).filter(t => !isInsideMathOrDrawing(t));
      if (ts.length > 0) {
        ts[0].textContent = (ts[0].textContent || "").replace(/^#{1,6}\s+/, "");
      }
    }

    // 3. Remove consecutive blank paragraphs safely (never deleting Shape/Chart/Math anchors)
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

    justifyBody(doc, body);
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

  function detectKhmerHeadingLevel(rawText) {
    if (!rawText) return 0;
    const t = rawText.replace(/[\u200B\r\n\u0007]/g, "").trim();
    if (!t || t.length > 130) return 0;

    if (/^(ជំពូក|ផ្នែកទី|មេរៀនទី|CHAPTER\b|PART\b)/i.test(t)) return 1;

    const frontBack = [
      "សេចក្តីផ្តើម", "អារម្ភកថា", "សេចក្តីថ្លែងអំណរគុណ", "មូលន័យសង្ខេប",
      "សេចក្តីសន្និដ្ឋាន", "អនុសាសន៍", "សំណូមពរ", "ឯកសារយោង", "ឧបសម្ព័ន្ធ",
      "បញ្ជីតារាង", "បញ្ជីរូបភាព", "abstract", "introduction", "conclusion", "references", "appendix"
    ];
    const lower = t.toLowerCase();
    if (t.length <= 60) {
      for (const title of frontBack) {
        if (lower === title || lower.startsWith(title + " ") || lower.startsWith(title + "៖") || lower.startsWith(title + ":")) {
          return 1;
        }
      }
    }

    if (/^[\u17E0-\u17E90-9]{1,2}[\.\-\u2013][\u17E0-\u17E90-9]{1,2}[\.\-\u2013][\u17E0-\u17E90-9]{1,2}[\.\-\u2013][\u17E0-\u17E90-9]{1,2}\s+\S/.test(t)) return 4;
    if (/^[\u17E0-\u17E90-9]{1,2}[\.\-\u2013][\u17E0-\u17E90-9]{1,2}[\.\-\u2013][\u17E0-\u17E90-9]{1,2}(?!\s*[\.\-\u2013\u17E0-\u17E90-9])\s+\S/.test(t)) return 3;
    if (/^[\u17E0-\u17E90-9]{1,2}[\.\-\u2013][\u17E0-\u17E90-9]{1,2}(?!\s*[\.\-\u2013\u17E0-\u17E90-9])\s+\S/.test(t)) return 2;
    if (t.length <= 80 && !t.endsWith("។") && /^(I|II|III|IV|V|VI|VII|VIII|IX|X|XI|XII)\.\s+\S/.test(t)) return 2;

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

  function mergePdfBrokenLinesText(rawText) {
    if (!rawText) return "";
    const lines = rawText.replace(/\r\n/g, "\n").replace(/\r/g, "\n").split("\n");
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

  global.VthoeurnOoxml = {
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
    compressImagesInOoxml
  };
})(window);
