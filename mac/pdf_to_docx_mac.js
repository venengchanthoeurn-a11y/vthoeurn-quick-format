/* global Office, Word, DecompressionStream, CompressionStream */
(function (global) {
  "use strict";

  // ==================== 1. KHMER PDF UNICODE REPAIR (100% PARITY WITH WINDOWS C#) ====================
  const KH_CLUSTER = "[\u1780-\u17A2](?:\u17D2[\u1780-\u17A2])*[\u17C9\u17CA]?";
  const RX_SPACE_BEFORE_MARK = /([\u1780-\u17D3])[ \t\u00A0]+([\u17B6-\u17D3\u17DD])/g;
  const RX_SPACE_AFTER_COENG = /\u17D2[ \t\u00A0]+([\u1780-\u17A2])/g;
  const RX_SPLIT_AO = new RegExp("(^|[^\u1780-\u17A2\u17D2])\u17C1(" + KH_CLUSTER + ")\u17B6", "g");
  const RX_SPLIT_AU = new RegExp("(^|[^\u1780-\u17A2\u17D2])\u17C1(" + KH_CLUSTER + ")\u17C5", "g");
  const RX_SPLIT_OE = new RegExp("(^|[^\u1780-\u17A2\u17D2])\u17C1(" + KH_CLUSTER + ")\u17B8", "g");
  const RX_SPLIT_YA = new RegExp("(^|[^\u1780-\u17A2\u17D2])\u17C1(" + KH_CLUSTER + ")\u17C0", "g");
  const RX_SPLIT_UE = new RegExp("(^|[^\u1780-\u17A2\u17D2])\u17C1(" + KH_CLUSTER + ")\u17BF", "g");
  const RX_LEAD_COENG_RO = /(^|[^\u1780-\u17A2])\u17D2\u179A([\u1780-\u17A2])/g;
  const RX_LEAD_PRE_VOWEL = new RegExp("(^|[^\u1780-\u17A2\u17D2])([\u17C1\u17C2\u17C3])(" + KH_CLUSTER + ")", "g");
  const RX_VOWEL_BEFORE_COENG = /([\u17B6-\u17C5])(\u17D2[\u1780-\u17A2])/g;
  const RX_VOWEL_BEFORE_REG = /([\u17B6-\u17C5])([\u17C9\u17CA])/g;
  const RX_SIGN_BEFORE_VOWEL = /([\u17C6-\u17C8\u17CB-\u17D1\u17DD])([\u17B6-\u17C5])/g;
  const RX_DUP_MARK = /([\u17B6-\u17D1\u17DD])\1+/g;

  function containsKhmer(s) { return /[\u1780-\u17FF]/.test(String(s || "")); }

  function repairKhmerPdfText(input) {
    let s = String(input || "");
    if (!containsKhmer(s)) return { text: s, repairs: 0 };
    let repairs = 0;
    const apply = (fn) => { const n = fn(s); if (n !== s) { s = n; repairs++; } };
    apply((t) => t.replace(/[\uFEFF\u00AD\u200C\u200D]/g, ""));
    apply((t) => t.replace(RX_SPACE_BEFORE_MARK, "$1$2").replace(RX_SPACE_AFTER_COENG, "\u17D2$1"));
    apply((t) => t.replace(RX_LEAD_COENG_RO, "$1$2\u17D2\u179A"));
    apply((t) => t.replace(RX_SPLIT_AO, "$1$2\u17C4").replace(RX_SPLIT_AU, "$1$2\u17C5").replace(RX_SPLIT_OE, "$1$2\u17BE").replace(RX_SPLIT_YA, "$1$2\u17C0").replace(RX_SPLIT_UE, "$1$2\u17BF"));
    apply((t) => t.replace(RX_LEAD_PRE_VOWEL, "$1$3$2"));
    apply((t) => t.replace(/\u17C1\u17B6/g, "\u17C4").replace(/\u17C1\u17B8/g, "\u17BE").replace(/\u17C1\u17C0/g, "\u17C0").replace(/\u17C1\u17BF/g, "\u17BF").replace(/\u17C1\u17C5/g, "\u17C5"));
    for (let p = 0; p < 2; p++) {
      const prev = s;
      s = s.replace(RX_VOWEL_BEFORE_COENG, "$2$1").replace(RX_VOWEL_BEFORE_REG, "$2$1").replace(RX_SIGN_BEFORE_VOWEL, "$2$1").replace(RX_DUP_MARK, "$1");
      if (s !== prev) repairs++; else break;
    }
    return { text: s, repairs };
  }

  // ==================== 2. ZLIB / PNG-PREDICTOR DECOMPRESSOR (SAFARI/WEBKIT & NODE) ====================
  async function zlibDecompress(u8) {
    if (!u8 || u8.length < 2) return u8 || new Uint8Array(0);
    if (typeof process !== "undefined" && process.versions && process.versions.node) {
      const zlib = require("zlib");
      try { return new Uint8Array(zlib.inflateSync(u8)); } catch (e) {
        try { return new Uint8Array(zlib.inflateRawSync(u8)); } catch (e2) { return u8; }
      }
    }
    if (typeof DecompressionStream !== "undefined") {
      for (const fmt of ["deflate", "deflate-raw"]) {
        try {
          const ds = new DecompressionStream(fmt);
          const w = ds.writable.getWriter();
          w.write(u8); w.close();
          const buf = await new Response(ds.readable).arrayBuffer();
          return new Uint8Array(buf);
        } catch (e) { /* try next */ }
      }
    }
    return u8;
  }

  function undoPngPredictor(data, columns, colors, bpc) {
    if (!data || columns <= 0) return data;
    const bpp = Math.max(1, Math.floor((colors * bpc + 7) / 8));
    const stride = Math.floor((columns * colors * bpc + 7) / 8);
    const rowSize = stride + 1;
    if (rowSize <= 1 || data.length < rowSize) return data;
    const rows = Math.floor(data.length / rowSize);
    const out = new Uint8Array(rows * stride);
    const prev = new Uint8Array(stride);
    for (let r = 0; r < rows; r++) {
      const inOff = r * rowSize, outOff = r * stride, filt = data[inOff];
      for (let c = 0; c < stride; c++) {
        const raw = data[inOff + 1 + c];
        const left = c >= bpp ? out[outOff + c - bpp] : 0;
        const up = prev[c];
        const ul = c >= bpp ? prev[c - bpp] : 0;
        let v = raw;
        if (filt === 1) v = raw + left;
        else if (filt === 2) v = raw + up;
        else if (filt === 3) v = raw + ((left + up) >> 1);
        else if (filt === 4) {
          const p = left + up - ul, pa = Math.abs(p - left), pb = Math.abs(p - up), pc = Math.abs(p - ul);
          v = raw + ((pa <= pb && pa <= pc) ? left : (pb <= pc ? up : ul));
        }
        out[outOff + c] = v & 0xFF;
      }
      prev.set(out.subarray(outOff, outOff + stride), 0);
    }
    return out;
  }

  function bytesToLatin1(u8, start, end) {
    const s = start || 0, e = end == null ? u8.length : end;
    let out = "";
    for (let i = s; i < e; i += 0x8000) out += String.fromCharCode.apply(null, u8.subarray(i, Math.min(e, i + 0x8000)));
    return out;
  }

  function getInt(dict, key, defVal) {
    const m = new RegExp("/" + key + "\\s+(-?\\d+)").exec(dict || "");
    return m ? parseInt(m[1], 10) : defVal;
  }
  function getRef(dict, key) {
    const m = new RegExp("/" + key + "\\s+(\\d+)\\s+\\d+\\s+R\\b").exec(dict || "");
    return m ? parseInt(m[1], 10) : -1;
  }
  function extractArray(dict, key) {
    const m = new RegExp("/" + key + "\\s*\\[").exec(dict || "");
    if (!m) return "";
    let depth = 0, st = m.index + m[0].length - 1;
    for (let i = st; i < dict.length; i++) {
      if (dict[i] === "[") depth++;
      else if (dict[i] === "]") { depth--; if (depth === 0) return dict.slice(st, i + 1); }
    }
    return "";
  }
  function extractSubDict(dict, key) {
    const m = new RegExp("/" + key + "\\s*<<").exec(dict || "");
    if (!m) return "";
    let depth = 0, st = m.index + m[0].length - 2;
    for (let i = st; i + 1 < dict.length; i++) {
      if (dict[i] === "<" && dict[i + 1] === "<") { depth++; i++; }
      else if (dict[i] === ">" && dict[i + 1] === ">") { depth--; i++; if (depth === 0) return dict.slice(st, i + 1); }
    }
    return "";
  }

  // ==================== 3. PDF OBJECT READER + /ToUnicode + /W + IMAGES ====================
  async function parsePdfBytes(pdfBytes) {
    const u8 = pdfBytes instanceof Uint8Array ? pdfBytes : new Uint8Array(pdfBytes);
    const latin1 = bytesToLatin1(u8);
    const objOffsets = new Map();
    const cache = new Map();

    const rxObj = /(?:^|[\r\n\s])(\d+)\s+\d+\s+obj(?=[\s<[/\(])/g;
    let mo;
    while ((mo = rxObj.exec(latin1)) !== null) {
      objOffsets.set(parseInt(mo[1], 10), mo.index + mo[0].length);
    }

    async function getObject(id) {
      if (cache.has(id)) return cache.get(id);
      if (!objOffsets.has(id)) return null;
      const off = objOffsets.get(id);
      let endObj = latin1.indexOf("endobj", off);
      if (endObj < 0) endObj = latin1.length;
      const stmPos = latin1.indexOf("stream", off);
      const res = { dictText: "", streamBytes: null };
      if (stmPos > 0 && stmPos < endObj) {
        res.dictText = latin1.slice(off, stmPos).trim();
        let dStart = stmPos + 6;
        if (u8[dStart] === 13) dStart++;
        if (u8[dStart] === 10) dStart++;
        let dEnd = latin1.lastIndexOf("endstream", endObj);
        if (dEnd < dStart) dEnd = endObj;
        while (dEnd > dStart && (u8[dEnd - 1] === 10 || u8[dEnd - 1] === 13)) dEnd--;
        const raw = u8.subarray(dStart, dEnd);
        const isFlate = res.dictText.indexOf("/FlateDecode") !== -1;
        const isDct = res.dictText.indexOf("/DCTDecode") !== -1;
        if (isFlate && !isDct) {
          let dec = await zlibDecompress(raw);
          const pred = getInt(res.dictText, "Predictor", 1);
          if (pred >= 10) dec = undoPngPredictor(dec, getInt(res.dictText, "Columns", 1), getInt(res.dictText, "Colors", 1), getInt(res.dictText, "BitsPerComponent", 8));
          res.streamBytes = dec;
        } else {
          res.streamBytes = raw;
        }
      } else {
        res.dictText = latin1.slice(off, endObj).trim();
      }
      cache.set(id, res);
      return res;
    }

    // Expand /ObjStm compressed object streams
    for (const [id, off] of objOffsets.entries()) {
      if (latin1.slice(off, off + 320).indexOf("/ObjStm") !== -1) {
        try {
          const stm = await getObject(id);
          if (!stm || !stm.streamBytes) continue;
          const first = getInt(stm.dictText, "First", -1);
          const n = getInt(stm.dictText, "N", 0);
          if (first < 0 || n <= 0 || first >= stm.streamBytes.length) continue;
          const hdr = bytesToLatin1(stm.streamBytes, 0, first).trim().split(/\s+/);
          const entries = [];
          for (let i = 0; i + 1 < hdr.length && entries.length < n; i += 2) {
            entries.push([parseInt(hdr[i], 10), first + parseInt(hdr[i + 1], 10)]);
          }
          const body = bytesToLatin1(stm.streamBytes);
          for (let i = 0; i < entries.length; i++) {
            const st = entries[i][1], en = (i + 1 < entries.length) ? entries[i + 1][1] : body.length;
            if (st >= 0 && en > st) cache.set(entries[i][0], { dictText: body.slice(st, en).trim(), streamBytes: null });
          }
        } catch (e) { /* ignore */ }
      }
    }

    async function resolveDictText(parent, key) {
      const r = getRef(parent, key);
      if (r > 0) { const o = await getObject(r); return o ? o.dictText : ""; }
      return extractSubDict(parent, key);
    }

    // Find page IDs via Catalog -> Pages tree
    let pagesRoot = -1;
    for (const id of objOffsets.keys()) {
      const o = await getObject(id);
      if (o && /\/Type\s*\/Catalog\b/.test(o.dictText)) { pagesRoot = getRef(o.dictText, "Pages"); if (pagesRoot > 0) break; }
    }
    if (pagesRoot < 0) {
      for (const [, o] of cache.entries()) {
        if (/\/Type\s*\/Catalog\b/.test(o.dictText)) { pagesRoot = getRef(o.dictText, "Pages"); if (pagesRoot > 0) break; }
      }
    }
    const pageIds = [], visited = new Set();
    async function collectPages(nid) {
      if (nid <= 0 || visited.has(nid)) return;
      visited.add(nid);
      const o = await getObject(nid);
      if (!o) return;
      if (/\/Type\s*\/Page(?!s)\b/.test(o.dictText)) { pageIds.push(nid); return; }
      let kids = extractArray(o.dictText, "Kids");
      if (!kids) { const kr = getRef(o.dictText, "Kids"); if (kr > 0) { const ko = await getObject(kr); if (ko) kids = ko.dictText; } }
      const rxR = /(\d+)\s+\d+\s+R/g; let rm;
      while ((rm = rxR.exec(kids || "")) !== null) await collectPages(parseInt(rm[1], 10));
    }
    if (pagesRoot > 0) await collectPages(pagesRoot);

    function hexToUtf16(hex) {
      let h = String(hex || "").replace(/\s+/g, "");
      if (h.length % 2 !== 0) h += "0";
      if (h.length === 2) return String.fromCharCode(parseInt(h, 16));
      let out = "";
      for (let i = 0; i + 3 < h.length; i += 4) {
        const c = parseInt(h.slice(i, i + 4), 16);
        if (c > 0) out += String.fromCharCode(c);
      }
      return out;
    }

    function parseCMap(txt) {
      const cm = { map1: new Map(), map2: new Map(), codeByteLen: 2 };
      const cs = /begincodespacerange([\s\S]*?)endcodespacerange/.exec(txt);
      if (cs) { const hm = /<([0-9A-Fa-f]+)>/.exec(cs[1]); if (hm) cm.codeByteLen = hm[1].length <= 2 ? 1 : 2; }
      const rxCharBlk = /beginbfchar([\s\S]*?)endbfchar/g; let bm;
      while ((bm = rxCharBlk.exec(txt)) !== null) {
        const rxP = /<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>/g; let pm;
        while ((pm = rxP.exec(bm[1])) !== null) {
          const src = parseInt(pm[1], 16), dst = hexToUtf16(pm[2]);
          if (pm[1].length <= 2) cm.map1.set(src, dst); else cm.map2.set(src, dst);
        }
      }
      const rxRngBlk = /beginbfrange([\s\S]*?)endbfrange/g; let rm;
      while ((rm = rxRngBlk.exec(txt)) !== null) {
        const rxR = /<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*(?:<([0-9A-Fa-f]+)>|\[([^\]]+)\])/g; let m;
        while ((m = rxR.exec(rm[1])) !== null) {
          const lo = parseInt(m[1], 16), hi = Math.min(lo + 4096, parseInt(m[2], 16)), is1 = m[1].length <= 2;
          if (m[3]) {
            const dh = m[3];
            if (dh.length === 4) {
              const baseU = parseInt(dh, 16);
              for (let k = lo; k <= hi; k++) (is1 ? cm.map1 : cm.map2).set(k, String.fromCharCode(baseU + (k - lo)));
            } else if (dh.length >= 8) {
              const pre = hexToUtf16(dh.slice(0, -4)), lastU = parseInt(dh.slice(-4), 16);
              for (let k = lo; k <= hi; k++) (is1 ? cm.map1 : cm.map2).set(k, pre + String.fromCharCode(lastU + (k - lo)));
            }
          } else if (m[4]) {
            const rxH = /<([0-9A-Fa-f]+)>/g; let hm, idx = 0;
            while ((hm = rxH.exec(m[4])) !== null && (lo + idx) <= hi) {
              (is1 ? cm.map1 : cm.map2).set(lo + idx, hexToUtf16(hm[1])); idx++;
            }
          }
        }
      }
      return cm;
    }

    function decodeCMap(cm, raw) {
      let sb = "", i = 0;
      while (i < raw.length) {
        if (cm.codeByteLen === 2 && i + 1 < raw.length) {
          const k2 = (raw[i] << 8) | raw[i + 1];
          if (cm.map2.has(k2)) { sb += cm.map2.get(k2); i += 2; continue; }
        }
        const k1 = raw[i];
        if (cm.map1.has(k1)) { sb += cm.map1.get(k1); i++; continue; }
        if (cm.codeByteLen === 2 && i + 1 < raw.length) { const k2 = (raw[i] << 8) | raw[i + 1]; if (k2 >= 32) sb += String.fromCharCode(k2); i += 2; }
        else { if (k1 >= 32 && k1 < 127) sb += String.fromCharCode(k1); i++; }
      }
      return sb;
    }

    function tokenize(cs) {
      const toks = []; let i = 0, len = cs.length;
      while (i < len) {
        const c = cs[i];
        if (c <= " ") { i++; continue; }
        if (c === "%") { while (i < len && cs[i] !== "\n" && cs[i] !== "\r") i++; continue; }
        if (c === "(") {
          let st = i, d = 0;
          while (i < len) {
            if (cs[i] === "\\" && i + 1 < len) { i += 2; continue; }
            if (cs[i] === "(") d++; else if (cs[i] === ")") { d--; if (d === 0) { i++; break; } }
            i++;
          }
          toks.push(cs.slice(st, i)); continue;
        }
        if (c === "<") {
          if (cs[i + 1] === "<") {
            let st = i, d = 0;
            while (i + 1 < len) {
              if (cs[i] === "<" && cs[i + 1] === "<") { d++; i += 2; continue; }
              if (cs[i] === ">" && cs[i + 1] === ">") { d--; i += 2; if (d === 0) break; continue; }
              if (cs[i] === "(") { let pd = 0; while (i < len) { if (cs[i] === "\\" && i + 1 < len) { i += 2; continue; } if (cs[i] === "(") pd++; else if (cs[i] === ")") { pd--; if (pd === 0) { i++; break; } } i++; } continue; }
              i++;
            }
            toks.push(cs.slice(st, i)); continue;
          }
          const st = i, cl = cs.indexOf(">", i + 1); i = cl >= 0 ? cl + 1 : len;
          toks.push(cs.slice(st, i)); continue;
        }
        if (c === "[") {
          let st = i, d = 0;
          while (i < len) {
            if (cs[i] === "(") { let pd = 0; while (i < len) { if (cs[i] === "\\" && i + 1 < len) { i += 2; continue; } if (cs[i] === "(") pd++; else if (cs[i] === ")") { pd--; if (pd === 0) { i++; break; } } i++; } continue; }
            if (cs[i] === "<" && cs[i + 1] !== "<") { const cl = cs.indexOf(">", i + 1); i = cl >= 0 ? cl + 1 : len; continue; }
            if (cs[i] === "[") d++; else if (cs[i] === "]") { d--; if (d === 0) { i++; break; } }
            i++;
          }
          toks.push(cs.slice(st, i)); continue;
        }
        if (c === "/") {
          const st = i++; while (i < len && cs[i] > " " && "()<>[]{}/%".indexOf(cs[i]) === -1) i++;
          toks.push(cs.slice(st, i)); continue;
        }
        const st = i++; while (i < len && cs[i] > " " && "()<>[]{}/%".indexOf(cs[i]) === -1) i++;
        toks.push(cs.slice(st, i));
      }
      return toks;
    }

    async function loadFonts(resDict) {
      const map = new Map();
      const fd = await resolveDictText(resDict, "Font");
      const rx = /\/([^\s/<>\[\]\(\)]+)\s+(\d+)\s+\d+\s+R\b/g; let m;
      while ((m = rx.exec(fd || "")) !== null) {
        const key = "/" + m[1], fo = await getObject(parseInt(m[2], 10));
        if (!fo) continue;
        const bfM = /\/BaseFont\s*\/([^\s/<>\[\]]+)/.exec(fo.dictText);
        const bf = bfM ? bfM[1] : "";
        const info = {
          baseFont: bf,
          isBold: /bold|muol|moul/i.test(bf),
          isItalic: /italic|oblique/i.test(bf),
          isMoul: /muol|moul/i.test(bf),
          cmap: null,
          widths: new Map(),
          defaultWidth: 1000
        };
        const tuR = getRef(fo.dictText, "ToUnicode");
        if (tuR > 0) { const tuo = await getObject(tuR); if (tuo && tuo.streamBytes) info.cmap = parseCMap(bytesToLatin1(tuo.streamBytes)); }
        // Load /W or /Widths
        const desc = extractArray(fo.dictText, "DescendantFonts");
        const dm = /(\d+)\s+\d+\s+R/.exec(desc || "");
        if (dm) {
          const cid = await getObject(parseInt(dm[1], 10));
          if (cid) {
            info.defaultWidth = getInt(cid.dictText, "DW", 1000);
            let wa = extractArray(cid.dictText, "W");
            if (!wa) { const wr = getRef(cid.dictText, "W"); if (wr > 0) { const wo = await getObject(wr); if (wo) wa = wo.dictText; } }
            if (wa && wa.length >= 2) {
              const wt = tokenize(wa.slice(1, -1));
              let k = 0;
              while (k + 1 < wt.length) {
                const cf = parseInt(wt[k], 10);
                if (isNaN(cf)) { k++; continue; }
                if (wt[k + 1][0] === "[") {
                  const nums = wt[k + 1].match(/-?\d+(?:\.\d+)?/g) || [];
                  for (let j = 0; j < nums.length; j++) info.widths.set(cf + j, parseFloat(nums[j]));
                  k += 2;
                } else if (k + 2 < wt.length) {
                  const cl = parseInt(wt[k + 1], 10), wv = parseFloat(wt[k + 2]);
                  if (!isNaN(cl) && cl - cf <= 4096) for (let c = cf; c <= cl; c++) info.widths.set(c, wv);
                  k += 3;
                } else break;
              }
            }
          }
        } else {
          const fc = getInt(fo.dictText, "FirstChar", -1);
          let wa = extractArray(fo.dictText, "Widths");
          if (!wa) { const wr = getRef(fo.dictText, "Widths"); if (wr > 0) { const wo = await getObject(wr); if (wo) wa = wo.dictText; } }
          if (fc >= 0 && wa) {
            const nums = wa.match(/-?\d+(?:\.\d+)?/g) || [];
            for (let j = 0; j < nums.length; j++) info.widths.set(fc + j, parseFloat(nums[j]));
          }
        }
        map.set(key, info);
      }
      return map;
    }

    async function loadXObjects(resDict) {
      const map = new Map();
      const xd = await resolveDictText(resDict, "XObject");
      const rx = /\/([^\s/<>\[\]\(\)]+)\s+(\d+)\s+\d+\s+R\b/g; let m;
      while ((m = rx.exec(xd || "")) !== null) map.set("/" + m[1], parseInt(m[2], 10));
      return map;
    }

    function parseLitOrHex(tok) {
      if (!tok) return new Uint8Array(0);
      if (tok[0] === "<" && tok[tok.length - 1] === ">") {
        let h = tok.slice(1, -1).replace(/\s+/g, "");
        if (h.length % 2 !== 0) h += "0";
        const out = new Uint8Array(h.length / 2);
        for (let i = 0; i < out.length; i++) out[i] = parseInt(h.slice(i * 2, i * 2 + 2), 16);
        return out;
      }
      if (tok[0] === "(" && tok[tok.length - 1] === ")") {
        const arr = [];
        for (let i = 1; i < tok.length - 1; i++) {
          let c = tok[i];
          if (c === "\\" && i + 1 < tok.length - 1) {
            i++; const nc = tok[i];
            if (nc === "n") arr.push(10); else if (nc === "r") arr.push(13); else if (nc === "t") arr.push(9);
            else if (nc >= "0" && nc <= "7") {
              let oct = parseInt(nc, 8);
              for (let d = 0; d < 2 && i + 1 < tok.length - 1 && tok[i + 1] >= "0" && tok[i + 1] <= "7"; d++) { i++; oct = oct * 8 + parseInt(tok[i], 8); }
              arr.push(oct & 0xFF);
            } else arr.push(nc.charCodeAt(0) & 0xFF);
          } else arr.push(c.charCodeAt(0) & 0xFF);
        }
        return new Uint8Array(arr);
      }
      return new Uint8Array(0);
    }

    function mulMat(a, b) {
      return [
        a[0] * b[0] + a[1] * b[2], a[0] * b[1] + a[1] * b[3],
        a[2] * b[0] + a[3] * b[2], a[2] * b[1] + a[3] * b[3],
        a[4] * b[0] + a[5] * b[2] + b[4], a[4] * b[1] + a[5] * b[3] + b[5]
      ];
    }
    function rgbHex(r, g, b) {
      const h = (v) => Math.max(0, Math.min(255, Math.round(v * 255))).toString(16).padStart(2, "0").toUpperCase();
      return h(r) + h(g) + h(b);
    }

    // Minimal PNG encoder for FlateDecode RGB/Gray PDF images (works in both Safari & Node!)
    function encodePngRgba(w, h, rgba) {
      const raw = new Uint8Array(h * (1 + w * 4));
      for (let y = 0; y < h; y++) {
        raw[y * (1 + w * 4)] = 0;
        raw.set(rgba.subarray(y * w * 4, (y + 1) * w * 4), y * (1 + w * 4) + 1);
      }
      // Uncompressed zlib blocks (RFC 1950 + stored DEFLATE blocks) — 100% pure JS, zero deps!
      const blocks = [];
      let pos = 0;
      while (pos < raw.length) {
        const sz = Math.min(65535, raw.length - pos);
        const last = (pos + sz >= raw.length) ? 1 : 0;
        const blk = new Uint8Array(5 + sz);
        blk[0] = last; blk[1] = sz & 0xFF; blk[2] = (sz >> 8) & 0xFF;
        blk[3] = (~sz) & 0xFF; blk[4] = ((~sz) >> 8) & 0xFF;
        blk.set(raw.subarray(pos, pos + sz), 5);
        blocks.push(blk); pos += sz;
      }
      let s1 = 1, s2 = 0;
      for (let i = 0; i < raw.length; i++) { s1 = (s1 + raw[i]) % 65521; s2 = (s2 + s1) % 65521; }
      const adler = ((s2 << 16) | s1) >>> 0;
      const zLen = 2 + blocks.reduce((a, b) => a + b.length, 0) + 4;
      const zData = new Uint8Array(zLen);
      zData[0] = 0x78; zData[1] = 0x01;
      let zp = 2;
      for (const b of blocks) { zData.set(b, zp); zp += b.length; }
      zData[zp] = (adler >>> 24) & 0xFF; zData[zp + 1] = (adler >>> 16) & 0xFF; zData[zp + 2] = (adler >>> 8) & 0xFF; zData[zp + 3] = adler & 0xFF;

      const crcT = new Uint32Array(256);
      for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1); crcT[n] = c >>> 0; }
      const chunk = (type, data) => {
        const out = new Uint8Array(12 + data.length);
        const dv = new DataView(out.buffer);
        dv.setUint32(0, data.length, false);
        for (let i = 0; i < 4; i++) out[4 + i] = type.charCodeAt(i);
        out.set(data, 8);
        let c = 0xFFFFFFFF;
        for (let i = 4; i < 8 + data.length; i++) c = crcT[(c ^ out[i]) & 0xFF] ^ (c >>> 8);
        dv.setUint32(8 + data.length, (c ^ 0xFFFFFFFF) >>> 0, false);
        return out;
      };
      const ihdr = new Uint8Array(13);
      const idv = new DataView(ihdr.buffer);
      idv.setUint32(0, w, false); idv.setUint32(4, h, false);
      ihdr[8] = 8; ihdr[9] = 6; // 8-bit RGBA
      const sig = new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10]);
      const c1 = chunk("IHDR", ihdr), c2 = chunk("IDAT", zData), c3 = chunk("IEND", new Uint8Array(0));
      const png = new Uint8Array(sig.length + c1.length + c2.length + c3.length);
      let p = 0; for (const part of [sig, c1, c2, c3]) { png.set(part, p); p += part.length; }
      return png;
    }

    async function extractImage(imgObj) {
      if (!imgObj || !imgObj.streamBytes || imgObj.streamBytes.length < 16) return null;
      if (imgObj.dictText.indexOf("/DCTDecode") !== -1) return { ext: "jpg", bytes: imgObj.streamBytes };
      const w = getInt(imgObj.dictText, "Width", 0), h = getInt(imgObj.dictText, "Height", 0), bpc = getInt(imgObj.dictText, "BitsPerComponent", 8);
      if (w <= 2 || h <= 2 || w > 3000 || h > 3000 || bpc !== 8) return null;
      const isRgb = imgObj.dictText.indexOf("/DeviceRGB") !== -1 || imgObj.streamBytes.length >= w * h * 3;
      const isGray = !isRgb && (imgObj.dictText.indexOf("/DeviceGray") !== -1 || imgObj.streamBytes.length >= w * h);
      if (!isRgb && !isGray) return null;
      let smask = null;
      const smr = getRef(imgObj.dictText, "SMask");
      if (smr > 0) { const smo = await getObject(smr); if (smo && smo.streamBytes && smo.streamBytes.length >= w * h) smask = smo.streamBytes; }
      const rgba = new Uint8Array(w * h * 4);
      const src = imgObj.streamBytes;
      for (let i = 0; i < w * h; i++) {
        if (isRgb) { rgba[i * 4] = src[i * 3] || 0; rgba[i * 4 + 1] = src[i * 3 + 1] || 0; rgba[i * 4 + 2] = src[i * 3 + 2] || 0; }
        else { const g = src[i] || 0; rgba[i * 4] = g; rgba[i * 4 + 1] = g; rgba[i * 4 + 2] = g; }
        rgba[i * 4 + 3] = smask ? smask[i] : 255;
      }
      return { ext: "png", bytes: encodePngRgba(w, h, rgba) };
    }

    async function interpretStream(cs, fonts, xobjs, page, gs, depth) {
      if (!cs || depth > 5) return;
      const toks = tokenize(cs);
      const stack = [];
      let tm = [1, 0, 0, 1, 0, 0], tlm = [1, 0, 0, 1, 0, 0];
      const ops = [], pendingRects = [], actStack = [];
      let actEmitted = false, cpx = 0, cpy = 0;

      function measureEm(fi, raw) {
        if (!fi || !raw.length) return 0;
        const step = (fi.cmap && fi.cmap.codeByteLen === 2) ? 2 : 1;
        let sum = 0;
        for (let i = 0; i < raw.length; ) {
          let code;
          if (step === 2 && i + 1 < raw.length) { code = (raw[i] << 8) | raw[i + 1]; i += 2; }
          else { code = raw[i]; i++; }
          sum += fi.widths.has(code) ? fi.widths.get(code) : fi.defaultWidth;
        }
        return sum / 1000;
      }

      function decodeTok(tok) {
        const raw = parseLitOrHex(tok);
        const fi = fonts.get(gs.fontKey);
        if (fi) {
          const text = fi.cmap ? decodeCMap(fi.cmap, raw) : bytesToLatin1(raw);
          return { text, em: measureEm(fi, raw) };
        }
        return { text: bytesToLatin1(raw), em: 0 };
      }

      function emitText(txt, emWidth) {
        if (!txt) return;
        const full = mulMat(tm, gs.ctm);
        const sx = Math.hypot(full[0], full[1]), sy = Math.hypot(full[2], full[3]);
        const effSY = Math.max(0.1, sy > 0.01 ? sy : sx);
        const effSX = Math.max(0.1, sx > 0.01 ? sx : sy);
        let effSz = gs.fontSize * effSY;
        if (effSz < 4) effSz = 10; if (effSz > 72) effSz = 36;
        const px = full[4], py = page.heightPt - full[5];
        const exactW = emWidth > 0 ? (emWidth * gs.fontSize * effSX) : 0;
        // Advance PDF text matrix tm horizontally (ISO 32000 §9.4.4)!
        if (emWidth > 0) {
          const adv = emWidth * gs.fontSize;
          tm[4] += adv * tm[0]; tm[5] += adv * tm[1];
        }
        const fi = fonts.get(gs.fontKey);
        page.spans.push({
          x: px, y: py, w: exactW, fontSize: Math.round(effSz * 10) / 10,
          text: txt, fontName: fi ? fi.baseFont : "",
          isBold: !!(fi && fi.isBold), isItalic: !!(fi && fi.isItalic), isMoul: !!(fi && fi.isMoul),
          colorHex: gs.fillHex
        });
      }

      for (let ti = 0; ti < toks.length; ti++) {
        const tok = toks[ti], c0 = tok[0];
        const isOp = !(c0 === "(" || c0 === "<" || c0 === "[" || c0 === "/" || c0 === "-" || c0 === "+" || c0 === "." || (c0 >= "0" && c0 <= "9"));
        if (!isOp) { ops.push(tok); continue; }
        const oc = ops.length;
        if (tok === "q") stack.push({ ctm: gs.ctm.slice(), fillHex: gs.fillHex, strokeHex: gs.strokeHex, fontKey: gs.fontKey, fontSize: gs.fontSize, leading: gs.leading });
        else if (tok === "Q") { if (stack.length) gs = stack.pop(); }
        else if (tok === "cm" && oc >= 6) gs.ctm = mulMat(ops.slice(oc - 6).map(parseFloat), gs.ctm);
        else if (tok === "BT") { tm = [1, 0, 0, 1, 0, 0]; tlm = [1, 0, 0, 1, 0, 0]; }
        else if (tok === "Tf" && oc >= 2) { gs.fontKey = ops[oc - 2]; gs.fontSize = Math.abs(parseFloat(ops[oc - 1])) || 11; }
        else if (tok === "TL" && oc >= 1) gs.leading = parseFloat(ops[oc - 1]) || 14;
        else if (tok === "Tm" && oc >= 6) { tm = ops.slice(oc - 6).map(parseFloat); tlm = tm.slice(); }
        else if ((tok === "Td" || tok === "TD") && oc >= 2) {
          const tx = parseFloat(ops[oc - 2]) || 0, ty = parseFloat(ops[oc - 1]) || 0;
          if (tok === "TD") gs.leading = -ty;
          tlm = mulMat([1, 0, 0, 1, tx, ty], tlm); tm = tlm.slice();
        } else if (tok === "T*") { tlm = mulMat([1, 0, 0, 1, 0, -gs.leading], tlm); tm = tlm.slice(); }
        else if (tok === "rg" && oc >= 3) gs.fillHex = rgbHex(parseFloat(ops[oc - 3]), parseFloat(ops[oc - 2]), parseFloat(ops[oc - 1]));
        else if (tok === "RG" && oc >= 3) gs.strokeHex = rgbHex(parseFloat(ops[oc - 3]), parseFloat(ops[oc - 2]), parseFloat(ops[oc - 1]));
        else if (tok === "g" && oc >= 1) { const gv = parseFloat(ops[oc - 1]); gs.fillHex = rgbHex(gv, gv, gv); }
        else if (tok === "G" && oc >= 1) { const gv = parseFloat(ops[oc - 1]); gs.strokeHex = rgbHex(gv, gv, gv); }
        else if (tok === "k" && oc >= 4) {
          const [c, m, y, k] = ops.slice(oc - 4).map(parseFloat);
          gs.fillHex = rgbHex((1 - c) * (1 - k), (1 - m) * (1 - k), (1 - y) * (1 - k));
        } else if (tok === "BDC" && oc >= 2) {
          const am = /\/ActualText\s*(\((?:\\.|[^\)])*\)|<[0-9A-Fa-f\s]*>)/.exec(ops[oc - 1]);
          let act = "";
          if (am) {
            const b = parseLitOrHex(am[1]);
            if (b.length >= 2 && b[0] === 0xFE && b[1] === 0xFF) { for (let j = 2; j + 1 < b.length; j += 2) act += String.fromCharCode((b[j] << 8) | b[j + 1]); }
            else act = new TextDecoder("utf-8").decode(b);
          }
          actStack.push(act); if (act) actEmitted = false;
        } else if (tok === "BMC") actStack.push("");
        else if (tok === "EMC") { if (actStack.length) actStack.pop(); actEmitted = false; }
        else if ((tok === "Tj" || tok === "'" || tok === "\"") && oc >= 1) {
          if (tok === "'" || tok === "\"") { tlm = mulMat([1, 0, 0, 1, 0, -gs.leading], tlm); tm = tlm.slice(); }
          const dw = decodeTok(ops[oc - 1]);
          const curAct = actStack.length ? actStack[actStack.length - 1] : "";
          if (curAct) { if (!actEmitted) { emitText(curAct, dw.em); actEmitted = true; } }
          else emitText(dw.text, dw.em);
        } else if (tok === "TJ" && oc >= 1) {
          const arr = ops[oc - 1]; let sb = "", totalEm = 0;
          if (arr.length >= 2 && arr[0] === "[") {
            const items = tokenize(arr.slice(1, -1));
            for (const it of items) {
              if (it[0] === "(" || it[0] === "<") { const dw = decodeTok(it); sb += dw.text; totalEm += dw.em; }
              else {
                const kern = parseFloat(it) || 0; totalEm -= kern / 1000;
                const pc = sb.length ? sb[sb.length - 1] : " ";
                if (!(pc >= "\u1780" && pc <= "\u17FF") && kern <= -450 && pc !== " ") sb += " ";
              }
            }
          }
          const curAct = actStack.length ? actStack[actStack.length - 1] : "";
          if (curAct) { if (!actEmitted) { emitText(curAct, totalEm); actEmitted = true; } }
          else emitText(sb, totalEm);
        } else if (tok === "re" && oc >= 4) {
          const [rx, ry, rw, rh] = ops.slice(oc - 4).map(parseFloat);
          const p1 = mulMat([1, 0, 0, 1, rx, ry], gs.ctm), p2 = mulMat([1, 0, 0, 1, rx + rw, ry + rh], gs.ctm);
          pendingRects.push({
            x: Math.min(p1[4], p2[4]), y: page.heightPt - Math.max(p1[5], p2[5]),
            w: Math.abs(p2[4] - p1[4]), h: Math.abs(p2[5] - p1[5]),
            fillHex: gs.fillHex, strokeHex: gs.strokeHex, hasFill: false, hasStroke: false
          });
        } else if (tok === "m" && oc >= 2) { cpx = parseFloat(ops[oc - 2]) || 0; cpy = parseFloat(ops[oc - 1]) || 0; }
        else if (tok === "l" && oc >= 2) {
          const nx = parseFloat(ops[oc - 2]) || 0, ny = parseFloat(ops[oc - 1]) || 0;
          const p1 = mulMat([1, 0, 0, 1, cpx, cpy], gs.ctm), p2 = mulMat([1, 0, 0, 1, nx, ny], gs.ctm);
          const dx = Math.abs(p2[4] - p1[4]), dy = Math.abs(p2[5] - p1[5]);
          if (dx > 20 || dy > 10) pendingRects.push({ x: Math.min(p1[4], p2[4]), y: page.heightPt - Math.max(p1[5], p2[5]), w: Math.max(1, dx), h: Math.max(1, dy), fillHex: gs.fillHex, strokeHex: gs.strokeHex });
          cpx = nx; cpy = ny;
        } else if (["f", "F", "f*", "S", "s", "B", "B*", "b", "b*"].indexOf(tok) !== -1) {
          const fill = ["f", "F", "f*", "B", "B*", "b", "b*"].indexOf(tok) !== -1;
          const stroke = ["S", "s", "B", "B*", "b", "b*"].indexOf(tok) !== -1;
          for (const r of pendingRects) { r.hasFill = fill; r.hasStroke = stroke; if (r.w > 5 && r.h > 0.5 && r.w < page.widthPt * 0.99) page.rects.push(r); }
          pendingRects.length = 0;
        } else if (tok === "n" || tok === "W" || tok === "W*") pendingRects.length = 0;
        else if (tok === "Do" && oc >= 1) {
          const xid = xobjs.get(ops[oc - 1]);
          if (xid) {
            const xo = await getObject(xid);
            if (xo && xo.dictText.indexOf("/Image") !== -1) {
              const im = await extractImage(xo);
              if (im) {
                const iw = Math.hypot(gs.ctm[0], gs.ctm[1]), ih = Math.hypot(gs.ctm[2], gs.ctm[3]);
                if (iw > 8 && ih > 8) page.images.push({ x: gs.ctm[4], y: Math.max(0, page.heightPt - (gs.ctm[5] + ih)), w: iw, h: ih, ext: im.ext, bytes: im.bytes });
              }
            } else if (xo && xo.dictText.indexOf("/Form") !== -1 && xo.streamBytes) {
              const sRes = await resolveDictText(xo.dictText, "Resources");
              const sF = sRes ? await loadFonts(sRes) : fonts;
              const sX = sRes ? await loadXObjects(sRes) : xobjs;
              await interpretStream(bytesToLatin1(xo.streamBytes), sF, sX, page, { ctm: gs.ctm.slice(), fillHex: gs.fillHex, strokeHex: gs.strokeHex, fontKey: gs.fontKey, fontSize: gs.fontSize, leading: gs.leading }, depth + 1);
            }
          }
        }
        ops.length = 0;
      }
    }

    const pages = [];
    for (const pid of pageIds) {
      const po = await getObject(pid);
      if (!po) continue;
      const page = { widthPt: 595.3, heightPt: 841.9, spans: [], rects: [], images: [] };
      let box = extractArray(po.dictText, "CropBox") || extractArray(po.dictText, "MediaBox");
      if (!box) { const pr = getRef(po.dictText, "Parent"); if (pr > 0) { const pao = await getObject(pr); if (pao) box = extractArray(pao.dictText, "MediaBox"); } }
      if (box) {
        const nums = (box.match(/-?\d+(?:\.\d+)?/g) || []).map(parseFloat);
        if (nums.length >= 4 && nums[2] - nums[0] > 100 && nums[3] - nums[1] > 100) { page.widthPt = nums[2] - nums[0]; page.heightPt = nums[3] - nums[1]; }
      }
      let resDict = await resolveDictText(po.dictText, "Resources");
      if (!resDict) { const pr = getRef(po.dictText, "Parent"); if (pr > 0) { const pao = await getObject(pr); if (pao) resDict = await resolveDictText(pao.dictText, "Resources"); } }
      const fonts = await loadFonts(resDict), xobjs = await loadXObjects(resDict);
      const chunks = [];
      const sc = getRef(po.dictText, "Contents");
      if (sc > 0) { const co = await getObject(sc); if (co && co.streamBytes) chunks.push(bytesToLatin1(co.streamBytes)); }
      else {
        const ca = extractArray(po.dictText, "Contents");
        const rxC = /(\d+)\s+\d+\s+R/g; let cm;
        while ((cm = rxC.exec(ca || "")) !== null) { const co = await getObject(parseInt(cm[1], 10)); if (co && co.streamBytes) chunks.push(bytesToLatin1(co.streamBytes)); }
      }
      await interpretStream(chunks.join("\n"), fonts, xobjs, page, { ctm: [1, 0, 0, 1, 0, 0], fillHex: "1E293B", strokeHex: "334155", fontKey: "", fontSize: 11, leading: 14 }, 0);
      pages.push(page);
    }
    return pages;
  }

  // ==================== 4. LAYOUT + TABLE + IMAGE -> OOXML DOCX BUILDER ====================
  function escXml(s) {
    return String(s || "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&apos;");
  }

  function clusterVals(vals, tol) {
    if (!vals.length) return [];
    const s = vals.slice().sort((a, b) => a - b);
    const out = []; let sum = s[0], cnt = 1, anc = s[0];
    for (let i = 1; i < s.length; i++) {
      if (Math.abs(s[i] - anc) <= tol) { sum += s[i]; cnt++; }
      else { out.push(sum / cnt); anc = s[i]; sum = s[i]; cnt = 1; }
    }
    out.push(sum / cnt);
    return out;
  }

  function estSpanW(sp) {
    if (sp.w > 1) return sp.w;
    const kf = sp.isMoul ? 0.88 : 0.64; let w = 0;
    for (let i = 0; i < sp.text.length; i++) {
      const c = sp.text[i];
      if (c === "\u17D2") { i++; w += sp.fontSize * 0.08; }
      else if (c >= "\u17B7" && c <= "\u17D3") w += sp.fontSize * 0.04;
      else if (c >= "\u1780" && c <= "\u17FF") w += sp.fontSize * kf;
      else w += sp.fontSize * 0.54;
    }
    return w;
  }

  function buildVisualLines(spans, doRepair) {
    const sorted = spans.slice().sort((a, b) => (a.y - b.y) || (a.x - b.x));
    const lines = []; let totalRepairs = 0;
    for (const sp of sorted) {
      if (!sp.text) continue;
      let target = null; const tol = Math.max(3.5, sp.fontSize * 0.42);
      for (let i = lines.length - 1; i >= 0; i--) {
        if (Math.abs(lines[i].y - sp.y) <= tol) { target = lines[i]; break; }
        if (sp.y - lines[i].y > tol * 2) break;
      }
      if (!target) {
        target = { y: sp.y, minX: sp.x, maxX: sp.x + estSpanW(sp), fontSize: sp.fontSize, isBold: sp.isBold, isItalic: sp.isItalic, isMoul: sp.isMoul, colorHex: sp.colorHex, text: "", raw: [] };
        lines.push(target);
      }
      target.raw.push(sp);
    }
    for (const ln of lines) {
      ln.raw.sort((a, b) => a.x - b.x);
      const hasSpace = ln.raw.some((r) => r.text && r.text.indexOf(" ") !== -1);
      let sb = "", prevEnd = NaN, minX = Infinity, maxX = -Infinity;
      for (let i = 0; i < ln.raw.length; i++) {
        const sp = ln.raw[i], ew = estSpanW(sp);
        if (sp.x < minX) minX = sp.x;
        if (sp.x + ew > maxX) maxX = sp.x + ew;
        if (i > 0 && !isNaN(prevEnd)) {
          const gap = sp.x - prevEnd;
          const lc = sb.length ? sb[sb.length - 1] : " ", nc = sp.text[0] || " ";
          const bothKh = (lc >= "\u1780" && lc <= "\u17FF") && (nc >= "\u1780" && nc <= "\u17FF");
          const thresh = bothKh ? (hasSpace ? Math.max(14, sp.fontSize * 1.35) : Math.max(7.5, sp.fontSize * 0.78)) : Math.max(3.2, sp.fontSize * 0.34);
          if (gap > thresh && sb.length && lc !== " " && !sp.text.startsWith(" ")) sb += " ";
        }
        sb += sp.text;
        prevEnd = Math.max(isNaN(prevEnd) ? 0 : prevEnd, sp.x + ew);
      }
      let txt = sb.trim();
      if (doRepair) { const r = repairKhmerPdfText(txt); txt = r.text; totalRepairs += r.repairs; }
      ln.text = txt; ln.minX = isFinite(minX) ? minX : 50; ln.maxX = isFinite(maxX) ? maxX : 150;
    }
    return { lines: lines.filter((l) => l.text.length > 0), repairs: totalRepairs };
  }

  function detectTables(page, doRepair) {
    const consumed = new Set();
    if (page.rects.length < 4) return { tables: [], consumed, repairs: 0 };
    const cellRects = [], hLines = [], vLines = [];
    for (const r of page.rects) {
      if (r.h <= 3.5 && r.w >= 25) hLines.push(r);
      else if (r.w <= 3.5 && r.h >= 10) vLines.push(r);
      else if (r.w >= 18 && r.h >= 10 && r.h <= 180) cellRects.push(r);
    }
    const xs = [], ys = [];
    for (const r of cellRects) { xs.push(r.x, r.x + r.w); ys.push(r.y, r.y + r.h); }
    for (const r of hLines) { xs.push(r.x, r.x + r.w); ys.push(r.y); }
    for (const r of vLines) { xs.push(r.x); ys.push(r.y, r.y + r.h); }
    const colEdges = clusterVals(xs, 5), rowEdges = clusterVals(ys, 5);
    if (colEdges.length < 3 || rowEdges.length < 3) return { tables: [], consumed, repairs: 0 };
    const nR = rowEdges.length - 1, nC = colEdges.length - 1;
    if (nR > 60 || nC > 15) return { tables: [], consumed, repairs: 0 };

    const grid = Array.from({ length: nR }, () => Array.from({ length: nC }, () => []));
    const usedR = new Set(), usedC = new Set(), cand = [];
    for (const sp of page.spans) {
      const cy = sp.y - sp.fontSize * 0.3, cx = sp.x + 2;
      if (cx < colEdges[0] - 4 || cx > colEdges[nC] + 4 || cy < rowEdges[0] - 4 || cy > rowEdges[nR] + 4) continue;
      let rI = -1, cI = -1;
      for (let r = 0; r < nR; r++) if (cy >= rowEdges[r] - 3 && cy <= rowEdges[r + 1] + 3) { rI = r; break; }
      for (let c = 0; c < nC; c++) if (cx >= colEdges[c] - 3 && cx <= colEdges[c + 1] + 3) { cI = c; break; }
      if (rI >= 0 && cI >= 0) { grid[rI][cI].push(sp); usedR.add(rI); usedC.add(cI); cand.push(sp); }
    }
    if (usedR.size < 2 || usedC.size < 2 || cand.length < 3) return { tables: [], consumed, repairs: 0 };

    let totalRepairs = 0;
    const cells = [];
    for (let r = 0; r < nR; r++) {
      const row = [];
      for (let c = 0; c < nC; c++) {
        const mx = (colEdges[c] + colEdges[c + 1]) / 2, my = (rowEdges[r] + rowEdges[r + 1]) / 2;
        let bg = "";
        for (const cr of cellRects) {
          if (cr.hasFill && cr.fillHex && cr.fillHex !== "FFFFFF" && mx >= cr.x - 2 && mx <= cr.x + cr.w + 2 && my >= cr.y - 2 && my <= cr.y + cr.h + 2) { bg = cr.fillHex; break; }
        }
        const vl = buildVisualLines(grid[r][c], doRepair);
        totalRepairs += vl.repairs;
        const txt = vl.lines.map((l) => l.text).join("\n");
        const first = vl.lines[0];
        row.push({ text: txt, bg, fg: first ? first.colorHex : "1E293B", fontSize: first ? first.fontSize : 10.5, bold: !!(r === 0 && bg) || !!(first && first.isBold) });
      }
      cells.push(row);
    }
    for (const sp of cand) consumed.add(sp);
    return { tables: [{ topY: rowEdges[0], leftX: colEdges[0], rightX: colEdges[nC], colEdges, rowEdges, cells }], consumed, repairs: totalRepairs };
  }

  function buildStoreZip(entries) {
    const enc = typeof TextEncoder !== "undefined" ? new TextEncoder() : null;
    const toB = (d) => (d instanceof Uint8Array) ? d : (typeof Buffer !== "undefined" ? new Uint8Array(Buffer.from(String(d), "utf8")) : enc.encode(String(d)));
    const crcT = new Uint32Array(256);
    for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1); crcT[n] = c >>> 0; }
    const crc32 = (b) => { let c = 0xFFFFFFFF; for (let i = 0; i < b.length; i++) c = crcT[(c ^ b[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };
    const locals = [], centrals = []; let off = 0;
    for (const e of entries) {
      const nb = toB(e.name), db = toB(e.data), crc = crc32(db);
      const lh = new Uint8Array(30 + nb.length), ldv = new DataView(lh.buffer);
      ldv.setUint32(0, 0x04034b50, true); ldv.setUint16(4, 20, true); ldv.setUint16(6, 0x0800, true);
      ldv.setUint32(14, crc, true); ldv.setUint32(18, db.length, true); ldv.setUint32(22, db.length, true); ldv.setUint16(26, nb.length, true);
      lh.set(nb, 30); locals.push(lh, db);
      const ch = new Uint8Array(46 + nb.length), cdv = new DataView(ch.buffer);
      cdv.setUint32(0, 0x02014b50, true); cdv.setUint16(4, 20, true); cdv.setUint16(6, 20, true); cdv.setUint16(8, 0x0800, true);
      cdv.setUint32(16, crc, true); cdv.setUint32(20, db.length, true); cdv.setUint32(24, db.length, true); cdv.setUint16(28, nb.length, true); cdv.setUint32(42, off, true);
      ch.set(nb, 46); centrals.push(ch); off += lh.length + db.length;
    }
    const cdSz = centrals.reduce((s, a) => s + a.length, 0);
    const eocd = new Uint8Array(22), edv = new DataView(eocd.buffer);
    edv.setUint32(0, 0x06054b50, true); edv.setUint16(8, entries.length, true); edv.setUint16(10, entries.length, true);
    edv.setUint32(12, cdSz, true); edv.setUint32(16, off, true);
    const out = new Uint8Array(off + cdSz + 22); let p = 0;
    for (const x of locals) { out.set(x, p); p += x.length; }
    for (const x of centrals) { out.set(x, p); p += x.length; }
    out.set(eocd, p); return out;
  }

  function bytesToBase64(bytes) {
    if (typeof Buffer !== "undefined") return Buffer.from(bytes).toString("base64");
    let bin = ""; for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    return btoa(bin);
  }

  function buildRunXml(text, khFont, enFont, sizePt, bold, italic, colorHex, noProof) {
    const hpt = Math.max(14, Math.min(144, Math.round(sizePt * 2)));
    const clr = (colorHex && colorHex.length === 6) ? colorHex : "1E293B";
    return String(text || "").split("\n").map((seg, idx) =>
      (idx > 0 ? "<w:r><w:br/></w:r>" : "") +
      `<w:r><w:rPr><w:rFonts w:ascii="${escXml(enFont)}" w:hAnsi="${escXml(enFont)}" w:cs="${escXml(khFont)}"/>${bold ? "<w:b/><w:bCs/>" : ""}${italic ? "<w:i/><w:iCs/>" : ""}<w:color w:val="${clr}"/><w:sz w:val="${hpt}"/><w:szCs w:val="${hpt}"/>${noProof ? "<w:noProof/>" : ""}</w:rPr><w:t xml:space="preserve">${escXml(seg)}</w:t></w:r>`
    ).join("");
  }

  async function convertPdfBytesToDocx(pdfBytes, opts) {
    const o = Object.assign({
      repairKhmerUnicode: true, fixKhmerFonts: true, disableRedUnderlines: true, fixBrokenLineBreaks: true,
      khmerBodyFont: "Khmer OS Siemreap", khmerHeadingFont: "Khmer OS Muol Light"
    }, opts || {});
    const pages = await parsePdfBytes(pdfBytes);
    if (!pages.length) throw new Error("មិនអាចអានទំព័រ PDF បានទេ!");

    const pageW = pages[0].widthPt || 595.3, pageH = pages[0].heightPt || 841.9;
    const mL = 56.7, mR = 56.7, mT = 56.7, mB = 56.7, contentW = Math.max(200, pageW - mL - mR);
    let bodyXml = "", relsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>';
    const media = []; let nextRel = 2, nextImg = 1, totalRepairs = 0, totalTables = 0, totalImages = 0, totalParas = 0, totalLb = 0, hasPng = false, hasJpg = false;

    for (let pi = 0; pi < pages.length; pi++) {
      if (pi > 0) bodyXml += '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
      const page = pages[pi];
      const dt = detectTables(page, o.repairKhmerUnicode);
      totalTables += dt.tables.length; totalRepairs += dt.repairs;
      const free = page.spans.filter((s) => !dt.consumed.has(s));
      const vl = buildVisualLines(free, o.repairKhmerUnicode);
      totalRepairs += vl.repairs;

      const merged = [];
      for (const cur of vl.lines) {
        if (o.fixBrokenLineBreaks && merged.length) {
          const prev = merged[merged.length - 1], dy = cur.y - prev.y;
          const pCtr = Math.abs(((prev.minX + prev.maxX) / 2) - pageW / 2) < 28 && (prev.maxX - prev.minX) < contentW * 0.78;
          const cCtr = Math.abs(((cur.minX + cur.maxX) / 2) - pageW / 2) < 28 && (cur.maxX - cur.minX) < contentW * 0.78;
          const sameSt = Math.abs(prev.fontSize - cur.fontSize) <= 0.8 && prev.isBold === cur.isBold && !prev.isMoul && !cur.isMoul;
          const closeY = dy > 2 && dy <= Math.max(22, prev.fontSize * 2.05);
          const wide = (prev.maxX - prev.minX) > contentW * 0.58;
          const lc = prev.text[prev.text.length - 1];
          const stop = /[។៕.?!:៖]/.test(lc);
          if (sameSt && closeY && !pCtr && !cCtr && wide && !stop) {
            const c0 = cur.text[0];
            const bothKh = (lc >= "\u1780" && lc <= "\u17FF") && (c0 >= "\u1780" && c0 <= "\u17FF");
            prev.text += (bothKh ? "" : " ") + cur.text; prev.maxX = Math.max(prev.maxX, cur.maxX); prev.y = cur.y; totalLb++;
            continue;
          }
        }
        merged.push(cur);
      }

      const blocks = [];
      for (const ln of merged) {
        let align = "left"; const sw = ln.maxX - ln.minX, mx = (ln.minX + ln.maxX) / 2;
        if (Math.abs(mx - pageW / 2) < 26 && sw < contentW * 0.80) align = "center";
        else if (ln.minX > pageW * 0.52 && sw < contentW * 0.50) align = "right";
        else if (sw > contentW * 0.82 && ln.text.length > 75) align = "both";
        blocks.push({ y: ln.y, kind: 0, ln, align });
      }
      for (const t of dt.tables) blocks.push({ y: t.topY, kind: 1, tbl: t });
      for (const im of page.images) blocks.push({ y: im.y, kind: 2, im });
      blocks.sort((a, b) => a.y - b.y);

      for (const b of blocks) {
        if (b.kind === 0) {
          totalParas++;
          const kf = b.ln.isMoul ? o.khmerHeadingFont : o.khmerBodyFont;
          const sa = (b.ln.fontSize >= 13.5 || b.ln.isMoul) ? 160 : 120;
          bodyXml += `<w:p><w:pPr><w:jc w:val="${b.align}"/><w:spacing w:before="0" w:after="${sa}" w:line="340" w:lineRule="auto"/></w:pPr>${buildRunXml(b.ln.text, kf, "Times New Roman", b.ln.fontSize, b.ln.isBold && !b.ln.isMoul, b.ln.isItalic, b.ln.colorHex, o.disableRedUnderlines)}</w:p>`;
        } else if (b.kind === 1) {
          const t = b.tbl, nC = t.colEdges.length - 1, tblPt = Math.max(100, t.rightX - t.leftX);
          const sc = tblPt > contentW ? (contentW / tblPt) : 1;
          const colTw = []; for (let c = 0; c < nC; c++) colTw.push(Math.max(400, Math.round((t.colEdges[c + 1] - t.colEdges[c]) * sc * 20)));
          bodyXml += `<w:tbl><w:tblPr><w:tblW w:w="${Math.round(tblPt * sc * 20)}" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblBorders><w:top w:val="single" w:sz="6" w:space="0" w:color="334155"/><w:left w:val="single" w:sz="6" w:space="0" w:color="334155"/><w:bottom w:val="single" w:sz="6" w:space="0" w:color="334155"/><w:right w:val="single" w:sz="6" w:space="0" w:color="334155"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="64748B"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="64748B"/></w:tblBorders><w:tblCellMar><w:top w:w="90" w:type="dxa"/><w:left w:w="120" w:type="dxa"/><w:bottom w:w="90" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${colTw.map((w) => `<w:gridCol w:w="${w}"/>`).join("")}</w:tblGrid>`;
          for (const row of t.cells) {
            bodyXml += "<w:tr>";
            for (let c = 0; c < row.length; c++) {
              const cell = row[c]; totalParas++;
              bodyXml += `<w:tc><w:tcPr><w:tcW w:w="${colTw[c]}" w:type="dxa"/>${cell.bg ? `<w:shd w:val="clear" w:color="auto" w:fill="${cell.bg}"/>` : ""}<w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>${cell.text ? buildRunXml(cell.text, o.khmerBodyFont, "Times New Roman", cell.fontSize, cell.bold, false, cell.fg, o.disableRedUnderlines) : ""}</w:p></w:tc>`;
            }
            bodyXml += "</w:tr>";
          }
          bodyXml += '</w:tbl><w:p><w:pPr><w:spacing w:before="0" w:after="80"/></w:pPr></w:p>';
        } else if (b.kind === 2 && b.im && b.im.bytes) {
          const rId = "rId" + (nextRel++), num = nextImg++, ext = b.im.ext === "png" ? "png" : "jpg";
          if (ext === "png") hasPng = true; else hasJpg = true;
          const mName = "media/image" + num + "." + ext;
          media.push({ name: "word/" + mName, data: b.im.bytes });
          relsXml += `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${mName}"/>`;
          let dw = b.im.w, dh = b.im.h;
          if (dw > contentW) { const sc = contentW / dw; dw *= sc; dh *= sc; }
          if (dh > pageH - mT - mB - 20) { const sc = (pageH - mT - mB - 20) / dh; dw *= sc; dh *= sc; }
          const cx = Math.max(91440, Math.round(dw * 12700)), cy = Math.max(91440, Math.round(dh * 12700));
          const imAlign = Math.abs((b.im.x + b.im.w / 2) - pageW / 2) < 36 ? "center" : (b.im.x > pageW * 0.55 ? "right" : "left");
          bodyXml += `<w:p><w:pPr><w:jc w:val="${imAlign}"/><w:spacing w:before="40" w:after="100"/></w:pPr><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${num + 10}" name="PDF_IMG_${num}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${num + 10}" name="Image${num}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rId}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
          totalImages++;
        }
      }
    }
    relsXml += "</Relationships>";

    const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>${bodyXml}<w:sectPr><w:pgSz w:w="${Math.round(pageW * 20)}" w:h="${Math.round(pageH * 20)}"${pageW > pageH ? ' w:orient="landscape"' : ""}/><w:pgMar w:top="${Math.round(mT * 20)}" w:right="${Math.round(mR * 20)}" w:bottom="${Math.round(mB * 20)}" w:left="${Math.round(mL * 20)}" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`;
    const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="${escXml(o.khmerBodyFont)}"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:noProof/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`;
    const ctXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${hasPng ? '<Default Extension="png" ContentType="image/png"/>' : ""}${hasJpg ? '<Default Extension="jpg" ContentType="image/jpeg"/>' : ""}<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`;
    const rootRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>';

    const zipBytes = buildStoreZip([
      { name: "[Content_Types].xml", data: ctXml },
      { name: "_rels/.rels", data: rootRels },
      { name: "word/_rels/document.xml.rels", data: relsXml },
      { name: "word/styles.xml", data: stylesXml },
      { name: "word/document.xml", data: docXml },
      ...media
    ]);

    return {
      docxBytes: zipBytes,
      docxBase64: bytesToBase64(zipBytes),
      pageCount: pages.length,
      paragraphCount: totalParas,
      tableCount: totalTables,
      imageCount: totalImages,
      khmerRepairs: totalRepairs,
      lineBreaksFixed: totalLb
    };
  }

  const api = { repairKhmerPdfText, parsePdfBytes, convertPdfBytesToDocx };
  global.VthoeurnPdfToDocxMac = api;
  if (typeof module !== "undefined" && module.exports) module.exports = api;
})(typeof window !== "undefined" ? window : globalThis);
