/* E.C.THOEURN-Q-FORMAT PWA — Pure-JS Zero-Dependency DOCX/PPTX ZIP & FlatOPC Bridge Engine (v37)
 * Works 100% Client-Side & 100% Offline on iPadOS Safari, Android Chrome, macOS & Windows browsers!
 */
(function (global) {
  "use strict";

  const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const PKG_NS = "http://schemas.microsoft.com/office/2006/xmlPackage";
  const REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships";

  const textEnc = new TextEncoder();
  const textDec = new TextDecoder("utf-8");

  // ==================== CRC-32 & BASE64 HELPERS ====================

  const CRC_TABLE = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
    CRC_TABLE[n] = c >>> 0;
  }

  function crc32(bytes) {
    let c = 0xFFFFFFFF;
    for (let i = 0; i < bytes.length; i++) {
      c = CRC_TABLE[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8);
    }
    return (c ^ 0xFFFFFFFF) >>> 0;
  }

  function base64ToBytes(b64) {
    const clean = String(b64 || "").replace(/\s+/g, "");
    const bin = atob(clean);
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  }

  function bytesToBase64(bytes) {
    const chunk = 0x8000;
    let bin = "";
    for (let i = 0; i < bytes.length; i += chunk) {
      bin += String.fromCharCode.apply(null, bytes.subarray(i, Math.min(i + chunk, bytes.length)));
    }
    return btoa(bin);
  }

  function escXml(s) {
    return String(s == null ? "" : s)
      .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;").replace(/'/g, "&apos;");
  }

  // ==================== PURE-JS ZIP WRITER (STORE) ====================

  function buildZipBytes(entries) {
    const localParts = [];
    const centralParts = [];
    let offset = 0;

    for (let i = 0; i < entries.length; i++) {
      const nameStr = String(entries[i].name || "").replace(/^\/+/, "");
      const nameBytes = textEnc.encode(nameStr);
      const rawData = entries[i].data instanceof Uint8Array
        ? entries[i].data
        : textEnc.encode(String(entries[i].data || ""));
      const crc = crc32(rawData);
      const size = rawData.length;

      // Local File Header (30 bytes + name)
      const lh = new Uint8Array(30 + nameBytes.length);
      const lv = new DataView(lh.buffer);
      lv.setUint32(0, 0x04034B50, true);
      lv.setUint16(4, 20, true);        // version needed 2.0
      lv.setUint16(6, 0x0800, true);    // UTF-8 filename
      lv.setUint16(8, 0, true);         // method = 0 (STORE)
      lv.setUint16(10, 0x0000, true);   // mod time
      lv.setUint16(12, 0x5421, true);   // mod date
      lv.setUint32(14, crc, true);
      lv.setUint32(18, size, true);
      lv.setUint32(22, size, true);
      lv.setUint16(26, nameBytes.length, true);
      lv.setUint16(28, 0, true);
      lh.set(nameBytes, 30);

      localParts.push(lh, rawData);

      // Central Directory Header (46 bytes + name)
      const ch = new Uint8Array(46 + nameBytes.length);
      const cv = new DataView(ch.buffer);
      cv.setUint32(0, 0x02014B50, true);
      cv.setUint16(4, 20, true);
      cv.setUint16(6, 20, true);
      cv.setUint16(8, 0x0800, true);
      cv.setUint16(10, 0, true);
      cv.setUint16(12, 0x0000, true);
      cv.setUint16(14, 0x5421, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, size, true);
      cv.setUint32(24, size, true);
      cv.setUint16(28, nameBytes.length, true);
      cv.setUint16(30, 0, true);
      cv.setUint16(32, 0, true);
      cv.setUint16(34, 0, true);
      cv.setUint16(36, 0, true);
      cv.setUint32(38, 0, true);
      cv.setUint32(42, offset, true);
      ch.set(nameBytes, 46);
      centralParts.push(ch);

      offset += lh.length + size;
    }

    let cdSize = 0;
    for (const c of centralParts) cdSize += c.length;

    const eocd = new Uint8Array(22);
    const ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054B50, true);
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, entries.length, true);
    ev.setUint16(10, entries.length, true);
    ev.setUint32(12, cdSize, true);
    ev.setUint32(16, offset, true);
    ev.setUint16(20, 0, true);

    const totalLen = offset + cdSize + 22;
    const out = new Uint8Array(totalLen);
    let pos = 0;
    for (const p of localParts) { out.set(p, pos); pos += p.length; }
    for (const c of centralParts) { out.set(c, pos); pos += c.length; }
    out.set(eocd, pos);
    return out;
  }

  // ==================== PURE-JS ZIP READER (STORE + DEFLATE-RAW) ====================

  async function inflateRawBytes(compBytes) {
    if (typeof DecompressionStream !== "undefined") {
      const ds = new DecompressionStream("deflate-raw");
      const writer = ds.writable.getWriter();
      writer.write(compBytes);
      writer.close();
      const resp = new Response(ds.readable);
      const buf = await resp.arrayBuffer();
      return new Uint8Array(buf);
    }
    throw new Error("Browser does not support DecompressionStream('deflate-raw') to open compressed .docx files.");
  }

  async function unzipBytesAsync(zipBytes) {
    const view = new DataView(zipBytes.buffer, zipBytes.byteOffset, zipBytes.byteLength);
    // Find EOCD (0x06054B50) scanning backwards from end
    let eocdPos = -1;
    const minPos = Math.max(0, zipBytes.length - 65557);
    for (let i = zipBytes.length - 22; i >= minPos; i--) {
      if (view.getUint32(i, true) === 0x06054B50) {
        eocdPos = i;
        break;
      }
    }
    if (eocdPos < 0) throw new Error("ឯកសារ .docx មិនត្រឹមត្រូវ (Invalid ZIP EOCD)");

    const cdCount = view.getUint16(eocdPos + 10, true);
    const cdOffset = view.getUint32(eocdPos + 16, true);
    const map = new Map();
    let ptr = cdOffset;

    for (let i = 0; i < cdCount; i++) {
      if (ptr + 46 > zipBytes.length || view.getUint32(ptr, true) !== 0x02014B50) break;
      const method = view.getUint16(ptr + 10, true);
      const compSize = view.getUint32(ptr + 20, true);
      const nameLen = view.getUint16(ptr + 28, true);
      const extraLen = view.getUint16(ptr + 30, true);
      const commentLen = view.getUint16(ptr + 32, true);
      const localOff = view.getUint32(ptr + 42, true);
      const name = textDec.decode(zipBytes.subarray(ptr + 46, ptr + 46 + nameLen));
      ptr += 46 + nameLen + extraLen + commentLen;

      if (name.endsWith("/")) continue;
      const lNameLen = view.getUint16(localOff + 26, true);
      const lExtraLen = view.getUint16(localOff + 28, true);
      const dataStart = localOff + 30 + lNameLen + lExtraLen;
      const slice = zipBytes.subarray(dataStart, dataStart + compSize);

      if (method === 0) {
        map.set(name, new Uint8Array(slice));
      } else if (method === 8) {
        map.set(name, await inflateRawBytes(slice));
      }
    }
    return map;
  }

  // ==================== CONTENT TYPE HELPERS ====================

  function guessContentType(partName) {
    const low = String(partName || "").toLowerCase();
    if (low.endsWith(".rels")) return "application/vnd.openxmlformats-package.relationships+xml";
    if (low === "/word/document.xml") return "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
    if (low === "/word/styles.xml") return "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml";
    if (low === "/word/settings.xml") return "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml";
    if (low === "/word/footnotes.xml") return "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml";
    if (low === "/word/endnotes.xml") return "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml";
    if (low === "/word/numbering.xml") return "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml";
    if (low === "/word/fonttable.xml") return "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml";
    if (low === "/word/websettings.xml") return "application/vnd.openxmlformats-officedocument.wordprocessingml.webSettings+xml";
    if (low.includes("/word/theme/")) return "application/vnd.openxmlformats-officedocument.theme+xml";
    if (low.includes("/word/header") || low.includes("/word/vth_hdr")) return "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml";
    if (low.includes("/word/footer") || low.includes("/word/vth_ftr")) return "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml";
    if (low.includes("/word/charts/chart")) return "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
    if (low.includes("/word/charts/colors")) return "application/vnd.ms-office.chartcolorstyle+xml";
    if (low.includes("/word/charts/style")) return "application/vnd.ms-office.chartstyle+xml";
    if (low.endsWith(".png")) return "image/png";
    if (low.endsWith(".jpg") || low.endsWith(".jpeg")) return "image/jpeg";
    if (low.endsWith(".gif")) return "image/gif";
    if (low.endsWith(".svg")) return "image/svg+xml";
    if (low.endsWith(".xlsx")) return "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
    if (low.endsWith(".xml")) return "application/xml";
    return "application/octet-stream";
  }

  function isXmlPart(partName, ct) {
    const low = String(partName || "").toLowerCase();
    const c = String(ct || "").toLowerCase();
    return low.endsWith(".xml") || low.endsWith(".rels") || c.includes("+xml") || c.includes("/xml");
  }

  // ==================== DOCX <-> FLATOPC CONVERTERS ====================

  async function docxBytesToFlatOpc(docxBytes) {
    const fileMap = await unzipBytesAsync(docxBytes);
    // Parse [Content_Types].xml if available for accurate part contentTypes
    const overrideMap = Object.create(null);
    const ctBytes = fileMap.get("[Content_Types].xml");
    if (ctBytes) {
      try {
        const ctDoc = new DOMParser().parseFromString(textDec.decode(ctBytes).replace(/^\uFEFF/, ""), "application/xml");
        const ovs = ctDoc.getElementsByTagName("Override");
        for (let i = 0; i < ovs.length; i++) {
          const pn = ovs[i].getAttribute("PartName");
          const ct = ovs[i].getAttribute("ContentType");
          if (pn && ct) overrideMap[pn] = ct;
        }
      } catch (e) { /* ignore */ }
    }

    let partsXml = "";
    for (const [rawPath, bytes] of fileMap.entries()) {
      if (rawPath === "[Content_Types].xml") continue;
      const partName = rawPath.startsWith("/") ? rawPath : "/" + rawPath;
      const ct = overrideMap[partName] || guessContentType(partName);
      if (isXmlPart(partName, ct)) {
        const xmlStr = textDec.decode(bytes).replace(/^\uFEFF/, "").replace(/^\s*<\?xml[^>]*\?>\s*/i, "");
        partsXml += `<pkg:part pkg:name="${escXml(partName)}" pkg:contentType="${escXml(ct)}"><pkg:xmlData>${xmlStr}</pkg:xmlData></pkg:part>\n`;
      } else {
        const b64 = bytesToBase64(bytes);
        partsXml += `<pkg:part pkg:name="${escXml(partName)}" pkg:contentType="${escXml(ct)}"><pkg:binaryData>${b64}</pkg:binaryData></pkg:part>\n`;
      }
    }

    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pkg:package xmlns:pkg="${PKG_NS}">\n${partsXml}</pkg:package>`;
  }

  function defaultStylesXml(isWestern) {
    const afterVal = isWestern ? "0" : "40";
    const lineVal = isWestern ? "240" : "360";
    const lineRule = isWestern ? "auto" : "exact";
    const fnKh = isWestern ? "16" : "18";
    const fnEn = isWestern ? "18" : "18";
    const fnEnFont = isWestern ? "Times New Roman" : "Khmer OS Siemreap";
    const bodyEnFont = isWestern ? "Times New Roman" : "Khmer OS Siemreap";
    const bodyEnSz = isWestern ? "24" : "22";
    return `<w:styles xmlns:w="${W_NS}">` +
      `<w:docDefaults><w:rPrDefault><w:rPr>` +
      `<w:rFonts w:ascii="${bodyEnFont}" w:hAnsi="${bodyEnFont}" w:cs="Khmer OS Siemreap" w:eastAsia="Khmer OS Siemreap"/>` +
      `<w:sz w:val="${bodyEnSz}"/><w:szCs w:val="22"/><w:lang w:val="en-US" w:bidi="km-KH"/>` +
      `</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="${afterVal}" w:line="${lineVal}" w:lineRule="${lineRule}"/></w:pPr></w:pPrDefault></w:docDefaults>` +
      `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/>` +
      `<w:pPr><w:spacing w:before="0" w:after="${afterVal}" w:line="${lineVal}" w:lineRule="${lineRule}"/>${isWestern ? "<w:contextualSpacing/>" : ""}</w:pPr></w:style>` +
      `<w:style w:type="paragraph" w:styleId="Header"><w:name w:val="header"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:style>` +
      `<w:style w:type="paragraph" w:styleId="Footer"><w:name w:val="footer"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:style>` +
      `<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/><w:basedOn w:val="Normal"/>` +
      `<w:rPr><w:rFonts w:ascii="${fnEnFont}" w:hAnsi="${fnEnFont}" w:cs="Khmer OS Siemreap" w:eastAsia="Khmer OS Siemreap"/><w:sz w:val="${fnEn}"/><w:szCs w:val="${fnKh}"/></w:rPr></w:style>` +
      `</w:styles>`;
  }

  function defaultSettingsXml() {
    return `<w:settings xmlns:w="${W_NS}">` +
      `<w:view w:val="print"/>` +
      `<w:zoom w:percent="100"/>` +
      `<w:defaultTabStop w:val="720"/>` +
      `<w:updateFields w:val="true"/>` +
      `<w:themeFontLang w:val="en-US" w:bidi="km-KH"/>` +
      `</w:settings>`;
  }

  function plainTextToFlatOpc(rawText, opts) {
    const o = opts || {};
    const isWestern = String(o.universityPreset || "ume").toLowerCase() === "western";
    const lines = String(rawText || "").replace(/\r\n/g, "\n").replace(/\r/g, "\n").split("\n");
    let parasXml = "";
    for (let i = 0; i < lines.length; i++) {
      const ln = lines[i];
      if (!ln.trim() && lines.length > 1) continue;
      parasXml += `<w:p><w:pPr><w:spacing w:before="0" w:after="40"/></w:pPr>` +
        `<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Khmer OS Siemreap" w:eastAsia="Khmer OS Siemreap"/>` +
        `<w:sz w:val="24"/><w:szCs w:val="22"/><w:noProof/></w:rPr><w:t xml:space="preserve">${escXml(ln)}</w:t></w:r></w:p>`;
    }
    if (!parasXml) parasXml = `<w:p/>`;
    const leftMar = isWestern ? "1871" : "1701";
    const rightMar = isWestern ? "1417" : "1134";
    const sectPr = `<w:sectPr><w:pgSz w:w="11906" w:h="16838" w:orient="portrait" w:code="9"/>` +
      `<w:pgMar w:top="1417" w:right="${rightMar}" w:bottom="1417" w:left="${leftMar}" w:header="709" w:footer="709" w:gutter="0"/></w:sectPr>`;

    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pkg:package xmlns:pkg="${PKG_NS}">
  <pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">
    <pkg:xmlData>
      <Relationships xmlns="${REL_NS}">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
      </Relationships>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">
    <pkg:xmlData>
      <w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">
        <w:body>${parasXml}${sectPr}</w:body>
      </w:document>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">
    <pkg:xmlData>
      <Relationships xmlns="${REL_NS}">
        <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
        <Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
      </Relationships>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/styles.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml">
    <pkg:xmlData>${defaultStylesXml(isWestern)}</pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/settings.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml">
    <pkg:xmlData>${defaultSettingsXml()}</pkg:xmlData>
  </pkg:part>
</pkg:package>`;
  }

  // ==================== BUILD STANDALONE HEADER/FOOTER XML FOR REAL DOCX ====================

  function buildDocxHeaderXml(topLeft, topRight, topLineSizePt, isWestern) {
    const ox = global.VthoeurnOoxml && global.VthoeurnOoxml.buildThesisHeaderOoxml
      ? global.VthoeurnOoxml.buildThesisHeaderOoxml(topLeft, topRight, topLineSizePt, isWestern)
      : "";
    if (ox) {
      const m = ox.match(/<w:body>([\s\S]*?)<\/w:body>/);
      if (m && m[1]) {
        return `<w:hdr xmlns:w="${W_NS}" xmlns:r="${R_NS}">${m[1]}</w:hdr>`;
      }
    }
    return `<w:hdr xmlns:w="${W_NS}"><w:p/></w:hdr>`;
  }

  function buildDocxFooterXml(bottomLeft, bottomRight, pageNumMode, bottomLineSizePt, isWestern) {
    // Pass useSimplePageField=true so standalone .docx files opened on iPad, Android, Mac & Windows NEVER display raw 27-nested { IF { =INT(...) } } walls!
    const ox = global.VthoeurnOoxml && global.VthoeurnOoxml.buildThesisFooterOoxml
      ? global.VthoeurnOoxml.buildThesisFooterOoxml(bottomLeft, bottomRight, pageNumMode, bottomLineSizePt, isWestern, true)
      : "";
    if (ox) {
      const m = ox.match(/<w:body>([\s\S]*?)<\/w:body>/);
      if (m && m[1]) {
        return `<w:ftr xmlns:w="${W_NS}" xmlns:r="${R_NS}">${m[1]}</w:ftr>`;
      }
    }
    return `<w:ftr xmlns:w="${W_NS}"><w:p/></w:ftr>`;
  }

  function buildDocxRomanFooterXml(isWestern) {
    const ox = global.VthoeurnOoxml && global.VthoeurnOoxml.buildSimplePageNumFooterOoxml
      ? global.VthoeurnOoxml.buildSimplePageNumFooterOoxml("roman", isWestern)
      : "";
    if (ox) {
      const m = ox.match(/<w:body>([\s\S]*?)<\/w:body>/);
      if (m && m[1]) {
        return `<w:ftr xmlns:w="${W_NS}" xmlns:r="${R_NS}">${m[1]}</w:ftr>`;
      }
    }
    return `<w:ftr xmlns:w="${W_NS}"><w:p/></w:ftr>`;
  }

  // ==================== MERGE COVERBOOK FLATOPC ONTO THESIS/DOCX FLATOPC ====================

  function prependCoverFlatOpcToDocFlatOpc(coverFlatOpc, docFlatOpc) {
    const parser = new DOMParser();
    const ser = new XMLSerializer();
    const covDoc = parser.parseFromString(String(coverFlatOpc).replace(/^\uFEFF/, ""), "application/xml");
    const mainDoc = parser.parseFromString(String(docFlatOpc).replace(/^\uFEFF/, ""), "application/xml");

    const findPart = (d, name) => {
      const ps = Array.from(d.getElementsByTagNameNS(PKG_NS, "part"));
      return ps.find(p => (p.getAttribute("pkg:name") || p.getAttribute("name")) === name) || null;
    };

    const covMainPart = findPart(covDoc, "/word/document.xml");
    const mainMainPart = findPart(mainDoc, "/word/document.xml");
    if (!covMainPart || !mainMainPart) return docFlatOpc;

    const covBody = covMainPart.getElementsByTagNameNS(W_NS, "body")[0];
    const mainBody = mainMainPart.getElementsByTagNameNS(W_NS, "body")[0];
    const mainDocEl = mainMainPart.getElementsByTagNameNS(W_NS, "document")[0];
    if (!covBody || !mainBody || !mainDocEl) return docFlatOpc;

    // Ensure drawing namespaces are declared on main w:document
    const reqNs = {
      "xmlns:r": R_NS,
      "xmlns:wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
      "xmlns:a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "xmlns:pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
      "xmlns:wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
      "xmlns:wpg": "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
      "xmlns:mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
      "xmlns:v": "urn:schemas-microsoft-com:vml",
      "xmlns:o": "urn:schemas-microsoft-com:office:office",
      "xmlns:w14": "http://schemas.microsoft.com/office/word/2010/wordml"
    };
    for (const [k, v] of Object.entries(reqNs)) {
      if (!mainDocEl.getAttribute(k)) mainDocEl.setAttribute(k, v);
    }

    // Copy cover media parts & rels into mainDoc with prefix "rIdCov_"
    const covRelsPart = findPart(covDoc, "/word/_rels/document.xml.rels");
    let mainRelsPart = findPart(mainDoc, "/word/_rels/document.xml.rels");
    if (!mainRelsPart) {
      const rp = parser.parseFromString(
        `<pkg:part xmlns:pkg="${PKG_NS}" pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData><Relationships xmlns="${REL_NS}"/></pkg:xmlData></pkg:part>`,
        "application/xml"
      );
      mainRelsPart = mainDoc.importNode(rp.documentElement, true);
      mainDoc.documentElement.appendChild(mainRelsPart);
    }
    const mainRelsRoot = mainRelsPart.getElementsByTagNameNS(REL_NS, "Relationships")[0] || mainRelsPart.getElementsByTagName("Relationships")[0];
    const existingPartNames = new Set(Array.from(mainDoc.getElementsByTagNameNS(PKG_NS, "part")).map(p => p.getAttribute("pkg:name") || p.getAttribute("name")));

    const idMap = Object.create(null);
    if (covRelsPart && mainRelsRoot) {
      const rels = Array.from(covRelsPart.getElementsByTagNameNS(REL_NS, "Relationship"));
      for (const r of rels) {
        const oldId = r.getAttribute("Id") || "";
        const type = r.getAttribute("Type") || "";
        const target = r.getAttribute("Target") || "";
        const newId = "rIdCov_" + oldId;
        idMap[oldId] = newId;
        const newRel = mainDoc.createElementNS(REL_NS, "Relationship");
        newRel.setAttribute("Id", newId);
        newRel.setAttribute("Type", type);
        newRel.setAttribute("Target", target);
        mainRelsRoot.appendChild(newRel);
      }
    }

    for (const pt of Array.from(covDoc.getElementsByTagNameNS(PKG_NS, "part"))) {
      const nm = pt.getAttribute("pkg:name") || pt.getAttribute("name") || "";
      if (nm.indexOf("/word/media/") === 0 && !existingPartNames.has(nm)) {
        mainDoc.documentElement.appendChild(mainDoc.importNode(pt, true));
        existingPartNames.add(nm);
      }
    }

    // Rewrite r:embed inside cover body nodes using idMap
    const covCloneNodes = [];
    for (let i = 0; i < covBody.childNodes.length; i++) {
      const ch = covBody.childNodes[i];
      if (ch.nodeType !== 1 || ch.localName === "sectPr") continue;
      let s = ser.serializeToString(ch);
      for (const [oldId, newId] of Object.entries(idMap)) {
        s = s.split(`r:embed="${oldId}"`).join(`r:embed="${newId}"`);
      }
      const wrapped = parser.parseFromString(`<w:body xmlns:w="${W_NS}" xmlns:r="${R_NS}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">${s}</w:body>`, "application/xml");
      if (wrapped.documentElement && wrapped.documentElement.firstChild) {
        covCloneNodes.push(mainDoc.importNode(wrapped.documentElement.firstChild, true));
      }
    }

    // Replace leading text-only cover section (if mainBody starts with text cover + sectBreak) OR prepend with a clean A4 section break!
    let firstBreakIdx = -1;
    const bodyKids = Array.from(mainBody.childNodes).filter(n => n.nodeType === 1 && n.localName !== "sectPr");
    for (let i = 0; i < Math.min(bodyKids.length, 10); i++) {
      if (bodyKids[i].getElementsByTagNameNS(W_NS, "sectPr").length > 0) {
        firstBreakIdx = i;
        break;
      }
    }
    let insertBeforeNode = mainBody.firstChild;
    if (firstBreakIdx >= 0) {
      // Check if section 0 is our text placeholder cover (contains no front matter / chapter)
      const sec0Txt = bodyKids.slice(0, firstBreakIdx + 1).map(n => n.textContent || "").join(" ");
      const hasFm = /គណៈកម្មការពិនិត្យ|សេចក្តីអំណះអំណាង|សេចក្តីថ្លែងអំណរគុណ|មាតិកា|ជំពូក/.test(sec0Txt);
      if (!hasFm) {
        // Keep the sectPr from bodyKids[firstBreakIdx], remove placeholder text paragraphs
        const breakEl = bodyKids[firstBreakIdx];
        const keptSectPr = breakEl.getElementsByTagNameNS(W_NS, "sectPr")[0].cloneNode(true);
        insertBeforeNode = breakEl.nextSibling;
        for (let i = 0; i <= firstBreakIdx; i++) mainBody.removeChild(bodyKids[i]);
        // Append section break paragraph after cover nodes
        const brP = mainDoc.createElementNS(W_NS, "w:p");
        const brPPr = mainDoc.createElementNS(W_NS, "w:pPr");
        const brSp = mainDoc.createElementNS(W_NS, "w:spacing");
        brSp.setAttributeNS(W_NS, "w:before", "0");
        brSp.setAttributeNS(W_NS, "w:after", "0");
        brSp.setAttributeNS(W_NS, "w:line", "20");
        brSp.setAttributeNS(W_NS, "w:lineRule", "exact");
        brPPr.appendChild(brSp);
        brPPr.appendChild(keptSectPr);
        brP.appendChild(brPPr);
        covCloneNodes.push(brP);
      } else {
        const brP = parser.parseFromString(
          `<w:p xmlns:w="${W_NS}"><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="11906" w:h="16838" w:orient="portrait" w:code="9"/><w:pgMar w:top="1417" w:right="1134" w:bottom="1417" w:left="1701" w:header="709" w:footer="709" w:gutter="0"/></w:sectPr></w:pPr></w:p>`,
          "application/xml"
        ).documentElement;
        covCloneNodes.push(mainDoc.importNode(brP, true));
      }
    } else {
      const brP = parser.parseFromString(
        `<w:p xmlns:w="${W_NS}"><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="11906" w:h="16838" w:orient="portrait" w:code="9"/><w:pgMar w:top="1417" w:right="1134" w:bottom="1417" w:left="1701" w:header="709" w:footer="709" w:gutter="0"/></w:sectPr></w:pPr></w:p>`,
        "application/xml"
      ).documentElement;
      covCloneNodes.push(mainDoc.importNode(brP, true));
    }

    for (const node of covCloneNodes) {
      mainBody.insertBefore(node, insertBeforeNode);
    }

    return ser.serializeToString(mainDoc);
  }

  // ==================== FLATOPC -> REAL .DOCX ZIP BYTES ====================

  function flatOpcToDocxBytes(flatOpcXml, thesisHfOpts) {
    const parser = new DOMParser();
    const ser = new XMLSerializer();
    const doc = parser.parseFromString(String(flatOpcXml || "").replace(/^\uFEFF/, ""), "application/xml");
    const parts = Array.from(doc.getElementsByTagNameNS(PKG_NS, "part"));

    // Collect parts into map: path (without leading slash) -> { ct, xmlDoc?, rawBytes?, xmlStr? }
    const partMap = new Map();
    for (const pt of parts) {
      const rawName = pt.getAttribute("pkg:name") || pt.getAttribute("name") || "";
      if (!rawName) continue;
      const path = rawName.replace(/^\/+/, "");
      const ct = pt.getAttribute("pkg:contentType") || pt.getAttribute("contentType") || guessContentType("/" + path);
      const xmlData = pt.getElementsByTagNameNS(PKG_NS, "xmlData")[0];
      const binData = pt.getElementsByTagNameNS(PKG_NS, "binaryData")[0];
      if (xmlData) {
        let rootEl = null;
        for (let i = 0; i < xmlData.childNodes.length; i++) {
          if (xmlData.childNodes[i].nodeType === 1) { rootEl = xmlData.childNodes[i]; break; }
        }
        if (rootEl) {
          partMap.set(path, { ct, xmlStr: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + ser.serializeToString(rootEl) });
        }
      } else if (binData) {
        partMap.set(path, { ct, rawBytes: base64ToBytes(binData.textContent || "") });
      }
    }

    // Ensure _rels/.rels exists
    if (!partMap.has("_rels/.rels")) {
      partMap.set("_rels/.rels", {
        ct: "application/vnd.openxmlformats-package.relationships+xml",
        xmlStr: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
      });
    }

    const isWestern = !!(thesisHfOpts && String(thesisHfOpts.universityPreset || "").toLowerCase() === "western");

    // Ensure styles.xml & settings.xml exist
    if (!partMap.has("word/styles.xml")) {
      partMap.set("word/styles.xml", {
        ct: "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml",
        xmlStr: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + defaultStylesXml(isWestern)
      });
    }
    if (!partMap.has("word/settings.xml")) {
      partMap.set("word/settings.xml", {
        ct: "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml",
        xmlStr: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + defaultSettingsXml()
      });
    }

    // Parse or create word/_rels/document.xml.rels
    let relsXml = partMap.has("word/_rels/document.xml.rels")
      ? partMap.get("word/_rels/document.xml.rels").xmlStr
      : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${REL_NS}"/>`;
    const relsDoc = parser.parseFromString(relsXml, "application/xml");
    const relsRoot = relsDoc.documentElement;
    const ensureRel = (id, type, target) => {
      const existing = Array.from(relsRoot.getElementsByTagName("*")).filter(n => n.localName === "Relationship");
      if (existing.some(r => r.getAttribute("Target") === target)) return;
      if (existing.some(r => r.getAttribute("Id") === id)) {
        const old = existing.find(r => r.getAttribute("Id") === id);
        if (old && old.parentNode) old.parentNode.removeChild(old);
      }
      const el = relsDoc.createElementNS(REL_NS, "Relationship");
      el.setAttribute("Id", id);
      el.setAttribute("Type", type);
      el.setAttribute("Target", target);
      relsRoot.appendChild(el);
    };
    ensureRel("rIdVthStyles", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles", "styles.xml");
    ensureRel("rIdVthSettings", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings", "settings.xml");

    // If thesisHfOpts is provided, wire REAL per-section Header & Footer parts directly into the .docx!
    if (thesisHfOpts && partMap.has("word/document.xml")) {
      const docXmlObj = parser.parseFromString(partMap.get("word/document.xml").xmlStr, "application/xml");
      const docRoot = docXmlObj.documentElement;
      if (!docRoot.getAttribute("xmlns:r")) docRoot.setAttribute("xmlns:r", R_NS);

      const emptyP = `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr></w:p>`;
      const hdrEmpty = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:hdr xmlns:w="${W_NS}">${emptyP}</w:hdr>`;
      const ftrEmpty = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:ftr xmlns:w="${W_NS}">${emptyP}</w:ftr>`;
      const ftrRoman = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` + buildDocxRomanFooterXml(isWestern);
      const topLineSz = thesisHfOpts.topLineSizePt !== undefined ? thesisHfOpts.topLineSizePt : thesisHfOpts.topLinePt;
      const botLineSz = thesisHfOpts.bottomLineSizePt !== undefined ? thesisHfOpts.bottomLineSizePt : thesisHfOpts.bottomLinePt;
      const hdrMain = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` + buildDocxHeaderXml(thesisHfOpts.topLeft, thesisHfOpts.topRight, topLineSz, isWestern);
      const ftrMain = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` + buildDocxFooterXml(thesisHfOpts.bottomLeft, thesisHfOpts.bottomRight, thesisHfOpts.pageNumMode, botLineSz, isWestern);

      const HDR_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml";
      const FTR_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml";
      const HDR_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header";
      const FTR_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer";

      partMap.set("word/header_empty.xml", { ct: HDR_CT, xmlStr: hdrEmpty });
      partMap.set("word/footer_empty.xml", { ct: FTR_CT, xmlStr: ftrEmpty });
      partMap.set("word/footer_roman.xml", { ct: FTR_CT, xmlStr: ftrRoman });
      partMap.set("word/header_main.xml", { ct: HDR_CT, xmlStr: hdrMain });
      partMap.set("word/footer_main.xml", { ct: FTR_CT, xmlStr: ftrMain });

      ensureRel("rIdVthHdrEmpty", HDR_REL, "header_empty.xml");
      ensureRel("rIdVthFtrEmpty", FTR_REL, "footer_empty.xml");
      ensureRel("rIdVthFtrRoman", FTR_REL, "footer_roman.xml");
      ensureRel("rIdVthHdrMain", HDR_REL, "header_main.xml");
      ensureRel("rIdVthFtrMain", FTR_REL, "footer_main.xml");

      const allSectPrs = Array.from(docXmlObj.getElementsByTagNameNS(W_NS, "sectPr"));
      const total = allSectPrs.length;
      const frontSec1 = Number(thesisHfOpts.frontSec) || (total >= 3 ? total - 1 : 0);
      const mainMinSec1 = Number(thesisHfOpts.mainMinSec) || (frontSec1 > 0 ? frontSec1 + 1 : (total >= 2 ? 2 : 1));

      for (let i = 0; i < total; i++) {
        const sp = allSectPrs[i];
        const sec1 = i + 1;
        // Remove old headerReference / footerReference / titlePg
        for (let k = sp.childNodes.length - 1; k >= 0; k--) {
          const ch = sp.childNodes[k];
          if (ch.nodeType === 1 && (ch.localName === "headerReference" || ch.localName === "footerReference" || ch.localName === "titlePg")) {
            sp.removeChild(ch);
          }
        }
        let hId = "rIdVthHdrMain";
        let fId = "rIdVthFtrMain";
        if (frontSec1 > 0 && sec1 < frontSec1) {
          hId = "rIdVthHdrEmpty"; fId = "rIdVthFtrEmpty";
        } else if (frontSec1 > 0 && sec1 === frontSec1) {
          hId = "rIdVthHdrEmpty"; fId = "rIdVthFtrRoman";
        } else if (sec1 < mainMinSec1) {
          hId = "rIdVthHdrEmpty"; fId = "rIdVthFtrEmpty";
        }

        const hRef = docXmlObj.createElementNS(W_NS, "w:headerReference");
        hRef.setAttributeNS(W_NS, "w:type", "default");
        hRef.setAttributeNS(R_NS, "r:id", hId);

        const fRef = docXmlObj.createElementNS(W_NS, "w:footerReference");
        fRef.setAttributeNS(W_NS, "w:type", "default");
        fRef.setAttributeNS(R_NS, "r:id", fId);

        if (sp.firstChild) {
          sp.insertBefore(fRef, sp.firstChild);
          sp.insertBefore(hRef, fRef);
        } else {
          sp.appendChild(hRef);
          sp.appendChild(fRef);
        }
      }

      partMap.set("word/document.xml", {
        ct: "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
        xmlStr: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + ser.serializeToString(docXmlObj.documentElement)
      });
    }

    partMap.set("word/_rels/document.xml.rels", {
      ct: "application/vnd.openxmlformats-package.relationships+xml",
      xmlStr: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + ser.serializeToString(relsDoc.documentElement)
    });

    // Build [Content_Types].xml
    const defaults = [
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>`,
      `<Default Extension="xml" ContentType="application/xml"/>`,
      `<Default Extension="png" ContentType="image/png"/>`,
      `<Default Extension="jpg" ContentType="image/jpeg"/>`,
      `<Default Extension="jpeg" ContentType="image/jpeg"/>`,
      `<Default Extension="gif" ContentType="image/gif"/>`,
      `<Default Extension="svg" ContentType="image/svg+xml"/>`,
      `<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>`
    ];
    const overrides = [];
    const entries = [];
    for (const [path, info] of partMap.entries()) {
      const partName = "/" + path;
      if (path.endsWith(".xml") && info.ct && info.ct !== "application/xml") {
        overrides.push(`<Override PartName="${escXml(partName)}" ContentType="${escXml(info.ct)}"/>`);
      }
      entries.push({
        name: path,
        data: info.rawBytes ? info.rawBytes : textEnc.encode(info.xmlStr || "")
      });
    }
    const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">\n` +
      defaults.join("\n") + "\n" + overrides.join("\n") + "\n</Types>";
    entries.unshift({ name: "[Content_Types].xml", data: textEnc.encode(contentTypesXml) });

    return buildZipBytes(entries);
  }

  // ==================== DOWNLOAD / SHARE HELPER (iPad, Android, Desktop) ====================

  const MIME_DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
  const MIME_PPTX = "application/vnd.openxmlformats-officedocument.presentationml.presentation";

  function downloadBinaryFile(bytes, filename, mimeType) {
    const blob = new Blob([bytes], { type: mimeType || "application/octet-stream" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    a.style.display = "none";
    document.body.appendChild(a);
    a.click();
    setTimeout(() => {
      try { document.body.removeChild(a); } catch (e) {}
      try { URL.revokeObjectURL(url); } catch (e) {}
    }, 3000);
    return blob;
  }

  async function shareOrDownloadFile(bytes, filename, mimeType, preferShare) {
    if (preferShare !== false && typeof navigator !== "undefined" && navigator.canShare && typeof File !== "undefined") {
      try {
        const f = new File([bytes], filename, { type: mimeType });
        if (navigator.canShare({ files: [f] })) {
          await navigator.share({ files: [f], title: filename });
          return "shared";
        }
      } catch (e) {
        if (e && e.name === "AbortError") return "cancelled";
      }
    }
    downloadBinaryFile(bytes, filename, mimeType);
    return "downloaded";
  }

  global.VthoeurnDocxBridge = {
    MIME_DOCX,
    MIME_PPTX,
    base64ToBytes,
    bytesToBase64,
    buildZipBytes,
    unzipBytesAsync,
    docxBytesToFlatOpc,
    plainTextToFlatOpc,
    prependCoverFlatOpcToDocFlatOpc,
    flatOpcToDocxBytes,
    downloadBinaryFile,
    shareOrDownloadFile
  };
})(window);
