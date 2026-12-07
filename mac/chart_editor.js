/* global window, document */
(function (global) {
  "use strict";

  // ==================== PURE-JS ZIP (STORE) + XLSX + PPTX BUILDER ====================
  const CRC_TABLE = (() => {
    const tbl = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) {
        c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      }
      tbl[n] = c >>> 0;
    }
    return tbl;
  })();

  function crc32(bytes) {
    let c = 0xFFFFFFFF;
    for (let i = 0; i < bytes.length; i++) {
      c = CRC_TABLE[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8);
    }
    return (c ^ 0xFFFFFFFF) >>> 0;
  }

  function strToUtf8(s) {
    return new TextEncoder().encode(String(s));
  }

  function buildZipBytes(entries) {
    // entries: [{ name: "path/file.xml", data: Uint8Array | string }]
    const locals = [];
    const centrals = [];
    let offset = 0;

    for (const ent of entries) {
      const nameBytes = strToUtf8(ent.name);
      const dataBytes = typeof ent.data === "string" ? strToUtf8(ent.data) : ent.data;
      const crc = crc32(dataBytes);
      const size = dataBytes.length;

      const lh = new Uint8Array(30 + nameBytes.length);
      const ldv = new DataView(lh.buffer);
      ldv.setUint32(0, 0x04034B50, true);
      ldv.setUint16(4, 20, true); // version needed
      ldv.setUint16(6, 0x0800, true); // UTF-8 flag
      ldv.setUint16(8, 0, true); // STORE
      ldv.setUint16(10, 0, true);
      ldv.setUint16(12, 0x5421, true);
      ldv.setUint32(14, crc, true);
      ldv.setUint32(18, size, true);
      ldv.setUint32(22, size, true);
      ldv.setUint16(26, nameBytes.length, true);
      ldv.setUint16(28, 0, true);
      lh.set(nameBytes, 30);

      locals.push(lh, dataBytes);

      const ch = new Uint8Array(46 + nameBytes.length);
      const cdv = new DataView(ch.buffer);
      cdv.setUint32(0, 0x02014B50, true);
      cdv.setUint16(4, 20, true);
      cdv.setUint16(6, 20, true);
      cdv.setUint16(8, 0x0800, true);
      cdv.setUint16(10, 0, true);
      cdv.setUint16(12, 0, true);
      cdv.setUint16(14, 0x5421, true);
      cdv.setUint32(16, crc, true);
      cdv.setUint32(20, size, true);
      cdv.setUint32(24, size, true);
      cdv.setUint16(28, nameBytes.length, true);
      cdv.setUint16(30, 0, true);
      cdv.setUint16(32, 0, true);
      cdv.setUint16(34, 0, true);
      cdv.setUint16(36, 0, true);
      cdv.setUint32(38, 0, true);
      cdv.setUint32(42, offset, true);
      ch.set(nameBytes, 46);
      centrals.push(ch);

      offset += lh.length + dataBytes.length;
    }

    let cdSize = 0;
    for (const c of centrals) cdSize += c.length;
    const eocd = new Uint8Array(22);
    const edv = new DataView(eocd.buffer);
    edv.setUint32(0, 0x06054B50, true);
    edv.setUint16(4, 0, true);
    edv.setUint16(6, 0, true);
    edv.setUint16(8, entries.length, true);
    edv.setUint16(10, entries.length, true);
    edv.setUint32(12, cdSize, true);
    edv.setUint32(16, offset, true);
    edv.setUint16(20, 0, true);

    const totalLen = offset + cdSize + eocd.length;
    const out = new Uint8Array(totalLen);
    let pos = 0;
    for (const part of locals) { out.set(part, pos); pos += part.length; }
    for (const part of centrals) { out.set(part, pos); pos += part.length; }
    out.set(eocd, pos);
    return out;
  }

  function bytesToBase64(bytes) {
    let bin = "";
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
      bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    return btoa(bin);
  }

  function esc(s) {
    return String(s == null ? "" : s)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function colLetters(idx0) {
    let n = idx0 + 1;
    let s = "";
    while (n > 0) {
      const rem = (n - 1) % 26;
      s = String.fromCharCode(65 + rem) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  // ==================== MINIMAL VALID XLSX GENERATOR ====================
  function buildXlsxBytes(chartData) {
    // chartData: { title, categories: string[], series: [{ name: string, values: number[] }] }
    const cats = chartData.categories || [];
    const sers = chartData.series || [];
    const rowsXml = [];

    // Header row 1: A1 empty, B1.. = series names
    let r1Cells = `<c r="A1" t="inlineStr"><is><t></t></is></c>`;
    for (let s = 0; s < sers.length; s++) {
      const ref = colLetters(s + 1) + "1";
      r1Cells += `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${esc(sers[s].name)}</t></is></c>`;
    }
    rowsXml.push(`<row r="1">${r1Cells}</row>`);

    for (let r = 0; r < cats.length; r++) {
      const rowNum = r + 2;
      let cells = `<c r="A${rowNum}" t="inlineStr"><is><t xml:space="preserve">${esc(cats[r])}</t></is></c>`;
      for (let s = 0; s < sers.length; s++) {
        const ref = colLetters(s + 1) + rowNum;
        const val = Number(sers[s].values[r]);
        cells += `<c r="${ref}"><v>${isFinite(val) ? val : 0}</v></c>`;
      }
      rowsXml.push(`<row r="${rowNum}">${cells}</row>`);
    }

    const lastCol = colLetters(Math.max(1, sers.length));
    const lastRow = cats.length + 1;

    const sheetXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:${lastCol}${lastRow}"/>
  <sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews>
  <sheetData>${rowsXml.join("")}</sheetData>
</worksheet>`;

    const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>`;

    const wbRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`;

    const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`;

    const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`;

    return buildZipBytes([
      { name: "[Content_Types].xml", data: contentTypes },
      { name: "_rels/.rels", data: rootRels },
      { name: "xl/workbook.xml", data: workbookXml },
      { name: "xl/_rels/workbook.xml.rels", data: wbRels },
      { name: "xl/worksheets/sheet1.xml", data: sheetXml }
    ]);
  }

  function bgrToHex(bgr) {
    const r = (bgr & 0xFF).toString(16).padStart(2, "0");
    const g = ((bgr >> 8) & 0xFF).toString(16).padStart(2, "0");
    const b = ((bgr >> 16) & 0xFF).toString(16).padStart(2, "0");
    return (r + g + b).toUpperCase();
  }

  // ==================== BUILD NATIVE CHART XML (SHARED WORD + PPTX) ====================
  function buildChartXml(spec, chartData) {
    const ct = (spec && spec.ctype) || "col";
    const cats = chartData.categories || [];
    const sers = chartData.series || [];
    const c1 = bgrToHex((spec && spec.c1) || 0x8B4A1B);
    const c2 = bgrToHex((spec && spec.c2) || 0x0E99E6);
    const c3 = bgrToHex((spec && spec.c3) || 0x438D1F);
    const pal = [c1, c2, c3, "0E888A", "743EB8", "DA9414"];

    const isPieLike = ct === "pie" || ct === "pieExploded" || ct === "donut" || ct === "donutThin" || ct === "gauge";
    const isRadar = ct === "radar" || ct === "radarFilled";
    const isLine = ct === "line" || ct === "lineSmooth" || ct === "lineMarkers" || ct === "lineMulti" || ct === "lineForecast";
    const isArea = ct === "area" || ct === "areaStacked";
    const isScatter = ct === "scatter" || ct === "bubble";
    const isBarHoriz = ct === "bar" || ct === "barStacked" || ct === "barPct100" || ct === "progress" || ct === "diverge" || ct === "funnel" || ct === "bullet";

    const useSers = isPieLike ? [sers[0]] : sers;
    const catPtsXml = cats.map((c, idx) => `<c:pt idx="${idx}"><c:v>${esc(c)}</c:v></c:pt>`).join("");
    const lastRow = cats.length + 1;

    const serXmlList = useSers.map((ser, sIdx) => {
      const colL = colLetters(sIdx + 1);
      const colHex = pal[sIdx % pal.length];
      const valPtsXml = cats.map((_, rIdx) => {
        const v = Number(ser.values[rIdx]);
        return `<c:pt idx="${rIdx}"><c:v>${isFinite(v) ? v : 0}</c:v></c:pt>`;
      }).join("");

      const catNode = `<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$${lastRow}</c:f><c:strCache><c:ptCount val="${cats.length}"/>${catPtsXml}</c:strCache></c:strRef></c:cat>`;
      const valNode = `<c:val><c:numRef><c:f>Sheet1!$${colL}$2:$${colL}$${lastRow}</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${cats.length}"/>${valPtsXml}</c:numCache></c:numRef></c:val>`;

      const dPtXml = isPieLike
        ? cats.map((_, rIdx) => {
            const pCol = pal[rIdx % pal.length];
            const expl = (ct === "pieExploded" && rIdx === 0) ? `<c:explosion val="15"/>` : "";
            return `<c:dPt><c:idx val="${rIdx}"/>${expl}<c:spPr><a:solidFill><a:srgbClr val="${pCol}"/></a:solidFill></c:spPr></c:dPt>`;
          }).join("")
        : "";

      const spPrXml = isLine
        ? `<c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="${colHex}"/></a:solidFill></a:ln></c:spPr>`
        : `<c:spPr><a:solidFill><a:srgbClr val="${colHex}"/></a:solidFill></c:spPr>`;

      if (isScatter) {
        const xPts = cats.map((_, rIdx) => `<c:pt idx="${rIdx}"><c:v>${rIdx + 1}</c:v></c:pt>`).join("");
        return `<c:ser>
          <c:idx val="${sIdx}"/><c:order val="${sIdx}"/>
          <c:tx><c:strRef><c:f>Sheet1!$${colL}$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>${esc(ser.name)}</c:v></c:pt></c:strCache></c:strRef></c:tx>
          ${spPrXml}
          <c:xVal><c:numRef><c:f>Sheet1!$A$2:$A$${lastRow}</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${cats.length}"/>${xPts}</c:numCache></c:numRef></c:xVal>
          <c:yVal><c:numRef><c:f>Sheet1!$${colL}$2:$${colL}$${lastRow}</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${cats.length}"/>${valPtsXml}</c:numCache></c:numRef></c:yVal>
        </c:ser>`;
      }

      return `<c:ser>
        <c:idx val="${sIdx}"/><c:order val="${sIdx}"/>
        <c:tx><c:strRef><c:f>Sheet1!$${colL}$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>${esc(ser.name)}</c:v></c:pt></c:strCache></c:strRef></c:tx>
        ${dPtXml}
        ${spPrXml}
        ${ct === "lineSmooth" ? "<c:smooth val=\"1\"/>" : ""}
        ${catNode}
        ${valNode}
      </c:ser>`;
    }).join("\n");

    let plotBody = "";
    const axesXml = `
      <c:catAx><c:axId val="1001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${isBarHoriz ? "l" : "b"}"/><c:crossAx val="1002"/><c:crosses val="autoZero"/></c:catAx>
      <c:valAx><c:axId val="1002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${isBarHoriz ? "b" : "l"}"/><c:majorGridlines/><c:crossAx val="1001"/><c:crosses val="autoZero"/></c:valAx>`;

    if (ct === "donut" || ct === "donutThin" || ct === "gauge") {
      const hole = (ct === "donutThin" || ct === "gauge") ? 75 : 55;
      plotBody = `<c:doughnutChart><c:varyColors val="1"/>${serXmlList}<c:dLbls><c:showPercent val="1"/><c:showVal val="0"/></c:dLbls><c:holeSize val="${hole}"/></c:doughnutChart>`;
    } else if (isPieLike) {
      plotBody = `<c:pieChart><c:varyColors val="1"/>${serXmlList}<c:dLbls><c:showPercent val="1"/><c:showVal val="0"/></c:dLbls></c:pieChart>`;
    } else if (isRadar) {
      plotBody = `<c:radarChart><c:radarStyle val="${ct === "radarFilled" ? "filled" : "marker"}"/>${serXmlList}<c:axId val="1001"/><c:axId val="1002"/></c:radarChart>${axesXml}`;
    } else if (isLine) {
      plotBody = `<c:lineChart><c:grouping val="standard"/>${serXmlList}<c:marker val="1"/><c:axId val="1001"/><c:axId val="1002"/></c:lineChart>${axesXml}`;
    } else if (isArea) {
      plotBody = `<c:areaChart><c:grouping val="${ct === "areaStacked" ? "stacked" : "standard"}"/>${serXmlList}<c:axId val="1001"/><c:axId val="1002"/></c:areaChart>${axesXml}`;
    } else if (isScatter) {
      plotBody = `<c:scatterChart><c:scatterStyle val="lineMarker"/>${serXmlList}<c:axId val="1001"/><c:axId val="1002"/></c:scatterChart>
      <c:valAx><c:axId val="1001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="1002"/></c:valAx>
      <c:valAx><c:axId val="1002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:crossAx val="1001"/></c:valAx>`;
    } else {
      const barDir = isBarHoriz ? "bar" : "col";
      const grp = (ct.includes("Pct100")) ? "percentStacked" : (ct.includes("Stacked") ? "stacked" : "clustered");
      plotBody = `<c:barChart><c:barDir val="${barDir}"/><c:grouping val="${grp}"/><c:varyColors val="0"/>${serXmlList}<c:dLbls><c:showVal val="1"/></c:dLbls><c:axId val="1001"/><c:axId val="1002"/></c:barChart>${axesXml}`;
    }

    const titleText = (chartData.title || (spec && spec.title) || "Chart").trim();
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <c:chart>
    <c:title>
      <c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="km-KH" sz="1400" b="1"><a:solidFill><a:srgbClr val="${c1}"/></a:solidFill><a:cs typeface="Khmer OS Siemreap"/></a:rPr><a:t>${esc(titleText)}</a:t></a:r></a:p></c:rich></c:tx>
      <c:overlay val="0"/>
    </c:title>
    <c:plotArea><c:layout/>${plotBody}</c:plotArea>
    <c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>
    <c:plotVisOnly val="1"/>
  </c:chart>
  <c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData>
</c:chartSpace>`;
  }

  // ==================== BUILD WORD OOXML CHART PACKAGE ====================
  function buildWordChartOoxmlWithData(spec, chartData) {
    const safeSpec = (spec && typeof spec === "object") ? spec : { ctype: "col", title: chartData && chartData.title, c1: 0x8B4A1B, c2: 0x0E99E6, c3: 0x438D1F };
    const chartXmlBody = buildChartXml(safeSpec, chartData).replace(/^\s*<\?xml[^?]*\?>\s*/i, "");
    const xlsxBytes = buildXlsxBytes(chartData);
    const xlsxB64 = bytesToBase64(xlsxBytes);
    const wEmu = 5486400; // 6 in
    const hEmu = 3200400; // 3.5 in
    const docPrId = Math.floor(Math.random() * 80000) + 2000;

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
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
        <w:body>
          <w:p>
            <w:pPr><w:jc w:val="center"/></w:pPr>
            <w:r>
              <w:drawing>
                <wp:inline distT="0" distB="0" distL="0" distR="0">
                  <wp:extent cx="${wEmu}" cy="${hEmu}"/>
                  <wp:effectExtent l="0" t="0" r="0" b="0"/>
                  <wp:docPr id="${docPrId}" name="VthoeurnChart"/>
                  <wp:cNvGraphicFramePr/>
                  <a:graphic>
                    <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
                      <c:chart r:id="rId1"/>
                    </a:graphicData>
                  </a:graphic>
                </wp:inline>
              </w:drawing>
            </w:r>
          </w:p>
        </w:body>
      </w:document>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">
    <pkg:xmlData>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart1.xml"/>
      </Relationships>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/charts/chart1.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml">
    <pkg:xmlData>${chartXmlBody}</pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/charts/_rels/chart1.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">
    <pkg:xmlData>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/Microsoft_Excel_Worksheet1.xlsx"/>
      </Relationships>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/embeddings/Microsoft_Excel_Worksheet1.xlsx" pkg:contentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet">
    <pkg:binaryData>${xlsxB64}</pkg:binaryData>
  </pkg:part>
</pkg:package>`;
  }

  // ==================== BUILD NATIVE PPTX SLIDE WITH EDITABLE CHART ====================
  function buildNativeChartPptxBase64(spec, chartData) {
    const chartXml = buildChartXml(spec, chartData);
    const xlsxBytes = buildXlsxBytes(chartData);

    const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  <Override PartName="/ppt/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>
</Types>`;

    const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`;

    const presXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`;

    const presRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
</Relationships>`;

    const slideXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:graphicFrame>
        <p:nvGraphicFramePr><p:cNvPr id="2" name="VthoeurnChart"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
        <p:xfrm><a:off x="1219200" y="857250"/><a:ext cx="9753600" cy="5143500"/></p:xfrm>
        <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId2"/></a:graphicData></a:graphic>
      </p:graphicFrame>
    </p:spTree>
  </p:cSld>
</p:sld>`;

    const slideRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>
</Relationships>`;

    const chartRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/Microsoft_Excel_Worksheet1.xlsx"/>
</Relationships>`;

    const layoutXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank">
  <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
</p:sldLayout>`;

    const layoutRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>`;

    const masterXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
</p:sldMaster>`;

    const masterRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>`;

    const themeXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Vthoeurn">
  <a:themeElements>
    <a:clrScheme name="Vthoeurn">
      <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1B4A8B"/></a:dk2>
      <a:lt2><a:srgbClr val="F4F6F9"/></a:lt2>
      <a:accent1><a:srgbClr val="1B4A8B"/></a:accent1>
      <a:accent2><a:srgbClr val="E6990E"/></a:accent2>
      <a:accent3><a:srgbClr val="1F8D43"/></a:accent3>
      <a:accent4><a:srgbClr val="0E888A"/></a:accent4>
      <a:accent5><a:srgbClr val="743EB8"/></a:accent5>
      <a:accent6><a:srgbClr val="D12B2B"/></a:accent6>
      <a:hlink><a:srgbClr val="1E6CD4"/></a:hlink>
      <a:folHlink><a:srgbClr val="743EB8"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Vthoeurn"><a:majorFont><a:latin typeface="Times New Roman"/><a:ea typeface=""/><a:cs typeface="Khmer OS Muol Light"/></a:majorFont><a:minorFont><a:latin typeface="Times New Roman"/><a:ea typeface=""/><a:cs typeface="Khmer OS Siemreap"/></a:minorFont></a:fontScheme>
    <a:fmtScheme name="Vthoeurn"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>
  </a:themeElements>
</a:theme>`;

    const zipBytes = buildZipBytes([
      { name: "[Content_Types].xml", data: contentTypes },
      { name: "_rels/.rels", data: rootRels },
      { name: "ppt/presentation.xml", data: presXml },
      { name: "ppt/_rels/presentation.xml.rels", data: presRels },
      { name: "ppt/slides/slide1.xml", data: slideXml },
      { name: "ppt/slides/_rels/slide1.xml.rels", data: slideRels },
      { name: "ppt/slideLayouts/slideLayout1.xml", data: layoutXml },
      { name: "ppt/slideLayouts/_rels/slideLayout1.xml.rels", data: layoutRels },
      { name: "ppt/slideMasters/slideMaster1.xml", data: masterXml },
      { name: "ppt/slideMasters/_rels/slideMaster1.xml.rels", data: masterRels },
      { name: "ppt/theme/theme1.xml", data: themeXml },
      { name: "ppt/charts/chart1.xml", data: chartXml },
      { name: "ppt/charts/_rels/chart1.xml.rels", data: chartRels },
      { name: "ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx", data: xlsxBytes }
    ]);
    return bytesToBase64(zipBytes);
  }

  // ==================== EXCEL-STYLE INTERACTIVE CHART MODAL ====================
  function getDefaultChartData(spec) {
    const ct = (spec && spec.ctype) || "col";
    if (ct === "gauge") {
      return {
        title: spec.title || "សូចនាករសម្រេចបាន (82%)",
        categories: ["សម្រេចបាន", "នៅសល់"],
        series: [{ name: "ភាគរយ (%)", values: [82, 18] }]
      };
    }
    if (ct === "pie" || ct === "pieExploded" || ct === "donut" || ct === "donutThin") {
      return {
        title: (spec && spec.title) || "សមាមាត្រភាគរយ (%)",
        categories: ["ផ្នែក A", "ផ្នែក B", "ផ្នែក C", "ផ្នែក D"],
        series: [{ name: "ភាគរយ (%)", values: [35, 28, 22, 15] }]
      };
    }
    if (ct === "diverge") {
      return {
        title: (spec && spec.title) || "អត្រាកំណើន និងថយចុះ",
        categories: ["ត្រីមាស ១", "ត្រីមាស ២", "ត្រីមាស ៣", "ត្រីមាស ៤"],
        series: [{ name: "អត្រា (%)", values: [45, -25, 68, -15] }]
      };
    }
    return {
      title: (spec && spec.title) || "របាយការណ៍ទិន្នន័យ",
      categories: ["ត្រីមាស ១", "ត្រីមាស ២", "ត្រីមាស ៣", "ត្រីមាស ៤"],
      series: [
        { name: "ឆ្នាំ ២០២៥", values: [65, 82, 74, 95] },
        { name: "ឆ្នាំ ២០២៦", values: [78, 90, 86, 110] }
      ]
    };
  }

  function openChartDataModal(spec, isPpt, handlers) {
    let modal = document.getElementById("vthChartModal");
    if (!modal) {
      modal = document.createElement("div");
      modal.id = "vthChartModal";
      modal.className = "chart-modal hidden";
      document.body.appendChild(modal);
    }

    const i18n = global.VthoeurnMacI18n;
    const t = (k, fb) => (i18n && i18n.tKey(k)) || fb;
    const data = getDefaultChartData(spec);

    function renderGrid() {
      const thCols = data.series.map((s, sIdx) =>
        `<th><input class="xl-hdr-inp" data-sidx="${sIdx}" value="${esc(s.name)}" /></th>`
      ).join("");
      const bodyRows = data.categories.map((cat, rIdx) => {
        const valCells = data.series.map((s, sIdx) =>
          `<td><input class="xl-num-inp" type="number" step="any" data-ridx="${rIdx}" data-sidx="${sIdx}" value="${s.values[rIdx] !== undefined ? s.values[rIdx] : 0}" /></td>`
        ).join("");
        return `<tr>
          <td class="xl-rownum">${rIdx + 2}</td>
          <td><input class="xl-cat-inp" data-ridx="${rIdx}" value="${esc(cat)}" /></td>
          ${valCells}
        </tr>`;
      }).join("");

      const actionButtons = isPpt
        ? `<button id="xlInsertNativePpt" class="btn btn-primary" style="flex:1">${esc(t("chartInsertSlideBtn", "Insert Editable Native Chart Slide"))}</button>
           <button id="xlInsertCurPpt" class="btn btn-accent" style="flex:1">${esc(t("chartInsertCurSlideBtn", "Insert on Current Slide"))}</button>`
        : `<button id="xlInsertWord" class="btn btn-primary" style="flex:1">${esc(t("chartInsertBtn", "Insert Chart"))}</button>`;

      modal.innerHTML = `
        <div class="chart-modal-card">
          <div class="chart-modal-hdr">
            <span>📊 ${esc(t("chartModalTitle", "Excel Data Table"))}</span>
            <button id="xlCloseX" class="xl-close-btn">✕</button>
          </div>
          <div class="chart-modal-body">
            <label class="xl-lbl">${esc(t("chartTitleLbl", "Chart Title:"))}</label>
            <input id="xlTitleInp" class="xl-title-inp" value="${esc(data.title)}" />
            <div class="xl-toolbar">
              <button id="xlAddRow" class="btn btn-secondary">${esc(t("chartAddRow", "+ Add Row"))}</button>
              <button id="xlAddCol" class="btn btn-secondary">${esc(t("chartAddCol", "+ Add Series"))}</button>
              <button id="xlDlXlsx" class="btn btn-secondary">${esc(t("chartDownloadXlsx", "Download .xlsx"))}</button>
            </div>
            <div class="xl-table-wrap">
              <table class="xl-table">
                <thead>
                  <tr>
                    <th class="xl-corner">1</th>
                    <th>A (Category)</th>
                    ${thCols}
                  </tr>
                </thead>
                <tbody>${bodyRows}</tbody>
              </table>
            </div>
          </div>
          <div class="chart-modal-ftr">
            ${actionButtons}
            <button id="xlCancel" class="btn btn-secondary">${esc(t("chartCancelBtn", "Close"))}</button>
          </div>
        </div>`;

      modal.classList.remove("hidden");

      const syncInputs = () => {
        const ti = document.getElementById("xlTitleInp");
        if (ti) data.title = ti.value;
        modal.querySelectorAll(".xl-hdr-inp").forEach(el => {
          const i = parseInt(el.getAttribute("data-sidx"), 10);
          if (data.series[i]) data.series[i].name = el.value;
        });
        modal.querySelectorAll(".xl-cat-inp").forEach(el => {
          const r = parseInt(el.getAttribute("data-ridx"), 10);
          data.categories[r] = el.value;
        });
        modal.querySelectorAll(".xl-num-inp").forEach(el => {
          const r = parseInt(el.getAttribute("data-ridx"), 10);
          const s = parseInt(el.getAttribute("data-sidx"), 10);
          if (data.series[s]) data.series[s].values[r] = parseFloat(el.value) || 0;
        });
      };

      const closeModal = () => modal.classList.add("hidden");
      document.getElementById("xlCloseX").onclick = closeModal;
      document.getElementById("xlCancel").onclick = closeModal;

      document.getElementById("xlAddRow").onclick = () => {
        syncInputs();
        data.categories.push("ផ្នែក " + (data.categories.length + 1));
        data.series.forEach(s => s.values.push(50));
        renderGrid();
      };
      document.getElementById("xlAddCol").onclick = () => {
        syncInputs();
        data.series.push({
          name: "ស៊េរី " + (data.series.length + 1),
          values: data.categories.map(() => 60)
        });
        renderGrid();
      };
      document.getElementById("xlDlXlsx").onclick = () => {
        syncInputs();
        const bytes = buildXlsxBytes(data);
        const blob = new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = "Vthoeurn_Chart_Data.xlsx";
        a.click();
        setTimeout(() => URL.revokeObjectURL(url), 1000);
      };

      const wordBtn = document.getElementById("xlInsertWord");
      if (wordBtn) {
        wordBtn.onclick = async () => {
          syncInputs();
          closeModal();
          await handlers.onInsertWord(spec, data);
        };
      }
      const pptNativeBtn = document.getElementById("xlInsertNativePpt");
      if (pptNativeBtn) {
        pptNativeBtn.onclick = async () => {
          syncInputs();
          closeModal();
          await handlers.onInsertPptNativeSlide(spec, data);
        };
      }
      const pptCurBtn = document.getElementById("xlInsertCurPpt");
      if (pptCurBtn) {
        pptCurBtn.onclick = async () => {
          syncInputs();
          closeModal();
          await handlers.onInsertPptCurrentSlide(spec, data);
        };
      }
    }

    renderGrid();
  }

  global.VthoeurnChartEditor = {
    buildZipBytes,
    bytesToBase64,
    buildXlsxBytes,
    buildWordChartOoxmlWithData,
    buildNativeChartPptxBase64,
    openChartDataModal
  };
})(window);
