/* ============================================================
   XLSX 生成器（浏览器端，基于 JSZip）
   生成带样式的 Excel：标题加粗放大、表头底色、重点行高亮
   用法:
     const xlsxBuilder = window.XlsxBuilder;
     const buf = await xlsxBuilder.build({
       filename: "报告名",
       sheets: [
         { name: "汇总", rows: [[...]], colWidths: [...] },
         { name: "比基尼", rows: [[...]] },
       ],
     });
     // buf 为 Uint8Array，可转 base64 后 POST /api/export
   ============================================================ */

window.XlsxBuilder = (function () {
  "use strict";

  const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types";
  const NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
  const IMAGE_CONCURRENCY = 8;
  const MAX_IMAGE_BYTES = 8 * 1024 * 1024;
  const EMU_PER_PIXEL = 9525;

  function escXml(s) {
    return String(s == null ? "" : s)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  }

  function colLetter(n) {
    let s = "";
    n = n + 1;
    while (n > 0) {
      const rem = (n - 1) % 26;
      s = String.fromCharCode(65 + rem) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  function imageExtension(contentType, src) {
    const type = String(contentType || "").split(";")[0].trim().toLowerCase();
    if (type === "image/jpeg" || type === "image/jpg") return "jpeg";
    if (type === "image/png") return "png";
    if (type === "image/gif") return "gif";
    const match = String(src || "").split("?")[0].match(/\.(png|jpe?g|gif)$/i);
    if (!match) return "";
    return match[1].toLowerCase() === "jpg" ? "jpeg" : match[1].toLowerCase();
  }

  function thumbnailImageSource(src) {
    if (!/^https:\/\/m\.media-amazon\.com\/images\/I\//i.test(src)) return src;
    return src.replace(/(\._[A-Z0-9,_]+_)\.(jpe?g|png)(?=$|\?)/i, "._AC_SX160_.$2");
  }

  async function mapLimit(items, limit, fn) {
    const result = new Array(items.length);
    let cursor = 0;
    const workers = Array.from({ length: Math.min(limit, items.length) }, async () => {
      while (cursor < items.length) {
        const index = cursor++;
        result[index] = await fn(items[index], index);
      }
    });
    await Promise.all(workers);
    return result;
  }

  const imageCache = new Map();
  async function fetchImage(src) {
    if (imageCache.has(src)) return imageCache.get(src);
    const pending = (async () => {
      const candidates = Array.from(new Set([thumbnailImageSource(src), src]));
      let lastError = null;
      for (const candidate of candidates) {
        try {
          const signal = typeof AbortSignal !== "undefined" && AbortSignal.timeout
            ? AbortSignal.timeout(20000)
            : undefined;
          const response = await fetch(candidate, { cache: "force-cache", signal });
          if (!response.ok) throw new Error(`图片下载失败 (${response.status})`);
          const contentType = response.headers.get("content-type") || "";
          const extension = imageExtension(contentType, candidate);
          if (!extension) throw new Error("不支持该图片格式");
          const bytes = new Uint8Array(await response.arrayBuffer());
          if (!bytes.length || bytes.length > MAX_IMAGE_BYTES) throw new Error("图片为空或超过 8 MB");
          return { bytes, extension, contentType };
        } catch (e) {
          lastError = e;
        }
      }
      throw lastError || new Error("图片下载失败");
    })();
    imageCache.set(src, pending);
    return pending;
  }

  async function prepareSheetImages(sheet) {
    const specs = [];
    (sheet.rows || []).forEach((row, rowIndex) => {
      Object.entries(row.imgs || {}).forEach(([col, spec]) => {
        if (!spec) return;
        const src = String(typeof spec === "string" ? spec : spec.src || "").trim();
        if (!src) return;
        specs.push({
          src,
          row: rowIndex,
          col: Number(col),
          width: Math.max(24, Number(spec.width) || 64),
          height: Math.max(24, Number(spec.height) || 64),
        });
      });
    });
    return (await mapLimit(specs, IMAGE_CONCURRENCY, async (spec) => {
      try {
        return { ...spec, ...(await fetchImage(spec.src)) };
      } catch (e) {
        console.warn("[XlsxBuilder] 跳过无法嵌入的图片:", spec.src, e);
        return null;
      }
    })).filter(Boolean);
  }

  /* 单元格样式索引 → 样式表
     style 0: 默认
     style 1: 标题（大号加粗）
     style 2: 区块标题（加粗蓝字）
     style 3: 表头（加粗白字蓝底）
     style 4: 重点高亮（黄底）
     style 5: 子类目标题（加粗灰底） */
  function buildStylesXml() {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="${NS_MAIN}">
  <numFmts count="1">
    <numFmt numFmtId="164" formatCode="0.00"/>
  </numFmts>
  <fonts count="6">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="16"/><name val="Calibri"/></font>
    <font><b/><color rgb="FF1D4ED8"/><sz val="13"/><name val="Calibri"/></font>
    <font><b/><color rgb="FFFFFFFF"/><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><name val="Calibri"/></font>
    <font><b/><color rgb="FF0F172A"/><sz val="12"/><name val="Calibri"/></font>
  </fonts>
  <fills count="6">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFF3CD"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF2563EB"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEFF6FF"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF1F5F9"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border><left style="thin"><color rgb="FFCBD5E1"/></left><right style="thin"><color rgb="FFCBD5E1"/></right><top style="thin"><color rgb="FFCBD5E1"/></top><bottom style="thin"><color rgb="FFCBD5E1"/></bottom><diagonal/></border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="7">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>
    <xf numFmtId="0" fontId="3" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>
    <xf numFmtId="0" fontId="4" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>
    <xf numFmtId="0" fontId="5" fillId="4" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
    <xf numFmtId="0" fontId="0" fillId="5" borderId="1" xfId="0" applyFill="1" applyBorder="1"/>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`;
  }

  /* 构建单个 sheet 的 XML
     rows: [{ c: [值...], s: [样式索引...] }] 或 { c, s } 样式可省略
     简写: 直接传值数组时全部默认样式 */
  function buildSheetXml(name, rows, colWidths, hasDrawing) {
    const rowCount = rows.length;
    let xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_REL}">
  <sheetViews><sheetView workbookViewId="0"/></sheetViews>
  <sheetFormatPr defaultRowHeight="16"/>
  <cols>`;
    const ncols = colWidths ? colWidths.length : 0;
    for (let ci = 0; ci < ncols; ci++) {
      xml += `<col min="${ci + 1}" max="${ci + 1}" width="${colWidths[ci]}" customWidth="1"/>`;
    }
    xml += `</cols>
  <sheetData>`;
    rows.forEach((r, ri) => {
      const cells = r.c || r;
      const styles = r.s || [];
      const imageHeight = Math.max(0, ...Object.values(r.imgs || {}).map((img) => Number(img && img.height) || 0));
      const rowAttrs = imageHeight
        ? ` ht="${Math.max(18, imageHeight * 0.75 + 4).toFixed(1)}" customHeight="1"`
        : "";
      xml += `<row r="${ri + 1}"${rowAttrs}>`;
      cells.forEach((v, ci) => {
        const styleIdx = styles[ci] != null ? styles[ci] : 0;
        const ref = colLetter(ci) + (ri + 1);
        if (v == null || v === "") {
          xml += `<c r="${ref}" s="${styleIdx}"/>`;
          return;
        }
        if (typeof v === "number") {
          xml += `<c r="${ref}" s="${styleIdx}"><v>${v}</v></c>`;
        } else {
          const text = String(v);
          // 内联字符串
          xml += `<c r="${ref}" s="${styleIdx}" t="inlineStr"><is><t xml:space="preserve">${escXml(text)}</t></is></c>`;
        }
      });
      xml += `</row>`;
    });
    xml += `</sheetData>`;
    if (hasDrawing) xml += `<drawing r:id="rId1"/>`;
    xml += `</worksheet>`;
    return xml;
  }

  function buildDrawingXml(images) {
    const emu = (px) => Math.round(px * EMU_PER_PIXEL);
    const anchors = images.map((img, index) => `
  <xdr:oneCellAnchor>
    <xdr:from>
      <xdr:col>${img.col}</xdr:col>
      <xdr:colOff>0</xdr:colOff>
      <xdr:row>${img.row}</xdr:row>
      <xdr:rowOff>0</xdr:rowOff>
    </xdr:from>
    <xdr:ext cx="${emu(img.width)}" cy="${emu(img.height)}"/>
    <xdr:pic>
      <xdr:nvPicPr>
        <xdr:cNvPr id="${index + 1}" name="Product image ${index + 1}"/>
        <xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr>
      </xdr:nvPicPr>
      <xdr:blipFill>
        <a:blip r:embed="${img.relId}"/>
        <a:stretch><a:fillRect/></a:stretch>
      </xdr:blipFill>
      <xdr:spPr>
        <a:xfrm>
          <a:off x="0" y="0"/>
          <a:ext cx="${emu(img.width)}" cy="${emu(img.height)}"/>
        </a:xfrm>
        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        <a:ln><a:noFill/></a:ln>
      </xdr:spPr>
    </xdr:pic>
    <xdr:clientData/>
  </xdr:oneCellAnchor>`).join("");
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${NS_REL}">${anchors}
</xdr:wsDr>`;
  }

  function buildDrawingRelsXml(images) {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${NS_PKG_REL}">
${images.map((img) => `  <Relationship Id="${img.relId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${img.mediaName}"/>`).join("\n")}
</Relationships>`;
  }

  function buildSheetRelsXml(drawingNumber) {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${NS_PKG_REL}">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing${drawingNumber}.xml"/>
</Relationships>`;
  }

  /* 主构建：返回 Uint8Array（xlsx 文件内容） */
  async function build(opts) {
    const sheets = opts.sheets || [];
    const zip = new JSZip();
    const preparedSheets = await Promise.all(sheets.map((sheet) => prepareSheetImages(sheet)));
    const drawingNumbers = new Array(sheets.length).fill(0);
    let imageIndex = 0;
    let drawingIndex = 0;
    preparedSheets.forEach((images, sheetIndex) => {
      if (!images.length) return;
      const drawingNumber = ++drawingIndex;
      drawingNumbers[sheetIndex] = drawingNumber;
      images.forEach((img, index) => {
        img.relId = `rId${index + 1}`;
        img.drawingNumber = drawingNumber;
        img.mediaName = `image${++imageIndex}.${img.extension}`;
      });
    });
    const allImages = preparedSheets.flat();
    const imageExtensions = new Set(allImages.map((img) => img.extension));

    // [Content_Types].xml
    const overrides = sheets
      .map((s, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`)
      .join("");
    const drawingOverrides = preparedSheets
      .map((images, i) => images.length
        ? `<Override PartName="/xl/drawings/drawing${drawingNumbers[i]}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`
        : "")
      .join("");
    const imageDefaults = Array.from(imageExtensions)
      .map((ext) => `<Default Extension="${ext}" ContentType="image/${ext === "jpeg" ? "jpeg" : ext}"/>`)
      .join("");
    const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="${NS_CT}">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  ${imageDefaults}
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  ${drawingOverrides}
  ${overrides}
</Types>`;
    zip.file("[Content_Types].xml", contentTypes);

    // _rels/.rels
    const pkgRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${NS_PKG_REL}">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`;
    zip.file("_rels/.rels", pkgRels);

    // xl/workbook.xml
    const sheetEls = sheets
      .map((s, i) => `<sheet name="${escXml(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`)
      .join("");
    const workbook = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_REL}">
  <sheets>${sheetEls}</sheets>
</workbook>`;
    zip.file("xl/workbook.xml", workbook);

    // xl/_rels/workbook.xml.rels
    const wbRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${NS_PKG_REL}">
  <Relationship Id="rIdS1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  ${sheets.map((s, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join("")}
</Relationships>`;
    zip.file("xl/_rels/workbook.xml.rels", wbRels);

    // xl/styles.xml
    zip.file("xl/styles.xml", buildStylesXml());

    // worksheets + embedded images
    sheets.forEach((s, i) => {
      const images = preparedSheets[i];
      zip.file(`xl/worksheets/sheet${i + 1}.xml`, buildSheetXml(s.name, s.rows, s.colWidths, images.length > 0));
      if (images.length) {
        const drawingNumber = drawingNumbers[i];
        zip.file(`xl/worksheets/_rels/sheet${i + 1}.xml.rels`, buildSheetRelsXml(drawingNumber));
        zip.file(`xl/drawings/drawing${drawingNumber}.xml`, buildDrawingXml(images));
        zip.file(`xl/drawings/_rels/drawing${drawingNumber}.xml.rels`, buildDrawingRelsXml(images));
      }
    });
    allImages.forEach((img) => {
      zip.file(`xl/media/${img.mediaName}`, img.bytes);
    });

    // 生成
    const blob = await zip.generateAsync({ type: "uint8array", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    return blob;
  }

  /* 工具：Uint8Array → base64 */
  function u8ToBase64(u8) {
    let binary = "";
    const chunk = 0x8000;
    for (let i = 0; i < u8.length; i += chunk) {
      binary += String.fromCharCode.apply(null, u8.subarray(i, i + chunk));
    }
    return btoa(binary);
  }

  return { build, u8ToBase64 };
})();
