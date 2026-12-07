/* ============================================================
   通用 XLSX/CSV 读取器（浏览器本地，基于 JSZip）
   - 支持读取 xlsx 的【所有 sheet】（榜单分析报告有 汇总+4子类目）
   - 支持 CSV 自动解析
   输出: { sheets: [{name, rows: [][]}], file: {name, size} }
   ============================================================ */

window.XlsxReader = (function () {
  "use strict";

  const NS_DRAWING = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
  const NS_DRAWING_MAIN = "http://schemas.openxmlformats.org/drawingml/2006/main";
  const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const IMAGE_MIME = {
    jpg: "image/jpeg",
    jpeg: "image/jpeg",
    png: "image/png",
    gif: "image/gif",
    webp: "image/webp",
  };

  function xmlText(el) {
    const t = el.getElementsByTagName("t");
    let out = "";
    for (let i = 0; i < t.length; i++) out += t[i].textContent || "";
    return out;
  }

  function parseSharedStrings(text) {
    const doc = new DOMParser().parseFromString(text, "application/xml");
    const si = doc.getElementsByTagName("si");
    const out = [];
    for (let i = 0; i < si.length; i++) out.push(xmlText(si[i]));
    return out;
  }

  function colIndex(ref) {
    let n = 0;
    for (let i = 0; i < ref.length; i++) {
      const c = ref.charCodeAt(i);
      if (c >= 65 && c <= 90) n = n * 26 + (c - 64);
      else break;
    }
    return n - 1;
  }

  function parseSheetXml(text, shared) {
    const doc = new DOMParser().parseFromString(text, "application/xml");
    const rows = doc.getElementsByTagName("row");
    const out = [];
    for (let r = 0; r < rows.length; r++) {
      const cells = rows[r].getElementsByTagName("c");
      const rowArr = [];
      rowArr.r = Number(rows[r].getAttribute("r") || r + 1);
      let hasData = false;
      for (let c = 0; c < cells.length; c++) {
        const cell = cells[c];
        const ref = cell.getAttribute("r") || "";
        const type = cell.getAttribute("t") || "n";
        const v = cell.getElementsByTagName("v")[0];
        let val = "";
        if (type === "s" && v) {
          val = shared[parseInt(v.textContent, 10)] || "";
        } else if (type === "inlineStr") {
          val = xmlText(cell);
        } else if (type === "str" || type === "n" || type === "b" || type === "e") {
          val = v ? v.textContent : "";
        }
        val = String(val == null ? "" : val).trim();
        if (val !== "") hasData = true;
        rowArr[colIndex(ref)] = val;
      }
      if (hasData) out.push(rowArr);
    }
    return out;
  }

  function childByLocalName(el, name) {
    for (let n = el && el.firstChild; n; n = n.nextSibling) {
      if (n.nodeType === 1 && n.localName === name) return n;
    }
    return null;
  }

  function resolvePartPath(basePart, target) {
    if (!target) return "";
    if (target.startsWith("/")) return target.slice(1);
    const parts = String(basePart || "").split("/");
    parts.pop();
    String(target).split("/").forEach((part) => {
      if (!part || part === ".") return;
      if (part === "..") parts.pop();
      else parts.push(part);
    });
    return parts.join("/");
  }

  function relsPathFor(part) {
    const slash = part.lastIndexOf("/");
    const dir = slash >= 0 ? part.slice(0, slash) : "";
    const file = slash >= 0 ? part.slice(slash + 1) : part;
    return `${dir}/_rels/${file}.rels`;
  }

  function bytesToBase64(bytes) {
    let binary = "";
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
      binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    return btoa(binary);
  }

  async function parseSheetImages(zip, sheetPart) {
    const sheetRelsFile = zip.file(relsPathFor(sheetPart));
    if (!sheetRelsFile) return {};
    const sheetRelsDoc = new DOMParser().parseFromString(await sheetRelsFile.async("text"), "application/xml");
    const drawingRel = Array.from(sheetRelsDoc.getElementsByTagName("Relationship"))
      .find((el) => /\/drawing$/i.test(el.getAttribute("Type") || ""));
    if (!drawingRel) return {};

    const drawingPart = resolvePartPath(sheetPart, drawingRel.getAttribute("Target") || "");
    const drawingFile = zip.file(drawingPart);
    if (!drawingFile) return {};
    const drawingRelsFile = zip.file(relsPathFor(drawingPart));
    if (!drawingRelsFile) return {};
    const drawingRelsDoc = new DOMParser().parseFromString(await drawingRelsFile.async("text"), "application/xml");
    const imageRels = {};
    Array.from(drawingRelsDoc.getElementsByTagName("Relationship")).forEach((el) => {
      if (/\/image$/i.test(el.getAttribute("Type") || "")) {
        imageRels[el.getAttribute("Id")] = resolvePartPath(drawingPart, el.getAttribute("Target") || "");
      }
    });

    const drawingDoc = new DOMParser().parseFromString(await drawingFile.async("text"), "application/xml");
    const anchors = [
      ...Array.from(drawingDoc.getElementsByTagNameNS(NS_DRAWING, "oneCellAnchor")),
      ...Array.from(drawingDoc.getElementsByTagNameNS(NS_DRAWING, "twoCellAnchor")),
    ];
    const images = {};
    const dataUrlCache = new Map();
    for (const anchor of anchors) {
      const from = childByLocalName(anchor, "from");
      const col = Number(childByLocalName(from, "col")?.textContent || -1);
      const row = Number(childByLocalName(from, "row")?.textContent || -1);
      const blip = anchor.getElementsByTagNameNS(NS_DRAWING_MAIN, "blip")[0];
      const relId = blip && (blip.getAttributeNS(NS_REL, "embed") || blip.getAttribute("r:embed"));
      const mediaPart = relId ? imageRels[relId] : "";
      if (col < 0 || row < 0 || !mediaPart) continue;
      let dataUrl = dataUrlCache.get(mediaPart);
      if (!dataUrl) {
        const mediaFile = zip.file(mediaPart);
        if (!mediaFile) continue;
        const ext = (mediaPart.split(".").pop() || "").toLowerCase();
        const mime = IMAGE_MIME[ext] || "image/jpeg";
        dataUrl = `data:${mime};base64,${bytesToBase64(await mediaFile.async("uint8array"))}`;
        dataUrlCache.set(mediaPart, dataUrl);
      }
      images[`${row},${col}`] = dataUrl;
    }
    return images;
  }

  function parseCSV(text) {
    const rows = [];
    let row = [];
    let cur = "";
    let inQuotes = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (inQuotes) {
        if (ch === '"') {
          if (text[i + 1] === '"') {
            cur += '"';
            i++;
          } else {
            inQuotes = false;
          }
        } else {
          cur += ch;
        }
      } else if (ch === '"') {
        inQuotes = true;
      } else if (ch === ",") {
        row.push(cur.trim());
        cur = "";
      } else if (ch === "\n" || ch === "\r") {
        if (ch === "\r" && text[i + 1] === "\n") i++;
        row.push(cur.trim());
        if (row.some((c) => c !== "")) rows.push(row);
        row = [];
        cur = "";
      } else {
        cur += ch;
      }
    }
    row.push(cur.trim());
    if (row.some((c) => c !== "")) rows.push(row);
    return rows;
  }

  /* 主入口：解析文件（File、ArrayBuffer 或 {name, arrayBuffer}） */
  async function readFile(input) {
    let name, buf;
    if (typeof input === "string") {
      name = input;
    } else if (input instanceof ArrayBuffer) {
      name = "file";
      buf = input;
    } else if (input && input.arrayBuffer instanceof ArrayBuffer) {
      // { name, arrayBuffer } 形式
      name = input.name || "file";
      buf = input.arrayBuffer;
    } else if (input && typeof input.arrayBuffer === "function") {
      // File 对象
      name = input.name || "file";
      buf = await input.arrayBuffer();
    } else {
      throw new Error("不支持的文件输入");
    }

    const lower = name.toLowerCase();
    if (lower.endsWith(".xlsx") || lower.endsWith(".xls")) {
      return parseXLSX(buf, name);
    }
    if (lower.endsWith(".csv") || lower.endsWith(".txt")) {
      const text = decodeTextBuffer(buf);
      return {
        sheets: [{ name: "CSV", rows: parseCSV(text) }],
        file: { name, size: buf.byteLength },
        buffer: buf,
      };
    }
    // 尝试按 xlsx 解析
    try {
      return await parseXLSX(buf, name);
    } catch (e) {
      const text = decodeTextBuffer(buf);
      return {
        sheets: [{ name: "文本", rows: parseCSV(text) }],
        file: { name, size: buf.byteLength },
        buffer: buf,
      };
    }
  }

  function decodeTextBuffer(buf) {
    const u8 = new Uint8Array(buf);
    if (u8.length >= 2 && u8[0] === 0xff && u8[1] === 0xfe) {
      return new TextDecoder("utf-16le").decode(buf);
    }
    if (u8.length >= 2 && u8[0] === 0xfe && u8[1] === 0xff) {
      return new TextDecoder("utf-16be").decode(buf);
    }
    return new TextDecoder("utf-8").decode(buf);
  }

  async function parseXLSX(arrayBuffer, name) {
    const zip = await JSZip.loadAsync(arrayBuffer);

    // 共享字符串
    const shared = [];
    const ssFile = zip.file("xl/sharedStrings.xml");
    if (ssFile) {
      shared.push(...parseSharedStrings(await ssFile.async("text")));
    }

    // sheet 名称与目标
    const wbDoc = new DOMParser().parseFromString(
      await zip.file("xl/workbook.xml").async("text"),
      "application/xml"
    );
    const relDoc = new DOMParser().parseFromString(
      await zip.file("xl/_rels/workbook.xml.rels").async("text"),
      "application/xml"
    );
    const rels = {};
    const relsEls = relDoc.getElementsByTagName("Relationship");
    for (let i = 0; i < relsEls.length; i++) {
      rels[relsEls[i].getAttribute("Id")] = relsEls[i].getAttribute("Target") || "";
    }

    const sheets = wbDoc.getElementsByTagName("sheet");
    const sheetTargets = [];
    for (let i = 0; i < sheets.length; i++) {
      const rid = sheets[i].getAttribute("r:id") || sheets[i].getAttribute("id") || "";
      const sname = sheets[i].getAttribute("name") || `Sheet${i + 1}`;
      let target = rels[rid] || "";
      if (target.startsWith("/")) target = target.slice(1);
      else if (target && !target.startsWith("xl/")) target = "xl/" + target;
      sheetTargets.push({ name: sname, target });
    }

    const outSheets = [];
    for (const s of sheetTargets) {
      const f = zip.file(s.target);
      if (!f) continue;
      try {
        const rows = parseSheetXml(await f.async("text"), shared);
        const images = await parseSheetImages(zip, s.target);
        const rowsByNumber = new Map(rows.map((row) => [row.r, row]));
        Object.entries(images).forEach(([position, dataUrl]) => {
          const [rowIndex, col] = position.split(",").map(Number);
          const row = rowsByNumber.get(rowIndex + 1);
          if (row && !row[col]) row[col] = dataUrl;
        });
        outSheets.push({ name: s.name, rows });
      } catch (e) {
        console.warn("解析 sheet 失败:", s.name, e);
      }
    }

    return {
      sheets: outSheets,
      file: { name, size: arrayBuffer.byteLength },
      buffer: arrayBuffer,
    };
  }

  /* 从 sheet 提取表头 + 数据行 */
  function table(sheet, headerRowIdx) {
    const idx = headerRowIdx == null ? 0 : headerRowIdx;
    const rows = sheet.rows || [];
    if (rows.length <= idx) return { headers: [], rows: [] };
    const headers = rows[idx].map((h, i) => (h === "" ? `列${i + 1}` : String(h).trim()));
    const data = rows.slice(idx + 1).filter((r) => r.some((c) => c !== ""));
    return { headers, rows: data };
  }

  /* 数值解析：去掉货币符号/百分号/千分位 */
  function num(v) {
    if (v === null || v === undefined || v === "") return null;
    if (typeof v === "number") return isNaN(v) ? null : v;
    const s = String(v).replace(/[$,£€¥\s]/g, "").replace(/%$/, "");
    const n = parseFloat(s);
    return isNaN(n) ? null : n;
  }

  return { readFile, table, num, parseCSV };
})();
