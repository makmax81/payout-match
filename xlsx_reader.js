/**
 * Zero-dependency Browser .xlsx Reader (100% client-side, 0 bytes uploaded).
 * Parses ZIP central directory, decompresses deflate-raw via native DecompressionStream,
 * resolves workbook.xml + rels + sharedStrings.xml, and extracts sparse cells accurately.
 */
(function (global) {
  async function inflateRaw(u8) {
    const ds = new DecompressionStream("deflate-raw");
    const writer = ds.writable.getWriter();
    writer.write(u8);
    writer.close();
    const out = await new Response(ds.readable).arrayBuffer();
    return new Uint8Array(out);
  }

  async function unzipEntries(arrayBuffer) {
    const view = new DataView(arrayBuffer);
    const bytes = new Uint8Array(arrayBuffer);
    // Find End of Central Directory (EOCD) signature 0x06054b50
    let eocdOffset = -1;
    const minStart = Math.max(0, bytes.length - 65557);
    for (let i = bytes.length - 22; i >= minStart; i--) {
      if (view.getUint32(i, true) === 0x06054b50) {
        eocdOffset = i;
        break;
      }
    }
    if (eocdOffset < 0) throw new Error("ไฟล์ไม่ใช่รูปแบบ .xlsx (ZIP) ที่ถูกต้อง");

    const entryCount = view.getUint16(eocdOffset + 10, true);
    let cdOffset = view.getUint32(eocdOffset + 16, true);
    const decoder = new TextDecoder("utf-8");
    const files = {};

    for (let i = 0; i < entryCount; i++) {
      if (view.getUint32(cdOffset, true) !== 0x02014b50) break;
      const method = view.getUint16(cdOffset + 10, true);
      const compSize = view.getUint32(cdOffset + 20, true);
      const nameLen = view.getUint16(cdOffset + 28, true);
      const extraLen = view.getUint16(cdOffset + 30, true);
      const commentLen = view.getUint16(cdOffset + 32, true);
      const localHeaderOffset = view.getUint32(cdOffset + 42, true);

      const name = decoder.decode(bytes.subarray(cdOffset + 46, cdOffset + 46 + nameLen));
      cdOffset += 46 + nameLen + extraLen + commentLen;

      if (name.endsWith("/")) continue;
      // Read local file header to find exact data offset
      const lhNameLen = view.getUint16(localHeaderOffset + 26, true);
      const lhExtraLen = view.getUint16(localHeaderOffset + 28, true);
      const dataStart = localHeaderOffset + 30 + lhNameLen + lhExtraLen;
      const compSlice = bytes.subarray(dataStart, dataStart + compSize);

      if (method === 0) {
        files[name] = compSlice;
      } else if (method === 8) {
        files[name] = await inflateRaw(compSlice);
      }
    }
    return files;
  }

  function colLettersToIndex(ref) {
    const m = /^([A-Za-z]+)/.exec(ref || "");
    if (!m) return 0;
    let idx = 0;
    const s = m[1].toUpperCase();
    for (let i = 0; i < s.length; i++) {
      idx = idx * 26 + (s.charCodeAt(i) - 64);
    }
    return idx - 1;
  }

  function parseXml(u8) {
    const text = new TextDecoder("utf-8").decode(u8);
    return new DOMParser().parseFromString(text, "application/xml");
  }

  function getByLocalName(parent, localName) {
    return Array.from(parent.getElementsByTagName("*")).filter((el) => el.localName === localName);
  }

  async function readXlsxSheets(arrayBuffer) {
    const files = await unzipEntries(arrayBuffer);

    // 1. Shared Strings (supports plain <t> and rich-text <r><t>)
    const sharedStrings = [];
    if (files["xl/sharedStrings.xml"]) {
      const ssDoc = parseXml(files["xl/sharedStrings.xml"]);
      for (const si of getByLocalName(ssDoc, "si")) {
        const ts = getByLocalName(si, "t");
        sharedStrings.push(ts.map((t) => t.textContent || "").join(""));
      }
    }

    // 2. Workbook rels
    const relsMap = {};
    if (files["xl/_rels/workbook.xml.rels"]) {
      const relDoc = parseXml(files["xl/_rels/workbook.xml.rels"]);
      for (const rel of getByLocalName(relDoc, "Relationship")) {
        const id = rel.getAttribute("Id");
        let target = (rel.getAttribute("Target") || "").replace(/^\/+/, "");
        if (target && !target.startsWith("xl/")) target = "xl/" + target;
        if (id && target) relsMap[id] = target;
      }
    }

    // 3. Sheet list
    const sheetTargets = [];
    if (files["xl/workbook.xml"]) {
      const wbDoc = parseXml(files["xl/workbook.xml"]);
      for (const sh of getByLocalName(wbDoc, "sheet")) {
        const name = sh.getAttribute("name") || "Sheet";
        const rid =
          sh.getAttribute("r:id") ||
          sh.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id");
        const target = relsMap[rid];
        if (target && files[target]) sheetTargets.push({ name, target });
      }
    }
    if (sheetTargets.length === 0) {
      Object.keys(files)
        .filter((k) => /^xl\/worksheets\/sheet\d+\.xml$/i.test(k))
        .sort()
        .forEach((k, idx) => sheetTargets.push({ name: `Sheet${idx + 1}`, target: k }));
    }

    // 4. Parse each worksheet preserving sparse column positions
    const result = [];
    for (const { name, target } of sheetTargets) {
      const doc = parseXml(files[target]);
      const rows = [];
      for (const rowEl of getByLocalName(doc, "row")) {
        const rowMap = new Map();
        let maxCol = -1;
        let fallbackCol = 0;
        for (const child of Array.from(rowEl.children)) {
          if (child.localName !== "c") continue;
          const ref = child.getAttribute("r") || "";
          const colIdx = ref ? colLettersToIndex(ref) : fallbackCol;
          fallbackCol = colIdx + 1;
          const ctype = child.getAttribute("t") || "";

          let val = "";
          if (ctype === "inlineStr") {
            val = getByLocalName(child, "t")
              .map((t) => t.textContent || "")
              .join("");
          } else {
            const vEl = Array.from(child.children).find((x) => x.localName === "v");
            const rawV = vEl ? (vEl.textContent || "").trim() : "";
            if (ctype === "s" && /^\d+$/.test(rawV)) {
              const sIdx = parseInt(rawV, 10);
              val = sharedStrings[sIdx] !== undefined ? sharedStrings[sIdx] : "";
            } else {
              val = rawV;
            }
          }
          rowMap.set(colIdx, val.trim());
          if (colIdx > maxCol) maxCol = colIdx;
        }
        if (maxCol >= 0) {
          const arr = new Array(maxCol + 1);
          let hasAny = false;
          for (let c = 0; c <= maxCol; c++) {
            const v = rowMap.get(c) || "";
            arr[c] = v;
            if (v !== "") hasAny = true;
          }
          if (hasAny) rows.push(arr);
        }
      }
      result.push({ name, rows });
    }
    return result;
  }

  global.KratobXlsx = { readXlsxSheets };
})(window);
