// Excel (.xlsx/.xls) & CSV/TSV parser with SheetJS primary + offline .xlsx/.csv fallback
window.GraphStudio = window.GraphStudio || {};

(() => {
  function decodeTextSmart(buffer) {
    const bytes = new Uint8Array(buffer);
    // Strip UTF-8 BOM if present
    const hasUtf8Bom = bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf;
    try {
      const dec = new TextDecoder('utf-8', { fatal: true });
      const text = dec.decode(hasUtf8Bom ? bytes.subarray(3) : bytes);
      return text;
    } catch {
      try {
        return new TextDecoder('shift-jis').decode(bytes);
      } catch {
        return new TextDecoder('utf-8').decode(bytes);
      }
    }
  }

  function parseDelimitedText(text, forceTab = false) {
    const lines = text.replace(/\r\n/g, '\n').replace(/\r/g, '\n');
    // Auto-detect delimiter from first non-empty line
    let delim = forceTab ? '\t' : ',';
    if (!forceTab) {
      const firstLine = lines.split('\n').find((l) => l.trim().length > 0) || '';
      const tabCount = (firstLine.match(/\t/g) || []).length;
      const commaCount = (firstLine.match(/,/g) || []).length;
      if (tabCount > commaCount) delim = '\t';
    }

    const rows = [];
    let row = [];
    let cell = '';
    let inQuotes = false;

    for (let i = 0; i < lines.length; i++) {
      const ch = lines[i];
      const next = lines[i + 1];
      if (inQuotes) {
        if (ch === '"' && next === '"') {
          cell += '"';
          i++;
        } else if (ch === '"') {
          inQuotes = false;
        } else {
          cell += ch;
        }
      } else if (ch === '"') {
        inQuotes = true;
      } else if (ch === delim) {
        row.push(cell);
        cell = '';
      } else if (ch === '\n') {
        row.push(cell);
        rows.push(row);
        row = [];
        cell = '';
      } else {
        cell += ch;
      }
    }
    if (cell.length > 0 || row.length > 0) {
      row.push(cell);
      rows.push(row);
    }
    return rows;
  }

  function normalizeRowsToSheet(name, rawRows) {
    const nonEmpty = rawRows.filter(
      (r) => Array.isArray(r) && r.some((v) => v !== null && v !== undefined && String(v).trim() !== '')
    );
    if (nonEmpty.length === 0) {
      return { name, headers: [], rows: [] };
    }

    const headerRow = nonEmpty[0];
    const colCount = Math.max(...nonEmpty.map((r) => r.length));
    const seen = new Map();
    const headers = [];

    for (let c = 0; c < colCount; c++) {
      let label = headerRow[c] !== undefined && headerRow[c] !== null ? String(headerRow[c]).trim() : '';
      if (!label) label = `列${c + 1}`;
      const count = (seen.get(label) || 0) + 1;
      seen.set(label, count);
      headers.push(count > 1 ? `${label} (${count})` : label);
    }

    const rows = nonEmpty.slice(1).map((r) => {
      const aligned = new Array(colCount);
      for (let c = 0; c < colCount; c++) {
        aligned[c] = r[c] !== undefined && r[c] !== null ? r[c] : '';
      }
      return aligned;
    });

    return { name, headers, rows };
  }

  // Minimal offline .xlsx (ZIP + XML) fallback parser using browser DecompressionStream
  async function inflateRaw(u8) {
    if (typeof DecompressionStream === 'undefined') {
      throw new Error('オフラインでの .xlsx 展開には対応ブラウザ（Chrome/Edge等）が必要です。');
    }
    const ds = new DecompressionStream('deflate-raw');
    const writer = ds.writable.getWriter();
    writer.write(u8);
    writer.close();
    const out = await new Response(ds.readable).arrayBuffer();
    return new Uint8Array(out);
  }

  async function unzipEntries(buffer) {
    const view = new DataView(buffer);
    const bytes = new Uint8Array(buffer);
    // Find End of Central Directory (0x06054b50)
    let eocdOffset = -1;
    for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65558); i--) {
      if (view.getUint32(i, true) === 0x06054b50) {
        eocdOffset = i;
        break;
      }
    }
    if (eocdOffset < 0) throw new Error('有効なZIP/XLSX形式ではありません。');

    const cdSize = view.getUint32(eocdOffset + 12, true);
    const cdOffset = view.getUint32(eocdOffset + 16, true);
    const dec = new TextDecoder('utf-8');
    const files = new Map();

    let ptr = cdOffset;
    const cdEnd = cdOffset + cdSize;
    while (ptr < cdEnd && ptr + 46 <= bytes.length) {
      if (view.getUint32(ptr, true) !== 0x02014b50) break;
      const method = view.getUint16(ptr + 10, true);
      const compSize = view.getUint32(ptr + 20, true);
      const nameLen = view.getUint16(ptr + 28, true);
      const extraLen = view.getUint16(ptr + 30, true);
      const commentLen = view.getUint16(ptr + 32, true);
      const localHeaderOffset = view.getUint32(ptr + 42, true);
      const fileName = dec.decode(bytes.subarray(ptr + 46, ptr + 46 + nameLen));
      ptr += 46 + nameLen + extraLen + commentLen;

      if (view.getUint32(localHeaderOffset, true) !== 0x04034b50) continue;
      const lhNameLen = view.getUint16(localHeaderOffset + 26, true);
      const lhExtraLen = view.getUint16(localHeaderOffset + 28, true);
      const dataStart = localHeaderOffset + 30 + lhNameLen + lhExtraLen;
      const slice = bytes.subarray(dataStart, dataStart + compSize);

      if (method === 0) {
        files.set(fileName, slice);
      } else if (method === 8) {
        files.set(fileName, await inflateRaw(slice));
      }
    }
    return files;
  }

  function colLettersToIndex(letters) {
    let idx = 0;
    for (let i = 0; i < letters.length; i++) {
      idx = idx * 26 + (letters.charCodeAt(i) - 64);
    }
    return idx - 1;
  }

  async function parseXlsxOffline(buffer) {
    const entries = await unzipEntries(buffer);
    const dec = new TextDecoder('utf-8');
    const domParser = new DOMParser();

    const sharedStrings = [];
    if (entries.has('xl/sharedStrings.xml')) {
      const ssDoc = domParser.parseFromString(dec.decode(entries.get('xl/sharedStrings.xml')), 'application/xml');
      const siList = ssDoc.getElementsByTagName('si');
      for (const si of siList) {
        const ts = si.getElementsByTagName('t');
        let str = '';
        for (const t of ts) str += t.textContent || '';
        sharedStrings.push(str);
      }
    }

    // Map sheet rIds -> targets
    const relMap = new Map();
    if (entries.has('xl/_rels/workbook.xml.rels')) {
      const relDoc = domParser.parseFromString(dec.decode(entries.get('xl/_rels/workbook.xml.rels')), 'application/xml');
      for (const rel of relDoc.getElementsByTagName('Relationship')) {
        const id = rel.getAttribute('Id');
        let target = rel.getAttribute('Target') || '';
        target = target.replace(/^\/+/, '');
        if (!target.startsWith('xl/')) target = `xl/${target}`;
        relMap.set(id, target);
      }
    }

    const sheetSpecs = [];
    if (entries.has('xl/workbook.xml')) {
      const wbDoc = domParser.parseFromString(dec.decode(entries.get('xl/workbook.xml')), 'application/xml');
      for (const s of wbDoc.getElementsByTagName('sheet')) {
        const name = s.getAttribute('name') || `Sheet${sheetSpecs.length + 1}`;
        const rId = s.getAttribute('r:id') || s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
        const path = relMap.get(rId) || `xl/worksheets/sheet${sheetSpecs.length + 1}.xml`;
        sheetSpecs.push({ name, path });
      }
    }

    if (sheetSpecs.length === 0) {
      for (const k of entries.keys()) {
        if (/^xl\/worksheets\/sheet\d+\.xml$/.test(k)) {
          sheetSpecs.push({ name: k.replace('xl/worksheets/', '').replace('.xml', ''), path: k });
        }
      }
    }

    const sheets = [];
    for (const spec of sheetSpecs) {
      const rawXml = entries.get(spec.path);
      if (!rawXml) continue;
      const sDoc = domParser.parseFromString(dec.decode(rawXml), 'application/xml');
      const rawRows = [];

      for (const rowEl of sDoc.getElementsByTagName('row')) {
        const rowArr = [];
        for (const cEl of rowEl.getElementsByTagName('c')) {
          const ref = cEl.getAttribute('r') || '';
          const match = /^([A-Z]+)\d+$/i.exec(ref);
          const colIdx = match ? colLettersToIndex(match[1].toUpperCase()) : rowArr.length;
          const type = cEl.getAttribute('t');
          let val = '';

          if (type === 'inlineStr') {
            const isEl = cEl.getElementsByTagName('is')[0];
            val = isEl ? isEl.textContent || '' : '';
          } else {
            const vEl = cEl.getElementsByTagName('v')[0];
            if (vEl) {
              const rawVal = vEl.textContent || '';
              if (type === 's') {
                val = sharedStrings[Number(rawVal)] ?? '';
              } else if (type === 'b') {
                val = rawVal === '1' ? 'TRUE' : 'FALSE';
              } else if (type === 'str' || type === 'e') {
                val = rawVal;
              } else {
                const n = Number(rawVal);
                val = Number.isFinite(n) && rawVal.trim() !== '' ? n : rawVal;
              }
            }
          }
          rowArr[colIdx] = val;
        }
        rawRows.push(rowArr);
      }
      sheets.push(normalizeRowsToSheet(spec.name, rawRows));
    }
    return sheets;
  }

  async function parseSingleFile(file) {
    const ext = (file.name.split('.').pop() || '').toLowerCase();
    const buffer = await file.arrayBuffer();

    if (ext === 'csv' || ext === 'tsv') {
      const text = decodeTextSmart(buffer);
      const rawRows = parseDelimitedText(text, ext === 'tsv');
      return {
        id: `ds_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
        fileName: file.name,
        sheets: [normalizeRowsToSheet(file.name.replace(/\.(csv|tsv)$/i, ''), rawRows)],
        activeSheetIndex: 0,
      };
    }

    if (window.XLSX) {
      const wb = window.XLSX.read(buffer, { type: 'array' });
      const sheets = wb.SheetNames.map((name) => {
        const ws = wb.Sheets[name];
        const rawRows = window.XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
        return normalizeRowsToSheet(name, rawRows);
      });
      return {
        id: `ds_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
        fileName: file.name,
        sheets,
        activeSheetIndex: 0,
      };
    }

    if (ext === 'xlsx') {
      const sheets = await parseXlsxOffline(buffer);
      return {
        id: `ds_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
        fileName: file.name,
        sheets,
        activeSheetIndex: 0,
      };
    }

    throw new Error('`.xls` 形式の読み込みにはオンライン環境（SheetJS読込）が必要です。`.xlsx` または `.csv` に変換して再度お試しください。');
  }

  function toFiniteNumber(val) {
    if (typeof val === 'number') {
      return Number.isFinite(val) ? val : null;
    }
    if (val === null || val === undefined) return null;
    const cleaned = String(val).trim().replace(/,/g, '');
    if (cleaned === '') return null;
    const num = Number(cleaned);
    return Number.isFinite(num) ? num : null;
  }

  function createSampleDataset() {
    const headers = ['時間 [s]', '実測値 A (℃)', '実測値 B (℃)', '理論モデル (℃)'];
    const rows = [];
    for (let t = 0; t <= 20; t += 1) {
      const theory = Number((22 + 58 * (1 - Math.exp(-t / 6.5))).toFixed(2));
      const measA = Number((theory + Math.sin(t * 0.8) * 2.1 - 1.2).toFixed(2));
      const measB = Number((22 + 48 * (1 - Math.exp(-t / 8.0)) + Math.cos(t * 0.6) * 1.6).toFixed(2));
      rows.push([t, measA, measB, theory]);
    }
    return {
      id: `ds_sample_${Date.now()}`,
      fileName: 'サンプル_温度変化実験.xlsx',
      sheets: [{ name: 'Sheet1', headers, rows }],
      activeSheetIndex: 0,
    };
  }

  window.GraphStudio.parseSingleFile = parseSingleFile;
  window.GraphStudio.toFiniteNumber = toFiniteNumber;
  window.GraphStudio.createSampleDataset = createSampleDataset;
})();
