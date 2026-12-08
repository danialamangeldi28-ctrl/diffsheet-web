/**
 * DiffSheet Zero-Dependency Browser XLSX / CSV / TSV Engine
 * Reads multi-sheet .xlsx (Deflate via DecompressionStream) & CSV/TSV;
 * Exports real styled multi-sheet OOXML .xlsx reconciliation workbooks.
 */

const enc = new TextEncoder();
const dec = new TextDecoder('utf-8');

// --- CRC32 & Store ZIP Writer ---
const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
    t[n] = c >>> 0;
  }
  return t;
})();

function crc32(bytes) {
  let c = 0xFFFFFFFF;
  for (let i = 0; i < bytes.length; i++) c = CRC_TABLE[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8);
  return (c ^ 0xFFFFFFFF) >>> 0;
}

export function buildZipBytes(entries) {
  const locals = [];
  const centrals = [];
  let offset = 0;

  for (const e of entries) {
    const nameB = enc.encode(e.name);
    const dataB = e.data instanceof Uint8Array ? e.data : enc.encode(String(e.data || ''));
    const crc = crc32(dataB);

    const lh = new Uint8Array(30 + nameB.length);
    const lv = new DataView(lh.buffer);
    lv.setUint32(0, 0x04034B50, true);
    lv.setUint16(4, 20, true);
    lv.setUint16(6, 0x0800, true);
    lv.setUint16(8, 0, true);
    lv.setUint32(14, crc, true);
    lv.setUint32(18, dataB.length, true);
    lv.setUint32(22, dataB.length, true);
    lv.setUint16(26, nameB.length, true);
    lh.set(nameB, 30);
    locals.push(lh, dataB);

    const ch = new Uint8Array(46 + nameB.length);
    const cv = new DataView(ch.buffer);
    cv.setUint32(0, 0x02014B50, true);
    cv.setUint16(4, 20, true);
    cv.setUint16(6, 20, true);
    cv.setUint16(8, 0x0800, true);
    cv.setUint16(10, 0, true);
    cv.setUint32(16, crc, true);
    cv.setUint32(20, dataB.length, true);
    cv.setUint32(24, dataB.length, true);
    cv.setUint16(28, nameB.length, true);
    cv.setUint32(42, offset, true);
    ch.set(nameB, 46);
    centrals.push(ch);

    offset += lh.length + dataB.length;
  }

  let cdSize = 0;
  for (const c of centrals) cdSize += c.length;
  const eocd = new Uint8Array(22);
  const ev = new DataView(eocd.buffer);
  ev.setUint32(0, 0x06054B50, true);
  ev.setUint16(8, entries.length, true);
  ev.setUint16(10, entries.length, true);
  ev.setUint32(12, cdSize, true);
  ev.setUint32(16, offset, true);

  const out = new Uint8Array(offset + cdSize + 22);
  let pos = 0;
  for (const c of locals) { out.set(c, pos); pos += c.length; }
  for (const c of centrals) { out.set(c, pos); pos += c.length; }
  out.set(eocd, pos);
  return out;
}

// --- CSV / TSV Parser ---
function detectDelimiter(sample) {
  const firstLines = sample.split(/\r?\n/).slice(0, 5).join('\n');
  const candidates = [',', ';', '\t'];
  let best = ',';
  let bestScore = -1;
  for (const d of candidates) {
    let count = 0;
    let inQ = false;
    for (let i = 0; i < firstLines.length; i++) {
      const ch = firstLines[i];
      if (ch === '"') inQ = !inQ;
      else if (!inQ && ch === d) count++;
    }
    if (count > bestScore) { bestScore = count; best = d; }
  }
  return best;
}

export function parseCsvTsv(rawText, filename) {
  const clean = String(rawText || '').replace(/^\uFEFF/, '');
  const delim = /\.tsv$/i.test(filename || '') ? '\t' : detectDelimiter(clean);
  const grid = [];
  let row = [];
  let cell = '';
  let inQ = false;

  for (let i = 0; i < clean.length; i++) {
    const ch = clean[i];
    if (inQ) {
      if (ch === '"') {
        if (clean[i + 1] === '"') { cell += '"'; i++; }
        else inQ = false;
      } else {
        cell += ch;
      }
    } else if (ch === '"' && cell.length === 0) {
      inQ = true;
    } else if (ch === delim) {
      row.push(cell);
      cell = '';
    } else if (ch === '\r') {
      if (clean[i + 1] === '\n') i++;
      row.push(cell);
      grid.push(row);
      row = [];
      cell = '';
    } else if (ch === '\n') {
      row.push(cell);
      grid.push(row);
      row = [];
      cell = '';
    } else {
      cell += ch;
    }
  }
  if (cell.length > 0 || row.length > 0) {
    row.push(cell);
    grid.push(row);
  }
  const nonEmpty = grid.filter((r) => r.some((c) => String(c || '').trim() !== ''));
  if (!nonEmpty.length) return { sheets: [{ name: 'Sheet1', headers: [], rows: [] }] };

  const headers = nonEmpty[0].map((h, idx) => String(h || '').trim() || `Column_${idx + 1}`);
  const rows = nonEmpty.slice(1).map((r) => {
    const padded = new Array(headers.length);
    for (let i = 0; i < headers.length; i++) padded[i] = r[i] == null ? '' : String(r[i]);
    return padded;
  });
  return { sheets: [{ name: (filename || 'CSV').replace(/\.[^.]+$/, '').slice(0, 31) || 'Sheet1', headers, rows }] };
}

// --- Native Browser ZIP + XLSX Reader ---
async function inflateRawBytes(u8, customInflater) {
  if (typeof customInflater === 'function') return customInflater(u8);
  if (typeof DecompressionStream === 'undefined') {
    throw new Error('Browser DecompressionStream is not available for reading compressed .xlsx files.');
  }
  const ds = new DecompressionStream('deflate-raw');
  const writer = ds.writable.getWriter();
  writer.write(u8);
  writer.close();
  const ab = await new Response(ds.readable).arrayBuffer();
  return new Uint8Array(ab);
}

async function unzipToMap(arrayBuffer, customInflater) {
  const bytes = arrayBuffer instanceof Uint8Array ? arrayBuffer : new Uint8Array(arrayBuffer);
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

  // Locate End of Central Directory (0x06054b50)
  let eocdPos = -1;
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
    if (dv.getUint32(i, true) === 0x06054B50) { eocdPos = i; break; }
  }
  if (eocdPos === -1) throw new Error('Invalid .xlsx archive (ZIP central directory not found).');

  const cdCount = dv.getUint16(eocdPos + 10, true);
  let cdOffset = dv.getUint32(eocdPos + 16, true);
  const files = new Map();

  for (let i = 0; i < cdCount; i++) {
    if (dv.getUint32(cdOffset, true) !== 0x02014B50) break;
    const method = dv.getUint16(cdOffset + 10, true);
    const compSize = dv.getUint32(cdOffset + 20, true);
    const nameLen = dv.getUint16(cdOffset + 28, true);
    const extraLen = dv.getUint16(cdOffset + 30, true);
    const commentLen = dv.getUint16(cdOffset + 32, true);
    const localOff = dv.getUint32(cdOffset + 42, true);

    const name = dec.decode(bytes.subarray(cdOffset + 46, cdOffset + 46 + nameLen));
    cdOffset += 46 + nameLen + extraLen + commentLen;

    const lNameLen = dv.getUint16(localOff + 26, true);
    const lExtraLen = dv.getUint16(localOff + 28, true);
    const dataStart = localOff + 30 + lNameLen + lExtraLen;
    const rawSlice = bytes.subarray(dataStart, dataStart + compSize);

    if (method === 0) {
      files.set(name, rawSlice);
    } else if (method === 8) {
      files.set(name, await inflateRawBytes(rawSlice, customInflater));
    }
  }
  return files;
}

function unescapeXml(str) {
  return String(str || '')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, d) => String.fromCharCode(parseInt(d, 10)))
    .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCharCode(parseInt(h, 16)))
    .replace(/&amp;/g, '&');
}

function colLettersToIndex(ref) {
  const m = String(ref || '').match(/^([A-Za-z]+)/);
  if (!m) return -1;
  const s = m[1].toUpperCase();
  let n = 0;
  for (let i = 0; i < s.length; i++) n = n * 26 + (s.charCodeAt(i) - 64);
  return n - 1;
}

function parseSharedStrings(xml) {
  const out = [];
  if (!xml) return out;
  const siRe = /<si\b[^>]*>([\s\S]*?)<\/si>/g;
  let m;
  while ((m = siRe.exec(xml)) !== null) {
    const inner = m[1];
    const tParts = [];
    const tRe = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
    let tm;
    while ((tm = tRe.exec(inner)) !== null) tParts.push(unescapeXml(tm[1]));
    out.push(tParts.join(''));
  }
  return out;
}

function parseWorksheetXml(xml, sharedStrings) {
  const grid = [];
  const rowRe = /<row\b[^>]*?(?:\/>|>([\s\S]*?)<\/row>)/g;
  let rm;
  let maxCol = 0;

  while ((rm = rowRe.exec(xml)) !== null) {
    const rBody = rm[1];
    if (!rBody) continue;
    const rowArr = [];
    const cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
    let cm;
    let fallbackIdx = 0;
    while ((cm = cellRe.exec(rBody)) !== null) {
      const attrs = cm[1] || '';
      const cBody = cm[2] || '';
      const refM = attrs.match(/\br="([^"]+)"/);
      const typeM = attrs.match(/\bt="([^"]+)"/);
      const cIdx = refM ? colLettersToIndex(refM[1]) : fallbackIdx;
      const cellType = typeM ? typeM[1] : '';
      fallbackIdx = cIdx + 1;
      if (cIdx + 1 > maxCol) maxCol = cIdx + 1;

      let val = '';
      if (!cBody) {
        val = '';
      } else if (cellType === 'inlineStr') {
        const ts = [];
        const tRe = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
        let tm;
        while ((tm = tRe.exec(cBody)) !== null) ts.push(unescapeXml(tm[1]));
        val = ts.join('');
      } else {
        const vM = cBody.match(/<v\b[^>]*>([\s\S]*?)<\/v>/);
        const rawV = vM ? unescapeXml(vM[1]) : '';
        if (cellType === 's') {
          const sIdx = parseInt(rawV, 10);
          val = Number.isFinite(sIdx) && sharedStrings[sIdx] != null ? sharedStrings[sIdx] : '';
        } else if (cellType === 'b') {
          val = rawV === '1' ? 'TRUE' : 'FALSE';
        } else {
          val = rawV;
        }
      }
      rowArr[cIdx] = val;
    }
    if (rowArr.some((x) => x != null && String(x).trim() !== '')) {
      grid.push(rowArr);
    }
  }

  if (!grid.length) return { headers: [], rows: [] };
  const headers = [];
  for (let i = 0; i < maxCol; i++) {
    const h = grid[0][i];
    headers.push(h != null && String(h).trim() !== '' ? String(h).trim() : `Column_${i + 1}`);
  }
  const rows = grid.slice(1).map((r) => {
    const out = new Array(headers.length);
    for (let i = 0; i < headers.length; i++) out[i] = r[i] == null ? '' : String(r[i]);
    return out;
  });
  return { headers, rows };
}

function getZipEntryCI(files, targetPath) {
  if (files.has(targetPath)) return files.get(targetPath);
  const lower = targetPath.toLowerCase();
  for (const [k, v] of files.entries()) {
    if (k.toLowerCase() === lower) return v;
  }
  return null;
}

export async function parseXlsxBuffer(arrayBuffer, customInflater) {
  const files = await unzipToMap(arrayBuffer, customInflater);
  const ssBytes = getZipEntryCI(files, 'xl/sharedStrings.xml');
  const ssXml = ssBytes ? dec.decode(ssBytes) : '';
  const sharedStrings = parseSharedStrings(ssXml);

  const wbBytes = getZipEntryCI(files, 'xl/workbook.xml');
  const wbXml = wbBytes ? dec.decode(wbBytes) : '';
  const relsBytes = getZipEntryCI(files, 'xl/_rels/workbook.xml.rels');
  const relsXml = relsBytes ? dec.decode(relsBytes) : '';

  const relMap = new Map();
  const relRe = /<Relationship\b([^>]+?)(?:\/>|>[\s\S]*?<\/Relationship>)/g;
  let rm;
  while ((rm = relRe.exec(relsXml)) !== null) {
    const idM = rm[1].match(/\bId="([^"]+)"/);
    const tgtM = rm[1].match(/\bTarget="([^"]+)"/);
    if (idM && tgtM) {
      let tgt = tgtM[1].replace(/^\/+/, '').replace(/^(?:\.\.\/)+/, '');
      if (!tgt.toLowerCase().startsWith('xl/')) tgt = `xl/${tgt}`;
      relMap.set(idM[1], tgt);
    }
  }

  const sheets = [];
  const shRe = /<sheet\b([^>]+?)(?:\/>|>[\s\S]*?<\/sheet>)/g;
  let sm;
  let idx = 1;
  while ((sm = shRe.exec(wbXml)) !== null) {
    const nameM = sm[1].match(/\bname="([^"]+)"/);
    const rIdM = sm[1].match(/\br:id="([^"]+)"/);
    const sheetName = nameM ? unescapeXml(nameM[1]) : `Sheet${idx}`;
    const target = (rIdM && relMap.get(rIdM[1])) || `xl/worksheets/sheet${idx}.xml`;
    const sheetBytes = getZipEntryCI(files, target);
    if (sheetBytes) {
      const parsed = parseWorksheetXml(dec.decode(sheetBytes), sharedStrings);
      sheets.push({ name: sheetName, headers: parsed.headers, rows: parsed.rows });
    }
    idx++;
  }

  if (!sheets.length) {
    const fallbackBytes = getZipEntryCI(files, 'xl/worksheets/sheet1.xml');
    if (fallbackBytes) {
      const parsed = parseWorksheetXml(dec.decode(fallbackBytes), sharedStrings);
      sheets.push({ name: 'Sheet1', headers: parsed.headers, rows: parsed.rows });
    }
  }
  if (!sheets.length) throw new Error('No readable worksheets found inside this .xlsx workbook.');
  return { sheets };
}

// --- Styled Multi-Sheet OOXML .xlsx Report Writer ---
function xe(s) {
  return String(s == null ? '' : s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '');
}

function indexToColLetters(idx) {
  let n = idx + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

/**
 * sheetsSpec: [{ name, headers, rows: [{ cells: [...], styleId?: 0|1|2|3|4 }] }]
 * Style IDs: 0=Normal, 1=Header(Dark Navy Bold), 2=Added(Green), 3=Removed(Red), 4=Modified(Amber)
 */
export function buildXlsxReportBytes(sheetsSpec) {
  const safeSheets = (sheetsSpec || []).map((s, idx) => ({
    id: idx + 1,
    name: String(s.name || `Sheet${idx + 1}`).replace(/[\\/?*\[\]:]/g, '').slice(0, 31) || `Sheet${idx + 1}`,
    headers: s.headers || [],
    rows: s.rows || []
  }));

  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
  </fonts>
  <fills count="6">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1E293B"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFD1FAE5"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEE2E2"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEF3C7"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFCBD5E1"/></left>
      <right style="thin"><color rgb="FFCBD5E1"/></right>
      <top style="thin"><color rgb="FFCBD5E1"/></top>
      <bottom style="thin"><color rgb="FFCBD5E1"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="5">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="4" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="5" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
  </cellXfs>
</styleSheet>`;

  const ctOverrides = safeSheets
    .map((s) => `  <Override PartName="/xl/worksheets/sheet${s.id}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`)
    .join('\n');

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
${ctOverrides}
</Types>`;

  const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`;

  const sheetTags = safeSheets
    .map((s) => `    <sheet name="${xe(s.name)}" sheetId="${s.id}" r:id="rId${s.id}"/>`)
    .join('\n');

  const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
${sheetTags}
  </sheets>
</workbook>`;

  const wbRels = [
    ...safeSheets.map(
      (s) => `  <Relationship Id="rId${s.id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${s.id}.xml"/>`
    ),
    `  <Relationship Id="rId${safeSheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`
  ].join('\n');

  const workbookRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
${wbRels}
</Relationships>`;

  const entries = [
    { name: '[Content_Types].xml', data: contentTypesXml },
    { name: '_rels/.rels', data: rootRelsXml },
    { name: 'xl/workbook.xml', data: workbookXml },
    { name: 'xl/_rels/workbook.xml.rels', data: workbookRelsXml },
    { name: 'xl/styles.xml', data: stylesXml }
  ];

  for (const s of safeSheets) {
    const rowXmls = [];
    // Compute auto-fit column widths so Excel & Apple Numbers never clip headers or values
    const colWidths = s.headers.map((h) => String(h == null ? '' : h).length);
    for (const rObj of s.rows) {
      const cells = Array.isArray(rObj) ? rObj : rObj.cells || [];
      for (let ci = 0; ci < cells.length; ci++) {
        const len = String(cells[ci] == null ? '' : cells[ci]).length;
        if (colWidths[ci] == null || len > colWidths[ci]) colWidths[ci] = len;
      }
    }
    const colsXml = colWidths.length
      ? `  <cols>\n${colWidths
          .map((w, ci) => {
            const width = Math.min(44, Math.max(13, Math.ceil(w * 1.15) + 4));
            return `    <col min="${ci + 1}" max="${ci + 1}" width="${width}" customWidth="1"/>`;
          })
          .join('\n')}\n  </cols>\n`
      : '';

    // Header row (style 1)
    if (s.headers.length) {
      const hCells = s.headers
        .map((h, ci) => `<c r="${indexToColLetters(ci)}1" t="inlineStr" s="1"><is><t>${xe(h)}</t></is></c>`)
        .join('');
      rowXmls.push(`    <row r="1" ht="24" customHeight="1">${hCells}</row>`);
    }
    s.rows.forEach((rObj, rIdx) => {
      const rNum = rIdx + 2;
      const cells = Array.isArray(rObj) ? rObj : rObj.cells || [];
      const rowStyle = Array.isArray(rObj) ? 0 : (rObj.styleId || 0);
      const cXml = cells
        .map((val, ci) => {
          const ref = `${indexToColLetters(ci)}${rNum}`;
          const stAttr = ` s="${rowStyle}"`;
          if (typeof val === 'number' && Number.isFinite(val)) {
            return `<c r="${ref}"${stAttr}><v>${val}</v></c>`;
          }
          const str = String(val == null ? '' : val);
          if (/^-?\d+(?:\.\d+)?$/.test(str) && str.length <= 15 && !/^0\d/.test(str)) {
            return `<c r="${ref}"${stAttr}><v>${str}</v></c>`;
          }
          return `<c r="${ref}" t="inlineStr"${stAttr}><is><t>${xe(str)}</t></is></c>`;
        })
        .join('');
      rowXmls.push(`    <row r="${rNum}" ht="20" customHeight="1">${cXml}</row>`);
    });

    const sheetXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
${colsXml}  <sheetData>
${rowXmls.join('\n')}
  </sheetData>
</worksheet>`;
    entries.push({ name: `xl/worksheets/sheet${s.id}.xml`, data: sheetXml });
  }

  return buildZipBytes(entries);
}
