/**
 * DiffSheet Smart Key-Column Reconciliation & Numeric Delta Engine
 * 100% Pure JS — zero external dependencies.
 */

export function parseNumeric(val) {
  if (typeof val === 'number' && Number.isFinite(val)) return val;
  const s = String(val == null ? '' : val).trim();
  if (!s) return null;
  // Handle currency/comma numbers like "$1,240.50", "-$45.00", "1 200.50"
  const cleaned = s.replace(/^([+-]?)\s*[$€£¥₸]\s*/, '$1').replace(/,/g, '').replace(/\s+/g, '');
  if (!/^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(cleaned)) return null;
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : null;
}

export function autoDetectKeyColumn(headersA, headersB, rowsA, rowsB) {
  const setB = new Set((headersB || []).map((h) => h.toLowerCase()));
  const shared = (headersA || []).filter((h) => setB.has(h.toLowerCase()));
  if (!shared.length) return '';

  let best = shared[0];
  let bestScore = -1;

  for (const h of shared) {
    const idxA = headersA.indexOf(h);
    const sampleA = (rowsA || []).slice(0, 500).map((r) => String(r[idxA] || '').trim()).filter(Boolean);
    const uniqRatio = sampleA.length ? new Set(sampleA).size / sampleA.length : 0;
    const nameBonus = /^(id|sku|code|email|invoice|order_id|product_id|employee_id|account|key|part_no)$/i.test(h)
      ? 2.0
      : /(id|sku|code|email|key|number|no)$/i.test(h)
      ? 1.1
      : 0;
    const score = uniqRatio * 3 + nameBonus;
    if (score > bestScore) {
      bestScore = score;
      best = h;
    }
  }
  return best;
}

export function diffSpreadsheets(sheetA, sheetB, opts = {}) {
  const headersA = sheetA.headers || [];
  const headersB = sheetB.headers || [];
  const rowsA = sheetA.rows || [];
  const rowsB = sheetB.rows || [];

  const keyMode = opts.keyMode || 'key';
  const keyCol1 = opts.keyCol1 || '';
  const keyCol2 = opts.keyCol2 || '';
  const ignoreCase = Boolean(opts.ignoreCase);
  const trimWs = opts.trimWhitespace !== false;
  const tolerance = Number.isFinite(Number(opts.numericTolerance)) ? Math.max(0, Number(opts.numericTolerance)) : 0;

  // Unified ordered column list
  const allColumns = [...headersA];
  const lowerSetA = new Set(headersA.map((h) => h.toLowerCase()));
  const addedColumns = [];
  for (const h of headersB) {
    if (!lowerSetA.has(h.toLowerCase())) {
      allColumns.push(h);
      addedColumns.push(h);
    }
  }
  const lowerSetB = new Set(headersB.map((h) => h.toLowerCase()));
  const removedColumns = headersA.filter((h) => !lowerSetB.has(h.toLowerCase()));

  const idxMapA = new Map(headersA.map((h, i) => [h.toLowerCase(), i]));
  const idxMapB = new Map(headersB.map((h, i) => [h.toLowerCase(), i]));

  function getCell(row, idxMap, colName) {
    const idx = idxMap.get(colName.toLowerCase());
    return idx == null || row[idx] == null ? '' : String(row[idx]);
  }

  function normVal(v) {
    let s = String(v == null ? '' : v);
    if (trimWs) s = s.trim();
    if (ignoreCase) s = s.toLowerCase();
    return s;
  }

  function cellsEqual(vA, vB) {
    const nA = normVal(vA);
    const nB = normVal(vB);
    if (nA === nB) return true;
    if (tolerance > 0) {
      const numA = parseNumeric(vA);
      const numB = parseNumeric(vB);
      if (numA != null && numB != null && Math.abs(numA - numB) <= tolerance) return true;
    }
    return false;
  }

  function makeRowKey(row, idxMap, rowIndex) {
    if (keyMode === 'row' || !keyCol1) return `Row #${rowIndex + 1}`;
    const p1 = normVal(getCell(row, idxMap, keyCol1));
    if (keyCol2 && keyCol2 !== keyCol1) {
      return `${p1} | ${normVal(getCell(row, idxMap, keyCol2))}`;
    }
    return p1 || `(empty #${rowIndex + 1})`;
  }

  const mapA = new Map();
  const duplicateKeysA = [];
  rowsA.forEach((r, i) => {
    let k = makeRowKey(r, idxMapA, i);
    if (mapA.has(k)) {
      duplicateKeysA.push(k);
      k = `${k} [dup #${i + 1}]`;
    }
    mapA.set(k, { row: r, index: i, key: k });
  });

  const mapB = new Map();
  const duplicateKeysB = [];
  rowsB.forEach((r, i) => {
    let k = makeRowKey(r, idxMapB, i);
    if (mapB.has(k)) {
      duplicateKeysB.push(k);
      k = `${k} [dup #${i + 1}]`;
    }
    mapB.set(k, { row: r, index: i, key: k });
  });

  const records = [];
  let addedCount = 0;
  let removedCount = 0;
  let modifiedCount = 0;
  let unchangedCount = 0;
  let changedCellsCount = 0;
  const colChangeCounts = new Map(allColumns.map((c) => [c, 0]));

  // Walk A first (captures removed, modified, unchanged)
  for (const [k, itemA] of mapA.entries()) {
    const itemB = mapB.get(k);
    if (!itemB) {
      removedCount++;
      const values = {};
      for (const col of allColumns) values[col] = { oldVal: getCell(itemA.row, idxMapA, col), newVal: '', changed: true };
      records.push({ status: 'removed', key: k, rowA: itemA.index + 2, rowB: null, changes: [], values });
    } else {
      const changes = [];
      const values = {};
      for (const col of allColumns) {
        const oldVal = getCell(itemA.row, idxMapA, col);
        const newVal = getCell(itemB.row, idxMapB, col);
        const changed = !cellsEqual(oldVal, newVal);
        let numDelta = null;
        let pctChange = null;
        if (changed) {
          changedCellsCount++;
          colChangeCounts.set(col, (colChangeCounts.get(col) || 0) + 1);
          const nA = parseNumeric(oldVal);
          const nB = parseNumeric(newVal);
          if (nA != null && nB != null) {
            numDelta = Math.round((nB - nA) * 10000) / 10000;
            if (nA !== 0) pctChange = Math.round(((nB - nA) / Math.abs(nA)) * 1000) / 10;
          }
          changes.push({ col, oldVal, newVal, numDelta, pctChange });
        }
        values[col] = { oldVal, newVal, changed, numDelta, pctChange };
      }
      if (changes.length > 0) {
        modifiedCount++;
        records.push({ status: 'modified', key: k, rowA: itemA.index + 2, rowB: itemB.index + 2, changes, values });
      } else {
        unchangedCount++;
        records.push({ status: 'unchanged', key: k, rowA: itemA.index + 2, rowB: itemB.index + 2, changes: [], values });
      }
    }
  }

  // Walk B for added rows
  for (const [k, itemB] of mapB.entries()) {
    if (!mapA.has(k)) {
      addedCount++;
      const values = {};
      for (const col of allColumns) values[col] = { oldVal: '', newVal: getCell(itemB.row, idxMapB, col), changed: true };
      records.push({ status: 'added', key: k, rowA: null, rowB: itemB.index + 2, changes: [], values });
    }
  }

  // Compute Numeric Column Totals & Deltas (huge business value for financial / pricing / stock sheets!)
  const numericDeltas = [];
  for (const col of allColumns) {
    if (col.toLowerCase() === keyCol1.toLowerCase() || col.toLowerCase() === keyCol2.toLowerCase()) continue;
    let sumA = 0, countA = 0, sumB = 0, countB = 0;
    for (const r of rowsA) {
      const n = parseNumeric(getCell(r, idxMapA, col));
      if (n != null) { sumA += n; countA++; }
    }
    for (const r of rowsB) {
      const n = parseNumeric(getCell(r, idxMapB, col));
      if (n != null) { sumB += n; countB++; }
    }
    const ratio = (countA + countB) / Math.max(1, rowsA.length + rowsB.length);
    if (ratio >= 0.65 && (countA > 0 || countB > 0)) {
      const delta = Math.round((sumB - sumA) * 100) / 100;
      const pct = sumA !== 0 ? Math.round(((sumB - sumA) / Math.abs(sumA)) * 1000) / 10 : null;
      numericDeltas.push({
        column: col,
        sumA: Math.round(sumA * 100) / 100,
        sumB: Math.round(sumB * 100) / 100,
        delta,
        pct
      });
    }
  }

  return {
    allColumns,
    addedColumns,
    removedColumns,
    keyMode,
    keyCol1,
    keyCol2,
    records,
    counts: {
      totalA: rowsA.length,
      totalB: rowsB.length,
      added: addedCount,
      removed: removedCount,
      modified: modifiedCount,
      unchanged: unchangedCount,
      totalChanges: addedCount + removedCount + modifiedCount,
      changedCells: changedCellsCount
    },
    columnChanges: Array.from(colChangeCounts.entries())
      .filter(([, cnt]) => cnt > 0)
      .map(([col, cnt]) => ({ column: col, changedCells: cnt }))
      .sort((a, b) => b.changedCells - a.changedCells),
    numericDeltas,
    duplicateKeysA,
    duplicateKeysB
  };
}

export function buildReconciliationXlsxSpec(diff, meta = {}) {
  const summaryRows = [
    { cells: ['File A (Baseline)', meta.fileA || 'File A'], styleId: 0 },
    { cells: ['File B (Updated)', meta.fileB || 'File B'], styleId: 0 },
    { cells: ['Match Mode', diff.keyMode === 'key' ? `Key Column (${diff.keyCol1}${diff.keyCol2 ? ' + ' + diff.keyCol2 : ''})` : 'Row-by-Row'], styleId: 0 },
    { cells: ['Rows in File A', diff.counts.totalA], styleId: 0 },
    { cells: ['Rows in File B', diff.counts.totalB], styleId: 0 },
    { cells: ['Modified Rows', diff.counts.modified], styleId: 4 },
    { cells: ['Added Rows', diff.counts.added], styleId: 2 },
    { cells: ['Removed Rows', diff.counts.removed], styleId: 3 },
    { cells: ['Unchanged Rows', diff.counts.unchanged], styleId: 0 },
    { cells: ['Changed Cells Total', diff.counts.changedCells], styleId: 4 }
  ];
  if (diff.numericDeltas.length) {
    summaryRows.push({ cells: ['', ''], styleId: 0 });
    summaryRows.push({ cells: ['Numeric Column', 'Sum (File A)', 'Sum (File B)', 'Net Delta', '% Change'], styleId: 1 });
    for (const nd of diff.numericDeltas) {
      summaryRows.push({
        cells: [nd.column, nd.sumA, nd.sumB, nd.delta, nd.pct != null ? `${nd.pct}%` : '—'],
        styleId: nd.delta > 0 ? 2 : nd.delta < 0 ? 3 : 0
      });
    }
  }

  const modRows = [];
  for (const r of diff.records) {
    if (r.status !== 'modified') continue;
    for (const ch of r.changes) {
      modRows.push({
        cells: [
          r.key,
          ch.col,
          ch.oldVal,
          ch.newVal,
          ch.numDelta != null ? ch.numDelta : '',
          ch.pctChange != null ? `${ch.pctChange}%` : ''
        ],
        styleId: 4
      });
    }
  }

  const addRows = diff.records
    .filter((r) => r.status === 'added')
    .map((r) => ({
      cells: diff.allColumns.map((c) => (r.values[c] ? r.values[c].newVal : '')),
      styleId: 2
    }));

  const remRows = diff.records
    .filter((r) => r.status === 'removed')
    .map((r) => ({
      cells: diff.allColumns.map((c) => (r.values[c] ? r.values[c].oldVal : '')),
      styleId: 3
    }));

  return [
    { name: 'Summary', headers: ['Metric / Column', 'Value / File A Sum', 'File B Sum', 'Net Delta', '% Change'], rows: summaryRows },
    { name: 'Modified Cells', headers: ['Key', 'Column', 'Old Value (File A)', 'New Value (File B)', 'Numeric Delta', '% Change'], rows: modRows },
    { name: 'Added Rows', headers: diff.allColumns, rows: addRows },
    { name: 'Removed Rows', headers: diff.allColumns, rows: remRows }
  ];
}

function csvCell(v) {
  const s = String(v == null ? '' : v);
  return /[",\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
}

export function buildChangesCsv(diff) {
  const cols = ['Status', 'Key', ...diff.allColumns];
  const lines = [cols.map(csvCell).join(',')];
  for (const r of diff.records) {
    if (r.status === 'unchanged') continue;
    const rowCells = [r.status.toUpperCase(), r.key];
    for (const c of diff.allColumns) {
      const cell = r.values[c] || { oldVal: '', newVal: '', changed: false };
      if (r.status === 'added') rowCells.push(cell.newVal);
      else if (r.status === 'removed') rowCells.push(cell.oldVal);
      else rowCells.push(cell.changed ? `${cell.oldVal} -> ${cell.newVal}` : cell.newVal);
    }
    lines.push(rowCells.map(csvCell).join(','));
  }
  return lines.join('\n') + '\n';
}

function xe(s) {
  return String(s == null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

export function buildHtmlAuditReport(diff, meta = {}) {
  const ndRows = diff.numericDeltas
    .map((nd) => `<tr><td><strong>${xe(nd.column)}</strong></td><td>${nd.sumA.toLocaleString()}</td><td>${nd.sumB.toLocaleString()}</td><td style="color:${nd.delta >= 0 ? '#10b981' : '#ef4444'};font-weight:700">${nd.delta >= 0 ? '+' : ''}${nd.delta.toLocaleString()}</td><td>${nd.pct != null ? nd.pct + '%' : '—'}</td></tr>`)
    .join('');

  const chRows = diff.records
    .filter((r) => r.status !== 'unchanged')
    .slice(0, 500)
    .map((r) => {
      const detail = r.status === 'modified'
        ? r.changes.map((c) => `<div><strong>${xe(c.col)}:</strong> <del>${xe(c.oldVal)}</del> → <ins>${xe(c.newVal)}</ins></div>`).join('')
        : r.status === 'added'
        ? diff.allColumns.slice(0, 5).map((c) => `${xe(c)}: ${xe(r.values[c]?.newVal || '')}`).join(' · ')
        : diff.allColumns.slice(0, 5).map((c) => `${xe(c)}: ${xe(r.values[c]?.oldVal || '')}`).join(' · ');
      return `<tr class="st-${r.status}"><td><span class="b b-${r.status}">${r.status.toUpperCase()}</span></td><td><code>${xe(r.key)}</code></td><td>${detail}</td></tr>`;
    })
    .join('');

  return `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8" />
<title>DiffSheet Reconciliation Report</title>
<style>
  body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif; color: #0f172a; margin: 0; padding: 32px; background: #f8fafc; line-height: 1.5; }
  .wrap { max-width: 1020px; margin: 0 auto; background: #fff; padding: 28px; border-radius: 12px; border: 1px solid #e2e8f0; }
  h1 { margin-bottom: 4px; color: #0f172a; }
  .sub { color: #64748b; font-size: 13px; margin-bottom: 20px; }
  .kpis { display: grid; grid-template-columns: repeat(4, 1fr); gap: 10px; margin-bottom: 22px; }
  .kpi { padding: 12px; border-radius: 8px; border: 1px solid #e2e8f0; background: #f8fafc; }
  .kpi-v { font-size: 24px; font-weight: 800; }
  .kpi-l { font-size: 11.5px; color: #64748b; }
  table { width: 100%; border-collapse: collapse; margin-bottom: 24px; font-size: 13px; }
  th, td { text-align: left; padding: 9px 11px; border-bottom: 1px solid #e2e8f0; vertical-align: top; }
  th { background: #0f172a; color: #fff; font-size: 11px; text-transform: uppercase; }
  .b { font-size: 10px; font-weight: 800; padding: 2px 7px; border-radius: 99px; }
  .b-added { background: #d1fae5; color: #065f46; }
  .b-removed { background: #fee2e2; color: #991b1b; }
  .b-modified { background: #fef3c7; color: #92400e; }
  del { color: #dc2626; background: #fee2e2; padding: 0 3px; text-decoration: line-through; }
  ins { color: #047857; background: #d1fae5; padding: 0 3px; text-decoration: none; font-weight: 600; }
  @media print { body { background: #fff; padding: 0; } .wrap { border: none; padding: 0; } }
</style>
</head>
<body>
<div class="wrap">
  <h1>DiffSheet — Spreadsheet Reconciliation Report</h1>
  <div class="sub">File A: <strong>${xe(meta.fileA || 'Baseline')}</strong> vs File B: <strong>${xe(meta.fileB || 'Updated')}</strong> · Generated ${new Date().toISOString().slice(0, 19).replace('T', ' ')} UTC</div>
  <div class="kpis">
    <div class="kpi"><div class="kpi-v" style="color:#d97706">${diff.counts.modified}</div><div class="kpi-l">Modified Rows (${diff.counts.changedCells} cells)</div></div>
    <div class="kpi"><div class="kpi-v" style="color:#059669">+${diff.counts.added}</div><div class="kpi-l">Added Rows</div></div>
    <div class="kpi"><div class="kpi-v" style="color:#dc2626">-${diff.counts.removed}</div><div class="kpi-l">Removed Rows</div></div>
    <div class="kpi"><div class="kpi-v">${diff.counts.unchanged}</div><div class="kpi-l">Unchanged Rows</div></div>
  </div>
  ${ndRows ? `<h2>Numeric Column Totals &amp; Net Deltas</h2><table><thead><tr><th>Column</th><th>File A Total</th><th>File B Total</th><th>Net Delta</th><th>% Change</th></tr></thead><tbody>${ndRows}</tbody></table>` : ''}
  <h2>Row-Level Changes</h2>
  <table><thead><tr><th>Status</th><th>Key</th><th>Differences</th></tr></thead><tbody>${chRows || '<tr><td colspan="3">Files are identical!</td></tr>'}</tbody></table>
</div>
</body>
</html>`;
}

export function buildDemoDatasets() {
  const headers = ['SKU', 'Product_Name', 'Category', 'Unit_Price', 'Stock_Qty', 'Supplier'];
  const rowsA = [
    ['SKU-1001', 'USB-C 100W GaN Charger', 'Power', '39.99', '140', 'VoltTech'],
    ['SKU-1002', 'Mechanical Keyboard 75%', 'Peripherals', '119.00', '45', 'KeyCraft'],
    ['SKU-1003', '4K Webcam Pro', 'Video', '89.50', '62', 'OptiLens'],
    ['SKU-1004', 'Aluminum Laptop Stand', 'Desk', '44.00', '95', 'DeskFlow'],
    ['SKU-1005', 'NVMe 2TB SSD Enclosure', 'Storage', '34.99', '110', 'ByteShell'],
    ['SKU-1006', 'Noise-Cancelling Headset', 'Audio', '169.00', '28', 'SonicLab'],
    ['SKU-1007', 'HDMI 2.1 Braided Cable 2m', 'Cables', '14.50', '320', 'VoltTech'],
    ['SKU-1008', 'Ergonomic Vertical Mouse', 'Peripherals', '59.00', '74', 'KeyCraft'],
    ['SKU-1009', 'Desk Mat Wool Felt XL', 'Desk', '29.00', '88', 'DeskFlow'],
    ['SKU-1010', 'Thunderbolt 4 Dock 12-in-1', 'Power', '229.00', '19', 'VoltTech'],
    ['SKU-1011', 'LED Monitor Light Bar', 'Desk', '49.99', '53', 'OptiLens'],
    ['SKU-1012', 'MicroSD Express 512GB', 'Storage', '64.00', '41', 'ByteShell']
  ];
  // Reordered, modified prices/stock, 2 removed (1007, 1012), 3 newly added (1013-1015)!
  const rowsB = [
    ['SKU-1010', 'Thunderbolt 4 Dock 12-in-1', 'Power', '249.00', '14', 'VoltTech'],
    ['SKU-1001', 'USB-C 100W GaN Charger', 'Power', '42.99', '185', 'VoltTech'],
    ['SKU-1002', 'Mechanical Keyboard 75%', 'Peripherals', '119.00', '45', 'KeyCraft'],
    ['SKU-1013', 'MagSafe Travel Stand 3-in-1', 'Power', '69.00', '120', 'VoltTech'],
    ['SKU-1003', '4K Webcam Pro', 'Video', '79.50', '90', 'OptiLens'],
    ['SKU-1004', 'Aluminum Laptop Stand', 'Desk', '44.00', '95', 'DeskFlow'],
    ['SKU-1005', 'NVMe 2TB SSD Enclosure', 'Storage', '34.99', '78', 'ByteShell'],
    ['SKU-1014', 'Studio Condenser USB Mic', 'Audio', '129.00', '60', 'SonicLab'],
    ['SKU-1006', 'Noise-Cancelling Headset', 'Audio', '179.00', '22', 'SonicLab'],
    ['SKU-1008', 'Ergonomic Vertical Mouse', 'Peripherals', '59.00', '74', 'KeyCraft'],
    ['SKU-1009', 'Desk Mat Wool Felt XL', 'Desk', '32.00', '88', 'DeskFlow'],
    ['SKU-1011', 'LED Monitor Light Bar', 'Desk', '49.99', '53', 'OptiLens'],
    ['SKU-1015', 'Braided USB4 Cable 240W', 'Cables', '19.99', '260', 'VoltTech']
  ];
  return {
    nameA: 'supplier-catalog-nov.xlsx',
    nameB: 'supplier-catalog-dec.xlsx',
    sheetA: { name: 'Catalog_Nov', headers, rows: rowsA },
    sheetB: { name: 'Catalog_Dec', headers, rows: rowsB }
  };
}
