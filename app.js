import { CONFIG } from './lib/config.js';
import { parseCsvTsv, parseXlsxBuffer, buildXlsxReportBytes } from './lib/xlsx-engine.js';
import {
  autoDetectKeyColumn,
  diffSpreadsheets,
  buildReconciliationXlsxSpec,
  buildChangesCsv,
  buildHtmlAuditReport,
  buildDemoDatasets
} from './lib/diff-engine.js';
import { getLicenseState, activateLicense, deactivateLicense } from './lib/license.js';

const $ = (id) => document.getElementById(id);

const state = {
  isPro: false,
  maskedKey: '',
  fileA: null, // { name, sheets: [{ name, headers, rows }], sheetIndex: 0 }
  fileB: null,
  diff: null,
  cappedFree: false,
  filterStatus: 'changes', // changes | modified | added | removed | all
  searchQuery: '',
  page: 1,
  pageSize: 100
};

function showToast(msg) {
  const el = $('toast');
  if (!el || !msg) return;
  el.textContent = msg;
  el.classList.remove('hidden');
  clearTimeout(el._t);
  el._t = setTimeout(() => el.classList.add('hidden'), 2600);
}

function openProModal(reason) {
  $('licMsg').textContent = reason || '';
  $('licMsg').className = 'msg';
  $('proModal').classList.remove('hidden');
}

function requirePro(label) {
  if (state.isPro) return true;
  openProModal(`${label} is included in DiffSheet Pro (${CONFIG.PRO_PRICE_LABEL} — vs $15/mo Diffchecker).`);
  return false;
}

function downloadBlob(blob, filename) {
  const u = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = u;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  setTimeout(() => { a.remove(); URL.revokeObjectURL(u); }, 1500);
}

function applyLicenseUi() {
  document.querySelectorAll('.checkout-link').forEach((a) => { a.href = CONFIG.CHECKOUT_URL; });
  if (state.isPro) {
    $('proBtn').textContent = 'Pro ✓';
    $('proLocked').classList.add('hidden');
    $('proActive').classList.remove('hidden');
    $('maskedKey').textContent = state.maskedKey || 'ACTIVE';
  } else {
    $('proBtn').textContent = 'Pro ($15)';
    $('proLocked').classList.remove('hidden');
    $('proActive').classList.add('hidden');
  }
}

async function parseDroppedFile(file) {
  const name = file.name || 'file.csv';
  if (/\.xls$/i.test(name)) {
    throw new Error('Legacy binary .xls is not supported. Please save as .xlsx or .csv first.');
  }
  if (/\.xlsx$/i.test(name)) {
    const ab = await file.arrayBuffer();
    const wb = await parseXlsxBuffer(ab);
    return { name, sheets: wb.sheets, sheetIndex: 0 };
  }
  const txt = await file.text();
  const wb = parseCsvTsv(txt, name);
  return { name, sheets: wb.sheets, sheetIndex: 0 };
}

function populateSheetSelect(selId, fileObj) {
  const sel = $(selId);
  sel.replaceChildren();
  if (!fileObj || !fileObj.sheets.length) {
    sel.classList.add('hidden');
    return;
  }
  fileObj.sheets.forEach((sh, i) => {
    const opt = document.createElement('option');
    opt.value = String(i);
    opt.textContent = `Sheet: ${sh.name} (${sh.rows.length} rows)`;
    sel.appendChild(opt);
  });
  sel.value = String(fileObj.sheetIndex || 0);
  sel.classList.toggle('hidden', fileObj.sheets.length <= 1);
}

function populateKeySelectors() {
  const shA = state.fileA && state.fileA.sheets[state.fileA.sheetIndex || 0];
  const shB = state.fileB && state.fileB.sheets[state.fileB.sheetIndex || 0];
  if (!shA || !shB) return;

  const setB = new Set(shB.headers.map((h) => h.toLowerCase()));
  const shared = shA.headers.filter((h) => setB.has(h.toLowerCase()));
  const detected = autoDetectKeyColumn(shA.headers, shB.headers, shA.rows, shB.rows);

  const prev1 = $('keyCol1').value;
  const prev2 = $('keyCol2').value;
  $('keyCol1').replaceChildren();
  $('keyCol2').replaceChildren();

  const none2 = document.createElement('option');
  none2.value = '';
  none2.textContent = '2nd Key (Pro: Composite)';
  $('keyCol2').appendChild(none2);

  if (!shared.length) {
    const opt = document.createElement('option');
    opt.value = '';
    opt.textContent = '(No shared headers — Row mode)';
    $('keyCol1').appendChild(opt);
    $('matchMode').value = 'row';
    return;
  }

  for (const col of shared) {
    const o1 = document.createElement('option');
    o1.value = col; o1.textContent = col;
    $('keyCol1').appendChild(o1);

    const o2 = document.createElement('option');
    o2.value = col; o2.textContent = `+ ${col}`;
    $('keyCol2').appendChild(o2);
  }
  $('keyCol1').value = shared.includes(prev1) ? prev1 : detected;
  $('keyCol2').value = shared.includes(prev2) ? prev2 : '';
}

function updateFileMeta() {
  if (state.fileA) {
    const sh = state.fileA.sheets[state.fileA.sheetIndex || 0];
    $('fileAName').textContent = state.fileA.name;
    $('fileAMeta').textContent = `${sh.rows.length.toLocaleString()} rows · ${sh.headers.length} columns`;
    populateSheetSelect('sheetASelect', state.fileA);
  }
  if (state.fileB) {
    const sh = state.fileB.sheets[state.fileB.sheetIndex || 0];
    $('fileBName').textContent = state.fileB.name;
    $('fileBMeta').textContent = `${sh.rows.length.toLocaleString()} rows · ${sh.headers.length} columns`;
    populateSheetSelect('sheetBSelect', state.fileB);
  }
}

function runDiff() {
  if (!state.fileA || !state.fileB) return;
  const rawA = state.fileA.sheets[state.fileA.sheetIndex || 0];
  const rawB = state.fileB.sheets[state.fileB.sheetIndex || 0];

  // Enforce fair Free 250-row limit
  const overCap = !state.isPro && (rawA.rows.length > CONFIG.FREE_ROW_LIMIT || rawB.rows.length > CONFIG.FREE_ROW_LIMIT);
  state.cappedFree = overCap;
  const shA = overCap ? { ...rawA, rows: rawA.rows.slice(0, CONFIG.FREE_ROW_LIMIT) } : rawA;
  const shB = overCap ? { ...rawB, rows: rawB.rows.slice(0, CONFIG.FREE_ROW_LIMIT) } : rawB;

  const keyMode = $('matchMode').value;
  const keyCol1 = $('keyCol1').value;
  let keyCol2 = $('keyCol2').value;
  if (keyCol2 && !state.isPro) {
    keyCol2 = '';
    $('keyCol2').value = '';
    openProModal('Composite 2-Column Keys require DiffSheet Pro ($15 one-time).');
  }

  let tol = parseFloat($('toleranceInput').value || '0') || 0;
  if (tol > 0 && !state.isPro) {
    tol = 0;
    $('toleranceInput').value = '0';
    openProModal('Numeric Tolerance (e.g. ±0.01) requires DiffSheet Pro ($15 one-time).');
  }

  state.diff = diffSpreadsheets(shA, shB, {
    keyMode,
    keyCol1,
    keyCol2,
    ignoreCase: $('ignoreCaseChk').checked,
    trimWhitespace: $('trimWsChk').checked,
    numericTolerance: tol
  });
  state.page = 1;
  renderResults();
}

function getVisibleRecords() {
  if (!state.diff) return [];
  const q = state.searchQuery.trim().toLowerCase();
  return state.diff.records.filter((r) => {
    if (state.filterStatus === 'changes' && r.status === 'unchanged') return false;
    if (state.filterStatus === 'modified' && r.status !== 'modified') return false;
    if (state.filterStatus === 'added' && r.status !== 'added') return false;
    if (state.filterStatus === 'removed' && r.status !== 'removed') return false;
    if (q) {
      if (r.key.toLowerCase().includes(q)) return true;
      for (const col of state.diff.allColumns) {
        const c = r.values[col];
        if (c && (c.oldVal.toLowerCase().includes(q) || c.newVal.toLowerCase().includes(q))) return true;
      }
      return false;
    }
    return true;
  });
}

function renderResults() {
  const d = state.diff;
  if (!d) return;

  $('resultsSection').classList.remove('hidden');
  $('capBanner').classList.toggle('hidden', !state.cappedFree);
  if (state.cappedFree) {
    $('capText').textContent = `Free mode compared the first ${CONFIG.FREE_ROW_LIMIT} rows per sheet. Unlock unlimited rows & Excel report export with DiffSheet Pro ($15 once).`;
  }

  const dupCount = d.duplicateKeysA.length + d.duplicateKeysB.length;
  $('dupBanner').classList.toggle('hidden', dupCount === 0);
  if (dupCount > 0) {
    $('dupText').textContent = `Heads up: found ${d.duplicateKeysA.length} duplicate key(s) in File A and ${d.duplicateKeysB.length} in File B (disambiguated automatically).`;
  }

  $('kMod').textContent = d.counts.modified.toLocaleString();
  $('kModCells').textContent = `${d.counts.changedCells.toLocaleString()} changed cells`;
  $('kAdd').textContent = `+${d.counts.added.toLocaleString()}`;
  $('kRem').textContent = `-${d.counts.removed.toLocaleString()}`;
  $('kSame').textContent = d.counts.unchanged.toLocaleString();

  // Numeric Column Deltas
  const deltaWrap = $('deltaStrip');
  deltaWrap.replaceChildren();
  if (d.numericDeltas.length) {
    deltaWrap.classList.remove('hidden');
    for (const nd of d.numericDeltas.slice(0, 6)) {
      const pill = document.createElement('div');
      pill.className = 'delta-pill';
      const cLbl = document.createElement('div');
      cLbl.className = 'delta-col';
      cLbl.textContent = `${nd.column} Net Delta`;
      const vLbl = document.createElement('div');
      vLbl.className = nd.delta > 0 ? 'delta-val delta-pos' : nd.delta < 0 ? 'delta-val delta-neg' : 'delta-val';
      const sign = nd.delta > 0 ? '+' : '';
      const pctStr = nd.pct != null ? ` (${nd.pct > 0 ? '+' : ''}${nd.pct}%)` : '';
      vLbl.textContent = `${sign}${nd.delta.toLocaleString()}${pctStr}`;
      const sub = document.createElement('div');
      sub.style.fontSize = '11px';
      sub.style.color = 'var(--muted)';
      sub.textContent = `${nd.sumA.toLocaleString()} → ${nd.sumB.toLocaleString()}`;
      pill.append(cLbl, vLbl, sub);
      deltaWrap.appendChild(pill);
    }
  } else {
    deltaWrap.classList.add('hidden');
  }

  // Filter chips active state + counts
  $('chipChanges').textContent = `Changes (${d.counts.totalChanges})`;
  $('chipMod').textContent = `Modified (${d.counts.modified})`;
  $('chipAdd').textContent = `Added (${d.counts.added})`;
  $('chipRem').textContent = `Removed (${d.counts.removed})`;
  $('chipAll').textContent = `All Rows (${d.records.length})`;
  document.querySelectorAll('[data-fstat]').forEach((b) => {
    b.classList.toggle('active', b.getAttribute('data-fstat') === state.filterStatus);
  });

  // Table header
  const theadRow = $('diffHeadRow');
  theadRow.replaceChildren();
  const keyHeader = d.keyMode === 'key'
    ? (d.keyCol2 ? `Key (${d.keyCol1} + ${d.keyCol2})` : `Key (${d.keyCol1})`)
    : 'Row';
  const baseHeaders = ['Status', keyHeader, ...d.allColumns];
  for (const h of baseHeaders) {
    const th = document.createElement('th');
    th.textContent = h;
    theadRow.appendChild(th);
  }

  // Paginated rows
  const visible = getVisibleRecords();
  const totalPages = Math.max(1, Math.ceil(visible.length / state.pageSize));
  if (state.page > totalPages) state.page = totalPages;
  const start = (state.page - 1) * state.pageSize;
  const pageSlice = visible.slice(start, start + state.pageSize);

  const tbody = $('diffBody');
  tbody.replaceChildren();

  if (!pageSlice.length) {
    const tr = document.createElement('tr');
    const td = document.createElement('td');
    td.colSpan = baseHeaders.length;
    td.style.padding = '28px';
    td.style.textAlign = 'center';
    td.style.color = 'var(--muted)';
    td.textContent = visible.length === 0 && d.counts.totalChanges === 0
      ? '✓ Files are 100% identical! No differences found.'
      : 'No rows match your current filter.';
    tr.appendChild(td);
    tbody.appendChild(tr);
  } else {
    for (const r of pageSlice) {
      const tr = document.createElement('tr');
      tr.className = `row-${r.status}`;

      const tdSt = document.createElement('td');
      const sp = document.createElement('span');
      sp.className = `st-badge st-${r.status}`;
      sp.textContent = r.status.toUpperCase();
      tdSt.appendChild(sp);
      tr.appendChild(tdSt);

      const tdKey = document.createElement('td');
      tdKey.className = 'mono';
      tdKey.style.fontWeight = '700';
      tdKey.textContent = r.key;
      tr.appendChild(tdKey);

      for (const col of d.allColumns) {
        const td = document.createElement('td');
        const cell = r.values[col] || { oldVal: '', newVal: '', changed: false };
        if (r.status === 'modified' && cell.changed) {
          const box = document.createElement('div');
          box.className = 'cell-diff';
          const oldEl = document.createElement('span');
          oldEl.className = 'cell-old';
          oldEl.textContent = cell.oldVal || '(empty)';
          const newEl = document.createElement('span');
          newEl.className = 'cell-new';
          newEl.textContent = cell.newVal || '(empty)';
          box.append(oldEl, newEl);
          if (cell.numDelta != null) {
            const pct = document.createElement('span');
            pct.className = 'cell-pct';
            const sign = cell.numDelta > 0 ? '+' : '';
            pct.textContent = `${sign}${cell.numDelta}${cell.pctChange != null ? ` (${cell.pctChange > 0 ? '+' : ''}${cell.pctChange}%)` : ''}`;
            box.appendChild(pct);
          }
          td.appendChild(box);
        } else if (r.status === 'added') {
          td.className = 'mono';
          td.style.color = '#6ee7b7';
          td.textContent = cell.newVal;
        } else if (r.status === 'removed') {
          td.className = 'mono';
          td.style.color = '#fda4af';
          td.textContent = cell.oldVal;
        } else {
          td.className = 'mono';
          td.style.color = '#cbd5e1';
          td.textContent = cell.newVal;
        }
        tr.appendChild(td);
      }
      tbody.appendChild(tr);
    }
  }

  $('pagerInfo').textContent = `Page ${state.page} of ${totalPages} · ${visible.length.toLocaleString()} rows in view`;
  $('prevBtn').disabled = state.page <= 1;
  $('nextBtn').disabled = state.page >= totalPages;
}

function loadDemo() {
  const demo = buildDemoDatasets();
  state.fileA = { name: demo.nameA, sheets: [demo.sheetA], sheetIndex: 0 };
  state.fileB = { name: demo.nameB, sheets: [demo.sheetB], sheetIndex: 0 };
  updateFileMeta();
  populateKeySelectors();
  runDiff();
  showToast('Loaded November vs December Supplier Catalog demo!');
}

function wireDropZone(zoneId, inputId, side) {
  const zone = $(zoneId);
  const input = $(inputId);
  const handleFile = async (file) => {
    if (!file) return;
    try {
      const parsed = await parseDroppedFile(file);
      if (side === 'A') state.fileA = parsed;
      else state.fileB = parsed;
      updateFileMeta();
      if (state.fileA && state.fileB) {
        populateKeySelectors();
        runDiff();
      }
      showToast(`Loaded ${file.name}`);
    } catch (err) {
      showToast(err && err.message ? err.message : 'Could not parse spreadsheet.');
    }
  };

  input.addEventListener('change', () => handleFile(input.files && input.files[0]));
  zone.addEventListener('dragover', (e) => { e.preventDefault(); zone.classList.add('dragover'); });
  zone.addEventListener('dragleave', () => zone.classList.remove('dragover'));
  zone.addEventListener('drop', (e) => {
    e.preventDefault();
    zone.classList.remove('dragover');
    handleFile(e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0]);
  });
}

function wireEvents() {
  wireDropZone('dropA', 'fileAInput', 'A');
  wireDropZone('dropB', 'fileBInput', 'B');

  $('demoBtn').addEventListener('click', loadDemo);
  $('swapBtn').addEventListener('click', () => {
    if (!state.fileA || !state.fileB) return;
    const tmp = state.fileA;
    state.fileA = state.fileB;
    state.fileB = tmp;
    updateFileMeta();
    populateKeySelectors();
    runDiff();
    showToast('Swapped File A ↔ File B');
  });

  $('sheetASelect').addEventListener('change', (e) => {
    if (!state.fileA) return;
    state.fileA.sheetIndex = parseInt(e.target.value, 10) || 0;
    updateFileMeta(); populateKeySelectors(); runDiff();
  });
  $('sheetBSelect').addEventListener('change', (e) => {
    if (!state.fileB) return;
    state.fileB.sheetIndex = parseInt(e.target.value, 10) || 0;
    updateFileMeta(); populateKeySelectors(); runDiff();
  });

  ['matchMode', 'keyCol1', 'keyCol2', 'ignoreCaseChk', 'trimWsChk', 'toleranceInput'].forEach((id) => {
    $(id).addEventListener('change', runDiff);
  });

  document.querySelectorAll('[data-fstat]').forEach((b) => {
    b.addEventListener('click', () => {
      state.filterStatus = b.getAttribute('data-fstat');
      state.page = 1;
      renderResults();
    });
  });

  $('searchInput').addEventListener('input', (e) => {
    state.searchQuery = e.target.value;
    state.page = 1;
    renderResults();
  });

  $('prevBtn').addEventListener('click', () => { if (state.page > 1) { state.page--; renderResults(); } });
  $('nextBtn').addEventListener('click', () => { state.page++; renderResults(); });

  // Free Copy Summary
  $('copySummaryBtn').addEventListener('click', async () => {
    if (!state.diff) return;
    const d = state.diff;
    const lines = [
      `DiffSheet Summary: ${state.fileA.name} vs ${state.fileB.name}`,
      `Modified: ${d.counts.modified} rows (${d.counts.changedCells} cells) | Added: +${d.counts.added} | Removed: -${d.counts.removed} | Unchanged: ${d.counts.unchanged}`,
      ...d.numericDeltas.map((nd) => `• ${nd.column}: ${nd.sumA} → ${nd.sumB} (${nd.delta >= 0 ? '+' : ''}${nd.delta}${nd.pct != null ? `, ${nd.pct}%` : ''})`)
    ];
    try {
      await navigator.clipboard.writeText(lines.join('\n'));
      showToast('Reconciliation summary copied to clipboard!');
    } catch (_) {
      showToast('Could not access clipboard.');
    }
  });

  // Pro Exports
  $('exportXlsxBtn').addEventListener('click', () => {
    if (!state.diff || !requirePro('Color-Coded Multi-Sheet Excel (.xlsx) Export')) return;
    const spec = buildReconciliationXlsxSpec(state.diff, { fileA: state.fileA.name, fileB: state.fileB.name });
    const bytes = buildXlsxReportBytes(spec);
    downloadBlob(
      new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
      `diffsheet-reconciliation-${new Date().toISOString().slice(0, 10)}.xlsx`
    );
    showToast('Downloaded styled 4-sheet Excel (.xlsx) report!');
  });

  $('exportHtmlBtn').addEventListener('click', () => {
    if (!state.diff || !requirePro('Printable HTML / PDF Audit Report')) return;
    const html = buildHtmlAuditReport(state.diff, { fileA: state.fileA.name, fileB: state.fileB.name });
    downloadBlob(
      new Blob([html], { type: 'text/html;charset=utf-8' }),
      `diffsheet-audit-report-${new Date().toISOString().slice(0, 10)}.html`
    );
    showToast('Downloaded printable HTML / PDF report!');
  });

  $('exportCsvBtn').addEventListener('click', () => {
    if (!state.diff || !requirePro('Changes-Only CSV Export')) return;
    const csv = buildChangesCsv(state.diff);
    downloadBlob(
      new Blob([csv], { type: 'text/csv;charset=utf-8' }),
      `diffsheet-changes-${new Date().toISOString().slice(0, 10)}.csv`
    );
    showToast('Downloaded changes-only CSV!');
  });

  $('exportJsonBtn').addEventListener('click', () => {
    if (!state.diff || !requirePro('Changes-Only JSON Export')) return;
    const payload = JSON.stringify({
      fileA: state.fileA.name,
      fileB: state.fileB.name,
      counts: state.diff.counts,
      numericDeltas: state.diff.numericDeltas,
      changes: state.diff.records.filter((r) => r.status !== 'unchanged')
    }, null, 2);
    downloadBlob(
      new Blob([payload], { type: 'application/json;charset=utf-8' }),
      `diffsheet-changes-${new Date().toISOString().slice(0, 10)}.json`
    );
    showToast('Downloaded structured JSON diff!');
  });

  // Pro Modal
  $('proBtn').addEventListener('click', () => openProModal(''));
  $('capUnlockBtn').addEventListener('click', () => openProModal(''));
  $('closeProBtn').addEventListener('click', () => $('proModal').classList.add('hidden'));
  $('proModal').addEventListener('click', (e) => { if (e.target === $('proModal')) $('proModal').classList.add('hidden'); });

  $('activateLicBtn').addEventListener('click', async () => {
    $('activateLicBtn').disabled = true;
    $('licMsg').textContent = 'Verifying license key...';
    $('licMsg').className = 'msg';
    const res = await activateLicense($('licKeyInput').value);
    $('activateLicBtn').disabled = false;
    $('licMsg').textContent = res.message;
    $('licMsg').className = res.ok ? 'msg ok' : 'msg err';
    if (res.ok) {
      state.isPro = true;
      state.maskedKey = res.maskedKey;
      $('licKeyInput').value = '';
      applyLicenseUi();
      runDiff();
      showToast('DiffSheet Pro Lifetime unlocked!');
    }
  });

  $('deactivateLicBtn').addEventListener('click', async () => {
    await deactivateLicense();
    state.isPro = false;
    state.maskedKey = '';
    applyLicenseUi();
    runDiff();
    showToast('License removed from this browser.');
  });
}

async function init() {
  const lic = await getLicenseState();
  state.isPro = lic.isPro;
  state.maskedKey = lic.maskedKey;
  applyLicenseUi();
  wireEvents();
  loadDemo();
}

init();
