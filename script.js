// ================= State =================
const state = {
  excelFile: null,
  htmlFiles: [],
  wb: null,
  sheetName: null,
  rows: null,
  results: [],
  extra: [],
  filter: 'all',
  search: '',
  sort: { key: null, dir: 1 }
};

const $ = id => document.getElementById(id);
const excelInput = $('excelInput'), folderInput = $('folderInput');
const runBtn = $('runBtn'), downloadBtn = $('downloadBtn');
const errorsCsvBtn = $('errorsCsvBtn'), copyErrorsBtn = $('copyErrorsBtn');
const statusEl = $('status');
const resultTbody = document.querySelector('#resultTable tbody');
const RING_CIRCUMFERENCE = 2 * Math.PI * 66;

// ================= UI helpers =================
function setStatus(msg, isErr = false) {
  statusEl.textContent = msg;
  statusEl.classList.toggle('err', isErr);
}
let toastTimer;
function toast(msg) {
  const t = $('toast');
  t.textContent = msg;
  t.classList.add('show');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => t.classList.remove('show'), 2200);
}
function setProgress(done, total) {
  $('progress').hidden = false;
  const ratio = total ? done / total : 0;
  $('progressBar').style.width = (ratio * 100) + '%';
  const ringFill = $('ringFill');
  if (ringFill) {
    ringFill.style.strokeDashoffset = RING_CIRCUMFERENCE * (1 - ratio);
  }
  if ($('ringPercent')) $('ringPercent').textContent = `${Math.round(ratio * 100)}%`;
  if ($('progressText')) $('progressText').textContent = `${done} / ${total}`;
}
function escapeHtml(val) {
  return (val === undefined || val === null) ? '' : val.toString()
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
function fmtSize(b) { return b > 1048576 ? (b / 1048576).toFixed(1) + ' MB' : Math.max(1, Math.round(b / 1024)) + ' KB'; }
function updateRunBtn() {
  const disabled = !(state.excelFile && state.htmlFiles.length);
  if ($('nextBtn')) $('nextBtn').disabled = disabled;
  runBtn.disabled = disabled;
}

function setStep(step) {
  $('step1Panel').hidden = step !== 1;
  $('step2Panel').hidden = step !== 2;
  $('step3Panel').hidden = step !== 3;
  document.querySelectorAll('#stepper .step').forEach(el => {
    const s = Number(el.dataset.step);
    el.classList.toggle('active', s === step);
    el.classList.toggle('done', s < step);
  });
}

// ================= Drag & drop / file pickers =================
function walkEntry(entry, out) {
  return new Promise(resolve => {
    if (entry.isFile) {
      entry.file(f => { out.push(f); resolve(); }, () => resolve());
    } else if (entry.isDirectory) {
      const reader = entry.createReader();
      const all = [];
      const readBatch = () => reader.readEntries(async batch => {
        if (!batch.length) {
          for (const c of all) await walkEntry(c, out);
          resolve();
        } else { all.push(...batch); readBatch(); }
      }, () => resolve());
      readBatch();
    } else resolve();
  });
}

function setupDrop(zone, input, onFiles, isFolder) {
  zone.addEventListener('click', e => {
    if (e.target.closest('label.pill-browse-btn')) return;
    input.click();
  });
  zone.addEventListener('keydown', e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); input.click(); } });
  input.addEventListener('change', () => onFiles(Array.from(input.files)));
  ['dragenter', 'dragover'].forEach(ev => zone.addEventListener(ev, e => { e.preventDefault(); zone.classList.add('over'); }));
  ['dragleave', 'drop'].forEach(ev => zone.addEventListener(ev, e => { e.preventDefault(); zone.classList.remove('over'); }));
  zone.addEventListener('drop', async e => {
    const items = e.dataTransfer.items;
    if (isFolder && items && items.length && items[0].webkitGetAsEntry) {
      const entries = Array.from(items).map(i => i.webkitGetAsEntry()).filter(Boolean);
      const files = [];
      for (const en of entries) await walkEntry(en, files);
      onFiles(files);
    } else {
      onFiles(Array.from(e.dataTransfer.files));
    }
  });
}

async function updatePreStats() {
  if (!state.excelFile && !state.htmlFiles.length) { $('preStats').hidden = true; return; }
  let foundCount = 0;
  if (state.excelFile) {
    try {
      const wb = XLSX.read(await state.excelFile.arrayBuffer(), { type: 'array' });
      const { rows } = pickDataSheet(wb);
      if (rows.length > 1) {
        const hx = findHeaderIndices(rows[0]);
        for (let r = 1; r < rows.length; r++) {
          const st = (rows[r][hx.statusIdx] ?? '').toString().trim().toLowerCase().replace(/\s+/g, '');
          if (st === 'found') foundCount++;
        }
      }
    } catch {}
  }
  let sCount = 0, cCount = 0, nfCount = 0;
  for (const f of state.htmlFiles) {
    const { suffix } = classifyFileName(f.name);
    if (suffix === 'S') sCount++;
    else if (suffix === 'C') cCount++;
    else if (suffix === 'NF') nfCount++;
  }
  $('preFound').textContent = state.excelFile ? foundCount : '0';
  $('preS').textContent = sCount;
  $('preC').textContent = cCount;
  $('preNF').textContent = nfCount;
  $('preStats').hidden = false;
}

setupDrop($('excelDrop'), excelInput, files => {
  const f = files.find(x => /\.xlsx?$/i.test(x.name));
  if (!f) { toast('Please choose an .xlsx / .xls file'); return; }
  state.excelFile = f;
  $('excelInfo').innerHTML = `<b>${escapeHtml(f.name)}</b> · ${fmtSize(f.size)}`;
  $('excelInfo').classList.remove('hidden');
  $('excelDrop').classList.add('ready');
  updateRunBtn();
  updatePreStats();
}, false);

setupDrop($('folderDrop'), folderInput, files => {
  const html = files.filter(f => /\.html?$/i.test(f.name));
  if (!html.length) { toast('No .html files found in that folder'); return; }
  state.htmlFiles = html;
  const c = { S: 0, C: 0, NF: 0, other: 0 };
  html.forEach(f => { const s = classifyFileName(f.name).suffix; s ? c[s]++ : c.other++; });
  $('folderInfo').innerHTML = `<b>${html.length} HTML files</b> · S: ${c.S} · C: ${c.C} · NF: ${c.NF}` +
    (c.other ? ` · <span style="color:#dc2626">Other: ${c.other}</span>` : '');
  $('folderInfo').classList.remove('hidden');
  $('folderDrop').classList.add('ready');
  updateRunBtn();
  updatePreStats();
}, true);

// ================= Excel helpers =================
function findHeaderIndices(headerRow) {
  const lower = headerRow.map(h => (h || '').toString().trim().toLowerCase());
  const offlineIdxs = [];
  lower.forEach((h, i) => { if (h.includes('offline filename')) offlineIdxs.push(i); });
  const fileNameIdx = lower.findIndex(h => h === 'filename' || h === 'file name');
  const courtNameIdx = lower.findIndex(h => h.includes('court'));
  const caseIdx = lower.findIndex(h => h.includes('case number') || h.includes('summons number'));
  const saveCaseIdx = lower.findIndex(h => h.includes('save case number'));
  const statusIdx = lower.findIndex(h => h === 'status');
  const remarksIdx = lower.findIndex(h => h === 'remarks');
  const toolStatusIdx = lower.findIndex(h => h === 'tool status');
  return {
    numIdx: 0,
    fileIdx: offlineIdxs.length > 0 ? offlineIdxs[0] : (fileNameIdx !== -1 ? fileNameIdx : 1),
    courtIdx: offlineIdxs.length > 1 ? offlineIdxs[1] : courtNameIdx,
    caseIdx: caseIdx !== -1 ? caseIdx : 3,
    saveCaseIdx,
    statusIdx: statusIdx !== -1 ? statusIdx : 4,
    remarksIdx: remarksIdx !== -1 ? remarksIdx : 5,
    toolStatusIdx
  };
}

function normCase(val) { return (val || '').toString().trim().toUpperCase(); }
function normCourt(val) { return (val || '').toString().trim().replace(/\s+/g, ' ').toLowerCase(); }

function pickDataSheet(wb) {
  let best = null;
  for (const sheetName of wb.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, defval: '' });
    if (!rows.length) continue;
    const headerRow = rows[0].map(h => (h || '').toString().trim().toLowerCase());
    const hasCaseCol = headerRow.some(h => h.includes('case number') || h.includes('summons number'));
    const dataRowCount = rows.slice(1).filter(r => r.some(c => c !== '' && c != null)).length;
    if (hasCaseCol && dataRowCount > 0) return { sheetName, rows };
    if (!best || dataRowCount > best.dataRowCount) best = { sheetName, rows, dataRowCount };
  }
  return best ? { sheetName: best.sheetName, rows: best.rows } : { sheetName: null, rows: [] };
}

// ================= HTML helpers =================
// "CR-00715-26_C.html" -> { base: "CR-00715-26", suffix: "C" }
function classifyFileName(fileName) {
  const noExt = fileName.replace(/\.html?$/i, '');
  const i = noExt.lastIndexOf('_');
  if (i === -1) return { base: noExt.toUpperCase(), suffix: null, copy: false };
  const base = noExt.substring(0, i).toUpperCase();
  const tail = noExt.substring(i + 1).trim();
  // Accept "S", "C", "NF" and copies like "NF - Copy", "NF - Copy (2)", "NF (1)"
  const m = tail.match(/^(S|C|NF)(\s*-\s*copy(\s*\(\d+\))?|\s*\(\d+\))?$/i);
  if (m) return { base, suffix: m[1].toUpperCase(), copy: !!m[2] };
  return { base: noExt.toUpperCase(), suffix: null, copy: false };
}

const readFileAsText = file => file.text();
const parseDoc = text => new DOMParser().parseFromString(text, 'text/html');
const _entityEl = document.createElement('textarea');

function stripTagsAndDecode(html) {
  const noTags = html.replace(/<[^>]*>/g, ' ').replace(/\s+/g, ' ').trim();
  if (!noTags.includes('&')) return noTags;
  _entityEl.innerHTML = noTags;
  return _entityEl.value.replace(/\s+/g, ' ').trim();
}

function extractHtmlFields(text) {
  const titleM = text.match(/<title[^>]*>([\s\S]*?)<\/title>/i);
  const title = titleM ? stripTagsAndDecode(titleM[1]) : '';

  const dtMap = {};
  const dtRe = /<dt\b[^>]*>([\s\S]*?)<\/dt>\s*<dd\b[^>]*>([\s\S]*?)<\/dd>/gi;
  let m;
  while ((m = dtRe.exec(text)) !== null) {
    const k = stripTagsAndDecode(m[1]).toLowerCase();
    if (k && !(k in dtMap)) dtMap[k] = stripTagsAndDecode(m[2]);
  }

  let activeTab = null;
  const btnRe = /<button\b([^>]*)>/gi;
  while ((m = btnRe.exec(text)) !== null) {
    const attrs = m[1];
    if (/role\s*=\s*["']tab["']/i.test(attrs) && /aria-selected\s*=\s*["']true["']/i.test(attrs)) {
      const tabM = attrs.match(/data-tab-name\s*=\s*["']([^"']*)["']/i);
      if (tabM) { activeTab = tabM[1].trim().toLowerCase(); break; }
    }
  }

  return { title, dtMap, activeTab };
}

function getDdValueByLabel(doc, label) {
  const target = label.trim().toLowerCase();
  for (const dt of doc.querySelectorAll('dt')) {
    if (dt.textContent.trim().toLowerCase() === target) {
      const dd = dt.nextElementSibling;
      if (dd) return dd.textContent.trim();
    }
  }
  return null;
}

function getActiveTabType(doc) {
  const btn = doc.querySelector('button[role="tab"][aria-selected="true"]');
  return btn ? (btn.getAttribute('data-tab-name') || '').trim().toLowerCase() : null;
}

function isGenuineNotFoundFast(text, dtMap) {
  const h1M = text.match(/<h1[^>]*>([\s\S]*?)<\/h1>/i);
  const h1ok = h1M ? stripTagsAndDecode(h1M[1]).toLowerCase().includes('case number search results') : false;
  const total = dtMap['total results'] ?? null;
  const totalZero = total !== null && total.trim() === '0';
  const bodyM = text.match(/<body\b[^>]*>([\s\S]*)<\/body>/i);
  const noResults = (bodyM ? bodyM[1] : text).toLowerCase().includes('no results found');
  return h1ok && (totalZero || noResults);
}

// ================= Core: run QC =================
async function runQC() {
  if (!state.excelFile) { setStatus('Please upload the Excel file first.', true); return; }
  if (!state.htmlFiles.length) { setStatus('Please upload the HTML folder first.', true); return; }

  const t0 = performance.now();
  runBtn.disabled = true;
  const liveLog = $('liveLog');
  liveLog.innerHTML = '';
  $('liveLogPanel').hidden = false;
  if ($('ringFill')) $('ringFill').style.strokeDashoffset = RING_CIRCUMFERENCE;
  if ($('ringPercent')) $('ringPercent').textContent = '0%';
  if ($('progressText')) $('progressText').textContent = '0 / 0';
  setStatus('Reading Excel file...');

  let wb;
  try {
    wb = XLSX.read(await state.excelFile.arrayBuffer(), { type: 'array' });
  } catch (err) {
    setStatus('Could not read the Excel file: ' + err.message, true);
    updateRunBtn();
    return;
  }

  const { sheetName, rows } = pickDataSheet(wb);
  if (!rows.length) { setStatus('Could not find a sheet with Case Number data in this Excel file.', true); updateRunBtn(); return; }

  const headerRow = rows[0];
  const hx = findHeaderIndices(headerRow);
  if (hx.toolStatusIdx === -1) {
    hx.toolStatusIdx = headerRow.length;
    headerRow[hx.toolStatusIdx] = 'Tool Status';
  }

  // Group HTML files by case number
  const filesByCase = {};
  const dupFiles = {};
  const unclassified = [];
  for (const file of state.htmlFiles) {
    const { base, suffix, copy } = classifyFileName(file.name);
    if (!suffix) { unclassified.push(file); continue; }
    if (!filesByCase[base]) filesByCase[base] = {};
    const existing = filesByCase[base][suffix];
    if (copy || existing) (dupFiles[base] = dupFiles[base] || []).push(file.name);
    // keep the original (non-copy) file for checking
    if (!existing || (existing._copy && !copy)) { file._copy = copy; filesByCase[base][suffix] = file; }
  }

  const results = [];
  const usedKeys = new Set();
  const validRowIndices = [];
  for (let r = 1; r < rows.length; r++) {
    const caseRaw = rows[r][hx.caseIdx];
    if (caseRaw && caseRaw.toString().trim() !== '') {
      validRowIndices.push(r);
    }
  }
  const total = validRowIndices.length;
  $('liveTotal').textContent = total;
  $('liveChecked').textContent = '0';
  $('livePending').textContent = total;
  $('liveClean').textContent = '0';
  $('liveError').textContent = '0';
  if ($('progressText')) $('progressText').textContent = `0 / ${total}`;
  let liveCleanCount = 0, liveErrorCount = 0;

  const checkRow = async r => {
    const row = rows[r];
    const caseRaw = row[hx.caseIdx];
    if (!caseRaw || caseRaw.toString().trim() === '') return null;

    const caseKey = normCase(caseRaw);
    const saveCaseRaw = hx.saveCaseIdx !== -1 ? row[hx.saveCaseIdx] : '';
    const fileKey = normCase(saveCaseRaw || caseRaw).replace(/\//g, '_');
    usedKeys.add(fileKey);
    const matched = filesByCase[fileKey] || {};
    const expectedCourt = ((hx.courtIdx !== -1 ? row[hx.courtIdx] : '') || row[hx.fileIdx] || '').toString().trim();
    const result = await processCase(caseKey, matched, expectedCourt);
    const excelStatus = (row[hx.statusIdx] ?? '').toString().trim();

    // Extra checks
    const notes = [];
    if (dupFiles[fileKey]) notes.push(`Duplicate file(s) in folder: ${dupFiles[fileKey].join(', ')}`);
    if (matched.NF && (matched.S || matched.C)) notes.push('NF file present alongside S/C files');
    // Status vs files rule
    const st = excelStatus.toLowerCase().replace(/\s+/g, '');
    const hasSC = !!(matched.S || matched.C), hasNF = !!matched.NF;
    if (st === 'notfound' && hasSC) {
      notes.push(`Status is "Not Found" but ${[matched.S && '_S', matched.C && '_C'].filter(Boolean).join(' & ')} file(s) found`);
    } else if (st === 'found' && hasNF && !hasSC) {
      notes.push('Status is "Found" but _NF file found');
    } else if (excelStatus && st !== result.status.toLowerCase().replace(/\s+/g, '')) {
      notes.push(`Excel status "${excelStatus}" but files show "${result.status}"`);
    }
    if (notes.length) {
      result.toolStatus = 'Error';
      result.remarks = [result.remarks, ...notes].filter(Boolean).join('; ');
    }

    while (row.length <= hx.toolStatusIdx) row.push('');
    if (!excelStatus) row[hx.statusIdx] = result.status; // keep the entered status; mismatches go to Remarks
    row[hx.remarksIdx] = result.remarks;
    row[hx.toolStatusIdx] = result.toolStatus;

    return {
      excelRow: r + 1,
      num: row[hx.numIdx],
      fileName: row[hx.fileIdx],
      court: row[hx.courtIdx],
      caseNumber: caseRaw,
      excelStatus,
      status: result.status,
      toolStatus: result.toolStatus,
      remarks: result.remarks,
      files: matched
    };
  };

  const CONCURRENCY = 24;
  let nextIdx = 0;
  let checked = 0;
  let lastPaint = performance.now();

  const runWorker = async () => {
    while (nextIdx < validRowIndices.length) {
      const i = nextIdx++;
      const r = validRowIndices[i];
      const item = await checkRow(r);
      if (item) {
        item.idx = results.length;
        results.push(item);
        if (item.toolStatus === 'Error') liveErrorCount++;
        else liveCleanCount++;
        const line = document.createElement('div');
        line.className = `log-line ${item.toolStatus === 'Error' ? 'err' : 'ok'}`;
        line.textContent = `[Row ${item.excelRow}] ${item.caseNumber} — ${item.toolStatus}${item.remarks ? ': ' + item.remarks : ''}`;
        liveLog.appendChild(line);
      }
      checked++;
      $('liveChecked').textContent = checked;
      $('livePending').textContent = total - checked;
      $('liveClean').textContent = liveCleanCount;
      $('liveError').textContent = liveErrorCount;
      liveLog.scrollTop = liveLog.scrollHeight;
      setProgress(checked, total);
      setStatus(`Checking cases... ${checked} / ${total}`);
      if (performance.now() - lastPaint >= 16) {
        lastPaint = performance.now();
        await new Promise(res => requestAnimationFrame(res));
      }
    }
  };

  await Promise.all(Array.from({ length: Math.min(CONCURRENCY, total) }, runWorker));
  results.sort((a, b) => a.excelRow - b.excelRow);
  results.forEach((item, idx) => { item.idx = idx; });
  setProgress(total, total);

  // Filename -> Case Number list (for the "Case Numbers" sheet)
  setStatus('Extracting case numbers from file names...');
  await new Promise(res => setTimeout(res));
  try {
    const caseList = [];
    for (let start = 0; start < state.htmlFiles.length; start += 32) {
      const slice = state.htmlFiles.slice(start, start + 32);
      const items = await Promise.all(slice.map(async f => {
        if (f._caseInFile === undefined) {
          try {
            const txt = await readFileAsText(f);
            const m = txt.match(/<dt[^>]*>\s*Case Number\s*<\/dt>\s*<dd[^>]*>([^<]+)<\/dd>/i);
            f._caseInFile = m ? normCase(m[1]) : '';
          } catch { f._caseInFile = ''; }
        }
        return [f.name.replace(/\.html?$/i, ''), f._caseInFile || ''];
      }));
      caseList.push(...items);
      await new Promise(res => setTimeout(res));
    }
    caseList.sort((a, b) => a[0].localeCompare(b[0], undefined, { numeric: true }));

    // Extra / unmatched files
    const extra = [];
    Object.keys(filesByCase).forEach(base => {
      if (!usedKeys.has(base)) Object.values(filesByCase[base]).forEach(f => extra.push(f.name));
    });
    unclassified.forEach(f => extra.push(f.name + ' (unrecognised file name pattern)'));

    Object.assign(state, { wb, sheetName, rows, results, extra, caseList, filter: 'all', search: '' });
    $('searchBox').value = '';

    renderStats();
    renderTable();
    renderExtraFiles();
    renderCaseList();
    $('liveLogPanel').hidden = true;
    $('viewTabs').hidden = false;
    setView('results');
    setStep(3);

    [downloadBtn, errorsCsvBtn, copyErrorsBtn].forEach(b => b.disabled = false);
    updateRunBtn();
    const secs = ((performance.now() - t0) / 1000).toFixed(1);
    const errs = results.filter(r => r.toolStatus === 'Error').length;
    setStatus(`Done in ${secs}s. ${results.length} case(s) checked from sheet "${sheetName}" — ${errs} error(s), ${extra.length} extra file(s).`);
    setTimeout(() => { $('progress').hidden = true; }, 600);
  } catch (err) {
    setStatus('Error finishing QC: ' + err.message, true);
    updateRunBtn();
  }
}

// ================= Core: process one case =================
function parseHtmlFieldsWithFallback(text) {
  const fields = extractHtmlFields(text);
  if (!fields.dtMap['case number'] || fields.activeTab === null) {
    const doc = parseDoc(text);
    if (!fields.title) fields.title = (doc.querySelector('title')?.textContent || '').trim();
    if (!fields.dtMap['case number']) {
      const cn = getDdValueByLabel(doc, 'Case Number');
      if (cn !== null) fields.dtMap['case number'] = cn;
    }
    if (!fields.dtMap['court']) {
      const ct = getDdValueByLabel(doc, 'Court');
      if (ct !== null) fields.dtMap['court'] = ct;
    }
    if (!fields.dtMap['court(s)']) {
      const cts = getDdValueByLabel(doc, 'Court(s)');
      if (cts !== null) fields.dtMap['court(s)'] = cts;
    }
    if (!fields.dtMap['total results']) {
      const tr = getDdValueByLabel(doc, 'Total Results');
      if (tr !== null) fields.dtMap['total results'] = tr;
    }
    if (fields.activeTab === null) fields.activeTab = getActiveTabType(doc);
  }
  return fields;
}

const MIN_FILE_SIZE_KB = { S: 3700, C: 6000, NF: 2100 };

/** Flag files smaller than the minimum expected KB threshold for their suffix. */
function checkFileSize(file, suffix, errors) {
  const minKb = MIN_FILE_SIZE_KB[suffix];
  if (!minKb || !file) return;
  if (file.size < minKb * 1024) {
    const actualKb = Math.floor(file.size / 1024);
    errors.push(`File size too small in ${suffix} file (${actualKb} KB; expected >= ${minKb} KB)`);
  }
}

/** Flag files whose <title> contains the word "Save". */
function checkTitleSaveWord(title, suffix, errors) {
  if (/\bsave\b/i.test(title)) {
    errors.push(`Page title in ${suffix} file contains "Save" (${title})`);
  }
}

async function processCase(caseNumber, matched, expectedCourt = '') {
  if (matched.S && matched.C) {
    const [sText, cText] = await Promise.all([readFileAsText(matched.S), readFileAsText(matched.C)]);
    const sFields = parseHtmlFieldsWithFallback(sText);
    const cFields = parseHtmlFieldsWithFallback(cText);
    const caseInS = normCase(sFields.dtMap['case number']);
    const caseInC = normCase(cFields.dtMap['case number']);
    matched.S._caseInFile = caseInS; matched.C._caseInFile = caseInC;
    const tabS = sFields.activeTab, tabC = cFields.activeTab;

    const errors = [];
    checkFileSize(matched.S, 'S', errors);
    checkFileSize(matched.C, 'C', errors);
    checkTitleSaveWord(sFields.title, 'S', errors);
    checkTitleSaveWord(cFields.title, 'C', errors);
    if (caseInS !== caseNumber) errors.push(`Case number mismatch in S file${caseInS ? ` (found ${caseInS})` : ''}`);
    if (caseInC !== caseNumber) errors.push(`Case number mismatch in C file${caseInC ? ` (found ${caseInC})` : ''}`);
    if (expectedCourt) {
      const courtInS = sFields.dtMap['court'] ?? null;
      const courtInC = cFields.dtMap['court'] ?? null;
      const expCourt = normCourt(expectedCourt);
      if (normCourt(courtInS) !== expCourt) errors.push(`Court mismatch in S file${courtInS ? ` (found ${courtInS})` : ''}`);
      if (normCourt(courtInC) !== expCourt) errors.push(`Court mismatch in C file${courtInC ? ` (found ${courtInC})` : ''}`);
    }
    if (tabS === 'charges' && tabC === 'summary') errors.push('S and C files appear swapped');
    else {
      if (tabS !== 'summary') errors.push('S file is not a Summary page');
      if (tabC !== 'charges') errors.push('C file is not a Charges page');
    }
    return { status: 'Found', toolStatus: errors.length ? 'Error' : 'Clean', remarks: errors.join('; ') };
  }

  if (matched.S || matched.C) {
    return { status: 'Found', toolStatus: 'Error', remarks: matched.S ? 'C file missing' : 'S file missing' };
  }

  if (matched.NF) {
    const nfText = await readFileAsText(matched.NF);
    const nfFields = parseHtmlFieldsWithFallback(nfText);
    const caseInNF = normCase(nfFields.dtMap['case number']);
    const courtInNF = nfFields.dtMap['court(s)'] ?? null;
    matched.NF._caseInFile = caseInNF;
    const errors = [];
    checkFileSize(matched.NF, 'NF', errors);
    checkTitleSaveWord(nfFields.title, 'NF', errors);
    if (caseInNF !== caseNumber) errors.push(`Case number mismatch in NF file${caseInNF ? ` (found ${caseInNF})` : ''}`);
    if (!courtInNF) {
      errors.push('Court(s) missing in NF file (court filter not selected)');
    } else if (expectedCourt && courtInNF.trim().toLowerCase() !== expectedCourt.trim().toLowerCase()) {
      errors.push(`Court mismatch in NF file (found ${courtInNF})`);
    }
    if (!isGenuineNotFoundFast(nfText, nfFields.dtMap)) errors.push('NF file does not confirm zero results');
    return { status: 'Not Found', toolStatus: errors.length ? 'Error' : 'Clean', remarks: errors.join('; ') };
  }

  return { status: 'Not Found', toolStatus: 'Error', remarks: 'No matching files found in folder' };
}

// ================= Render =================
function renderStats() {
  const R = state.results;
  const n = s => R.filter(s).length;
  const clean = n(r => r.toolStatus === 'Clean');
  $('sTotal').textContent = R.length;
  $('sFound').textContent = n(r => r.status === 'Found');
  $('sNotFound').textContent = n(r => r.status === 'Not Found');
  $('sClean').textContent = clean;
  $('sError').textContent = n(r => r.toolStatus === 'Error');
  const rate = R.length ? Math.round((clean / R.length) * 100) : 0;
  $('sRate').textContent = rate + '%';
  $('sRateBar').style.width = rate + '%';
  if ($('pieChart')) {
    const passPct = R.length ? (clean / R.length) * 100 : 0;
    $('pieChart').style.background = `conic-gradient(#22c55e 0% ${passPct}%, #ef4444 ${passPct}% 100%)`;
  }
  $('stats').hidden = !R.length;
  syncFilterUI();
}

function matchesFilter(r) {
  switch (state.filter) {
    case 'clean': return r.toolStatus === 'Clean';
    case 'error': return r.toolStatus === 'Error';
    case 'found': return r.status === 'Found';
    case 'notfound': return r.status === 'Not Found';
    default: return true;
  }
}

function visibleRows() {
  const q = state.search.trim().toLowerCase();
  let list = state.results.filter(r => matchesFilter(r) &&
    (!q || [r.num, r.fileName, r.court, r.caseNumber, r.excelStatus, r.status, r.toolStatus, r.remarks]
      .some(v => (v ?? '').toString().toLowerCase().includes(q))));
  const { key, dir } = state.sort;
  if (key) {
    list = [...list].sort((a, b) =>
      (a[key] ?? '').toString().localeCompare((b[key] ?? '').toString(), undefined, { numeric: true }) * dir);
  }
  return list;
}

function renderTable() {
  const list = visibleRows();
  resultTbody.innerHTML = list.map(r => {
    const fileBtns = ['S', 'C', 'NF'].filter(s => r.files[s])
      .map(s => `<button class="file-btn" data-idx="${r.idx}" data-suf="${s}">${s}</button>`).join('');
    return `<tr class="${r.toolStatus === 'Error' ? 'is-error' : ''}">
      <td>${escapeHtml(r.num)}</td>
      <td>${escapeHtml(r.fileName)}</td>
      <td>${escapeHtml(r.court)}</td>
      <td><b>${escapeHtml(r.caseNumber)}</b></td>
      <td>${escapeHtml(r.excelStatus) || '<span style="color:#a1a1aa">—</span>'}</td>
      <td><span class="tag ${r.status === 'Found' ? 'found' : 'notfound'}">${r.status}</span></td>
      <td><span class="tag ${r.toolStatus === 'Clean' ? 'clean' : 'error'}">${r.toolStatus}</span></td>
      <td class="remarks">${escapeHtml(r.remarks) || '<span style="color:#a1a1aa">—</span>'}</td>
      <td>${fileBtns || '<span style="color:#a1a1aa">—</span>'}</td>
    </tr>`;
  }).join('');
  $('emptyMsg').hidden = list.length > 0;
  $('resultPanel').hidden = !state.results.length;
  $('copyFilteredCasesBtn').disabled = list.length === 0;
  $('tableFoot').textContent = `Showing ${list.length} of ${state.results.length} case(s)`;

  document.querySelectorAll('th[data-sort]').forEach(th => {
    th.classList.remove('asc', 'desc');
    if (th.dataset.sort === state.sort.key) th.classList.add(state.sort.dir === 1 ? 'asc' : 'desc');
  });
}

function renderExtraFiles() {
  const list = $('extraList');
  list.innerHTML = '';
  state.extra.forEach(name => {
    const li = document.createElement('li');
    li.textContent = name;
    list.appendChild(li);
  });
  $('extraCount').textContent = state.extra.length;
  $('extraPanel').hidden = !state.extra.length;
}

function syncFilterUI() {
  document.querySelectorAll('#chips button').forEach(b => b.classList.toggle('active', b.dataset.filter === state.filter));
  document.querySelectorAll('.stat[data-filter]').forEach(b =>
    b.classList.toggle('active', state.filter !== 'all' && b.dataset.filter === state.filter));
}

function setFilter(f) {
  state.filter = f;
  syncFilterUI();
  renderTable();
}

// ================= Case Numbers tab =================
function caseListText() {
  return (state.caseList || []).map(([name, cn]) => `${name} : ${cn || '(not found)'}`).join('\n');
}
function renderCaseList() {
  $('caseBox').textContent = caseListText();
  $('caseCount').textContent = (state.caseList || []).length;
}
function setView(v) {
  $('resultsView').hidden = v !== 'results';
  $('casesView').hidden = v !== 'cases';
  document.querySelectorAll('#viewTabs button').forEach(b => b.classList.toggle('active', b.dataset.view === v));
}
$('viewTabs').addEventListener('click', e => { if (e.target.dataset.view) setView(e.target.dataset.view); });
$('copyCasesBtn').addEventListener('click', async () => {
  try { await navigator.clipboard.writeText(caseListText()); toast('Case numbers copied'); }
  catch { toast('Clipboard not available in this browser'); }
});

// ================= Preview modal =================
async function openPreview(idx, suffix) {
  const r = state.results[idx];
  if (!r) return;
  $('previewTitle').textContent = `${r.caseNumber} — ${r.files[suffix].name}`;
  $('previewTabs').innerHTML = ['S', 'C', 'NF'].filter(s => r.files[s])
    .map(s => `<button data-idx="${idx}" data-suf="${s}" class="${s === suffix ? 'active' : ''}">${s}</button>`).join('');
  $('previewFrame').srcdoc = await readFileAsText(r.files[suffix]);
  $('previewModal').hidden = false;
}
function closePreview() {
  $('previewModal').hidden = true;
  $('previewFrame').srcdoc = '';
}

// ================= Exports =================
function downloadResultExcel() {
  if (!state.rows) return;
  const wb = state.wb;
  const setSheet = (name, ws) => {
    if (wb.Sheets[name]) wb.SheetNames.splice(wb.SheetNames.indexOf(name), 1);
    wb.Sheets[name] = ws;
    wb.SheetNames.push(name);
  };

  // Data sheet (kept in its original position)
  const dataWs = XLSX.utils.aoa_to_sheet(state.rows);
  dataWs['!cols'] = state.rows[0].map((_, c) => ({
    wch: Math.min(60, Math.max(10, ...state.rows.slice(0, 200).map(r => (r[c] ?? '').toString().length + 2)))
  }));
  dataWs['!autofilter'] = { ref: dataWs['!ref'] };
  wb.Sheets[state.sheetName] = dataWs;

  // Summary sheet
  const R = state.results;
  const cnt = f => R.filter(f).length;
  const summary = [
    ['QC Summary'],
    ['Generated', new Date().toLocaleString()],
    ['Excel file', state.excelFile.name],
    ['Data sheet', state.sheetName],
    [],
    ['Total cases', R.length],
    ['Found', cnt(r => r.status === 'Found')],
    ['Not Found', cnt(r => r.status === 'Not Found')],
    ['Clean', cnt(r => r.toolStatus === 'Clean')],
    ['Errors', cnt(r => r.toolStatus === 'Error')],
    ['Extra files in folder', state.extra.length]
  ];
  const sumWs = XLSX.utils.aoa_to_sheet(summary);
  sumWs['!cols'] = [{ wch: 24 }, { wch: 40 }];
  setSheet('QC Summary', sumWs);

  // Errors sheet
  const errRows = [['Excel Row', '#', 'Offline Filename', 'Court', 'Case Number', 'Status', 'Remarks']];
  R.filter(r => r.toolStatus === 'Error')
    .forEach(r => errRows.push([r.excelRow, r.num, r.fileName, r.court, r.caseNumber, r.status, r.remarks]));
  const errWs = XLSX.utils.aoa_to_sheet(errRows);
  errWs['!cols'] = [{ wch: 10 }, { wch: 6 }, { wch: 30 }, { wch: 20 }, { wch: 20 }, { wch: 12 }, { wch: 70 }];
  setSheet('QC Errors', errWs);

  // Extra files sheet
  const exWs = XLSX.utils.aoa_to_sheet([['Extra / Unmatched Files'], ...state.extra.map(n => [n])]);
  exWs['!cols'] = [{ wch: 60 }];
  setSheet('Extra Files', exWs);

  // Case Numbers sheet: filename -> case number
  const cnWs = XLSX.utils.aoa_to_sheet([['File Name', 'Case Number'], ...(state.caseList || [])]);
  cnWs['!cols'] = [{ wch: 40 }, { wch: 26 }];
  if (cnWs['!ref']) cnWs['!autofilter'] = { ref: cnWs['!ref'] };
  setSheet('Case Numbers', cnWs);

  const base = state.excelFile.name.replace(/\.xlsx?$/i, '');
  XLSX.writeFile(wb, `${base}_QC_Result.xlsx`);
  toast('Result Excel downloaded');
}

function errorRows() { return state.results.filter(r => r.toolStatus === 'Error'); }

function exportErrorsCsv() {
  const errs = errorRows();
  if (!errs.length) { toast('No errors to export 🎉'); return; }
  const q = v => `"${(v ?? '').toString().replace(/"/g, '""')}"`;
  const lines = [['Excel Row', '#', 'Offline Filename', 'Court', 'Case Number', 'Status', 'Remarks'].map(q).join(',')];
  errs.forEach(r => lines.push([r.excelRow, r.num, r.fileName, r.court, r.caseNumber, r.status, r.remarks].map(q).join(',')));
  const blob = new Blob(['﻿' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = 'QC_Errors.csv';
  a.click();
  URL.revokeObjectURL(a.href);
  toast(`${errs.length} error row(s) exported`);
}

async function copyErrors() {
  const errs = errorRows();
  if (!errs.length) { toast('No errors to copy 🎉'); return; }
  const text = ['Case Number\tStatus\tRemarks', ...errs.map(r => `${r.caseNumber}\t${r.status}\t${r.remarks}`)].join('\n');
  try {
    await navigator.clipboard.writeText(text);
    toast(`${errs.length} error row(s) copied — paste into Excel`);
  } catch {
    toast('Clipboard not available in this browser');
  }
}

async function copyFilteredCaseNumbers() {
  const cases = visibleRows().map(r => r.caseNumber).filter(Boolean);
  if (!cases.length) { toast('No case numbers to copy'); return; }
  try {
    await navigator.clipboard.writeText(cases.join('\n'));
    toast(`${cases.length} case number(s) copied`);
  } catch {
    toast('Clipboard not available in this browser');
  }
}

// ================= Reset =================
function resetAll() {
  Object.assign(state, { excelFile: null, htmlFiles: [], wb: null, sheetName: null, rows: null, results: [], extra: [], filter: 'all', search: '', sort: { key: null, dir: 1 } });
  excelInput.value = '';
  folderInput.value = '';
  $('excelInfo').textContent = 'Drop .xlsx here or click to browse';
  $('folderInfo').textContent = 'Drop a folder here or click to browse';
  $('excelInfo').classList.add('hidden');
  $('folderInfo').classList.add('hidden');
  $('excelDrop').classList.remove('ready');
  $('folderDrop').classList.remove('ready');
  if ($('ringFill')) $('ringFill').style.strokeDashoffset = RING_CIRCUMFERENCE;
  if ($('ringPercent')) $('ringPercent').textContent = '0%';
  if ($('progressText')) $('progressText').textContent = '0 / 0';
  $('searchBox').value = '';
  ['stats', 'resultPanel', 'extraPanel', 'progress', 'viewTabs', 'preStats', 'liveLogPanel'].forEach(id => $(id).hidden = true);
  $('liveLog').innerHTML = '';
  setStep(1);
  state.caseList = [];
  setView('results');
  [downloadBtn, errorsCsvBtn, copyErrorsBtn].forEach(b => b.disabled = true);
  updateRunBtn();
  setStatus('');
  toast('Reset done');
}

// ================= Events =================
runBtn.addEventListener('click', runQC);
downloadBtn.addEventListener('click', downloadResultExcel);
errorsCsvBtn.addEventListener('click', exportErrorsCsv);
copyErrorsBtn.addEventListener('click', copyErrors);
$('copyFilteredCasesBtn').addEventListener('click', copyFilteredCaseNumbers);
$('resetBtn').addEventListener('click', resetAll);
$('nextBtn').addEventListener('click', () => { setStep(2); runQC(); });
$('backBtn').addEventListener('click', () => setStep(1));
$('backToStep1Btn').addEventListener('click', () => setStep(1));

$('searchBox').addEventListener('input', e => { state.search = e.target.value; renderTable(); });
$('chips').addEventListener('click', e => { if (e.target.dataset.filter) setFilter(e.target.dataset.filter); });
document.querySelectorAll('.stat[data-filter]').forEach(b =>
  b.addEventListener('click', () => setFilter(state.filter === b.dataset.filter ? 'all' : b.dataset.filter)));

document.querySelector('#resultTable thead').addEventListener('click', e => {
  const key = e.target.dataset.sort;
  if (!key) return;
  state.sort = { key, dir: state.sort.key === key ? -state.sort.dir : 1 };
  renderTable();
});

resultTbody.addEventListener('click', e => {
  const b = e.target.closest('.file-btn');
  if (b) openPreview(+b.dataset.idx, b.dataset.suf);
});
$('previewTabs').addEventListener('click', e => {
  if (e.target.dataset.suf) openPreview(+e.target.dataset.idx, e.target.dataset.suf);
});
$('closePreview').addEventListener('click', closePreview);
$('previewModal').addEventListener('click', e => { if (e.target.id === 'previewModal') closePreview(); });

document.addEventListener('keydown', e => {
  if (e.key === 'Escape' && !$('previewModal').hidden) closePreview();
  if ((e.ctrlKey || e.metaKey) && e.key === 'Enter' && !runBtn.disabled) runQC();
  if (e.key === '/' && document.activeElement.tagName !== 'INPUT' && state.results.length) {
    e.preventDefault();
    $('searchBox').focus();
  }
});
