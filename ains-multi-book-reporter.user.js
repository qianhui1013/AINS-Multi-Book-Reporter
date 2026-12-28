// ==UserScript==
// @name         AINS Multi-Book Reporter
// @namespace    cheetong.ains.batchassistant
// @version      0.5.5
// @author       Qian Hui
// @description  Batch submit multiple reading reports for one student.
// @homepageURL  https://github.com/qianhui1013/AINS-Multi-Book-Reporter
// @supportURL   https://github.com/qianhui1013/AINS-Multi-Book-Reporter/issues
// @updateURL    https://raw.githubusercontent.com/qianhui1013/AINS-Multi-Book-Reporter/main/ains-multi-book-reporter.user.js
// @downloadURL  https://raw.githubusercontent.com/qianhui1013/AINS-Multi-Book-Reporter/main/ains-multi-book-reporter.user.js
// @match        https://ains.moe.gov.my/web/*
// @grant        none
// @require      https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js
// @run-at       document-idle
// ==/UserScript==

(() => {
  'use strict';

  const VERSION = '0.5.5';
  const FLOATING_BOTTOM = 190; // Keep clear vertical separation above AINS Whole Class Reporter.

  const STATE_KEY = 'ains_batch_assistant_v051_state';
  const DATA_KEY = 'ains_batch_assistant_v051_records';
  const PANEL_ID = 'ains-multi-book-reporter-v055';
  const sleep = ms => new Promise(resolve => setTimeout(resolve, ms));

  const readState = () => {
    try { return JSON.parse(localStorage.getItem(STATE_KEY) || '{}'); }
    catch (_) { return {}; }
  };
  const saveState = patch => {
    const next = { ...readState(), ...patch };
    localStorage.setItem(STATE_KEY, JSON.stringify(next));
    return next;
  };
  const readRecords = () => {
    try { return JSON.parse(localStorage.getItem(DATA_KEY) || '[]'); }
    catch (_) { return []; }
  };
  const visible = el => !!el && el.getClientRects().length > 0 &&
    getComputedStyle(el).display !== 'none' &&
    getComputedStyle(el).visibility !== 'hidden';

  function status(message) {
    const el = document.querySelector('#aba-status');
    if (el) el.textContent = message;
    saveState({ status: message });
    renderSummary();
  }
  function progress(value) {
    const el = document.querySelector('#aba-progress-fill');
    if (el) el.style.width = `${Math.max(0, Math.min(100, value))}%`;
  }
  function renderSummary() {
    const s = readState();
    const records = readRecords();
    const box = document.querySelector('#aba-summary');
    if (!box) return;
    const i = Number(s.index || 0);
    const done = (s.results || []).filter(x => x.status === 'success').length;
    const failed = (s.results || []).filter(x => x.status === 'failed').length;
    const current = records[i];
    box.textContent = [
      `Total records: ${records.length}`,
      `Successful: ${done}    Failed: ${failed}`,
      current ? `Current: ${Math.min(i + 1, records.length)} / ${records.length} — ${current.tajuk}` : 'Current: No pending records',
      `Latest status: ${s.status || 'Waiting for action'}`
    ].join('\n');
    progress(records.length ? (done / records.length) * 100 : 0);
  }

  function makePanel() {
    if (document.getElementById(PANEL_ID)) return;

    const panel = document.createElement('div');
    panel.id = PANEL_ID;
    panel.classList.add('aba-collapsed');
    panel.innerHTML = `
      <button type="button" class="aba-launcher" id="aba-launcher"
        aria-label="Open AINS Multi-Book Reporter" title="AINS Multi-Book Reporter">
        <span class="aba-book-icon" aria-hidden="true">📚</span>
        <span class="aba-launcher-label">AINS Multi-Book Reporter</span>
      </button>
      <div class="aba-window">
        <div class="aba-head">
          <div class="aba-brand">
            <div class="aba-title">📚 AINS Multi-Book Reporter <span id="aba-version"></span></div>
            <div class="aba-description">Batch submit multiple reading reports for one student.</div>
            <div class="aba-author">Developed by Qian Hui</div>
          </div>
          <button type="button" id="aba-min" aria-label="Minimise panel" title="Minimise">−</button>
        </div>
        <div class="aba-body">
          <input id="aba-file" type="file" accept=".xlsx,.xls">
          <div class="aba-actions">
            <button type="button" id="aba-import">Import Excel</button>
            <button type="button" id="aba-start">Start</button>
            <button type="button" id="aba-stop">Stop</button>
            <button type="button" id="aba-reset">Reset Progress</button>
          </div>
          <pre id="aba-summary">No Excel file imported.</pre>
          <div class="aba-progress"><div id="aba-progress-fill"></div></div>
          <div id="aba-status">Waiting for import.</div>
          <div class="aba-log-title">Processing Log</div>
          <pre id="aba-log">No processing records yet.</pre>
        </div>
      </div>`;

    const css = document.createElement('style');
    css.textContent = `
      #${PANEL_ID} {
        position: fixed; right: 18px; bottom: ${FLOATING_BOTTOM}px;
        width: 410px; max-width: calc(100vw - 28px);
        z-index: 2147483647; color: #173b2b; font: 14px Arial, sans-serif;
      }
      #${PANEL_ID} .aba-launcher {
        display: none; margin-left: auto; width: 280px; height: 58px;
        box-sizing: border-box; border: 2px solid #65bd75; border-radius: 30px;
        background: #90EE90; color: #174b2c;
        box-shadow: 0 5px 18px #0003; cursor: pointer;
        align-items: center; justify-content: center; gap: 12px;
        padding: 0 18px; font: 700 14px Arial, sans-serif;
        white-space: nowrap;
      }
      #${PANEL_ID} .aba-book-icon { font-size: 24px; line-height: 1; flex: 0 0 auto; }
      #${PANEL_ID} .aba-launcher-label {
        font: 700 14px Arial, sans-serif; line-height: 1;
      }
      #${PANEL_ID} .aba-window {
        display: block; overflow: hidden; background: #fff;
        border: 1px solid #b8d9bf; border-radius: 16px; box-shadow: 0 8px 30px #0003;
      }
      #${PANEL_ID}.aba-collapsed .aba-launcher { display: flex; }
      #${PANEL_ID}.aba-collapsed .aba-window { display: none; }
      #${PANEL_ID} .aba-head {
        background: #90EE90; color: #173b2b; padding: 15px 16px;
        display: flex; justify-content: space-between; align-items: flex-start;
        gap: 12px; border-bottom: 1px solid #c4e8ca;
      }
      #${PANEL_ID} .aba-brand { min-width: 0; }
      #${PANEL_ID} .aba-title { font-size: 17px; font-weight: 700; line-height: 1.35; }
      #${PANEL_ID} .aba-description { margin-top: 7px; color: #28583a; font-size: 12px; line-height: 1.45; }
      #${PANEL_ID} .aba-author { margin-top: 5px; color: #28583a; font-size: 12px; font-weight: 700; }
      #${PANEL_ID} .aba-head button {
        flex: 0 0 32px; width: 32px; height: 32px; border: 0;
        border-radius: 50%; background: #e8f9eb; color: #174b2c;
        font-size: 21px; cursor: pointer;
      }
      #${PANEL_ID} .aba-body { padding: 14px; max-height: 68vh; overflow: auto; }
      #${PANEL_ID} input[type=file] { width: 100%; font-size: 12px; margin: 3px 0 12px; }
      #${PANEL_ID} .aba-actions { display: flex; gap: 7px; flex-wrap: wrap; }
      #${PANEL_ID} button:not(.aba-launcher) {
        border: 0; border-radius: 8px; padding: 9px 11px;
        background: #278b48; color: #fff; font-weight: 600; cursor: pointer;
      }
      #${PANEL_ID} #aba-stop { background: #c83c3c; }
      #${PANEL_ID} #aba-reset { background: #748078; }
      #${PANEL_ID} pre {
        white-space: pre-wrap; overflow-wrap: anywhere; background: #f0f8f1;
        color: #203c2b; border-radius: 9px; padding: 10px; margin: 12px 0 0;
        font: 12px/1.55 Arial, sans-serif;
      }
      #${PANEL_ID} .aba-progress { height: 7px; background: #e7eee8; border-radius: 8px; margin-top: 12px; overflow: hidden; }
      #${PANEL_ID} #aba-progress-fill { height: 100%; width: 0; background: #42a85d; transition: width .2s; }
      #${PANEL_ID} #aba-status { margin-top: 9px; font-size: 12px; line-height: 1.5; color: #28583a; }
      #${PANEL_ID} .aba-log-title { font-weight: 700; margin-top: 13px; color: #1f6537; }
      #${PANEL_ID} #aba-log { max-height: 150px; overflow: auto; }
      @media (max-width: 480px) { #${PANEL_ID} { right: 10px; bottom: ${FLOATING_BOTTOM}px; } #${PANEL_ID} .aba-launcher { width: min(280px, calc(100vw - 28px)); } }
    `;
    document.head.appendChild(css);
    document.body.appendChild(panel);

    panel.querySelector('#aba-version').textContent = `v${VERSION}`;

    const collapse = () => panel.classList.add('aba-collapsed');
    const expand = () => panel.classList.remove('aba-collapsed');
    panel.querySelector('#aba-launcher').addEventListener('click', expand);
    panel.querySelector('#aba-min').addEventListener('click', collapse);
    panel.querySelector('#aba-import').onclick = () => panel.querySelector('#aba-file').click();
    panel.querySelector('#aba-file').addEventListener('change', importExcel);
    panel.querySelector('#aba-start').onclick = start;
    panel.querySelector('#aba-stop').onclick = () => {
      saveState({ running: false });
      status('Stopped. The automation will not continue to the next record.');
    };
    panel.querySelector('#aba-reset').onclick = resetProgress;

    renderSummary();
    renderLog();
    const s = readState();
    if (s.status) status('Previous progress restored.');
  }

  function renderLog() {
    const el = document.querySelector('#aba-log');
    if (!el) return;
    const results = readState().results || [];
    el.textContent = results.length
      ? results.map(r => `${r.status === 'success' ? '✓' : r.status === 'failed' ? '✗' : '…'} ${r.id} — ${r.title}${r.reason ? `（${r.reason}）` : ''}`).join('\n')
      : 'No processing records yet';
  }

  function resetProgress() {
    const s = readState();
    if (s.running) return status('Please click Stop before resetting progress.');
    const records = readRecords();
    if (!records.length) return status('No Excel file has been imported.');
    saveState({
      running: false, index: 0, phase: 'idle',
      results: records.map(r => ({ id: r.id, title: r.tajuk, status: 'pending' })),
      status: 'Progress has been reset.'
    });
    renderSummary();
    renderLog();
    status('Progress reset. You can start again from the first record.');
  }

  const norm = x => String(x ?? '').trim().toUpperCase().replace(/[\s-]+/g, '_');
  function getCell(row, keys) {
    const candidates = Array.isArray(keys) ? keys : [keys];
    const headers = Object.keys(row).map(original => ({ original, normalized: norm(original) }));
    for (const candidate of candidates) {
      const match = headers.find(h => h.normalized === norm(candidate));
      if (match) return row[match.original];
    }
    return '';
  }
  const str = x => x == null ? '' : String(x).trim();

  function category(x) {
    const v = str(x).toLowerCase();
    if (['fiksyen', 'fiction'].includes(v)) return 'fiction';
    if (['bukan fiksyen', 'bukan_fiksyen', 'nonfiction', 'non-fiction'].includes(v)) return 'nonFiction';
    return v;
  }
  function jenis(x) {
    const v = str(x).toLowerCase();
    if (['fizikal', 'physical'].includes(v)) return 'physical';
    if (['e-buku', 'e buku', 'ebook', 'e-book'].includes(v)) return 'ebook';
    return v;
  }
  function bahasa(x) {
    const v = str(x).toLowerCase();
    if (['bahasa melayu', 'melayu', 'my'].includes(v)) return 'my';
    if (['english', 'inggeris', 'en'].includes(v)) return 'en';
    if (['lain-lain', 'lain lain', 'others', 'other'].includes(v)) return 'others';
    return v;
  }

  function mapRow(row, index) {
    return {
      id: str(getCell(row, 'ID')) || `AUTO-${String(index + 1).padStart(3, '0')}`,
      tajuk: str(getCell(row, 'TAJUK')),
      tahun: str(getCell(row, 'TAHUN_TERBITAN')),
      penulis: str(getCell(row, 'PENULIS')),
      isbn: str(getCell(row, 'ISBN')),
      mukasurat: str(getCell(row, ['BILANGAN_MUKA_SURAT', 'MUKA_SURAT', 'MUKASURAT'])),
      penerbit: str(getCell(row, 'PENERBIT')),
      pautan: str(getCell(row, ['PAUTAN', 'PAUTAN_LAMAN_WEB', 'URL'])),
      kategori: category(getCell(row, 'KATEGORI')),
      jenis: jenis(getCell(row, ['JENIS_BAHAN', 'JENIS'])),
      bahasa: bahasa(getCell(row, 'BAHASA')),
      penilaian: Math.max(1, Math.min(5, parseInt(getCell(row, 'PENILAIAN'), 10) || 3)),
      rumusan: str(getCell(row, 'RUMUSAN')),
      pengajaran: str(getCell(row, 'PENGAJARAN'))
    };
  }

  function preview(records, sheetName) {
    const first = records[0];
    return `Import successful\nWorksheet: ${sheetName}\nRecords: ${records.length}\nFirst record: ${first.tajuk}\nCategory: ${first.kategori}; Type: ${first.jenis}; Language: ${first.bahasa}\nRating: ${first.penilaian}`;
  }

  async function importExcel(e) {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      if (readState().running) throw new Error('Automation is running. Please click Stop first.');
      status('Reading Excel file...');
      const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' });
      const sheetName = wb.SheetNames.includes('Reading_Reports') ? 'Reading_Reports' : wb.SheetNames[0];
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { defval: '' });
      if (!rows.length) throw new Error('The worksheet contains no data.');
      const records = rows.map((row, i) => mapRow(row, i));
      const required = ['tajuk','tahun','penulis','mukasurat','penerbit','kategori','jenis','bahasa','rumusan','pengajaran'];
      const errors = [];
      records.forEach((r, i) => {
        const missing = required.filter(k => !r[k]);
        if (missing.length) errors.push(`Row ${i + 2} (${r.tajuk || r.id}) is missing required fields: ${missing.join(', ')}`);
      });
      if (errors.length) throw new Error(errors.slice(0, 8).join('\n') + (errors.length > 8 ? `\nAnd ${errors.length - 8} more row(s) contain errors.` : ''));
      localStorage.setItem(DATA_KEY, JSON.stringify(records));
      saveState({
        running: false, index: 0, phase: 'idle', results: records.map(r => ({
          id: r.id, title: r.tajuk, status: 'pending'
        })), status: `Excel import successful: ${records.length} record(s) loaded.`
      });
      renderSummary();
      renderLog();
      status(`Import successful: ${file.name} | Worksheet: ${sheetName} | Reports: ${records.length}.`);
      const summary = document.querySelector('#aba-summary');
      if (summary) summary.textContent = preview(records, sheetName) + `\n\n${summary.textContent}`;
    } catch (err) {
      status('Import failed: ' + (err?.message || err));
    } finally {
      e.target.value = '';
    }
  }

  function ensureRunning() {
    if (!readState().running) throw new Error('Automation has been stopped.');
  }
  async function waitFor(fn, label, timeout = 25000) {
    const startAt = Date.now();
    while (Date.now() - startAt < timeout) {
      ensureRunning();
      const found = fn();
      if (found) return found;
      await sleep(250);
    }
    throw new Error(`Timed out while waiting for: ${label}`);
  }

  async function selectValue(name, value, label) {
    const el = await waitFor(() => {
      const x = document.querySelector(`#wizForm select[name="${name}"]`);
      return visible(x) ? x : null;
    }, label);
    if (![...el.options].some(o => o.value === value))
      throw new Error(`${label} has no matching option: ${value}`);
    // Keep the proven Firefox/AINS approach: direct assignment only.
    // Do not dispatch input/change events; AINS resets these selects on synthetic events.
    el.value = value;
    await sleep(1100);
    const selectedText = el.options[el.selectedIndex]?.textContent?.trim() || '';
    if (el.value !== value) {
      throw new Error(`${label} selection failed (target: ${value}; current: ${el.value || 'blank'}; displayed: ${selectedText}).`);
    }
  }

  async function fill(name, value, label, required = true) {
    if (!value && !required) return;
    const el = await waitFor(() => {
      const x = document.querySelector(`#wizForm [name="${name}"]`);
      return visible(x) ? x : null;
    }, label);
    el.value = String(value);
    await sleep(500);
    if (String(el.value) !== String(value))
      throw new Error(`${label} could not be filled (target: ${String(value)}; current: ${String(el.value || 'blank')}).`);
  }

  async function next() {
    const button = await waitFor(() => {
      const x = document.querySelector('#wizNext');
      return visible(x) && !x.disabled ? x : null;
    },  'Next');
    button.click();
  }

  async function step1(d) {
    status(`Step 1/4: ${d.tajuk} — Selecting category, material type and language...`);
    await selectValue('kategori', d.kategori,  'Category');
    await selectValue('jenis', d.jenis,  'Material Type');
    await selectValue('bahasa', d.bahasa,  'Language');
    await next();
    await waitFor(() => {
      const x = document.querySelector('#wizForm input[name="tajuk"]');
      return visible(x) ? x : null;
    }, 'Step 2');
  }

  async function step2(d) {
    status(`Step 2/4: ${d.tajuk} — Filling in book details...`);
    await fill('tajuk', d.tajuk, 'Tajuk');
    await fill('tahun', d.tahun,  'Publication Year');
    await fill('penulis', d.penulis,  'Author');
    await fill('isbn', d.isbn, 'ISBN', false);
    await fill('mukasurat', d.mukasurat,  'Number of Pages');
    await fill('penerbit', d.penerbit,  'Publisher');
    await fill('pautan', d.pautan,  'Website Link', false);
    await next();
    await waitFor(() => {
      const x = document.querySelector('#wizRating');
      return visible(x) ? x : null;
    }, 'Step 3');
  }

  async function step3(d) {
    status(`Step 3/4: ${d.tajuk} — Selecting ${d.penilaian} stars and entering the reading reflection...`);
    const star = await waitFor(() => {
      const x = document.querySelector(`#wizRating button[data-star="${d.penilaian}"]`);
      return visible(x) ? x : null;
    }, `${d.penilaian} stars`);
    star.click();
    await sleep(350);
    const hidden = document.querySelector('#wizStars');
    if (!hidden || String(hidden.value) !== String(d.penilaian))
      throw new Error('The star rating could not be confirmed.');
    await fill('rumusan', d.rumusan, 'Rumusan');
    await fill('pengajaran', d.pengajaran, 'Pengajaran');
    await next();
    await waitFor(() => {
      const x = document.querySelector('#wizConfirm');
      return visible(x) ? x : null;
    }, 'Step 4');
  }

  function successPage() {
    const text = (document.body.innerText || '').toLowerCase();
    return text.includes('rekod dihantar') ||
      text.includes('rekod anda telah dihantar') ||
      text.includes('menunggu pengesahan guru');
  }

  function normalizedText(el) {
    return String(el?.innerText || el?.value || el?.textContent || '')
      .replace(/\s+/g, ' ').trim().toLowerCase();
  }

  function findTambahLagiButton() {
    const candidates = [...document.querySelectorAll('button, a, input[type="button"], input[type="submit"], [role="button"]')];
    return candidates.find(el => visible(el) && normalizedText(el).includes('tambah rekod lagi')) || null;
  }

  function isHomeMenu() {
    // AINS keeps the top navigation tiles visible even while the wizard is open.
    // Therefore, menu text alone is NOT enough to identify the home page.
    // If any real wizard step is visible, this is a record-entry page, not home.
    const wizardSelectors = [
      '#wizForm select[name="kategori"]',
      '#wizForm input[name="tajuk"]',
      '#wizRating',
      '#wizConfirm',
      '#wizSubmit'
    ];
    const wizardIsVisible = wizardSelectors.some(selector =>
      visible(document.querySelector(selector))
    );
    if (wizardIsVisible) return false;

    // Do not mistake the submission confirmation screen for the home menu.
    if (successPage()) return false;

    const text = (document.body.innerText || '').toLowerCase();
    return text.includes('menu utama') &&
      text.includes('tambah rekod bacaan baru');
  }

  function findNewRecordButton() {
    // The home-page tile says "Tambah Rekod Bacaan Baru". Find its clickable
    // ancestor instead of the separate floating "Tambah Rekod Bacaan" shortcut.
    const nodes = [...document.querySelectorAll('body *')].filter(el =>
      visible(el) && normalizedText(el) === 'tambah rekod bacaan baru'
    );
    for (const node of nodes) {
      let el = node;
      for (let depth = 0; depth < 6 && el; depth++, el = el.parentElement) {
        const tag = el.tagName?.toLowerCase();
        const role = el.getAttribute?.('role');
        const clickable = ['a', 'button'].includes(tag) ||
          role === 'button' || el.hasAttribute?.('onclick') ||
          (getComputedStyle(el).cursor === 'pointer');
        if (clickable && visible(el)) return el;
      }
    }
    // Fallback: a clickable card may contain extra text/icon elements.
    return [...document.querySelectorAll('a, button, [role="button"], [onclick]')]
      .find(el => visible(el) && normalizedText(el).includes('tambah rekod bacaan baru')) || null;
  }

  function wizardStepVisible() {
    return [
      '#wizForm select[name="kategori"]',
      '#wizForm input[name="tajuk"]',
      '#wizRating',
      '#wizConfirm',
      '#wizSubmit'
    ].some(selector => visible(document.querySelector(selector)));
  }

  async function waitCooldownAndOpenNext() {
    ensureRunning();
    let s = readState();
    if (!s.cooldownUntil) {
      s = saveState({ cooldownUntil: Date.now() + 180000, phase: 'cooldown' });
    }

    // AINS may already have opened the next wizard (for example after a
    // navigation/reload or if the user clicked the tile manually). In that
    // case, do NOT wait for Menu Utama and do NOT click the tile a second time.
    const wizardAlreadyOpen = wizardStepVisible();

    if (!wizardAlreadyOpen && !isHomeMenu()) {
      status('Waiting for the AINS dashboard. If the next form is already open, processing will resume there...');
      await waitFor(() => isHomeMenu() || wizardStepVisible(),
        'AINS dashboard or new reading report form', 45000);
    }

    while (Date.now() < Number(readState().cooldownUntil || 0)) {
      ensureRunning();
      const remaining = Math.ceil((Number(readState().cooldownUntil) - Date.now()) / 1000);
      const where = wizardStepVisible() ? 'Next report form is open' : 'Returned to dashboard';
      status(`${where}. AINS limits new submissions. Cooldown remaining: ${Math.floor(remaining / 60)} min ${remaining % 60} sec...`);
      await sleep(1000);
    }

    ensureRunning();

    // If the wizard is already visible after the cooldown, resume it in place.
    if (wizardStepVisible()) {
      saveState({ phase: 'processing', cooldownUntil: null });
      status('Cooldown complete. A new reading report form is already open; continuing now.');
      await processCurrentRecord();
      return;
    }

    status('Cooldown complete. Opening Tambah Rekod Bacaan Baru...');
    const newButton = await waitFor(findNewRecordButton, 'Tambah Rekod Bacaan Baru', 30000);
    newButton.click();

    await waitFor(wizardStepVisible, 'new reading report form', 30000);

    saveState({ phase: 'processing', cooldownUntil: null });
    status('The new reading report form is open. Starting the next report.');
    await processCurrentRecord();
  }

  async function handleSuccess() {
    const s = readState();
    const records = readRecords();
    const index = Number(s.index || 0);
    if (s.phase !== 'submitting') {
      status("A submission success page was detected, but the saved state was not 'submitting'. Automation paused to prevent duplicates. Please verify manually.");
      saveState({ running: false });
      return;
    }

    const results = [...(s.results || [])];
    if (results[index]) results[index] = { ...results[index], status: 'success', reason: '' };
    const nextIndex = index + 1;
    saveState({
      index: nextIndex,
      results,
      phase: nextIndex < records.length ? 'opening-next' : 'finished',
      running: nextIndex < records.length
    });
    renderLog();
    renderSummary();

    if (nextIndex >= records.length) {
      saveState({ running: false, phase: 'finished' });
      progress(100);
      status(`Completed! ${records.length} reading report(s) have been submitted.`);
      return;
    }

    // AINS returns to Menu Utama after "Tambah Rekod Lagi".
    // Start a conservative 3-minute cooldown before navigating away.
    saveState({
      phase: 'cooldown',
      running: true,
      cooldownUntil: Date.now() + 180000
    });
    status(`Record ${index + 1} / ${records.length} submitted successfully. Clicking Tambah Rekod Lagi; after returning to the dashboard, the script will wait 3 minutes before opening the next report.`);
    const addButton = await waitFor(findTambahLagiButton, 'Tambah Rekod Lagi');
    ensureRunning();
    addButton.click();

    // Navigation may reload the page. State is persisted so the userscript
    // resumes the cooldown on the AINS main menu.
    await waitFor(isHomeMenu, 'AINS dashboard (Menu Utama)', 45000);
    await waitCooldownAndOpenNext();
  }

  async function step4() {
    const records = readRecords();
    const s = readState();
    const d = records[Number(s.index || 0)];
    status(`Step 4/4: ${d?.tajuk || 'current record'} — Confirming the details and submitting...`);
    const checkbox = await waitFor(() => {
      const x = document.querySelector('#wizConfirm');
      return visible(x) ? x : null;
    }, 'confirmation checkbox');
    if (!checkbox.checked) checkbox.click();
    await sleep(250);
    if (!checkbox.checked) throw new Error('The confirmation checkbox could not be selected.');

    const submit = await waitFor(() => {
      const x = document.querySelector('#wizSubmit');
      return visible(x) && !x.disabled ? x : null;
    }, 'Hantar Rekod');

    // Persist this state before clicking. If AINS reloads, the next page can
    // identify the success screen and advance without submitting the same row again.
    saveState({ phase: 'submitting', running: true });
    status(`Submitting: ${d?.tajuk || ''}...`);
    submit.click();

    const startAt = Date.now();
    while (Date.now() - startAt < 30000) {
      if (successPage()) {
        await handleSuccess();
        return;
      }
      await sleep(300);
    }

    // Never automatically retry an uncertain submission; that could create duplicates.
    saveState({ running: false, phase: 'uncertain' });
    status('Hantar Rekod was clicked, but success could not be confirmed within 30 seconds. Automation paused to prevent duplicate submission. Please check the AINS page.');
  }

  async function processCurrentRecord() {
    ensureRunning();
    const records = readRecords();
    const s = readState();
    const index = Number(s.index || 0);
    const d = records[index];
    if (!d) {
      saveState({ running: false, phase: 'finished' });
      status('No records remain to be processed.');
      return;
    }

    if (s.phase === 'submitting') {
      // A reload while submitting must not re-run the form. Only the success
      // page is allowed to mark it complete; otherwise ask for manual checking.
      if (successPage()) return handleSuccess();
      saveState({ running: false, phase: 'uncertain' });
      status('The previous record is awaiting submission confirmation, but the current page is not the success page. Automation paused to prevent duplicate submission. Please check manually.');
      return;
    }

    const confirm = document.querySelector('#wizConfirm');
    const rating = document.querySelector('#wizRating');
    const title = document.querySelector('#wizForm input[name="tajuk"]');
    const categorySelect = document.querySelector('#wizForm select[name="kategori"]');

    if (visible(confirm)) {
      await step4();
    } else if (visible(rating)) {
      await step3(d);
      await step4();
    } else if (visible(title)) {
      await step2(d);
      await step3(d);
      await step4();
    } else if (visible(categorySelect)) {
      await step1(d);
      await step2(d);
      await step3(d);
      await step4();
    } else {
      await waitFor(() => {
        return ['#wizConfirm', '#wizRating', '#wizForm input[name="tajuk"]',
          '#wizForm select[name="kategori"]'].some(selector => visible(document.querySelector(selector)));
      }, 'AINS reading report form');
      return processCurrentRecord();
    }
  }

  async function start() {
    const records = readRecords();
    if (!records.length) return status('Please import an Excel file first.');
    const s = readState();
    if (s.phase === 'uncertain')
      return status('The submission result for the current record is uncertain. Please check AINS manually before deciding how to continue.');
    if (Number(s.index || 0) >= records.length) {
      saveState({ running: false, phase: 'finished' });
      return status('All records have already been processed.');
    }

    saveState({ running: true });
    try {
      if (successPage()) return await handleSuccess();

      // After clicking "Tambah Rekod Lagi", AINS returns to Menu Utama.
      // Resume the persisted 3-minute cooldown after either SPA transition
      // or a full page reload; the next wizard may already be visible.
      if (readState().phase === 'cooldown' || readState().phase === 'opening-next') {
        return await waitCooldownAndOpenNext();
      }

      if (!location.pathname.endsWith('/web/new-record-book')) {
        status('Opening the AINS reading report page...');
        location.href = 'https://ains.moe.gov.my/web/new-record-book';
        return;
      }

      if (isHomeMenu()) {
        // If the user manually returned to the menu during a running batch,
        // only proceed automatically when a cooldown state was saved.
        saveState({ running: false });
        return status('You are on the AINS dashboard. Confirm that Tambah Rekod Lagi has been selected, or click Start to resume the current batch.');
      }

      if (s.phase === 'submitting') {
        saveState({ running: false, phase: 'uncertain' });
        return status('The previous record is awaiting submission confirmation, but the success page is not visible. Automation paused to prevent duplicates. Please check manually.');
      }
      saveState({ phase: 'processing' });
      await processCurrentRecord();
    } catch (err) {
      const latest = readState();
      if (latest.phase !== 'submitting' && latest.phase !== 'cooldown') {
        saveState({ running: false, phase: 'error' });
        const results = [...(latest.results || [])];
        const index = Number(latest.index || 0);
        if (results[index] && results[index].status === 'pending') {
          results[index] = { ...results[index], status: 'failed', reason: err?.message || String(err) };
          saveState({ results });
          renderLog();
        }
      } else {
        saveState({ running: false, phase: latest.phase === 'cooldown' ? 'cooldown' : 'uncertain' });
      }
      status('Automation paused: ' + (err?.message || err));
      console.error('[AINS Multi-Book Reporter v0.5.5]', err);
    }
  }

  makePanel();

  // Resume only when the user had started the batch and the page was reloaded
  // during navigation. An uncertain submit is deliberately not resumed.
  const initialState = readState();
  if (initialState.running && initialState.phase !== 'uncertain') {
    setTimeout(() => start(), 1000);
  }
})();
