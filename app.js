/* =========================================================================
   Number dictation — UI, speech recognition and Excel export
   ========================================================================= */
(function () {
  'use strict';

  const N = window.Numbers;
  const STORAGE_KEY = 'numberDictation.v1';
  const MAX_ROWS = 5000;
  const MAX_BATCH = 500;

  const $ = (selector, root) => (root || document).querySelector(selector);

  const DIALECTS = {
    ar: [
      ['ar-SA', 'العربية — السعودية'],
      ['ar-EG', 'العربية — مصر'],
      ['ar-AE', 'العربية — الإمارات'],
      ['ar-MA', 'العربية — المغرب'],
      ['ar-DZ', 'العربية — الجزائر'],
      ['ar-TN', 'العربية — تونس'],
      ['ar-IQ', 'العربية — العراق'],
      ['ar-JO', 'العربية — الأردن'],
      ['ar-KW', 'العربية — الكويت'],
      ['ar-QA', 'العربية — قطر'],
      ['ar-SY', 'العربية — سوريا'],
      ['ar-LB', 'العربية — لبنان'],
    ],
    fr: [
      ['fr-FR', 'الفرنسية — فرنسا'],
      ['fr-CA', 'الفرنسية — كندا'],
      ['fr-BE', 'الفرنسية — بلجيكا'],
      ['fr-CH', 'الفرنسية — سويسرا'],
    ],
  };

  const DEFAULT_SETTINGS = {
    lang: 'ar',
    dialectAr: 'ar-SA',
    dialectFr: 'fr-FR',
    fillAr: true,
    fillFr: true,
    showRaw: false,
    beep: true,
    autoSpeak: false,
    voiceUndo: true,
  };

  const state = {
    rows: [],
    settings: Object.assign({}, DEFAULT_SETTINGS),
    listening: false,
    lastAddedId: null,
    dictationTargetId: null,
  };

  const undoStack = [];
  let importedWorkbook = null;
  let importedFileName = '';
  let activeWorkbookSheet = '';
  let activeWorkbookCell = '';

  function pushUndo(action) {
    undoStack.push(action);
    if (undoStack.length > 200) undoStack.shift();
  }

  const el = {
    statusPill: $('#statusPill'),
    statusText: $('#statusText'),
    btnExport: $('#btnExport'),
    exportMenu: $('#exportMenu'),
    btnPrint: $('#btnPrint'),
    btnSettings: $('#btnSettings'),
    btnHelp: $('#btnHelp'),
    btnImport: $('#btnImport'),
    importFile: $('#importFile'),
    workbookView: $('#workbookView'),
    workbookFileName: $('#workbookFileName'),
    workbookCellStatus: $('#workbookCellStatus'),
    workbookTabs: $('#workbookTabs'),
    workbookSheetWrap: $('#workbookSheetWrap'),
    workbookSheet: $('#workbookSheet'),
    workbookMic: $('#workbookMic'),
    workbookSave: $('#workbookSave'),
    workbookClose: $('#workbookClose'),
    workbookLangAr: $('#workbookLangAr'),
    workbookLangFr: $('#workbookLangFr'),
    envBanner: $('#envBanner'),
    langAr: $('#langAr'),
    langFr: $('#langFr'),
    dialect: $('#dialect'),
    btnMic: $('#btnMic'),
    micLabel: $('#micLabel'),
    liveBadge: $('#liveBadge'),
    liveText: $('#liveText'),
    preview: $('#preview'),
    pvNum: $('#pvNum'),
    pvAr: $('#pvAr'),
    pvFr: $('#pvFr'),
    hintText: $('#hintText'),
    rowCount: $('#rowCount'),
    lastNum: $('#lastNum'),
    btnUndo: $('#btnUndo'),
    btnClear: $('#btnClear'),
    rowsBody: $('#rowsBody'),
    colRaw: $('#colRaw'),
    tableWrap: $('#tableWrap'),
    saveNote: $('#saveNote'),
    printMeta: $('#printMeta'),
    settingsDialog: $('#settingsDialog'),
    helpDialog: $('#helpDialog'),
    clearDialog: $('#clearDialog'),
    clearText: $('#clearText'),
    toasts: $('#toasts'),
    setFillAr: $('#setFillAr'),
    setFillFr: $('#setFillFr'),
    setBeep: $('#setBeep'),
    setAutoSpeak: $('#setAutoSpeak'),
    setShowRaw: $('#setShowRaw'),
    setVoiceUndo: $('#setVoiceUndo'),
    manualInput: $('#manualInput'),
    btnManualAdd: $('#btnManualAdd'),
    genFrom: $('#genFrom'),
    genTo: $('#genTo'),
    genStep: $('#genStep'),
    btnGenerate: $('#btnGenerate'),
    btnRandom: $('#btnRandom'),
    btnClear2: $('#btnClear2'),
    btnRegenerate: $('#btnRegenerate'),
  };

  /* ------------------------------------------------------------- helpers */

  function makeId() {
    return Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
  }

  function escapeHtml(value) {
    return String(value == null ? '' : value)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function displayNumber(n) {
    return N.format(n);
  }

  function rowsLabel(count) {
    if (!count) return 'لا صفوف';
    if (count === 1) return 'صف واحد';
    if (count === 2) return 'صفان';
    if (count <= 10) return `${count} صفوف`;
    return `${count} صفًا`;
  }

  function currentDialect() {
    return state.settings.lang === 'fr' ? state.settings.dialectFr : state.settings.dialectAr;
  }

  function recognitionLang() {
    return currentDialect();
  }

  function normalizeSettings(raw) {
    const settings = Object.assign({}, DEFAULT_SETTINGS);
    if (!raw || typeof raw !== 'object') return settings;
    if (raw.lang === 'fr' || raw.lang === 'ar') settings.lang = raw.lang;
    if (typeof raw.dialectAr === 'string') settings.dialectAr = raw.dialectAr;
    if (typeof raw.dialectFr === 'string') settings.dialectFr = raw.dialectFr;
    for (const key of ['fillAr', 'fillFr', 'showRaw', 'beep', 'autoSpeak', 'voiceUndo']) {
      if (typeof raw[key] === 'boolean') settings[key] = raw[key];
    }
    const validAr = DIALECTS.ar.some((d) => d[0] === settings.dialectAr);
    const validFr = DIALECTS.fr.some((d) => d[0] === settings.dialectFr);
    if (!validAr) settings.dialectAr = DEFAULT_SETTINGS.dialectAr;
    if (!validFr) settings.dialectFr = DEFAULT_SETTINGS.dialectFr;
    return settings;
  }

  function toast(message, type, timeout) {
    const node = document.createElement('div');
    node.className = 'toast' + (type ? ' ' + type : '');
    node.textContent = message;
    el.toasts.appendChild(node);
    const life = timeout || (type === 'error' ? 7000 : 4200);
    setTimeout(() => {
      node.classList.add('is-out');
      setTimeout(() => node.remove(), 240);
    }, life);
  }

  function flashSaved() {
    if (!el.saveNote) return;
    el.saveNote.textContent = 'تم الحفظ ✓';
    clearTimeout(flashSaved.timer);
    flashSaved.timer = setTimeout(() => {
      el.saveNote.textContent = 'يُحفظ تلقائيًا في هذا المتصفح';
    }, 1400);
  }

  /* -------------------------------------------------------------- storage */

  function saveState() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify({
        version: 1,
        rows: state.rows,
        settings: state.settings,
      }));
      flashSaved();
    } catch (error) {
      el.saveNote.textContent = 'تعذر الحفظ في المتصفح';
    }
  }

  function loadState() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (!raw) return;
      const data = JSON.parse(raw);
      state.settings = normalizeSettings(data.settings);
      if (Array.isArray(data.rows)) {
        state.rows = data.rows
          .filter((row) => row && Number.isFinite(Number(row.num)))
          .slice(0, MAX_ROWS)
          .map((row) => ({
            id: typeof row.id === 'string' ? row.id : makeId(),
            num: N.round6(Number(row.num)),
            ar: typeof row.ar === 'string' ? row.ar : '',
            fr: typeof row.fr === 'string' ? row.fr : '',
            raw: typeof row.raw === 'string' ? row.raw : '',
            lang: row.lang === 'fr' ? 'fr' : 'ar',
            at: Number(row.at) || Date.now(),
            arManual: !!row.arManual,
            frManual: !!row.frManual,
          }));
      }
    } catch (error) {
      /* corrupted storage: start fresh */
    }
  }

  /* ------------------------------------------------------------- language */

  function populateDialects() {
    const list = DIALECTS[state.settings.lang];
    el.dialect.innerHTML = list.map((item) => (
      `<option value="${item[0]}">${escapeHtml(item[1])}</option>`
    )).join('');
    const wanted = currentDialect();
    const exists = list.some((item) => item[0] === wanted);
    if (!exists) {
      if (state.settings.lang === 'fr') state.settings.dialectFr = list[0][0];
      else state.settings.dialectAr = list[0][0];
    }
    el.dialect.value = currentDialect();
  }

  function updateLanguageUI() {
    const isAr = state.settings.lang === 'ar';
    el.langAr.classList.toggle('is-active', isAr);
    el.langFr.classList.toggle('is-active', !isAr);
    el.langAr.setAttribute('aria-pressed', String(isAr));
    el.langFr.setAttribute('aria-pressed', String(!isAr));
    if (el.workbookLangAr && el.workbookLangFr) {
      el.workbookLangAr.classList.toggle('is-active', isAr);
      el.workbookLangFr.classList.toggle('is-active', !isAr);
      el.workbookLangAr.setAttribute('aria-pressed', String(isAr));
      el.workbookLangFr.setAttribute('aria-pressed', String(!isAr));
    }
    if (importedWorkbook && el.workbookCellStatus && !el.workbookView.hidden) {
      el.workbookCellStatus.textContent = workbookStatusText(activeWorkbookCell);
    }
    el.hintText.textContent = isAr
      ? 'مثال: «ثلاثة وعشرون» — توقف لحظة بعد كل رقم.'
      : 'Exemple : « vingt-trois » — faites une pause après chaque nombre.';
    el.hintText.dir = isAr ? 'rtl' : 'ltr';
    el.hintText.style.textAlign = isAr ? 'right' : 'left';
  }

  function setLanguage(lang) {
    if (lang !== 'ar' && lang !== 'fr') return;
    if (state.settings.lang === lang) {
      if (el.workbookView.hidden) el.dialect.focus();
      return;
    }
    state.settings.lang = lang;
    populateDialects();
    updateLanguageUI();
    saveState();
    if (state.listening) restartRecognition();
    if (state.rows.length) {
      el.liveText.textContent = 'تم تبديل لغة الإملاء. انطق الرقم التالي.';
      el.liveText.className = 'live-text';
    }
  }

  function syncSettingsUI() {
    el.setFillAr.checked = state.settings.fillAr;
    el.setFillFr.checked = state.settings.fillFr;
    el.setBeep.checked = state.settings.beep;
    el.setAutoSpeak.checked = state.settings.autoSpeak;
    el.setShowRaw.checked = state.settings.showRaw;
    el.setVoiceUndo.checked = state.settings.voiceUndo;
  }

  /* ------------------------------------------------------------ rendering */

  const SPEAK_ICON = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M11 5 6 9H3v6h3l5 4V5Z"/><path d="M15.5 8.5a5 5 0 0 1 0 7M18 6a8.5 8.5 0 0 1 0 12"/></svg>';
  const TRASH_ICON = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 7h16M9 7V4h6v3M6 7l1 14h10l1-14M10 11v6M14 11v6"/></svg>';
  const MIC_ICON = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 3a3 3 0 0 0-3 3v6a3 3 0 0 0 6 0V6a3 3 0 0 0-3-3Z"/><path d="M5 11a7 7 0 0 0 14 0M12 18v3M8.5 21h7"/></svg>';

  function emptyHtml() {
    const columns = 5 + (state.settings.showRaw ? 1 : 0);
    return `<tr><td colspan="${columns}" class="empty-cell">
      <div class="empty-state">
        <div class="empty-icon">${MIC_ICON}</div>
        <h3>ابدأ أول إملاء</h3>
        <p>اضغط زر الميكروفون ثم انطق رقمًا واحدًا. سيُضاف الرقم هنا مع كتابته بالعربية والفرنسية، صفًا تحت صف.</p>
        <button class="btn btn-primary" type="button" data-action="start-mic">${MIC_ICON} ابدأ الإملاء</button>
      </div>
    </td></tr>`;
  }

  function rowHtml(row, index) {
    const rawCell = state.settings.showRaw
      ? `<td class="cell-raw" dir="auto">${escapeHtml(row.raw || '')}</td>`
      : '';
    const fresh = row.id === state.lastAddedId ? ' is-new' : '';
    const target = row.id === state.dictationTargetId ? ' is-dictation-target' : '';
    return `<tr data-id="${row.id}" class="${fresh}${target}">
      <td class="row-index">${index + 1}</td>
      <td><input class="num-input" type="text" inputmode="decimal" dir="ltr" value="${escapeHtml(displayNumber(row.num))}" aria-label="الرقم ${index + 1}"></td>
      <td class="cell-words ar-words" data-field="ar" contenteditable="true" spellcheck="false" dir="rtl" aria-label="الكتابة بالعربية للرقم ${index + 1}">${escapeHtml(row.ar)}</td>
      <td class="cell-words fr-words" data-field="fr" contenteditable="true" spellcheck="false" dir="ltr" aria-label="Écriture en français du nombre ${index + 1}">${escapeHtml(row.fr)}</td>
      ${rawCell}
      <td class="cell-actions">
        <button class="icon-btn" type="button" data-act="speak" title="نطق الرقم" aria-label="نطق الرقم">${SPEAK_ICON}</button>
        <button class="icon-btn danger" type="button" data-act="delete" title="حذف الصف" aria-label="حذف الصف">${TRASH_ICON}</button>
      </td>
    </tr>`;
  }

  function updatePrintMeta() {
    if (!el.printMeta) return;
    const date = new Date().toLocaleDateString('ar-EG', { dateStyle: 'long' });
    el.printMeta.textContent = `${rowsLabel(state.rows.length)} · ${date}`;
  }

  function renderRows(options) {
    options = options || {};
    el.colRaw.hidden = !state.settings.showRaw;
    if (!state.rows.length) {
      el.rowsBody.innerHTML = emptyHtml();
      el.lastNum.hidden = true;
    } else {
      el.rowsBody.innerHTML = state.rows.map(rowHtml).join('');
      const last = state.rows[state.rows.length - 1];
      el.lastNum.hidden = false;
      el.lastNum.innerHTML = `آخر رقم: <b>${escapeHtml(displayNumber(last.num))}</b>`;
    }
    el.rowCount.textContent = rowsLabel(state.rows.length);
    el.btnUndo.disabled = !undoStack.length;
    el.btnClear.disabled = !state.rows.length;
    updatePrintMeta();
    if (options.scroll) {
      requestAnimationFrame(() => {
        el.tableWrap.scrollTop = el.tableWrap.scrollHeight;
      });
    }
  }

  /* ---------------------------------------------------------------- rows */

  function getRow(id) {
    return state.rows.find((row) => row.id === id) || null;
  }

  function buildRow(value, raw, lang) {
    return {
      id: makeId(),
      num: N.round6(value),
      ar: state.settings.fillAr ? N.toArabicWords(value) : '',
      fr: state.settings.fillFr ? N.toFrenchWords(value) : '',
      raw: raw || '',
      lang: lang === 'fr' ? 'fr' : 'ar',
      at: Date.now(),
      arManual: false,
      frManual: false,
    };
  }

  function appendNumbers(values, rawText, lang) {
    const usable = values.filter((value) => (
      Number.isFinite(value) && Math.abs(value) <= N.MAX_ABS
    ));
    if (!usable.length) return 0;
    let batch = usable;
    if (state.rows.length + batch.length > MAX_ROWS) {
      batch = batch.slice(0, Math.max(0, MAX_ROWS - state.rows.length));
      toast(`الحد الأقصى ${MAX_ROWS} صف في الجدول.`, 'warn');
    }
    if (!batch.length) return 0;
    const rows = batch.map((value) => buildRow(value, rawText, lang));
    state.rows.push.apply(state.rows, rows);
    state.lastAddedId = rows[rows.length - 1].id;
    pushUndo({ type: 'add', ids: rows.map((row) => row.id) });
    renderRows({ scroll: true });
    saveState();
    if (batch.length > 1) beep(true);
    return batch.length;
  }

  function addNumber(value, raw, lang) {
    const added = appendNumbers([value], raw, lang);
    if (!added) return false;
    const row = state.rows[state.rows.length - 1];
    if (state.settings.beep) beep(true);
    if (state.settings.autoSpeak) speakRow(row);
    return true;
  }

  function deleteRow(id) {
    const index = state.rows.findIndex((row) => row.id === id);
    if (index < 0) return;
    const removed = state.rows.splice(index, 1)[0];
    pushUndo({ type: 'delete', row: removed, index });
    renderRows();
    saveState();
  }

  function undoLast(fromVoice) {
    if (!undoStack.length) {
      toast('لا يوجد ما يمكن التراجع عنه.', 'warn');
      return;
    }
    const action = undoStack.pop();
    let message = 'تم التراجع.';
    if (action.type === 'add') {
      const ids = new Set(action.ids);
      const removed = state.rows.filter((row) => ids.has(row.id));
      state.rows = state.rows.filter((row) => !ids.has(row.id));
      state.lastAddedId = state.rows.length ? state.rows[state.rows.length - 1].id : null;
      message = removed.length === 1
        ? `تم التراجع عن الرقم ${displayNumber(removed[0].num)}.`
        : `تم التراجع عن ${rowsLabel(removed.length)}.`;
    } else if (action.type === 'delete') {
      const index = Math.min(action.index, state.rows.length);
      state.rows.splice(index, 0, action.row);
      state.lastAddedId = action.row.id;
      message = `تمت استعادة الرقم ${displayNumber(action.row.num)}.`;
    } else if (action.type === 'clear') {
      state.rows = action.rows.slice();
      state.lastAddedId = action.lastAddedId || null;
      message = `تمت استعادة ${rowsLabel(state.rows.length)}.`;
    } else if (action.type === 'edit') {
      const row = getRow(action.id);
      if (row) {
        row.num = action.num;
        row.ar = action.ar;
        row.fr = action.fr;
        row.raw = action.raw;
        row.arManual = action.arManual;
        row.frManual = action.frManual;
        state.lastAddedId = row.id;
        state.dictationTargetId = row.id;
        message = 'تمت استعادة الخلية السابقة.';
      }
    }
    renderRows();
    saveState();
    toast(`${fromVoice ? 'أمر صوتي: ' : ''}${message}`, 'success', 3200);
  }

  function clearAll() {
    const count = state.rows.length;
    if (!count) {
      toast('الجدول فارغ بالفعل.', 'info');
      return;
    }
    pushUndo({ type: 'clear', rows: state.rows.slice(), lastAddedId: state.lastAddedId });
    state.rows = [];
    state.lastAddedId = null;
    state.dictationTargetId = null;
    renderRows();
    saveState();
    toast(`تم مسح ${rowsLabel(count)}. يمكنك التراجع.`, 'success', 3600);
  }

  /* -------------------------------------------------------------- editing */

  function commitNumberEdit(input) {
    const tr = input.closest('tr');
    const row = tr ? getRow(tr.dataset.id) : null;
    if (!row) return;
    const parsed = N.parse(input.value, state.settings.lang);
    if (parsed === null || Math.abs(parsed) > N.MAX_ABS) {
      toast('تعذر فهم هذا الرقم. اكتب رقمًا مثل 23 أو كلمات مثل «ثلاثة وعشرون».', 'error');
      input.value = displayNumber(row.num);
      return;
    }
    row.num = parsed;
    if (!row.arManual) row.ar = N.toArabicWords(parsed);
    if (!row.frManual) row.fr = N.toFrenchWords(parsed);
    renderRows();
    saveState();
  }

  function activateDictationTarget(id, options) {
    options = options || {};
    const row = getRow(id);
    state.dictationTargetId = row ? row.id : null;
    for (const tr of el.rowsBody.querySelectorAll('tr[data-id]')) {
      tr.classList.toggle('is-dictation-target', tr.dataset.id === state.dictationTargetId);
    }
    if (!row) return;
    const tr = el.rowsBody.querySelector(`tr[data-id="${CSS.escape(row.id)}"]`);
    const input = tr ? tr.querySelector('.num-input') : null;
    if (input) {
      input.focus({ preventScroll: true });
      input.select();
      if (options.scroll !== false) tr.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    }
  }

  function applyDictatedNumber(value, raw, lang) {
    const index = state.rows.findIndex((row) => row.id === state.dictationTargetId);
    if (index < 0) return false;
    const row = state.rows[index];
    pushUndo({
      type: 'edit',
      id: row.id,
      num: row.num,
      ar: row.ar,
      fr: row.fr,
      raw: row.raw,
      arManual: row.arManual,
      frManual: row.frManual,
    });
    row.num = N.round6(value);
    row.ar = state.settings.fillAr ? N.toArabicWords(value) : row.ar;
    row.fr = state.settings.fillFr ? N.toFrenchWords(value) : row.fr;
    row.raw = raw || '';
    row.lang = lang === 'fr' ? 'fr' : 'ar';
    row.arManual = false;
    row.frManual = false;
    renderRows({ scroll: true });
    saveState();
    if (state.settings.beep) beep(true);
    if (state.settings.autoSpeak) speakRow(row);

    const next = state.rows[index + 1];
    if (next) {
      activateDictationTarget(next.id);
    } else {
      activateDictationTarget(row.id);
      toast('تم الوصول إلى آخر صف في الجدول.', 'info', 3200);
    }
    return true;
  }

  /* ------------------------------------------------------------ audio */

  let audioContext = null;

  function beep(ok) {
    try {
      const Ctor = window.AudioContext || window.webkitAudioContext;
      if (!Ctor) return;
      audioContext = audioContext || new Ctor();
      if (audioContext.state === 'suspended') audioContext.resume();
      const osc = audioContext.createOscillator();
      const gain = audioContext.createGain();
      osc.type = 'sine';
      osc.frequency.value = ok === false ? 220 : 880;
      const now = audioContext.currentTime;
      gain.gain.setValueAtTime(0.0001, now);
      gain.gain.exponentialRampToValueAtTime(0.055, now + 0.012);
      gain.gain.exponentialRampToValueAtTime(0.0001, now + (ok === false ? 0.2 : 0.13));
      osc.connect(gain);
      gain.connect(audioContext.destination);
      osc.start(now);
      osc.stop(now + (ok === false ? 0.22 : 0.15));
    } catch (error) {
      /* audio is a nice-to-have */
    }
  }

  function speak(text, lang) {
    if (!text || !('speechSynthesis' in window)) return;
    try {
      const utterance = new SpeechSynthesisUtterance(text);
      utterance.lang = lang === 'fr' ? state.settings.dialectFr : state.settings.dialectAr;
      utterance.rate = 0.92;
      utterance.pitch = 1;
      const voices = window.speechSynthesis.getVoices ? window.speechSynthesis.getVoices() : [];
      const prefix = lang === 'fr' ? 'fr' : 'ar';
      const exact = voices.find((voice) => voice.lang === utterance.lang);
      const loose = voices.find((voice) => voice.lang && voice.lang.toLowerCase().startsWith(prefix));
      if (exact || loose) utterance.voice = exact || loose;
      window.speechSynthesis.cancel();
      window.speechSynthesis.speak(utterance);
    } catch (error) {
      /* no speech synthesis */
    }
  }

  function speakRow(row) {
    const words = row.lang === 'fr'
      ? (row.fr || N.toFrenchWords(row.num))
      : (row.ar || N.toArabicWords(row.num));
    speak(words, row.lang);
  }

  /* ---------------------------------------------------- live / preview */

  function showLive(text, kind) {
    el.liveText.textContent = text && text.trim() ? text : '—';
    el.liveText.className = 'live-text' + (kind ? ' is-' + kind : '');
  }

  function setPreview(value) {
    if (value === null || value === undefined || !Number.isFinite(value)) {
      el.preview.hidden = true;
      return;
    }
    el.preview.hidden = false;
    el.pvNum.textContent = displayNumber(value);
    el.pvAr.textContent = N.toArabicWords(value);
    el.pvFr.textContent = N.toFrenchWords(value);
  }

  function setStatus(mode, text) {
    el.statusPill.classList.remove('is-idle', 'is-listening', 'is-error');
    el.statusPill.classList.add('is-' + mode);
    el.statusText.textContent = text;
  }

  function showStatusError(text) {
    setStatus('error', text);
    clearTimeout(showStatusError.timer);
    showStatusError.timer = setTimeout(() => {
      if (!state.listening) setStatus('idle', 'جاهز');
    }, 4500);
  }

  function setListeningUI(on) {
    state.listening = on;
    el.btnMic.classList.toggle('is-listening', on);
    el.btnMic.setAttribute('aria-pressed', String(on));
    el.btnMic.setAttribute('aria-label', on ? 'إيقاف الإملاء' : 'بدء الإملاء');
    el.micLabel.textContent = on ? 'إيقاف الإملاء' : 'ابدأ الإملاء';
    el.liveBadge.hidden = !on;
    if (el.workbookMic) {
      el.workbookMic.textContent = on ? 'إيقاف الإملاء' : 'ابدأ الإملاء';
      el.workbookMic.classList.toggle('is-listening', on);
      el.workbookMic.setAttribute('aria-pressed', String(on));
    }
    if (on) setStatus('listening', 'يستمع الآن');
    else setStatus('idle', 'جاهز');
  }

  /* --------------------------------------------------------- recognition */

  let recognition = null;
  let wantListening = false;
  let restartTimer = null;
  let startVerifyTimer = null;
  let interimCommitTimer = null;
  let finalCommitTimer = null;
  let pendingFinal = null;
  let recognitionRunning = false;
  let startPending = false;
  let restartAttempts = 0;
  let networkFailures = 0;
  let recognitionSession = 0;
  let announceReady = false;
  let sessionStartedAt = 0;
  let lastActivityAt = 0;
  let pendingInterim = null;
  let suppressedInterim = null;
  let watchdogTimer = null;
  const consumedResults = new Map();
  let lastFinal = { text: '', at: 0 };
  let lastAcceptedSpeech = { text: '', value: null, at: 0 };

  function resultKey(index) {
    return recognitionSession + ':' + index;
  }

  function normalizedTranscript(text) {
    return String(text || '').replace(/\s+/g, ' ').trim().toLowerCase();
  }

  function markConsumed(key, text, value, state) {
    if (!key) return;
    consumedResults.set(key, {
      text: normalizedTranscript(text),
      value: value == null ? null : value,
      at: Date.now(),
      state: state || 'final',
    });
    if (consumedResults.size > 80) {
      const oldest = consumedResults.keys().next().value;
      consumedResults.delete(oldest);
    }
  }

  function consumedMatches(consumed, text) {
    if (consumed.text === normalizedTranscript(text)) return true;
    return consumed.value != null
      && N.parse(text, state.settings.lang) === consumed.value;
  }

  function isConsumed(key, text) {
    if (!key) return false;
    const consumed = consumedResults.get(key);
    if (!consumed) return false;
    if (!consumedMatches(consumed, text)) return false;
    // Chrome may reuse the same result index for the next utterance in the
    // same continuous session. Only treat an echo as a duplicate within a
    // short window; after that, the same number said again is a new entry
    // (this was blocking the third repeated "1").
    const age = Date.now() - consumed.at;
    return consumed.state === 'interim' ? age <= 2400 : age <= 900;
  }

  function pickResultCandidate(result) {
    const alternatives = [];
    for (let j = 0; j < result.length; j += 1) {
      const alternative = result[j];
      const text = alternative && alternative.transcript
        ? alternative.transcript.replace(/\s+/g, ' ').trim()
        : '';
      if (text) alternatives.push(text);
    }
    for (const text of alternatives) {
      const value = N.parse(text, state.settings.lang);
      if (value !== null && Math.abs(value) <= N.MAX_ABS) {
        return { text, value };
      }
    }
    return alternatives.length ? { text: alternatives[0], value: null } : null;
  }

  function isUndoCommand(text) {
    const ar = N.normalizeArabic(text);
    const fr = N.normalizeFrench(text);
    return ['تراجع', 'ارجع', 'رجوع', 'التراجع'].includes(ar)
      || ['undo', 'annuler', 'retour', 'effacer'].includes(fr);
  }

  function splitRepeatedPhrase(segment) {
    const tokens = segment.trim().split(/\s+/).filter(Boolean);
    if (tokens.length < 2) return [segment];
    for (let unit = 1; unit <= Math.floor(tokens.length / 2); unit += 1) {
      if (tokens.length % unit !== 0) continue;
      const parts = [];
      let identical = true;
      for (let i = 0; i < tokens.length; i += unit) {
        const chunk = tokens.slice(i, i + unit).join(' ');
        if (i === 0) {
          parts.push(chunk);
        } else if (normalizedTranscript(chunk) !== normalizedTranscript(parts[0])) {
          identical = false;
          break;
        } else {
          parts.push(chunk);
        }
      }
      if (!identical) continue;
      const value = N.parse(parts[0], state.settings.lang);
      if (value !== null && Math.abs(value) <= N.MAX_ABS) return parts;
    }
    return [segment];
  }

  function processTranscript(transcript) {
    const clean = transcript.replace(/\s+/g, ' ').trim();
    if (!clean) return 0;

    if (state.settings.voiceUndo && isUndoCommand(clean)) {
      showLive('تراجع', 'ok');
      setPreview(null);
      if (importedWorkbook && !el.workbookView.hidden) {
        toast('يُرجى تعديل الخلية يدويًا؛ تراجع الصفوف غير متاح في وضع ملف Excel.', 'info');
      } else {
        undoLast(true);
      }
      return 1;
    }

    // A digit string such as "23,5" is one number; do not split its comma.
    let segments = null;
    if (/[\d\u0660-\u0669\u06F0-\u06F9]/.test(clean)) {
      const whole = N.parse(clean, state.settings.lang);
      if (whole !== null && Math.abs(whole) <= N.MAX_ABS) segments = [clean];
    }
    if (!segments) {
      segments = clean.split(/[،,;؛|\n]+/).map((part) => part.trim()).filter(Boolean);
    }
    // Recognition may merge two quickly spoken identical numbers into one
    // phrase ("واحد واحد"); that is two entries, not their sum.
    segments = segments.flatMap((segment) => splitRepeatedPhrase(segment));

    let added = 0;
    let lastValue = null;
    const failed = [];
    for (const segment of segments) {
      const value = N.parse(segment, state.settings.lang);
      if (value === null || Math.abs(value) > N.MAX_ABS) {
        failed.push(segment);
        continue;
      }
      const accepted = importedWorkbook && !el.workbookView.hidden
        ? writeDictationToWorkbookCell(value, segment)
        : state.dictationTargetId
          ? applyDictatedNumber(value, segment, state.settings.lang)
          : addNumber(value, segment, state.settings.lang);
      if (accepted) {
        added += 1;
        lastValue = value;
      }
    }

    if (added) {
      showLive(clean, 'ok');
      setPreview(lastValue);
      if (failed.length) {
        toast(`أُضيف ${added}، ولم يُفهم: ${failed.join(' / ')}`, 'warn');
      }
    } else {
      showLive(clean, 'bad');
      setPreview(null);
      beep(false);
      toast(`لم أفهم «${clean}». انطق الرقم بوضوح، مثل «ثلاثة وعشرون» أو «vingt-trois».`, 'error');
    }
    return added;
  }

  function handleFinalTranscript(transcript, key) {
    const clean = transcript.replace(/\s+/g, ' ').trim();
    if (!clean) return false;
    if (isConsumed(key, clean)) return false;
    const value = N.parse(clean, state.settings.lang);
    const ar = N.normalizeArabic(clean);
    const looksLikePartialTeen = /(?:^| )(?:احد|اثنان|اثنا|اثنين|ثلاثه|اربعه|خمسه|سته|سبعه|ثمانيه|تسعه)? ?(?:عشر|تاشر|طاشر)$/u.test(ar)
      && !N.normalizeArabic(clean).split(/\s+/).some((token) => N.normalizeArabic(token) === 'نصف');
    if (looksLikePartialTeen) {
      clearTimeout(finalCommitTimer);
      pendingFinal = { text: clean, key };
      finalCommitTimer = setTimeout(() => {
        const held = pendingFinal;
        pendingFinal = null;
        finalCommitTimer = null;
        if (!held || !wantListening) return;
        handleFinalTranscriptImmediate(held.text, held.key);
      }, 2200);
      showLive(clean, '');
      setPreview(value);
      return false;
    }
    clearTimeout(finalCommitTimer);
    pendingFinal = null;
    return handleFinalTranscriptImmediate(clean, key);
  }

  function handleFinalTranscriptImmediate(clean, key) {
    if (!clean) return false;
    if (isConsumed(key, clean)) return false;
    const value = N.parse(clean, state.settings.lang);
    if (value != null
      && lastAcceptedSpeech.value === value
      && Date.now() - lastAcceptedSpeech.at < 1800) {
      return false;
    }
    const now = Date.now();
    if (!key && clean === lastFinal.text && now - lastFinal.at < 1800) return false;
    lastFinal = { text: clean, at: now };
    const added = processTranscript(clean) > 0;
    if (added) lastAcceptedSpeech = { text: clean, value, at: Date.now() };
    markConsumed(key, clean, N.parse(clean, state.settings.lang));
    return added;
  }

  function commitPendingInterim() {
    clearTimeout(interimCommitTimer);
    interimCommitTimer = null;
    const pending = pendingInterim;
    pendingInterim = null;
    suppressedInterim = null;
    if (!wantListening || !pending || pending.value == null) return;
    if (lastAcceptedSpeech.value === pending.value
      && Date.now() - lastAcceptedSpeech.at < 1800) {
      markConsumed(pending.key, pending.text, pending.value, 'interim');
      return;
    }
    // Chrome sometimes leaves a complete utterance as "interim" indefinitely
    // in continuous mode. After a stable pause, accept it once; the later
    // final event for this same result index is then ignored above.
    markConsumed(pending.key, pending.text, pending.value, 'interim');
    if (processTranscript(pending.text) > 0) {
      lastAcceptedSpeech = {
        text: pending.text,
        value: pending.value,
        at: Date.now(),
      };
    }
  }

  function interimSignature(candidate) {
    if (candidate.value !== null && candidate.value !== undefined) {
      return 'value:' + candidate.value;
    }
    return 'text:' + normalizedTranscript(candidate.text).replace(/[.\u061F!?]+$/u, '');
  }

  function needsLongInterimStability(text) {
    const ar = N.normalizeArabic(text);
    const fr = N.normalizeFrench(text);
    return /(?:عشر|نصف|نص|تاش)/u.test(ar)
      || /(?:dix|demi|moitie)/u.test(fr);
  }

  function handleInterimCandidate(candidate, key) {
    showLive(candidate.text, '');
    setPreview(candidate.value === undefined ? null : candidate.value);
    // An interim arriving after speech-end but before the fast commit is
    // a revision of the same utterance, not the next number; only a fresh
    // interim after the previous utterance was consumed (pending cleared)
    // or on a different index starts a new cycle.
    if (!pendingInterim || pendingInterim.key !== key) {
      // A fresh interim for this index after the previous utterance was
      // already consumed means a new utterance reusing the index: start a
      // new cycle instead of letting the duplicate guard block it.
      consumedResults.delete(key);
    }
    const signature = interimSignature(candidate);
    const sameStable = pendingInterim
      && pendingInterim.key === key
      && pendingInterim.signature === signature;
    if (sameStable) {
      // Recognition keeps revising the same value ("واحد" / "واحدة" /
      // "واحد.") — that must not restart the stability countdown, or a
      // short number such as 1 appears to hang while "01" is instant.
      pendingInterim.text = candidate.text;
      pendingInterim.value = candidate.value;
      return;
    }
    pendingInterim = { key, text: candidate.text, value: candidate.value, signature };
    clearTimeout(interimCommitTimer);
    interimCommitTimer = null;
    if (candidate.value !== null && candidate.value !== undefined
      && Math.abs(candidate.value) <= N.MAX_ABS) {
      // Keep the gap between spoken numbers as small as possible: short
      // numbers (grades) commit after a brief stable pause, longer ones
      // keep a steadier delay so a mid-number pause cannot split them.
      const tokenCount = candidate.text.trim().split(/\s+/).filter(Boolean).length;
      const delay = needsLongInterimStability(candidate.text)
        ? 2200
        : (tokenCount <= 3 ? 900 : 1800);
      interimCommitTimer = setTimeout(commitPendingInterim, delay);
    }
  }

  function onSpeechEnd() {
    lastActivityAt = Date.now();
    if (!wantListening) return;
    if (!pendingInterim || pendingInterim.value == null) return;
    // A short, complete number ("واحد", "ثلاثة وعشرون") is safe to accept
    // soon after speech stops; longer numbers keep the steadier delay.
    const tokenCount = pendingInterim.text.trim().split(/\s+/).filter(Boolean).length;
    if (tokenCount > 3) return;
    pendingInterim.ended = true;
    clearTimeout(interimCommitTimer);
    const delay = needsLongInterimStability(pendingInterim.text) ? 2200 : 900;
    interimCommitTimer = setTimeout(commitPendingInterim, delay);
  }

  function onSpeechResult(event) {
    lastActivityAt = Date.now();
    networkFailures = 0;
    let interimText = '';
    let latestInterim = null;
    for (let i = event.resultIndex; i < event.results.length; i += 1) {
      const result = event.results[i];
      const candidate = pickResultCandidate(result);
      if (!candidate) continue;
      const key = resultKey(i);
      if (result.isFinal) {
        clearTimeout(interimCommitTimer);
        interimCommitTimer = null;
        if (pendingInterim && pendingInterim.key === key) pendingInterim = null;
        if (suppressedInterim && suppressedInterim.key === key) suppressedInterim = null;
        handleFinalTranscript(candidate.text, key);
      } else {
        interimText += (interimText ? ' ' : '') + candidate.text;
        latestInterim = { candidate, key };
      }
    }
    if (latestInterim) handleInterimCandidate(latestInterim.candidate, latestInterim.key);
  }

  function clearRecognitionTimers() {
    clearTimeout(restartTimer);
    restartTimer = null;
    clearTimeout(finalCommitTimer);
    finalCommitTimer = null;
    pendingFinal = null;
    clearTimeout(startVerifyTimer);
    startVerifyTimer = null;
    clearTimeout(interimCommitTimer);
    interimCommitTimer = null;
  }

  function stopListeningIntent() {
    wantListening = false;
    announceReady = false;
    clearRecognitionTimers();
    pendingInterim = null;
    suppressedInterim = null;
    lastAcceptedSpeech = { text: '', value: null, at: 0 };
    recognitionRunning = false;
    startPending = false;
    setListeningUI(false);
  }

  function scheduleRestart(delay) {
    if (!wantListening) return;
    clearTimeout(restartTimer);
    restartTimer = setTimeout(() => {
      restartTimer = null;
      requestStart();
    }, Math.max(0, delay || 0));
  }

  function detachRecognition() {
    if (!recognition) return;
    recognition.onstart = null;
    recognition.onresult = null;
    recognition.onerror = null;
    recognition.onend = null;
    recognition.onsoundstart = null;
    recognition.onspeechstart = null;
    recognition.onspeechend = null;
    try { recognition.abort(); } catch (error) { /* noop */ }
    recognition = null;
    recognitionRunning = false;
    startPending = false;
  }

  function onSpeechError(event) {
    const error = event.error || '';
    lastActivityAt = Date.now();
    if (error === 'no-speech' || error === 'aborted') {
      // The engine normally follows with `end`; schedule a backup restart
      // in case it does not, so listening never silently hangs.
      if (wantListening) scheduleRestart(error === 'aborted' ? 100 : 300);
      return;
    }
    if (error === 'not-allowed' || error === 'service-not-allowed') {
      stopListeningIntent();
      showStatusError('إذن الميكروفون مرفوض');
      toast('المتصفح لا يملك إذن الميكروفون. اضغط أيقونة القفل بجانب العنوان، اسمح بالميكروفون، ثم أعد المحاولة.', 'error', 9000);
      return;
    }
    if (error === 'network') {
      networkFailures += 1;
      if (wantListening && networkFailures < 3) {
        showStatusError('تعذر الاتصال بالخدمة');
        scheduleRestart(1200 * networkFailures);
        return;
      }
      stopListeningIntent();
      showStatusError('تعذر الاتصال بالخدمة');
      toast('تعذر الوصول إلى خدمة التعرف على الكلام. تأكد من الإنترنت، وأن التطبيق مفتوح في Google Chrome أو Microsoft Edge عبر Start.bat (نوافذ المعاينة داخل بعض البرامج لا تدعم الإملاء).', 'error', 11000);
      return;
    }
    if (error === 'audio-capture') {
      stopListeningIntent();
      showStatusError('لا يوجد ميكروفون');
      toast('لم يتم العثور على ميكروفون متاح. تأكد من توصيله وأنه يعمل.', 'error', 8000);
      return;
    }
    if (error === 'language-not-supported') {
      stopListeningIntent();
      showStatusError('اللهجة غير مدعومة');
      toast('هذه اللغة أو اللهجة غير مدعومة في المتصفح. اختر لهجة أخرى من القائمة.', 'warn', 8000);
      return;
    }
    toast('تعذر الاستماع: ' + error, 'error');
    if (wantListening) scheduleRestart(800);
  }

  function ensureRecognition(forceNew) {
    if (forceNew) detachRecognition();
    if (recognition) return recognition;
    const Ctor = window.SpeechRecognition || window.webkitSpeechRecognition;
    if (!Ctor) return null;
    recognition = new Ctor();
    recognition.continuous = true;
    recognition.interimResults = true;
    try { recognition.maxAlternatives = 3; } catch (error) { /* older engines */ }
    recognition.lang = recognitionLang();
    recognition.onstart = () => {
      recognitionRunning = true;
      startPending = false;
      restartAttempts = 0;
      networkFailures = 0;
      recognitionSession += 1;
      sessionStartedAt = Date.now();
      lastActivityAt = sessionStartedAt;
      // Do not discard a pending interim here: on a cold start the first
      // utterance (often the first cell's 1) can arrive just before this
      // event, and clearing it would silently lose that number.
      if (wantListening) {
        setListeningUI(true);
        if (announceReady) {
          announceReady = false;
          if (state.settings.beep) beep(true);
        }
      }
    };
    recognition.onresult = onSpeechResult;
    recognition.onerror = onSpeechError;
    recognition.onsoundstart = () => { lastActivityAt = Date.now(); };
    recognition.onspeechstart = () => { lastActivityAt = Date.now(); };
    recognition.onspeechend = onSpeechEnd;
    recognition.onend = () => {
      recognitionRunning = false;
      startPending = false;
      clearTimeout(startVerifyTimer);
      startVerifyTimer = null;
      if (!wantListening) {
        setListeningUI(false);
        return;
      }
      scheduleRestart(60);
    };
    return recognition;
  }

  function requestStart() {
    if (!wantListening) return false;
    if (recognitionRunning || startPending) return true;
    clearTimeout(restartTimer);
    restartTimer = null;
    const rec = ensureRecognition();
    if (!rec) {
      stopListeningIntent();
      toast('المتصفح لا يدعم الإملاء الصوتي. استخدم Google Chrome أو Microsoft Edge.', 'error', 8000);
      return false;
    }
    try {
      rec.lang = recognitionLang();
      startPending = true;
      rec.start();
    } catch (error) {
      // InvalidStateError and similar transient failures must be retried;
      // previously this was swallowed and dictation appeared hung.
      startPending = false;
      restartAttempts += 1;
      if (restartAttempts >= 3) {
        detachRecognition();
        restartAttempts = 0;
      }
      scheduleRestart(Math.min(300 + restartAttempts * 350, 1800));
      return false;
    }
    clearTimeout(startVerifyTimer);
    startVerifyTimer = setTimeout(() => {
      startVerifyTimer = null;
      if (!wantListening || recognitionRunning || !startPending) return;
      // start() returned but the engine never actually started: rebuild it.
      detachRecognition();
      restartAttempts = 0;
      scheduleRestart(250);
    }, 2800);
    return true;
  }

  function startListening() {
    if (wantListening) {
      // Recover a silently dead engine instead of trusting the UI state.
      if (!recognitionRunning && !startPending) requestStart();
      return;
    }
    const rec = ensureRecognition();
    if (!rec) {
      toast('المتصفح لا يدعم الإملاء الصوتي. استخدم Google Chrome أو Microsoft Edge.', 'error', 8000);
      return;
    }
    wantListening = true;
    announceReady = true;
    requestStart();
    // The engine is not actually listening until its start event fires;
    // say so (and beep when ready) so a quick first number is not clipped.
    setStatus('listening', 'جارٍ بدء الميكروفون…');
  }

  function stopListening() {
    wantListening = false;
    announceReady = false;
    clearRecognitionTimers();
    pendingInterim = null;
    suppressedInterim = null;
    lastAcceptedSpeech = { text: '', value: null, at: 0 };
    if (recognition) {
      try { recognition.stop(); } catch (error) {
        try { recognition.abort(); } catch (abortError) { /* noop */ }
      }
    }
    recognitionRunning = false;
    startPending = false;
    setListeningUI(false);
  }

  function restartRecognition() {
    if (!wantListening || !recognition) return;
    clearTimeout(restartTimer);
    restartTimer = null;
    recognitionRunning = false;
    startPending = false;
    try { recognition.abort(); } catch (error) { /* noop */ }
    scheduleRestart(80);
  }

  function toggleListening() {
    if (wantListening) stopListening();
    else startListening();
  }

  // Watchdog: if the UI says "listening" but the engine is dead or has been
  // silently stalled for a long time, rebuild and restart it automatically.
  watchdogTimer = setInterval(() => {
    if (!wantListening) return;
    const now = Date.now();
    if (!recognitionRunning && !startPending && !restartTimer) {
      requestStart();
      return;
    }
    if (recognitionRunning && lastActivityAt && now - lastActivityAt > 120000) {
      detachRecognition();
      scheduleRestart(200);
    }
  }, 2500);

  window.addEventListener('focus', () => {
    if (wantListening && !recognitionRunning && !startPending && !restartTimer) {
      requestStart();
    }
  });

  /* ------------------------------------------------------------- exports */

  function todayStamp() {
    const now = new Date();
    const pad = (value) => String(value).padStart(2, '0');
    return `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())}`;
  }

  function buildExportData(withAnswers) {
    const header = ['م', 'الرقم', 'بالعربية', 'بالفرنسية'];
    const rows = state.rows.map((row, index) => [
      index + 1,
      row.num,
      withAnswers ? row.ar : '',
      withAnswers ? row.fr : '',
    ]);
    return { header, rows };
  }

  function triggerDownload(blob, filename) {
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = filename;
    document.body.appendChild(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  }

  function exportXlsx(withAnswers) {
    const { header, rows } = buildExportData(withAnswers);
    const worksheet = XLSX.utils.aoa_to_sheet([header].concat(rows));
    worksheet['!cols'] = [{ wch: 6 }, { wch: 14 }, { wch: 48 }, { wch: 54 }];
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, withAnswers ? 'الإملاء' : 'ورقة الإملاء');
    workbook.Workbook = { Views: [{ RTL: true }] };
    const date = todayStamp();
    const name = withAnswers
      ? `إملاء كشوف النقاط بصوتك - الإجابات ${date}.xlsx`
      : `إملاء كشوف النقاط بصوتك - ورقة الإملاء ${date}.xlsx`;
    XLSX.writeFile(workbook, name, { compression: true });
    toast(withAnswers ? 'تم تصدير الملف مع الإجابات.' : 'تم تصدير ورقة الإملاء.', 'success');
  }

  function exportCsv() {
    const { header, rows } = buildExportData(true);
    const all = [header].concat(rows);
    const csv = all.map((row) => row.map((cell) => {
      const text = String(cell == null ? '' : cell);
      return /[",\n]/.test(text) ? '"' + text.replace(/"/g, '""') + '"' : text;
    }).join(',')).join('\r\n');
    const blob = new Blob(['\uFEFF' + csv], { type: 'text/csv;charset=utf-8;' });
    triggerDownload(blob, `إملاء كشوف النقاط بصوتك ${todayStamp()}.csv`);
    toast('تم تصدير ملف CSV.', 'success');
  }

  function exportXlsFallback(withAnswers) {
    const { header, rows } = buildExportData(withAnswers);
    const head = `<tr>${header.map((cell) => `<th>${escapeHtml(cell)}</th>`).join('')}</tr>`;
    const body = rows.map((row) => (
      `<tr>${row.map((cell) => `<td>${escapeHtml(cell)}</td>`).join('')}</tr>`
    )).join('');
    const html = `<!DOCTYPE html><html dir="rtl"><head><meta charset="utf-8">
      <style>table{border-collapse:collapse}th,td{border:1px solid #999;padding:6px 10px;font-family:Tahoma,Arial;font-size:14px}th{background:#eee}</style>
      </head><body><table>${head}${body}</table></body></html>`;
    const blob = new Blob(['\uFEFF' + html], { type: 'application/vnd.ms-excel;charset=utf-8' });
    triggerDownload(blob, `إملاء كشوف النقاط بصوتك ${todayStamp()}.xls`);
    toast('تم التصدير بصيغة Excel متوافقة.', 'success');
  }

  const XLSX_CDN_URL = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js';
  let xlsxLoadPromise = null;

  // The local vendor copy is preferred (works offline on localhost), but if
  // it is missing from the deployed site (e.g. not uploaded to GitHub Pages),
  // load SheetJS from its official CDN on demand instead of failing import.
  function ensureXlsxLibrary() {
    if (typeof XLSX !== 'undefined') return Promise.resolve(true);
    if (!xlsxLoadPromise) {
      xlsxLoadPromise = new Promise((resolve) => {
        const script = document.createElement('script');
        script.src = XLSX_CDN_URL;
        script.async = true;
        script.onload = () => resolve(typeof XLSX !== 'undefined');
        script.onerror = () => {
          xlsxLoadPromise = null;
          resolve(false);
        };
        document.head.appendChild(script);
      });
    }
    return xlsxLoadPromise;
  }

  function exportSheet(kind) {
    if (!state.rows.length) {
      toast('أضف رقمًا واحدًا على الأقل قبل التصدير.', 'warn');
      return;
    }
    if (kind === 'csv') {
      exportCsv();
      return;
    }
    const answers = kind === 'answers';
    const write = () => {
      try {
        exportXlsx(answers);
      } catch (error) {
        exportXlsFallback(answers);
      }
    };
    if (typeof XLSX !== 'undefined') {
      write();
      return;
    }
    ensureXlsxLibrary().then((loaded) => {
      if (loaded) write();
      else exportXlsFallback(answers);
    });
  }

  function parseImportedExcel(arrayBuffer, fileName) {
    if (typeof XLSX === 'undefined') {
      throw new Error('لم تُحمّل مكتبة Excel. تأكد من وجود مجلد vendor في المستودع أو من اتصال الإنترنت، ثم أعد المحاولة.');
    }
    // Some real-world workbooks fail only when styles/dates are requested;
    // retry with progressively simpler options before giving up.
    const attempts = [
      { type: 'array', cellDates: true, cellStyles: true, cellNF: true },
      { type: 'array', cellDates: true },
      { type: 'array' },
    ];
    let lastError = null;
    for (const options of attempts) {
      try {
        const workbook = XLSX.read(arrayBuffer, options);
        if (workbook.SheetNames.length) return { workbook, fileName };
        lastError = new Error('الملف لا يحتوي على أي ورقة عمل');
      } catch (error) {
        lastError = error;
      }
    }
    throw lastError || new Error('تعذرت قراءة الملف');
  }

  function getWorkbookWorksheet() {
    return importedWorkbook && activeWorkbookSheet
      ? importedWorkbook.Sheets[activeWorkbookSheet]
      : null;
  }

  function workbookStatusText(address) {
    const language = state.settings.lang === 'fr' ? 'الفرنسية' : 'العربية';
    const selection = address ? `الخلية ${address} · ` : 'انقر خلية، ثم استخدم الأسهم · ';
    return `${selection}↑↓ صفوف · ←→ أعمدة · Enter للصف التالي · لغة الإملاء: ${language}`;
  }

  function getWorkbookCellStyle(cell) {
    if (!cell || !importedWorkbook || !importedWorkbook.Styles || cell.s == null) return '';
    const styles = importedWorkbook.Styles;
    const xf = typeof cell.s === 'number'
      ? (styles.CellXf || [])[cell.s]
      : cell.s;
    if (!xf) return '';
    const declarations = [];
    const font = xf.font || (styles.Fonts || [])[xf.fontId];
    const fill = xf.fill || (styles.Fills || [])[xf.fillId];
    const border = xf.border || (styles.Borders || [])[xf.borderId];
    const colorValue = (color) => {
      if (!color || !color.rgb) return '';
      const rgb = String(color.rgb).replace(/^FF/i, '');
      return /^[0-9A-F]{6}$/i.test(rgb) ? `#${rgb}` : '';
    };
    if (font) {
      if (font.bold) declarations.push('font-weight:700');
      if (font.italic) declarations.push('font-style:italic');
      if (font.underline) declarations.push('text-decoration:underline');
      if (font.sz) declarations.push(`font-size:${Math.max(8, Math.min(36, font.sz))}pt`);
      const color = colorValue(font.color);
      if (color) declarations.push(`color:${color}`);
      if (font.name) {
        const fontName = String(font.name).replace(/[^a-zA-Z0-9 _-]/g, '');
        if (fontName) declarations.push(`font-family:${fontName},Arial,sans-serif`);
      }
    }
    if (fill && fill.fgColor) {
      const color = colorValue(fill.fgColor);
      if (color) declarations.push(`background-color:${color}`);
    }
    const alignment = xf.alignment;
    if (alignment) {
      if (['left', 'center', 'right', 'justify', 'general'].includes(alignment.horizontal)) {
        declarations.push(`text-align:${alignment.horizontal === 'general' ? 'left' : alignment.horizontal}`);
      }
      if (['top', 'center', 'bottom'].includes(alignment.vertical)) {
        declarations.push(`vertical-align:${alignment.vertical}`);
      }
      if (alignment.wrapText) declarations.push('white-space:normal');
      if (alignment.textRotation) declarations.push('writing-mode:vertical-rl');
    }
    if (border) {
      for (const sideName of ['left', 'right', 'top', 'bottom']) {
        const side = border[sideName];
        if (!side || !side.style) continue;
        const color = colorValue(side.color) || '#64748b';
        const width = /thick|double/.test(side.style) ? 2 : 1;
        const line = side.style === 'dashed' || side.style === 'dotted' ? 'dashed' : 'solid';
        declarations.push(`border-${sideName}:${width}px ${line} ${color}`);
      }
    }
    return declarations.join(';');
  }

  function renderWorkbookSheet() {
    const worksheet = getWorkbookWorksheet();
    if (!worksheet) return;
    const html = XLSX.utils.sheet_to_html(worksheet, { id: 'workbookTable' });
    const parsed = new DOMParser().parseFromString(html, 'text/html');
    const table = parsed.querySelector('table');
    if (!table) throw new Error('Could not render the worksheet');
    table.className = 'xlsx-table';
    table.dir = 'rtl';
    const range = worksheet['!ref'] ? XLSX.utils.decode_range(worksheet['!ref']) : {
      s: { r: 0, c: 0 },
      e: { r: 19, c: 9 },
    };
    const columnHeaders = [];
    const columnGroup = document.createElement('colgroup');
    const rowIndexColumn = document.createElement('col');
    rowIndexColumn.style.width = '42px';
    columnGroup.appendChild(rowIndexColumn);
    for (let column = range.s.c; column <= range.e.c; column += 1) {
      let label = '';
      let value = column + 1;
      while (value > 0) {
        const remainder = (value - 1) % 26;
        label = String.fromCharCode(65 + remainder) + label;
        value = Math.floor((value - 1) / 26);
      }
      columnHeaders.push(`<th class="xlsx-axis-column">${label}</th>`);
      const col = document.createElement('col');
      const width = (worksheet['!cols'] || [])[column];
      col.style.width = `${width && width.wch ? Math.max(32, width.wch * 8) : 100}px`;
      columnGroup.appendChild(col);
    }
    table.insertBefore(columnGroup, table.firstChild);
    table.insertAdjacentHTML('afterbegin', `<thead><tr><th class="xlsx-axis-corner"></th>${columnHeaders.join('')}</tr></thead>`);

    for (const cellElement of table.querySelectorAll('td[id^="workbookTable-"]')) {
      const address = cellElement.id.slice('workbookTable-'.length);
      let position = null;
      try {
        position = XLSX.utils.decode_cell(address);
      } catch (error) {
        continue;
      }
      const cell = worksheet[address];
      cellElement.dataset.address = address;
      cellElement.contentEditable = 'true';
      cellElement.tabIndex = 0;
      cellElement.setAttribute('role', 'gridcell');
      cellElement.setAttribute('aria-label', `الخلية ${address}`);
      try {
        cellElement.style.cssText += ';' + getWorkbookCellStyle(cell);
      } catch (error) {
        /* styling is optional; keep the cell usable */
      }
      const column = (worksheet['!cols'] || [])[position.c];
      if (column && column.wch) {
        cellElement.style.minWidth = `${Math.max(32, column.wch * 8)}px`;
        cellElement.style.width = `${Math.max(32, column.wch * 8)}px`;
      }
      if (cell && cell.z) cellElement.title = `تنسيق الرقم: ${cell.z}`;
    }

    for (const rowElement of table.querySelectorAll('tr')) {
      const firstCell = rowElement.querySelector('[data-address]');
      if (!firstCell) continue;
      let position = null;
      try {
        position = XLSX.utils.decode_cell(firstCell.dataset.address);
      } catch (error) {
        continue;
      }
      const rowHeader = document.createElement('th');
      rowHeader.className = 'xlsx-axis-row';
      rowHeader.textContent = String(position.r + 1);
      rowElement.insertBefore(rowHeader, rowElement.firstChild);
      const row = (worksheet['!rows'] || [])[position.r];
      if (row && row.hpt) rowElement.style.height = `${row.hpt * 96 / 72}px`;
    }
    el.workbookSheet.replaceChildren(table);
    el.workbookFileName.textContent = importedFileName;
    el.workbookCellStatus.textContent = workbookStatusText(activeWorkbookCell);
    selectWorkbookCell(activeWorkbookCell, false);
    renderWorkbookTabs();
  }

  // Simpler grid used only if the styled HTML rendering fails on an
  // unusual workbook; it keeps selection, editing and dictation working.
  function renderWorkbookSheetFallback() {
    const worksheet = getWorkbookWorksheet();
    if (!worksheet) return;
    let range;
    try {
      range = worksheet['!ref'] ? XLSX.utils.decode_range(worksheet['!ref']) : {
        s: { r: 0, c: 0 },
        e: { r: 19, c: 9 },
      };
    } catch (error) {
      range = { s: { r: 0, c: 0 }, e: { r: 19, c: 9 } };
    }
    const table = document.createElement('table');
    table.className = 'xlsx-table';
    table.dir = 'rtl';
    const headRow = document.createElement('tr');
    const corner = document.createElement('th');
    corner.className = 'xlsx-axis-corner';
    headRow.appendChild(corner);
    for (let column = range.s.c; column <= range.e.c; column += 1) {
      let label = '';
      let value = column + 1;
      while (value > 0) {
        label = String.fromCharCode(65 + ((value - 1) % 26)) + label;
        value = Math.floor((value - 1) / 26);
      }
      const header = document.createElement('th');
      header.className = 'xlsx-axis-column';
      header.textContent = label;
      headRow.appendChild(header);
    }
    const thead = document.createElement('thead');
    thead.appendChild(headRow);
    table.appendChild(thead);
    const tbody = document.createElement('tbody');
    for (let r = range.s.r; r <= range.e.r; r += 1) {
      const tr = document.createElement('tr');
      const rowHeader = document.createElement('th');
      rowHeader.className = 'xlsx-axis-row';
      rowHeader.textContent = String(r + 1);
      tr.appendChild(rowHeader);
      for (let c = range.s.c; c <= range.e.c; c += 1) {
        const address = XLSX.utils.encode_cell({ r, c });
        const cell = worksheet[address];
        const td = document.createElement('td');
        td.dataset.address = address;
        td.contentEditable = 'true';
        td.tabIndex = 0;
        td.setAttribute('role', 'gridcell');
        td.setAttribute('aria-label', `الخلية ${address}`);
        if (cell) {
          try {
            td.textContent = XLSX.utils.format_cell(cell);
          } catch (error) {
            td.textContent = cell.v == null ? '' : String(cell.v);
          }
        }
        tr.appendChild(td);
      }
      tbody.appendChild(tr);
    }
    table.appendChild(tbody);
    el.workbookSheet.replaceChildren(table);
    el.workbookFileName.textContent = importedFileName;
    el.workbookCellStatus.textContent = workbookStatusText(activeWorkbookCell);
    selectWorkbookCell(activeWorkbookCell, false);
    renderWorkbookTabs();
  }

  function renderActiveWorkbookSheet() {
    try {
      renderWorkbookSheet();
    } catch (error) {
      renderWorkbookSheetFallback();
    }
  }

  function renderWorkbookTabs() {
    el.workbookTabs.innerHTML = importedWorkbook.SheetNames.map((name) => (
      `<button class="workbook-tab${name === activeWorkbookSheet ? ' is-active' : ''}" type="button" data-sheet="${escapeHtml(name)}">${escapeHtml(name)}</button>`
    )).join('');
  }

  function openImportedWorkbook(parsed) {
    importedWorkbook = parsed.workbook;
    importedFileName = parsed.fileName;
    activeWorkbookSheet = importedWorkbook.SheetNames.find((name) => importedWorkbook.Sheets[name])
      || importedWorkbook.SheetNames[0];
    activeWorkbookCell = '';
    el.workbookView.hidden = false;
    $('.app-main').hidden = true;
    $('.topbar-tools').hidden = true;
    renderActiveWorkbookSheet();
    toast('تم فتح ورقة العمل. اختر خلية وابدأ الإملاء.', 'success');
  }

  function closeWorkbookView() {
    el.workbookView.hidden = true;
    $('.app-main').hidden = false;
    $('.topbar-tools').hidden = false;
    if (state.listening) stopListening();
  }

  function selectWorkbookCell(address, focus) {
    if (!address) return;
    const previous = el.workbookSheet.querySelector('.xlsx-cell-selected');
    if (previous) previous.classList.remove('xlsx-cell-selected');
    const cell = el.workbookSheet.querySelector(`[data-address="${address}"]`);
    if (!cell) return;
    activeWorkbookCell = address;
    cell.classList.add('xlsx-cell-selected');
    el.workbookCellStatus.textContent = workbookStatusText(address);
    if (focus) {
      cell.focus();
      const selection = window.getSelection();
      const range = document.createRange();
      range.selectNodeContents(cell);
      selection.removeAllRanges();
      selection.addRange(range);
    }
  }

  function ensureWorkbookCellExists(address, position) {
    if (el.workbookSheet.querySelector(`[data-address="${address}"]`)) return false;
    const worksheet = getWorkbookWorksheet();
    if (!worksheet) return false;
    const range = worksheet['!ref']
      ? XLSX.utils.decode_range(worksheet['!ref'])
      : { s: { r: 0, c: 0 }, e: { r: 0, c: 0 } };
    const outside = position.r < range.s.r || position.c < range.s.c
      || position.r > range.e.r || position.c > range.e.c;
    range.s.r = Math.min(range.s.r, position.r);
    range.s.c = Math.min(range.s.c, position.c);
    range.e.r = Math.max(range.e.r, position.r);
    range.e.c = Math.max(range.e.c, position.c);
    worksheet['!ref'] = XLSX.utils.encode_range(range);
    if (outside) renderActiveWorkbookSheet();
    return outside;
  }

  function moveWorkbookCell(cellElement, deltaRow, deltaColumn) {
    saveWorkbookCell(cellElement);
    const position = XLSX.utils.decode_cell(cellElement.dataset.address);
    const next = { r: position.r + deltaRow, c: position.c + deltaColumn };
    if (next.r < 0 || next.c < 0) return false;
    const address = XLSX.utils.encode_cell(next);
    ensureWorkbookCellExists(address, next);
    selectWorkbookCell(address, true);
    const target = el.workbookSheet.querySelector(`[data-address="${address}"]`);
    if (target) target.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    return true;
  }

  function saveWorkbookCell(cellElement) {
    const worksheet = getWorkbookWorksheet();
    const address = cellElement.dataset.address;
    if (!worksheet || !address) return;
    const text = cellElement.innerText.replace(/\u00a0/g, ' ').trim();
    const prior = worksheet[address];
    if (!text) {
      if (prior) {
        prior.v = '';
        prior.t = 's';
        delete prior.f;
        delete prior.w;
      }
      return;
    }
    if (prior && prior.t === 'n' && /^[-+]?\d+(?:[.,]\d+)?$/.test(text)) {
      prior.v = Number(text.replace(',', '.'));
      prior.t = 'n';
      delete prior.f;
    } else {
      worksheet[address] = Object.assign({}, prior || {}, { t: 's', v: text });
      delete worksheet[address].f;
    }
    delete worksheet[address].w;
  }

  function writeDictationToWorkbookCell(value, raw) {
    if (!importedWorkbook || el.workbookView.hidden || !activeWorkbookCell) {
      toast('اختر خلية في ورقة العمل أولًا.', 'warn');
      return false;
    }
    const worksheet = getWorkbookWorksheet();
    const address = activeWorkbookCell;
    const existing = worksheet[address] || {};
    worksheet[address] = Object.assign({}, existing, { t: 'n', v: N.round6(value) });
    delete worksheet[address].f;
    delete worksheet[address].w;
    const cellElement = el.workbookSheet.querySelector(`[data-address="${address}"]`);
    if (cellElement) {
      cellElement.textContent = XLSX.utils.format_cell(worksheet[address]);
      cellElement.classList.add('xlsx-dictated-cell');
    }
    const position = XLSX.utils.decode_cell(address);
    const nextPosition = { r: position.r + 1, c: position.c };
    const nextAddress = XLSX.utils.encode_cell(nextPosition);
    if (cellElement && !el.workbookSheet.querySelector(`[data-address="${nextAddress}"]`)) {
      const range = worksheet['!ref']
        ? XLSX.utils.decode_range(worksheet['!ref'])
        : { s: { r: 0, c: 0 }, e: { r: 0, c: 0 } };
      range.e.r = Math.max(range.e.r, nextPosition.r);
      range.e.c = Math.max(range.e.c, nextPosition.c);
      worksheet['!ref'] = XLSX.utils.encode_range(range);
      renderActiveWorkbookSheet();
    }
    selectWorkbookCell(nextAddress, false);
    const nextCell = el.workbookSheet.querySelector(`[data-address="${nextAddress}"]`);
    if (nextCell) nextCell.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    if (state.settings.beep) beep(true);
    if (state.settings.autoSpeak) {
      speak(state.settings.lang === 'fr' ? N.toFrenchWords(value) : N.toArabicWords(value), state.settings.lang);
    }
    showLive(raw, 'ok');
    setPreview(value);
    return true;
  }

  async function onImportFileChange(event) {
    const file = event.target.files && event.target.files[0];
    if (!file) return;
    try {
      const loaded = await ensureXlsxLibrary();
      if (!loaded) {
        throw new Error('لم تُحمّل مكتبة Excel. تأكد من وجود مجلد vendor في المستودع أو من اتصال الإنترنت، ثم أعد المحاولة.');
      }
      const buffer = await file.arrayBuffer();
      openImportedWorkbook(parseImportedExcel(buffer, file.name));
    } catch (error) {
      console.error('Excel import failed:', error);
      const detail = error && error.message
        ? String(error.message).split('\n')[0]
        : 'خطأ غير معروف';
      toast(`تعذر استيراد «${file.name}»: ${detail}. تأكد أن الملف بصيغة Excel غير محمية بكلمة مرور (xlsx أو xls أو csv)، وجرّب حفظه من Excel بهذه الصيغة ثم أعد المحاولة. إن استمر الخطأ انسخ هذه الرسالة للمساعدة.`, 'error', 15000);
    } finally {
      event.target.value = '';
    }
  }

  async function saveImportedWorkbook() {
    if (!importedWorkbook) return;
    const loaded = await ensureXlsxLibrary();
    if (!loaded) {
      toast('لم تُحمّل مكتبة Excel. تأكد من الاتصال بالإنترنت ثم أعد المحاولة.', 'error', 8000);
      return;
    }
    const baseName = importedFileName.replace(/\.(xlsx|xls|xlsm|csv)$/i, '');
    const filename = `${baseName || 'ورقة العمل'} - معدّل.xlsx`;
    try {
      XLSX.writeFile(importedWorkbook, filename, { compression: true });
      toast('تم تنزيل نسخة Excel المعدّلة.', 'success');
    } catch (error) {
      toast(`تعذر حفظ ملف Excel: ${error.message || error}`, 'error', 8000);
    }
  }

  function printSheet() {
    updatePrintMeta();
    window.print();
  }

  /* -------------------------------------------------------------- tools */

  function regenerateMissing() {
    let filled = 0;
    for (const row of state.rows) {
      if (!row.ar) {
        row.ar = N.toArabicWords(row.num);
        row.arManual = false;
        filled += 1;
      }
      if (!row.fr) {
        row.fr = N.toFrenchWords(row.num);
        row.frManual = false;
        filled += 1;
      }
    }
    if (filled) {
      renderRows();
      saveState();
      toast(`تم توليد ${filled} خلية فارغة.`, 'success');
    } else {
      toast('لا توجد خلايا فارغة لتوليدها.', 'info');
    }
  }

  function addManual() {
    const text = el.manualInput.value.trim();
    if (!text) {
      el.manualInput.focus();
      return;
    }
    const value = N.parse(text, state.settings.lang);
    if (value === null || Math.abs(value) > N.MAX_ABS) {
      toast('تعذر فهم المدخل. جرّب رقمًا مثل 23 أو كلمات مثل «ثلاثة وعشرون».', 'error');
      return;
    }
    addNumber(value, text, state.settings.lang);
    el.manualInput.value = '';
    el.manualInput.focus();
  }

  function addRange() {
    let from = Math.trunc(Number(el.genFrom.value));
    let to = Math.trunc(Number(el.genTo.value));
    const step = Math.max(1, Math.trunc(Number(el.genStep.value)) || 1);
    if (!Number.isFinite(from) || !Number.isFinite(to)) {
      toast('أدخل قيمتي «من» و«إلى» أولًا.', 'error');
      return;
    }
    if (from > to) {
      const swap = from;
      from = to;
      to = swap;
    }
    if (from < -N.MAX_ABS) from = -N.MAX_ABS;
    if (to > N.MAX_ABS) to = N.MAX_ABS;
    const wanted = Math.floor((to - from) / step) + 1;
    const values = [];
    for (let value = from; value <= to && values.length < MAX_BATCH; value += step) {
      values.push(value);
    }
    if (!values.length) {
      toast('النطاق فارغ.', 'warn');
      return;
    }
    appendNumbers(values, 'نطاق', state.settings.lang);
    toast(`أُضيف ${rowsLabel(values.length)} إلى الجدول.`, 'success');
    if (wanted > MAX_BATCH) {
      toast(`تمت إضافة أول ${MAX_BATCH} رقم فقط من النطاق.`, 'warn');
    }
  }

  function addRandom() {
    let from = Math.trunc(Number(el.genFrom.value));
    let to = Math.trunc(Number(el.genTo.value));
    if (!Number.isFinite(from) || !Number.isFinite(to) || from === to) {
      from = 1;
      to = 100;
    }
    if (from > to) {
      const swap = from;
      from = to;
      to = swap;
    }
    const span = to - from + 1;
    const values = [];
    for (let i = 0; i < 10; i += 1) {
      values.push(from + Math.floor(Math.random() * span));
    }
    appendNumbers(values, 'عشوائي', state.settings.lang);
    toast('أُضيفت ١٠ أرقام عشوائية.', 'success');
  }

  /* ------------------------------------------------------------ environment */

  function detectEnvironment() {
    const Ctor = window.SpeechRecognition || window.webkitSpeechRecognition;
    const messages = [];
    if (!Ctor) {
      messages.push('<strong>المتصفح لا يدعم الإملاء الصوتي.</strong> افتح التطبيق في Google Chrome أو Microsoft Edge.');
      el.btnMic.disabled = true;
      el.workbookMic.disabled = true;
      setStatus('error', 'غير مدعوم');
    }
    if (location.protocol === 'file:') {
      messages.push('يفضل تشغيل التطبيق عبر ملف <strong>Start.bat</strong> بدل فتح الملف مباشرة، حتى يعمل الميكروفون بموثوقية.');
    } else if (!window.isSecureContext) {
      messages.push('افتح التطبيق عبر <strong>localhost</strong> أو HTTPS حتى يسمح المتصفح باستخدام الميكروفون.');
    }
    if (navigator.onLine === false) {
      messages.push('لا يوجد اتصال بالإنترنت الآن. التعرف على الكلام يحتاج اتصالًا.');
    }
    const brands = navigator.userAgentData && Array.isArray(navigator.userAgentData.brands)
      ? navigator.userAgentData.brands.map((item) => item.brand)
      : [];
    const knownBrowser = brands.some((brand) => /Google Chrome|Microsoft Edge|Brave|Opera|Vivaldi|Samsung/i.test(brand));
    if (brands.length && !knownBrowser) {
      messages.push('هذه النافذة تعمل بمتصفح Chromium مدمج وقد لا تدعم خدمة التعرف على الكلام. شغّل <strong>Start.bat</strong> لفتح التطبيق في Chrome أو Edge.');
    }
    if (typeof XLSX === 'undefined') {
      messages.push('لم تُحمّل مكتبة Excel المحلية (vendor). ستُحمّل من الإنترنت تلقائيًا عند الاستيراد أو التصدير، ويُفضّل رفع مجلد <strong>vendor</strong> مع بقية الملفات.');
    }
    if (messages.length) {
      el.envBanner.innerHTML = messages.map((message) => `<p>${message}</p>`).join('');
      el.envBanner.hidden = false;
    }
  }

  /* ---------------------------------------------------------------- events */

  function closeExportMenu() {
    if (el.exportMenu.hidden) return;
    el.exportMenu.hidden = true;
    el.btnExport.setAttribute('aria-expanded', 'false');
  }

  function openClearDialog() {
    el.clearText.textContent = state.rows.length
      ? `سيتم حذف ${rowsLabel(state.rows.length)} من الجدول. لا يمكن التراجع عن هذه الخطوة.`
      : 'الجدول فارغ بالفعل.';
    el.clearDialog.returnValue = 'cancel';
    if (!el.clearDialog.open) el.clearDialog.showModal();
  }

  function onRowClick(event) {
    const numInput = event.target.closest('.num-input');
    if (numInput && el.rowsBody.contains(numInput)) {
      const tr = numInput.closest('tr');
      if (tr) activateDictationTarget(tr.dataset.id);
    }
    const startButton = event.target.closest('[data-action="start-mic"]');
    if (startButton) {
      startListening();
      return;
    }
    const button = event.target.closest('[data-act]');
    if (!button) return;
    const tr = button.closest('tr');
    const row = tr ? getRow(tr.dataset.id) : null;
    if (!row) return;
    if (button.dataset.act === 'speak') speakRow(row);
    else if (button.dataset.act === 'delete') deleteRow(row.id);
  }

  function onRowChange(event) {
    const input = event.target.closest('.num-input');
    if (input && el.rowsBody.contains(input)) commitNumberEdit(input);
  }

  function onRowKeydown(event) {
    if (event.key !== 'Enter' || event.isComposing) return;
    if (event.target.closest('.num-input') || event.target.closest('[data-field]')) {
      event.preventDefault();
      event.target.blur();
    }
  }

  function onRowFocusOut(event) {
    const cell = event.target.closest('[data-field]');
    if (!cell || !el.rowsBody.contains(cell)) return;
    const tr = cell.closest('tr');
    const row = tr ? getRow(tr.dataset.id) : null;
    if (!row) return;
    const field = cell.dataset.field;
    if (field !== 'ar' && field !== 'fr') return;
    const text = cell.innerText.replace(/\u00a0/g, ' ').replace(/\s+/g, ' ').trim();
    if (row[field] !== text) {
      row[field] = text;
      row[field + 'Manual'] = true;
      saveState();
    }
  }

  function bindEvents() {
    el.btnMic.addEventListener('click', toggleListening);
    el.btnImport.addEventListener('click', () => el.importFile.click());
    el.importFile.addEventListener('change', onImportFileChange);
    el.workbookMic.addEventListener('click', toggleListening);
    el.workbookSave.addEventListener('click', saveImportedWorkbook);
    el.workbookClose.addEventListener('click', closeWorkbookView);
    el.workbookLangAr.addEventListener('click', () => setLanguage('ar'));
    el.workbookLangFr.addEventListener('click', () => setLanguage('fr'));
    el.workbookTabs.addEventListener('click', (event) => {
      const tab = event.target.closest('[data-sheet]');
      if (!tab || !importedWorkbook) return;
      activeWorkbookSheet = tab.dataset.sheet;
      activeWorkbookCell = '';
      renderActiveWorkbookSheet();
    });
    el.workbookSheetWrap.addEventListener('click', (event) => {
      const cell = event.target.closest('[data-address]');
      if (cell && el.workbookSheet.contains(cell)) selectWorkbookCell(cell.dataset.address, false);
    });
    el.workbookSheetWrap.addEventListener('focusin', (event) => {
      const cell = event.target.closest('[data-address]');
      if (cell && el.workbookSheet.contains(cell)) selectWorkbookCell(cell.dataset.address, false);
    });
    el.workbookSheetWrap.addEventListener('input', (event) => {
      const cell = event.target.closest('[data-address]');
      if (cell && el.workbookSheet.contains(cell)) saveWorkbookCell(cell);
    });
    el.workbookSheetWrap.addEventListener('focusout', (event) => {
      const cell = event.target.closest('[data-address]');
      if (cell && el.workbookSheet.contains(cell)) saveWorkbookCell(cell);
    });
    el.workbookSheetWrap.addEventListener('keydown', (event) => {
      const cell = event.target.closest('[data-address]');
      if (!cell || event.isComposing || event.shiftKey || event.ctrlKey
        || event.altKey || event.metaKey) return;
      let deltaRow = 0;
      let deltaColumn = 0;
      if (event.key === 'ArrowUp') deltaRow = -1;
      else if (event.key === 'ArrowDown' || event.key === 'Enter') deltaRow = 1;
      else if (event.key === 'ArrowLeft') deltaColumn = 1;
      else if (event.key === 'ArrowRight') deltaColumn = -1;
      else return;
      // The worksheet is RTL: visual left is the next column (B after A).
      if (moveWorkbookCell(cell, deltaRow, deltaColumn)) event.preventDefault();
    });

    el.langAr.addEventListener('click', () => setLanguage('ar'));
    el.langFr.addEventListener('click', () => setLanguage('fr'));
    el.dialect.addEventListener('change', () => {
      if (state.settings.lang === 'fr') state.settings.dialectFr = el.dialect.value;
      else state.settings.dialectAr = el.dialect.value;
      saveState();
      if (state.listening) restartRecognition();
    });

    el.btnUndo.addEventListener('click', () => undoLast(false));
    el.btnClear.addEventListener('click', openClearDialog);
    el.btnClear2.addEventListener('click', () => {
      if (el.settingsDialog.open) el.settingsDialog.close('cancel');
      openClearDialog();
    });

    el.btnSettings.addEventListener('click', () => {
      syncSettingsUI();
      if (!el.settingsDialog.open) el.settingsDialog.showModal();
    });
    el.btnHelp.addEventListener('click', () => {
      if (!el.helpDialog.open) el.helpDialog.showModal();
    });
    el.btnPrint.addEventListener('click', printSheet);

    el.btnExport.addEventListener('click', (event) => {
      event.stopPropagation();
      const willOpen = el.exportMenu.hidden;
      el.exportMenu.hidden = !willOpen;
      el.btnExport.setAttribute('aria-expanded', String(willOpen));
    });
    el.exportMenu.addEventListener('click', (event) => {
      const button = event.target.closest('[data-export]');
      if (!button) return;
      closeExportMenu();
      exportSheet(button.dataset.export);
    });
    document.addEventListener('click', (event) => {
      if (!event.target.closest('.export-wrap')) closeExportMenu();
    });

    el.rowsBody.addEventListener('click', onRowClick);
    el.rowsBody.addEventListener('change', onRowChange);
    el.rowsBody.addEventListener('keydown', onRowKeydown);
    el.rowsBody.addEventListener('focusout', onRowFocusOut);

    for (const button of document.querySelectorAll('.example')) {
      button.addEventListener('click', () => {
        const value = Number(button.dataset.num);
        if (Number.isFinite(value)) addNumber(value, '', state.settings.lang);
      });
    }

    const settingInputs = [
      [el.setFillAr, 'fillAr'],
      [el.setFillFr, 'fillFr'],
      [el.setBeep, 'beep'],
      [el.setAutoSpeak, 'autoSpeak'],
      [el.setVoiceUndo, 'voiceUndo'],
    ];
    for (const [input, key] of settingInputs) {
      input.addEventListener('change', () => {
        state.settings[key] = input.checked;
        saveState();
      });
    }
    el.setShowRaw.addEventListener('change', () => {
      state.settings.showRaw = el.setShowRaw.checked;
      saveState();
      renderRows();
    });

    el.btnRegenerate.addEventListener('click', regenerateMissing);
    el.btnManualAdd.addEventListener('click', addManual);
    el.manualInput.addEventListener('keydown', (event) => {
      if (event.key === 'Enter') {
        event.preventDefault();
        addManual();
      }
    });
    el.btnGenerate.addEventListener('click', addRange);
    el.btnRandom.addEventListener('click', addRandom);
    for (const input of [el.genFrom, el.genTo, el.genStep]) {
      input.addEventListener('keydown', (event) => {
        if (event.key === 'Enter') {
          event.preventDefault();
          addRange();
        }
      });
    }

    el.clearDialog.addEventListener('close', () => {
      if (el.clearDialog.returnValue === 'confirm') clearAll();
    });
    for (const dialog of [el.settingsDialog, el.helpDialog, el.clearDialog]) {
      dialog.addEventListener('click', (event) => {
        if (event.target === dialog) dialog.close('cancel');
      });
    }

    window.addEventListener('beforeprint', updatePrintMeta);
    window.addEventListener('beforeunload', saveState);
    document.addEventListener('visibilitychange', () => {
      if (document.visibilityState === 'hidden') saveState();
    });
    window.addEventListener('online', () => toast('عاد الاتصال بالإنترنت.', 'success', 3000));
    window.addEventListener('offline', () => toast('انقطع الاتصال. التعرف على الكلام يحتاج إنترنت.', 'warn', 6000));
  }

  /* ----------------------------------------------------------------- init */

  loadState();
  populateDialects();
  updateLanguageUI();
  syncSettingsUI();
  renderRows();
  detectEnvironment();
  bindEvents();
})();
