/**
 * MoDa & Kobo Dynamic Data Batch Updater
 * Automatically detects Asset UID, fetches live submission data from MoDa,
 * compares MoDa Live Data vs Excel, and applies bulk PATCH updates safely.
 */

(function () {
  'use strict';

  if (window.__MODA_UPDATER_LOADED__) return;
  window.__MODA_UPDATER_LOADED__ = true;

  console.log('🚀 MoDa Data Batch Updater v1.1.2 loaded.');

  // Global State
  let detectedAssetUid = '';
  let liveInterceptedUid = '';
  let loadedWorkbook = null;
  let parsedDiffs = [];
  let isUpdating = false;
  let abortRequested = false;

  // Intercept network requests to capture Asset UID automatically
  const origFetch = window.fetch;
  window.fetch = async function (...args) {
    try {
      const url = typeof args[0] === 'string' ? args[0] : (args[0] && args[0].url ? args[0].url : '');
      const m = url.match(/\/api\/v2\/assets\/([a-zA-Z0-9_-]+)/);
      if (m && m[1] && m[1] !== 'undefined') {
        liveInterceptedUid = m[1];
        if (!detectedAssetUid) {
          detectedAssetUid = m[1];
          const input = document.getElementById('moda-asset-uid-input');
          if (input) input.value = detectedAssetUid;
        }
      }
    } catch (e) {}
    return origFetch.apply(this, args);
  };

  // Utility: Extract CSRF Token
  function getCsrfToken() {
    const match = document.cookie.match(/csrftoken=([^;]+)/);
    if (match) return match[1];
    const metaTag = document.querySelector('meta[name="csrf-token"]');
    if (metaTag) return metaTag.getAttribute('content');
    return '';
  }

  // Utility: Auto-detect Asset UID from URL, Intercept, or API
  async function detectAssetUid() {
    if (liveInterceptedUid) return liveInterceptedUid;

    const hashMatch = window.location.hash.match(/forms\/([a-zA-Z0-9_-]+)/);
    if (hashMatch) return hashMatch[1];

    const pathMatch = window.location.pathname.match(/(?:forms|assets)\/([a-zA-Z0-9_-]+)/);
    if (pathMatch) return pathMatch[1];

    const numMatch = window.location.pathname.match(/\/(\d+)\/?(?:#.*)?$/) || window.location.pathname.match(/\/(\d+)\/#/);
    const formIdFromUrl = numMatch ? numMatch[1] : '';

    try {
      const res = await fetch('/api/v2/assets/?format=json', { credentials: 'same-origin' });
      if (res.ok) {
        const data = await res.json();
        const results = data.results || (Array.isArray(data) ? data : []);

        if (formIdFromUrl) {
          const byId = results.find(a => String(a.id) === formIdFromUrl || (a.uid && a.uid.includes(formIdFromUrl)));
          if (byId) return byId.uid;
        }

        const currentTitle = document.title;
        const byTitle = results.find(a => a.name && currentTitle.includes(a.name));
        if (byTitle) return byTitle.uid;

        if (results.length > 0) return results[0].uid;
      }
    } catch (err) {
      console.warn('Asset detection error:', err);
    }

    return '';
  }

  // Inject Floating Button
  function injectTriggerButton() {
    if (document.getElementById('moda-updater-btn')) return;

    const btn = document.createElement('button');
    btn.id = 'moda-updater-btn';
    btn.innerHTML = `
      <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
        <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"></path>
        <polyline points="7 10 12 15 17 10"></polyline>
        <line x1="12" y1="15" x2="12" y2="3"></line>
      </svg>
      <span>تحديث البيانات من إكسل 📥</span>
    `;

    btn.addEventListener('click', openModal);
    document.body.appendChild(btn);
  }

  // Create Modal UI
  function createModal() {
    if (document.getElementById('moda-modal-overlay')) return;

    const overlay = document.createElement('div');
    overlay.id = 'moda-modal-overlay';
    overlay.innerHTML = `
      <div id="moda-modal-content">
        <!-- Header -->
        <div class="moda-modal-header">
          <div class="moda-modal-title">
            <h2>مزامنة وتحديث بيانات MoDa تلقائياً</h2>
            <span class="moda-badge">المقارنة الذكية مع المنصة ⚡</span>
          </div>
          <button class="moda-close-btn" id="moda-close-btn" title="إغلاق">&times;</button>
        </div>

        <!-- Body -->
        <div class="moda-modal-body">
          <!-- Info Row -->
          <div class="moda-info-box">
            <div class="moda-info-item">
              <strong>المشروع النشط (Asset UID):</strong>
              <input type="text" id="moda-asset-uid-input" class="moda-input-sm" placeholder="جاري الاكتشاف..." />
              <button class="moda-btn moda-btn-secondary" id="moda-detect-btn" style="padding: 4px 10px; font-size: 12px;">إعادة فحص 🔄</button>
            </div>
            <div class="moda-info-item">
              <strong>مصدر المقارنة المعتمد:</strong>
              <select id="moda-compare-mode" class="moda-input-sm" style="width: auto; font-weight: 600;">
                <option value="live" selected>⚡ مقارنة بيانات المنصة (MoDa الحالية) مع الإكسل</option>
                <option value="sheet">📑 مقارنة بين شيتات الإكسل (Final vs Original)</option>
              </select>
            </div>
          </div>

          <!-- Upload Dropzone -->
          <div class="moda-dropzone" id="moda-dropzone">
            <input type="file" id="moda-file-input" accept=".xlsx, .xls, .csv" style="display: none;" />
            <div class="moda-dropzone-icon">📊</div>
            <h3 id="moda-file-label">اسحب وأفلت ملف الإكسل هنا، أو انقر لاختياره</h3>
            <p>يدعم أي ملف إكسل يحتوي على عمود المعرف _id؛ سيتم فحص ومقارنة الأجوبة في المنصة لتحديثها</p>
          </div>

          <!-- Sheet Selection Row -->
          <div class="moda-sheet-select-row" id="moda-sheet-row" style="display: none;">
            <div style="display: flex; align-items: center; gap: 8px; flex: 1;">
              <strong>الشيت المعتمد للتحديث:</strong>
              <select id="moda-final-sheet" class="moda-input-sm" style="width: auto;"></select>
            </div>
            <div id="moda-orig-sheet-box" style="display: none; align-items: center; gap: 8px; flex: 1;">
              <strong>الشيت الأصلي للمقارنة:</strong>
              <select id="moda-orig-sheet" class="moda-input-sm" style="width: auto;"></select>
            </div>
            <button class="moda-btn moda-btn-secondary" id="moda-reanalyze-btn">إعادة المقارنة 🔍</button>
          </div>

          <!-- Fetching Status Message -->
          <div id="moda-live-status-alert" style="display: none; background: #e0f2fe; border: 1px solid #7dd3fc; color: #0369a1; padding: 12px 16px; border-radius: 8px; font-size: 13px; font-weight: 600;">
            جاري جلب البيانات الأصلية الحالية من MoDa لمقارنتها بدقة...
          </div>

          <!-- Stats Grid -->
          <div class="moda-stats-grid" id="moda-stats-grid" style="display: none;">
            <div class="moda-stat-card">
              <span class="moda-stat-title">إجمالي الزيارات بالملف</span>
              <span class="moda-stat-val" id="moda-stat-total">0</span>
            </div>
            <div class="moda-stat-card highlight">
              <span class="moda-stat-title">زيارات تختلف عن المنصة (ستُعدل)</span>
              <span class="moda-stat-val primary" id="moda-stat-changed-visits">0</span>
            </div>
            <div class="moda-stat-card">
              <span class="moda-stat-title">إجمالي الأجوبة المختلفة في الأسئلة</span>
              <span class="moda-stat-val warning" id="moda-stat-changed-fields">0</span>
            </div>
            <div class="moda-stat-card">
              <span class="moda-stat-title">الزيارات المحددة للتطبيق</span>
              <span class="moda-stat-val success" id="moda-stat-selected">0</span>
            </div>
          </div>

          <!-- Comparison Source Note -->
          <div id="moda-source-badge-note" style="display: none; font-size: 12px; font-weight: 600; color: #0284c7; padding: 4px 8px;"></div>

          <!-- Diff Container -->
          <div class="moda-diff-container" id="moda-diff-container" style="display: none;">
            <div class="moda-diff-toolbar">
              <input type="text" id="moda-diff-search" class="moda-search-input" placeholder="🔍 ابحث برقم الزيارة (ID) أو اسم السؤال..." />
              <div style="display: flex; gap: 10px; align-items: center;">
                <label style="font-size: 13px; cursor: pointer; display: flex; align-items: center; gap: 6px;">
                  <input type="checkbox" id="moda-select-all" checked />
                  تحديد جميع الزيارات المعدلة
                </label>
              </div>
            </div>

            <div class="moda-table-scroll">
              <table class="moda-diff-table" id="moda-diff-table">
                <thead>
                  <tr>
                    <th style="width: 40px; text-align: center;">تطبيق</th>
                    <th style="width: 140px;">رقم الزيارة (ID)</th>
                    <th style="width: 110px;">الأسئلة المختلفة</th>
                    <th>الأجوبة التي سيتم تعديلها (الجواب الحالي بالمنصة ⬅ الجواب الجديد بالإكسل)</th>
                  </tr>
                </thead>
                <tbody id="moda-diff-tbody"></tbody>
              </table>
            </div>
          </div>

          <!-- Progress Section -->
          <div class="moda-progress-box" id="moda-progress-box" style="display: none;">
            <div class="moda-progress-status">
              <span id="moda-progress-label">جاري تحديث الزيارات على المنصة...</span>
              <span id="moda-progress-percent">0%</span>
            </div>
            <div class="moda-progress-bar-bg">
              <div class="moda-progress-bar-fill" id="moda-progress-fill"></div>
            </div>
            <div class="moda-live-log" id="moda-live-log"></div>
          </div>
        </div>

        <!-- Footer -->
        <div class="moda-modal-footer">
          <div>
            <button class="moda-btn moda-btn-secondary" id="moda-cancel-btn">إغلاق</button>
          </div>
          <div style="display: flex; gap: 12px;">
            <button class="moda-btn moda-btn-danger" id="moda-stop-btn" style="display: none;">إيقاف العملية ⏸</button>
            <button class="moda-btn moda-btn-primary" id="moda-confirm-btn" disabled>
              تأكيد وتطبيق التعديلات على MoDa 🚀
            </button>
          </div>
        </div>
      </div>
    `;

    document.body.appendChild(overlay);

    // Event listeners
    document.getElementById('moda-close-btn').addEventListener('click', closeModal);
    document.getElementById('moda-cancel-btn').addEventListener('click', closeModal);

    const dropzone = document.getElementById('moda-dropzone');
    const fileInput = document.getElementById('moda-file-input');

    dropzone.addEventListener('click', () => fileInput.click());
    fileInput.addEventListener('change', handleFileSelect);

    dropzone.addEventListener('dragover', (e) => {
      e.preventDefault();
      dropzone.classList.add('dragover');
    });

    dropzone.addEventListener('dragleave', () => {
      dropzone.classList.remove('dragover');
    });

    dropzone.addEventListener('drop', (e) => {
      e.preventDefault();
      dropzone.classList.remove('dragover');
      if (e.dataTransfer.files.length > 0) {
        fileInput.files = e.dataTransfer.files;
        handleFileSelect();
      }
    });

    document.getElementById('moda-detect-btn').addEventListener('click', async () => {
      const uid = await detectAssetUid();
      if (uid) {
        detectedAssetUid = uid;
        document.getElementById('moda-asset-uid-input').value = uid;
      } else {
        alert('يرجى كتابة Asset UID في الحقل يدوياً (يمكنك نسخه من رابط الصفحة أو إعدادات النموذج).');
      }
    });

    document.getElementById('moda-compare-mode').addEventListener('change', (e) => {
      const isSheetMode = e.target.value === 'sheet';
      document.getElementById('moda-orig-sheet-box').style.display = isSheetMode ? 'flex' : 'none';
      if (loadedWorkbook) processWorkbookComparison();
    });

    document.getElementById('moda-diff-search').addEventListener('input', renderDiffTable);
    document.getElementById('moda-select-all').addEventListener('change', toggleSelectAll);
    document.getElementById('moda-confirm-btn').addEventListener('click', startBatchUpdate);
    document.getElementById('moda-stop-btn').addEventListener('click', () => {
      abortRequested = true;
      logMessage('⚠️ تم طلب إيقاف التحديث من قبل المستخدم...');
    });
  }

  async function openModal() {
    createModal();
    const overlay = document.getElementById('moda-modal-overlay');
    overlay.classList.add('active');

    detectedAssetUid = await detectAssetUid();
    const uidInput = document.getElementById('moda-asset-uid-input');
    if (detectedAssetUid) {
      uidInput.value = detectedAssetUid;
    }
  }

  function closeModal() {
    if (isUpdating) {
      if (!confirm('التحديث جاري حالياً. هل أنت متأكد من الإغلاق؟')) return;
    }
    const overlay = document.getElementById('moda-modal-overlay');
    if (overlay) overlay.classList.remove('active');
  }

  // Handle File Selection
  async function handleFileSelect() {
    const fileInput = document.getElementById('moda-file-input');
    if (!fileInput.files.length) return;

    const file = fileInput.files[0];
    document.getElementById('moda-file-label').innerHTML = `📄 ${file.name} (${(file.size / 1024).toFixed(1)} KB)`;

    const reader = new FileReader();
    reader.onload = function (e) {
      const data = new Uint8Array(e.target.result);
      if (typeof XLSX === 'undefined') {
        alert('خطأ: مكتبة SheetJS غير متوفرة!');
        return;
      }
      loadedWorkbook = XLSX.read(data, { type: 'array' });
      setupSheetOptions(loadedWorkbook);
      processWorkbookComparison();
    };
    reader.readAsArrayBuffer(file);
  }

  function setupSheetOptions(wb) {
    const sheetRow = document.getElementById('moda-sheet-row');
    const finalSelect = document.getElementById('moda-final-sheet');
    const origSelect = document.getElementById('moda-orig-sheet');

    finalSelect.innerHTML = '';
    origSelect.innerHTML = '';

    wb.SheetNames.forEach(name => {
      finalSelect.innerHTML += `<option value="${name}">${name}</option>`;
      origSelect.innerHTML += `<option value="${name}">${name}</option>`;
    });

    if (wb.SheetNames.includes('Final version')) finalSelect.value = 'Final version';
    else if (wb.SheetNames.includes('Compare_02')) finalSelect.value = 'Compare_02';

    if (wb.SheetNames.includes('Orginal Version')) origSelect.value = 'Orginal Version';
    else if (wb.SheetNames.includes('Original Version')) origSelect.value = 'Original Version';

    sheetRow.style.display = 'flex';
    document.getElementById('moda-reanalyze-btn').onclick = processWorkbookComparison;
  }

  // Fetch Live Submissions from MoDa by list of IDs
  async function fetchLiveMoDaSubmissions(assetUid, ids) {
    const liveMap = new Map();
    const batchSize = 100;
    const alertBox = document.getElementById('moda-live-status-alert');
    alertBox.style.display = 'block';

    for (let i = 0; i < ids.length; i += batchSize) {
      const batchIds = ids.slice(i, i + batchSize).map(Number);
      alertBox.innerText = `⏳ جاري جلب السجلات الحالية من قاعدة بيانات MoDa للمقارنة (${Math.min(i + batchSize, ids.length)} من ${ids.length})...`;

      try {
        const queryParam = encodeURIComponent(JSON.stringify({ _id: { $in: batchIds } }));
        const res = await fetch(`/api/v2/assets/${assetUid}/data/?query=${queryParam}&format=json`, {
          credentials: 'same-origin'
        });

        if (res.ok) {
          const data = await res.json();
          const results = data.results || (Array.isArray(data) ? data : []);
          results.forEach(sub => {
            if (sub._id) liveMap.set(String(sub._id).trim(), sub);
          });
        }
      } catch (err) {
        console.warn('Error fetching live batch:', err);
      }
    }

    alertBox.style.display = 'none';
    return liveMap;
  }

  // Main Comparison Logic
  async function processWorkbookComparison() {
    if (!loadedWorkbook) return;

    const compareMode = document.getElementById('moda-compare-mode').value;
    const finalSheetName = document.getElementById('moda-final-sheet').value;
    const finalSheet = loadedWorkbook.Sheets[finalSheetName];

    if (!finalSheet) {
      alert('الشيت المحدد غير موجود!');
      return;
    }

    const finalRows = XLSX.utils.sheet_to_json(finalSheet, { header: 1, defval: null });
    if (finalRows.length < 2) {
      alert('الملف لا يحتوي على صفوف كافية!');
      return;
    }

    const row0 = finalRows[0] || [];
    const row1 = finalRows[1] || [];

    let headersXml = [];
    let headersLabel = [];
    let dataStartIndex = 1;

    const row1HasId = row1.some(h => String(h).trim() === '_id' || String(h).trim().toLowerCase() === 'id');
    const row0HasId = row0.some(h => String(h).trim() === '_id' || String(h).trim().toLowerCase() === 'id');

    if (row1HasId) {
      headersXml = row1;
      headersLabel = row0;
      dataStartIndex = 2;
    } else if (row0HasId) {
      headersXml = row0;
      headersLabel = row0;
      dataStartIndex = 1;
    } else {
      headersXml = row1.length > 0 ? row1 : row0;
      headersLabel = row0;
      dataStartIndex = row1.length > 0 ? 2 : 1;
    }

    let idColIdx = headersXml.findIndex(h => String(h).trim() === '_id');
    if (idColIdx === -1) idColIdx = headersXml.findIndex(h => String(h).trim().toLowerCase() === 'id');
    if (idColIdx === -1) idColIdx = headersLabel.findIndex(h => String(h).trim() === '_id');

    if (idColIdx === -1) {
      alert('تعذر العثور على عمود المعرف (_id أو ID) في الملف!');
      return;
    }

    const ignoreColumns = new Set([
      's.n', 'start', 'today', 'end', 'imei', 'deviceid', 'subscriberid', 'simserial',
      'phonenumber', 'username', '_id', '_uuid', '_submission_time', '_validation_status',
      '_notes', '_status', '_submitted_by', '__version__', '_tags', '_index', 'instanceid'
    ]);

    const excelIds = [];
    for (let i = dataStartIndex; i < finalRows.length; i++) {
      const val = finalRows[i][idColIdx];
      if (val !== null && val !== undefined && String(val).trim() !== '') {
        excelIds.push(String(val).trim());
      }
    }

    let origLiveMap = new Map();
    let origSheetMap = new Map();

    const assetUid = (document.getElementById('moda-asset-uid-input').value || '').trim();
    const sourceNote = document.getElementById('moda-source-badge-note');

    if (compareMode === 'live' && assetUid) {
      origLiveMap = await fetchLiveMoDaSubmissions(assetUid, excelIds);
      if (origLiveMap.size > 0) {
        sourceNote.style.display = 'block';
        sourceNote.innerHTML = `✅ المصدر: تم جلب ومطابقة (${origLiveMap.size}) زيارة مباشرة من سيرفر MoDa الحية`;
      }
    } else {
      const origSheetName = document.getElementById('moda-orig-sheet').value;
      const origSheet = loadedWorkbook.Sheets[origSheetName];
      if (origSheet) {
        const origRows = XLSX.utils.sheet_to_json(origSheet, { header: 1, defval: null });
        for (let i = dataStartIndex; i < origRows.length; i++) {
          const val = origRows[i][idColIdx];
          if (val !== null && val !== undefined && String(val).trim() !== '') {
            origSheetMap.set(String(val).trim(), origRows[i]);
          }
        }
      }
      sourceNote.style.display = 'block';
      sourceNote.innerHTML = `📑 المصدر: مقارنة شيت (${finalSheetName}) مع شيت (${origSheetName}) في ملف الإكسل`;
    }

    parsedDiffs = [];
    let totalRows = 0;
    let totalChangedFields = 0;

    for (let i = dataStartIndex; i < finalRows.length; i++) {
      const rowFinal = finalRows[i];
      const idVal = rowFinal[idColIdx];
      if (idVal === null || idVal === undefined || String(idVal).trim() === '') continue;

      totalRows++;
      const idStr = String(idVal).trim();
      const changes = [];

      if (compareMode === 'live' && origLiveMap.size > 0) {
        const liveSub = origLiveMap.get(idStr);
        if (liveSub) {
          for (let c = 0; c < headersXml.length; c++) {
            const xmlKey = String(headersXml[c] || '').trim();
            const colLabel = String(headersLabel[c] || xmlKey).trim();
            if (!xmlKey || ignoreColumns.has(xmlKey.toLowerCase())) continue;

            const valFinal = rowFinal[c];
            let valLive = liveSub[xmlKey];
            if (valLive === undefined) {
              const matchedKey = Object.keys(liveSub).find(k => k.endsWith('/' + xmlKey));
              if (matchedKey) valLive = liveSub[matchedKey];
            }

            const strFinal = valFinal === null || valFinal === undefined ? '' : String(valFinal).trim();
            const strLive = valLive === null || valLive === undefined ? '' : String(valLive).trim();

            if (strFinal !== strLive && !(strFinal === '' && strLive === '')) {
              changes.push({
                xml: xmlKey,
                label: colLabel,
                oldVal: strLive || '(فارغ بالمنصة)',
                newVal: strFinal || '(فارغ)',
                rawNewVal: valFinal
              });
              totalChangedFields++;
            }
          }
        }
      } else {
        const rowOrig = origSheetMap.get(idStr);
        for (let c = 0; c < headersXml.length; c++) {
          const xmlKey = String(headersXml[c] || '').trim();
          const colLabel = String(headersLabel[c] || xmlKey).trim();
          if (!xmlKey || ignoreColumns.has(xmlKey.toLowerCase())) continue;

          const valFinal = rowFinal[c];
          const valOrig = rowOrig ? rowOrig[c] : null;

          const strFinal = valFinal === null || valFinal === undefined ? '' : String(valFinal).trim();
          const strOrig = valOrig === null || valOrig === undefined ? '' : String(valOrig).trim();

          if (strFinal !== strOrig && !(strFinal === '' && strOrig === '')) {
            changes.push({
              xml: xmlKey,
              label: colLabel,
              oldVal: strOrig || '(فارغ)',
              newVal: strFinal || '(فارغ)',
              rawNewVal: valFinal
            });
            totalChangedFields++;
          }
        }
      }

      if (changes.length > 0) {
        parsedDiffs.push({
          id: idStr,
          selected: true,
          changes: changes
        });
      }
    }

    document.getElementById('moda-stats-grid').style.display = 'grid';
    document.getElementById('moda-diff-container').style.display = 'flex';

    document.getElementById('moda-stat-total').innerText = totalRows;
    document.getElementById('moda-stat-changed-visits').innerText = parsedDiffs.length;
    document.getElementById('moda-stat-changed-fields').innerText = totalChangedFields;
    document.getElementById('moda-stat-selected').innerText = parsedDiffs.length;

    renderDiffTable();

    const confirmBtn = document.getElementById('moda-confirm-btn');
    if (parsedDiffs.length > 0) {
      confirmBtn.removeAttribute('disabled');
      confirmBtn.innerHTML = `تأكيد وتطبيق التعديلات (${parsedDiffs.length} زيارة) 🚀`;
    } else {
      confirmBtn.setAttribute('disabled', 'true');
      confirmBtn.innerHTML = `لا توجد فروقات للتطبيق (البيانات متطابقة)`;
    }
  }

  // Render Diff Table with clear cards and correct text direction
  function renderDiffTable() {
    const tbody = document.getElementById('moda-diff-tbody');
    const searchTerm = (document.getElementById('moda-diff-search').value || '').trim().toLowerCase();

    tbody.innerHTML = '';

    const filtered = parsedDiffs.filter(d => {
      if (!searchTerm) return true;
      if (d.id.includes(searchTerm)) return true;
      return d.changes.some(c => c.xml.toLowerCase().includes(searchTerm) || c.label.toLowerCase().includes(searchTerm));
    });

    if (filtered.length === 0) {
      tbody.innerHTML = `<tr><td colspan="4" style="text-align:center; padding: 20px; color: #64748b;">لا توجد سجلات مطابقة للبحث</td></tr>`;
      return;
    }

    filtered.forEach((diffItem) => {
      const tr = document.createElement('tr');

      // Build isolated LTR question cards to prevent Bidi inversion
      const previewHtml = diffItem.changes.slice(0, 3).map(c => `
        <div class="diff-question-card">
          <div class="diff-question-title">
            <span>❓ ${c.label}</span>
            <span style="font-weight: normal; color: #64748b; font-family: monospace;">(${c.xml})</span>
          </div>
          <div class="diff-values-row">
            <span style="font-size: 11px; color: #991b1b; font-weight: 600;">الجواب في MoDa:</span>
            <span class="val-box val-old-box" title="الجواب الحالي">${c.oldVal}</span>
            <span class="val-arrow-icon">➔</span>
            <span style="font-size: 11px; color: #166534; font-weight: 600;">الجواب الجديد:</span>
            <span class="val-box val-new-box" title="الجواب الجديد">${c.newVal}</span>
          </div>
        </div>
      `).join('');

      const moreCount = diffItem.changes.length - 3;
      const moreHtml = moreCount > 0 ? `<div style="font-size: 11px; color: #0284c7; font-weight: 600; padding: 4px;">+ ${moreCount} أسئلة مختلفة أخرى...</div>` : '';

      tr.innerHTML = `
        <td style="text-align: center;">
          <input type="checkbox" class="moda-row-checkbox" data-id="${diffItem.id}" ${diffItem.selected ? 'checked' : ''} />
        </td>
        <td>
          <strong style="color: #0369a1; font-family: monospace; font-size: 14px;">${diffItem.id}</strong>
        </td>
        <td>
          <span class="moda-badge">${diffItem.changes.length} أسئلة</span>
        </td>
        <td>
          ${previewHtml}
          ${moreHtml}
        </td>
      `;

      tbody.appendChild(tr);
    });

    tbody.querySelectorAll('.moda-row-checkbox').forEach(chk => {
      chk.addEventListener('change', (e) => {
        const id = e.target.getAttribute('data-id');
        const item = parsedDiffs.find(d => d.id === id);
        if (item) item.selected = e.target.checked;
        updateSelectedCount();
      });
    });
  }

  function toggleSelectAll(e) {
    const checked = e.target.checked;
    parsedDiffs.forEach(d => d.selected = checked);
    renderDiffTable();
    updateSelectedCount();
  }

  function updateSelectedCount() {
    const selectedCount = parsedDiffs.filter(d => d.selected).length;
    document.getElementById('moda-stat-selected').innerText = selectedCount;
    const confirmBtn = document.getElementById('moda-confirm-btn');
    if (selectedCount > 0) {
      confirmBtn.removeAttribute('disabled');
      confirmBtn.innerHTML = `تأكيد وتطبيق التعديلات (${selectedCount} زيارة) 🚀`;
    } else {
      confirmBtn.setAttribute('disabled', 'true');
      confirmBtn.innerHTML = `يرجى تحديد زيارة واحدة على الأقل`;
    }
  }

  function logMessage(msg) {
    const logBox = document.getElementById('moda-live-log');
    if (!logBox) return;
    const line = document.createElement('div');
    line.innerText = `[${new Date().toLocaleTimeString()}] ${msg}`;
    logBox.appendChild(line);
    logBox.scrollTop = logBox.scrollHeight;
  }

  // Execute Batch Updates
  async function startBatchUpdate() {
    const assetUidInput = document.getElementById('moda-asset-uid-input');
    const assetUid = (assetUidInput.value || '').trim();

    if (!assetUid) {
      alert('يرجى تحديد أو إدخال Asset UID للمشروع أولاً!');
      assetUidInput.focus();
      return;
    }

    const selectedItems = parsedDiffs.filter(d => d.selected);
    if (selectedItems.length === 0) {
      alert('لم تقم بتحديد أي زيارات لتحديثها!');
      return;
    }

    const csrfToken = getCsrfToken();
    if (!confirm(`هل أنت متأكد من تطبيق تعديل الأجوبة على ${selectedItems.length} زيارة في MoDa مباشرة؟`)) {
      return;
    }

    isUpdating = true;
    abortRequested = false;

    document.getElementById('moda-confirm-btn').style.display = 'none';
    document.getElementById('moda-stop-btn').style.display = 'inline-flex';
    document.getElementById('moda-progress-box').style.display = 'flex';

    const fill = document.getElementById('moda-progress-fill');
    const percentTxt = document.getElementById('moda-progress-percent');
    const statusLabel = document.getElementById('moda-progress-label');

    logMessage(`🚀 بدء عملية تحديث الأجوبة لـ ${selectedItems.length} زيارة في المشروع (${assetUid})...`);

    let successCount = 0;
    let failCount = 0;

    for (let i = 0; i < selectedItems.length; i++) {
      if (abortRequested) {
        logMessage('🛑 تم إيقاف العملية بواسطة المستخدم.');
        break;
      }

      const item = selectedItems[i];
      const subId = parseInt(item.id, 10);

      const updateData = {};
      item.changes.forEach(c => {
        let v = c.rawNewVal;
        if (typeof v === 'string' && /^-?\d+(\.\d+)?$/.test(v.trim())) {
          v = Number(v.trim());
        }
        updateData[c.xml] = v;
      });

      const payload = {
        payload: {
          submission_ids: [subId],
          data: updateData,
          confirm: true
        }
      };

      try {
        statusLabel.innerText = `جاري تحديث الزيارة (${i + 1} من ${selectedItems.length}): ID ${item.id}...`;

        const res = await fetch(`/api/v2/assets/${assetUid}/data/bulk/`, {
          method: 'PATCH',
          headers: {
            'Content-Type': 'application/json',
            'X-CSRFToken': csrfToken,
            'X-Requested-With': 'XMLHttpRequest'
          },
          credentials: 'same-origin',
          body: JSON.stringify(payload)
        });

        if (res.ok) {
          successCount++;
          logMessage(`✅ [نجاح] الزيارة ID: ${item.id} تم تحديث أجوبة (${item.changes.length}) أسئلة.`);
        } else {
          const errText = await res.text();
          failCount++;
          logMessage(`❌ [خطأ] الزيارة ID: ${item.id} - رمز: ${res.status}. ${errText.slice(0, 100)}`);
        }
      } catch (err) {
        failCount++;
        logMessage(`❌ [فشل اتصال] الزيارة ID: ${item.id}: ${err.message}`);
      }

      const pct = Math.round(((i + 1) / selectedItems.length) * 100);
      fill.style.width = `${pct}%`;
      percentTxt.innerText = `${pct}%`;

      await new Promise(r => setTimeout(r, 120));
    }

    isUpdating = false;
    document.getElementById('moda-stop-btn').style.display = 'none';
    document.getElementById('moda-confirm-btn').style.display = 'inline-flex';
    document.getElementById('moda-confirm-btn').innerText = 'تم الانتهاء بنجاح! 🎉';
    document.getElementById('moda-confirm-btn').disabled = true;

    statusLabel.innerText = `اكتملت العملية! نجح: ${successCount} | فشل: ${failCount}`;
    logMessage(`🏁 انتهت العملية بالكامل. الإجمالي الناجح: ${successCount}، الفاشل: ${failCount}`);

    if (successCount > 0) {
      setTimeout(() => {
        if (confirm(`تم تحديث ${successCount} زيارة بنجاح في MoDa! هل تريد إعادة تحميل جدول البيانات الآن لرؤية التحديثات؟`)) {
          window.location.reload();
        }
      }, 500);
    }
  }

  // Initialize
  function init() {
    injectTriggerButton();
    window.addEventListener('hashchange', injectTriggerButton);
    setInterval(injectTriggerButton, 3000);
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})();
