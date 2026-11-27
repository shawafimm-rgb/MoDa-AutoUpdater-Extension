/**
 * MoDa & Kobo Dynamic Data Batch Updater
 * Automatically detects Asset UID, parses any Excel format, compares differences,
 * and patches updates safely via KoboToolbox API v2 using current browser session.
 */

(function () {
  'use strict';

  // Prevent multiple injections
  if (window.__MODA_UPDATER_LOADED__) return;
  window.__MODA_UPDATER_LOADED__ = true;

  console.log('🚀 MoDa Data Batch Updater Extension loaded.');

  // Global State
  let detectedAssetUid = '';
  let parsedDiffs = []; // [{ id, rowData, changes: [{ xml, label, oldVal, newVal }] }]
  let isUpdating = false;
  let abortRequested = false;

  // 1. Utility: Extract CSRF Token
  function getCsrfToken() {
    const match = document.cookie.match(/csrftoken=([^;]+)/);
    if (match) return match[1];
    const metaTag = document.querySelector('meta[name="csrf-token"]');
    if (metaTag) return metaTag.getAttribute('content');
    return '';
  }

  // 2. Utility: Extract Asset UID from URL or DOM
  function detectAssetUid() {
    // A: Check hash, e.g., #/forms/aXYZ12345/data/table
    const hashMatch = window.location.hash.match(/forms\/([a-zA-Z0-9_-]+)/);
    if (hashMatch) return hashMatch[1];

    // B: Check pathname, e.g., /forms/aXYZ12345/... or /assets/aXYZ12345/
    const pathMatch = window.location.pathname.match(/(?:forms|assets)\/([a-zA-Z0-9_-]+)/);
    if (pathMatch) return pathMatch[1];

    // C: Check links inside DOM
    const formLink = document.querySelector('a[href*="#/forms/"]');
    if (formLink) {
      const m = formLink.getAttribute('href').match(/forms\/([a-zA-Z0-9_-]+)/);
      if (m) return m[1];
    }

    return '';
  }

  // 3. Inject Floating Button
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

    btn.addEventListener('click', () => {
      openModal();
    });

    document.body.appendChild(btn);
  }

  // 4. Build and Inject Modal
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
            <span class="moda-badge">الإصدار المرن 1.0</span>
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
              <button class="moda-btn moda-btn-secondary" id="moda-detect-btn" style="padding: 4px 10px; font-size: 12px;">إعادة فحص</button>
            </div>
            <div class="moda-info-item">
              <strong>حالة الجلسة:</strong>
              <span id="moda-session-status" style="color: var(--moda-success); font-weight: 600;">متصل بالمتصفح (Active Session)</span>
            </div>
          </div>

          <!-- Upload Dropzone -->
          <div class="moda-dropzone" id="moda-dropzone">
            <input type="file" id="moda-file-input" accept=".xlsx, .xls, .csv" style="display: none;" />
            <div class="moda-dropzone-icon">📊</div>
            <h3 id="moda-file-label">اسحب وأفلت ملف الإكسل هنا، أو انقر لاختياره</h3>
            <p>يدعم ملفات مقارنة MoDa مع الشيتات (Final version / Orginal Version) أو أي ملف يحتوي على عمود المعرف _id</p>
          </div>

          <!-- Sheet Selector (Dynamic) -->
          <div class="moda-sheet-select-row" id="moda-sheet-row" style="display: none;">
            <div style="display: flex; align-items: center; gap: 10px; flex: 1;">
              <strong>الشيت المعتمد (النسخة النهائية):</strong>
              <select id="moda-final-sheet" class="moda-input-sm" style="width: auto;"></select>
            </div>
            <div style="display: flex; align-items: center; gap: 10px; flex: 1;">
              <strong>الشيت الأصلي (للمقارنة):</strong>
              <select id="moda-orig-sheet" class="moda-input-sm" style="width: auto;"></select>
            </div>
            <button class="moda-btn moda-btn-secondary" id="moda-reanalyze-btn">إعادة المقارنة</button>
          </div>

          <!-- Stats Grid -->
          <div class="moda-stats-grid" id="moda-stats-grid" style="display: none;">
            <div class="moda-stat-card">
              <span class="moda-stat-title">إجمالي الزيارات بالملف</span>
              <span class="moda-stat-val" id="moda-stat-total">0</span>
            </div>
            <div class="moda-stat-card highlight">
              <span class="moda-stat-title">زيارات طرأ عليها تعديل</span>
              <span class="moda-stat-val primary" id="moda-stat-changed-visits">0</span>
            </div>
            <div class="moda-stat-card">
              <span class="moda-stat-title">إجمالي الحقول والأسئلة المعدلة</span>
              <span class="moda-stat-val warning" id="moda-stat-changed-fields">0</span>
            </div>
            <div class="moda-stat-card">
              <span class="moda-stat-title">الزيارات المحددة للتطبيق</span>
              <span class="moda-stat-val success" id="moda-stat-selected">0</span>
            </div>
          </div>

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
                    <th style="width: 100px;">الحقول المعدلة</th>
                    <th>تفاصيل الأسئلة والتعديلات (القديم ⬅ الجديد)</th>
                  </tr>
                </thead>
                <tbody id="moda-diff-tbody">
                  <!-- Rows injected here -->
                </tbody>
              </table>
            </div>
          </div>

          <!-- Progress Section -->
          <div class="moda-progress-box" id="moda-progress-box" style="display: none;">
            <div class="moda-progress-status">
              <span id="moda-progress-label">جاري تحديث الزيارات...</span>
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

    document.getElementById('moda-detect-btn').addEventListener('click', () => {
      const uid = detectAssetUid();
      if (uid) {
        detectedAssetUid = uid;
        document.getElementById('moda-asset-uid-input').value = uid;
      } else {
        alert('لم يتم العثور على Asset UID في الرابط الحالي تلقائياً. يرجى التأكد من أنك فاتح صفحة الجدول (Tableview) أو أدخله يدوياً.');
      }
    });

    document.getElementById('moda-diff-search').addEventListener('input', filterDiffTable);
    document.getElementById('moda-select-all').addEventListener('change', toggleSelectAll);
    document.getElementById('moda-confirm-btn').addEventListener('click', startBatchUpdate);
    document.getElementById('moda-stop-btn').addEventListener('click', () => {
      abortRequested = true;
      logMessage('⚠️ تم طلب إيقاف التحديث من قبل المستخدم...');
    });
  }

  function openModal() {
    createModal();
    const overlay = document.getElementById('moda-modal-overlay');
    overlay.classList.add('active');

    // Auto-detect UID
    detectedAssetUid = detectAssetUid();
    const uidInput = document.getElementById('moda-asset-uid-input');
    if (detectedAssetUid) {
      uidInput.value = detectedAssetUid;
    } else {
      // Try fetching assets from API
      fetchAssetsList();
    }
  }

  function closeModal() {
    if (isUpdating) {
      if (!confirm('التحديث جاري حالياً. هل أنت متأكد من الإغلاق؟')) return;
    }
    const overlay = document.getElementById('moda-modal-overlay');
    if (overlay) overlay.classList.remove('active');
  }

  // Fetch project assets list from MoDa API if not directly in URL
  async function fetchAssetsList() {
    try {
      const res = await fetch('/api/v2/assets/?format=json', { credentials: 'same-origin' });
      if (!res.ok) return;
      const data = await res.json();
      if (data && data.results && data.results.length > 0) {
        // Find best match with current page title
        const currentTitle = document.title;
        let matched = data.results.find(a => currentTitle.includes(a.name));
        if (!matched) matched = data.results[0];
        detectedAssetUid = matched.uid;
        document.getElementById('moda-asset-uid-input').value = detectedAssetUid;
        console.log('✅ Auto-detected Asset UID from API:', detectedAssetUid);
      }
    } catch (err) {
      console.warn('Could not auto-fetch asset UID:', err);
    }
  }

  // 5. Handle File Selection and Parsing
  let loadedWorkbook = null;

  async function handleFileSelect() {
    const fileInput = document.getElementById('moda-file-input');
    if (!fileInput.files.length) return;

    const file = fileInput.files[0];
    document.getElementById('moda-file-label').innerHTML = `📄 ${file.name} (${(file.size / 1024).toFixed(1)} KB)`;

    const reader = new FileReader();
    reader.onload = function (e) {
      const data = new Uint8Array(e.target.result);
      if (typeof XLSX === 'undefined') {
        alert('خطأ: مكتبة قراءة ملفات الإكسل غير جاهزة!');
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

    // Auto-select smart defaults
    if (wb.SheetNames.includes('Final version')) finalSelect.value = 'Final version';
    else if (wb.SheetNames.includes('Compare_02')) finalSelect.value = 'Compare_02';

    if (wb.SheetNames.includes('Orginal Version')) origSelect.value = 'Orginal Version';
    else if (wb.SheetNames.includes('Original Version')) origSelect.value = 'Original Version';

    sheetRow.style.display = 'flex';
    document.getElementById('moda-reanalyze-btn').onclick = processWorkbookComparison;
  }

  // 6. Generic Flexible Comparison Logic
  function processWorkbookComparison() {
    if (!loadedWorkbook) return;

    const finalSheetName = document.getElementById('moda-final-sheet').value;
    const origSheetName = document.getElementById('moda-orig-sheet').value;

    const finalSheet = loadedWorkbook.Sheets[finalSheetName];
    const origSheet = loadedWorkbook.Sheets[origSheetName];

    if (!finalSheet) {
      alert('الشيت المحدد غير موجود!');
      return;
    }

    const finalRows = XLSX.utils.sheet_to_json(finalSheet, { header: 1, defval: null });
    const origRows = origSheet ? XLSX.utils.sheet_to_json(origSheet, { header: 1, defval: null }) : [];

    if (finalRows.length < 2) {
      alert('الملف لا يحتوي على صفوف بيانات كافية!');
      return;
    }

    // Determine headers:
    // If row 1 has XML codes (e.g. no spaces, codes like SCHAttendReg, and contains _id):
    const row0 = finalRows[0] || [];
    const row1 = finalRows[1] || [];

    let headersXml = [];
    let headersLabel = [];
    let dataStartIndex = 1;

    // Check where _id exists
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
      // Fallback
      headersXml = row1.length > 0 ? row1 : row0;
      headersLabel = row0;
      dataStartIndex = row1.length > 0 ? 2 : 1;
    }

    // Find _id index
    let idColIdx = headersXml.findIndex(h => String(h).trim() === '_id');
    if (idColIdx === -1) idColIdx = headersXml.findIndex(h => String(h).trim().toLowerCase() === 'id');
    if (idColIdx === -1) idColIdx = headersLabel.findIndex(h => String(h).trim() === '_id');

    if (idColIdx === -1) {
      alert('تعذر العثور على عمود المعرف (_id أو ID) في الملف! يرجى التأكد من وجود عمود _id.');
      return;
    }

    // System columns to ignore during diff
    const ignoreColumns = new Set([
      's.n', 'start', 'today', 'end', 'imei', 'deviceid', 'subscriberid', 'simserial',
      'phonenumber', 'username', '_id', '_uuid', '_submission_time', '_validation_status',
      '_notes', '_status', '_submitted_by', '__version__', '_tags', '_index', 'instanceid'
    ]);

    // Build Original Map by _id (if original sheet exists)
    const origMap = new Map();
    if (origRows.length > dataStartIndex) {
      for (let i = dataStartIndex; i < origRows.length; i++) {
        const row = origRows[i];
        const idVal = row[idColIdx];
        if (idVal !== null && idVal !== undefined && String(idVal).trim() !== '') {
          origMap.set(String(idVal).trim(), row);
        }
      }
    }

    // Compare and extract diffs
    parsedDiffs = [];
    let totalRows = 0;
    let totalChangedFields = 0;

    for (let i = dataStartIndex; i < finalRows.length; i++) {
      const rowFinal = finalRows[i];
      const idVal = rowFinal[idColIdx];
      if (idVal === null || idVal === undefined || String(idVal).trim() === '') continue;

      totalRows++;
      const idStr = String(idVal).trim();
      const rowOrig = origMap.get(idStr);

      const changes = [];

      for (let c = 0; c < headersXml.length; c++) {
        const xmlKey = String(headersXml[c] || '').trim();
        const colLabel = String(headersLabel[c] || xmlKey).trim();

        if (!xmlKey || ignoreColumns.has(xmlKey.toLowerCase())) continue;

        const valFinal = rowFinal[c];
        const valOrig = rowOrig ? rowOrig[c] : null;

        const strFinal = valFinal === null || valFinal === undefined ? '' : String(valFinal).trim();
        const strOrig = valOrig === null || valOrig === undefined ? '' : String(valOrig).trim();

        // If different and not both empty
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

      if (changes.length > 0) {
        parsedDiffs.push({
          id: idStr,
          selected: true,
          changes: changes
        });
      }
    }

    // Update Stats
    document.getElementById('moda-stats-grid').style.display = 'grid';
    document.getElementById('moda-diff-container').style.display = 'flex';

    document.getElementById('moda-stat-total').innerText = totalRows;
    document.getElementById('moda-stat-changed-visits').innerText = parsedDiffs.length;
    document.getElementById('moda-stat-changed-fields').innerText = totalChangedFields;
    document.getElementById('moda-stat-selected').innerText = parsedDiffs.length;

    renderDiffTable();

    // Enable button
    const confirmBtn = document.getElementById('moda-confirm-btn');
    if (parsedDiffs.length > 0) {
      confirmBtn.removeAttribute('disabled');
      confirmBtn.innerHTML = `تأكيد وتطبيق التعديلات (${parsedDiffs.length} زيارة) 🚀`;
    } else {
      confirmBtn.setAttribute('disabled', 'true');
      confirmBtn.innerHTML = `لا توجد تعديلات لتطبيقها`;
    }
  }

  // 7. Render Diff Table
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
      tbody.innerHTML = `<tr><td colspan="4" style="text-align:center; padding: 20px; color: #64748b;">لا توجد نتائج مطابقة للبحث</td></tr>`;
      return;
    }

    filtered.forEach((diffItem, idx) => {
      const tr = document.createElement('tr');

      // Sample preview of first 3 changes
      const previewHtml = diffItem.changes.slice(0, 3).map(c => `
        <div style="margin-bottom: 4px; font-size: 12px;">
          <strong>${c.label || c.xml}:</strong> 
          <span class="val-old">${c.oldVal}</span>
          <span class="val-arrow">➔</span>
          <span class="val-new">${c.newVal}</span>
        </div>
      `).join('');

      const moreCount = diffItem.changes.length - 3;
      const moreHtml = moreCount > 0 ? `<div style="font-size: 11px; color: #0284c7;">+ ${moreCount} أسئلة أخرى...</div>` : '';

      tr.innerHTML = `
        <td style="text-align: center;">
          <input type="checkbox" class="moda-row-checkbox" data-id="${diffItem.id}" ${diffItem.selected ? 'checked' : ''} />
        </td>
        <td>
          <strong style="color: #0369a1; font-family: monospace; font-size: 13px;">${diffItem.id}</strong>
        </td>
        <td>
          <span class="moda-badge">${diffItem.changes.length} حقول</span>
        </td>
        <td>
          ${previewHtml}
          ${moreHtml}
        </td>
      `;

      tbody.appendChild(tr);
    });

    // Wire individual checkboxes
    tbody.querySelectorAll('.moda-row-checkbox').forEach(chk => {
      chk.addEventListener('change', (e) => {
        const id = e.target.getAttribute('data-id');
        const item = parsedDiffs.find(d => d.id === id);
        if (item) item.selected = e.target.checked;
        updateSelectedCount();
      });
    });
  }

  function filterDiffTable() {
    renderDiffTable();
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

  // 8. Execute Batch Updates via KoboToolbox API v2 PATCH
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
    if (!csrfToken) {
      if (!confirm('لم يتم العثور على رمز csrftoken تلقائياً. هل تريد المتابعة بالاعتماد على كوكيز الجلسة فقط؟')) return;
    }

    if (!confirm(`هل أنت متأكد من تطبيق التعديلات على ${selectedItems.length} زيارة في MoDa مباشرة؟ لا يمكن التراجع التلقائي عن هذه العملية.`)) {
      return;
    }

    // Switch UI to Progress Mode
    isUpdating = true;
    abortRequested = false;

    document.getElementById('moda-confirm-btn').style.display = 'none';
    document.getElementById('moda-stop-btn').style.display = 'inline-flex';
    document.getElementById('moda-progress-box').style.display = 'flex';

    const fill = document.getElementById('moda-progress-fill');
    const percentTxt = document.getElementById('moda-progress-percent');
    const statusLabel = document.getElementById('moda-progress-label');

    logMessage(`🚀 بدء عملية التحديث لـ ${selectedItems.length} زيارة في المشروع (${assetUid})...`);

    let successCount = 0;
    let failCount = 0;

    for (let i = 0; i < selectedItems.length; i++) {
      if (abortRequested) {
        logMessage('🛑 تم إيقاف العملية بواسطة المستخدم.');
        break;
      }

      const item = selectedItems[i];
      const subId = parseInt(item.id, 10);

      // Build data dictionary with correct types
      const updateData = {};
      item.changes.forEach(c => {
        let v = c.rawNewVal;
        // Parse numbers if strictly numeric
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
          logMessage(`✅ [نجاح] الزيارة ID: ${item.id} تم تحديث (${item.changes.length}) حقول.`);
        } else {
          const errText = await res.text();
          failCount++;
          logMessage(`❌ [خطأ] الزيارة ID: ${item.id} - رمز الاستجابة: ${res.status}. ${errText.slice(0, 100)}`);
        }
      } catch (err) {
        failCount++;
        logMessage(`❌ [فشل اتصال] الزيارة ID: ${item.id}: ${err.message}`);
      }

      // Update progress bar
      const pct = Math.round(((i + 1) / selectedItems.length) * 100);
      fill.style.width = `${pct}%`;
      percentTxt.innerText = `${pct}%`;

      // Small delay (120ms) to respect rate limits
      await new Promise(r => setTimeout(r, 120));
    }

    // Done
    isUpdating = false;
    document.getElementById('moda-stop-btn').style.display = 'none';
    document.getElementById('moda-confirm-btn').style.display = 'inline-flex';
    document.getElementById('moda-confirm-btn').innerText = 'تم الانتهاء بنجاح! 🎉';
    document.getElementById('moda-confirm-btn').disabled = true;

    statusLabel.innerText = `اكتملت العملية! نجح: ${successCount} | فشل: ${failCount}`;
    logMessage(`🏁 انتهت العملية بالكامل. الإجمالي الناجح: ${successCount}، الفاشل: ${failCount}`);

    if (successCount > 0) {
      setTimeout(() => {
        if (confirm(`تم تحديث ${successCount} زيارة بنجاح على MoDa! هل تريد إعادة تحميل جدول البيانات لتحديث الشاشة الآن؟`)) {
          window.location.reload();
        }
      }, 500);
    }
  }

  // 9. Auto-Inject button once page is ready
  function init() {
    injectTriggerButton();

    // Re-check for Single Page App navigation (hash changes)
    window.addEventListener('hashchange', () => {
      injectTriggerButton();
    });

    setInterval(injectTriggerButton, 3000);
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})();
