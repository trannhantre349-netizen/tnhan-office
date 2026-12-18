/*!
 * app.js — lớp giao diện cho TNhan Gỡ Khóa Sửa Office.
 * Toàn bộ xử lý diễn ra trong RAM trên trình duyệt, không gửi file đi đâu.
 * Không dùng innerHTML, không eval, không inline style.
 */
(function () {
  'use strict';

  var U = window.OfficeUnlock;
  var CFB = window.CfbReader;
  var Crypto = window.OfficeCrypto;
  var ACCEPTED = ['xlsx', 'xlsm', 'docx', 'docm', 'pptx', 'pptm'];
  var LEGACY_STREAMS = ['Workbook', 'Book', 'WordDocument', 'PowerPoint Document'];
  var KIND_LABEL = { excel: 'Excel', word: 'Word', powerpoint: 'PowerPoint' };
  var THEME_KEY = 'tnhan-office-theme';
  var THEMES = ['auto', 'light', 'dark'];
  var THEME_LABEL = { auto: 'Tự động', light: 'Sáng', dark: 'Tối' };
  var TOAST_MS = 4200;

  var dom = {
    dropzone: document.getElementById('dropzone'),
    fileInput: document.getElementById('file-input'),
    errorBox: document.getElementById('error-box'),
    resultCard: document.getElementById('result-card'),
    metaName: document.getElementById('meta-name'),
    metaSize: document.getElementById('meta-size'),
    metaType: document.getElementById('meta-type'),
    macroWarning: document.getElementById('macro-warning'),
    outputName: document.getElementById('output-name'),
    outputExt: document.getElementById('output-ext'),
    toolbar: document.getElementById('locks-toolbar'),
    locksCount: document.getElementById('locks-count'),
    locksList: document.getElementById('locks-list'),
    noLocks: document.getElementById('no-locks'),
    unlockBtn: document.getElementById('unlock-btn'),
    downloadDecryptedBtn: document.getElementById('download-decrypted-btn'),
    decryptCard: document.getElementById('decrypt-card'),
    passwordInput: document.getElementById('password-input'),
    passwordToggle: document.getElementById('password-toggle'),
    decryptProgress: document.getElementById('decrypt-progress'),
    decryptProgressText: document.getElementById('decrypt-progress-text'),
    decryptProgressBar: document.getElementById('decrypt-progress-bar'),
    decryptError: document.getElementById('decrypt-error'),
    decryptBtn: document.getElementById('decrypt-btn'),
    decryptCancelBtn: document.getElementById('decrypt-cancel-btn'),
    resetBtn: document.getElementById('reset-btn'),
    summary: document.getElementById('summary'),
    selectAll: document.getElementById('select-all'),
    selectNone: document.getElementById('select-none'),
    themeToggle: document.getElementById('theme-toggle'),
    themeLabel: document.getElementById('theme-label'),
    toast: document.getElementById('toast'),
    modeSingle: document.getElementById('mode-single'),
    modeBatch: document.getElementById('mode-batch'),
    singleMode: document.getElementById('single-mode'),
    batchMode: document.getElementById('batch-mode'),
    optUnprotect: document.getElementById('opt-unprotect'),
    optHidden: document.getElementById('opt-hidden'),
    optVeryHidden: document.getElementById('opt-veryhidden'),
    batchDropzone: document.getElementById('batch-dropzone'),
    batchFileInput: document.getElementById('batch-file-input'),
    queueList: document.getElementById('queue-list'),
    queueEmpty: document.getElementById('queue-empty'),
    queueProgress: document.getElementById('queue-progress'),
    progressText: document.getElementById('progress-text'),
    progressBar: document.getElementById('progress-bar'),
    batchRunBtn: document.getElementById('batch-run-btn'),
    batchCancelBtn: document.getElementById('batch-cancel-btn'),
    batchClearBtn: document.getElementById('batch-clear-btn'),
    batchResetBtn: document.getElementById('batch-reset-btn'),
    batchSummary: document.getElementById('batch-summary')
  };

  var state = {
    file: null,
    buffer: null,
    analysis: null,
    objectUrls: [],
    busy: false,
    wasDecrypted: false,
    encryptionInfo: null,
    encryptedPackage: null,
    worker: null,
    decryptBusy: false
  };

  var STATUS_LABEL = {
    pending: 'Chờ',
    processing: 'Đang xử lý',
    done: 'Xong',
    noprotect: 'Không có khóa',
    error: 'Lỗi'
  };

  var EDIT_LOCK_TYPES = {
    sheetProtection: true,
    workbookProtection: true,
    fileSharing: true,
    documentProtection: true,
    writeProtection: true,
    readOnlyRecommended: true,
    modifyVerifier: true
  };

  var SHORT_ERROR = {
    OLE2: 'File cũ (.xls/.doc/.ppt) hoặc đặt mật khẩu mở file — chỉ hỗ trợ ở chế độ 1 file.',
    INVALID: 'Không phải tài liệu Office OOXML hợp lệ.',
    EMPTY: 'File rỗng hoặc không đọc được nội dung.',
    UNLOCK_FAILED: 'Không gỡ được khóa nào trên file này.',
    NO_ZIP_LIB: 'Thiếu thư viện JSZip để đọc file nén.'
  };

  var CRYPTO_ERROR = {
    CRYPTO_PASSWORD: 'Mật khẩu mở file không đúng. Vui lòng kiểm tra lại.',
    CRYPTO_UNSUPPORTED: 'Kiểu mã hóa của file này chưa được hỗ trợ.',
    CRYPTO_CORRUPT: 'Không đọc được dữ liệu mã hóa của file.',
    CRYPTO_INPUT: 'Dữ liệu mã hóa không hợp lệ.'
  };

  var batch = {
    mode: 'single',
    items: [],
    running: false,
    controller: null,
    seq: 0
  };

  var toastTimer = null;

  /* ------------------------------ Tiện ích ------------------------------ */

  function show(el, visible) {
    if (!el) return;
    if (visible) el.classList.remove('is-hidden');
    else el.classList.add('is-hidden');
  }

  function setText(el, text) {
    if (el) el.textContent = text;
  }

  function formatBytes(bytes) {
    if (!isFinite(bytes) || bytes < 0) return '—';
    if (bytes < 1024) return bytes + ' B';
    var units = ['KB', 'MB', 'GB'];
    var value = bytes / 1024;
    var i = 0;
    while (value >= 1024 && i < units.length - 1) { value /= 1024; i++; }
    return (value >= 10 ? Math.round(value) : Math.round(value * 10) / 10) + ' ' + units[i];
  }

  function showToast(message, isError) {
    if (!dom.toast) return;
    setText(dom.toast, message);
    dom.toast.classList.toggle('is-error', !!isError);
    show(dom.toast, true);
    if (toastTimer) window.clearTimeout(toastTimer);
    toastTimer = window.setTimeout(function () {
      show(dom.toast, false);
    }, TOAST_MS);
  }

  function showError(message) {
    setText(dom.errorBox, message);
    show(dom.errorBox, !!message);
  }

  function trackUrl(url) {
    state.objectUrls.push(url);
  }

  function releaseUrls() {
    for (var i = 0; i < state.objectUrls.length; i++) {
      try { URL.revokeObjectURL(state.objectUrls[i]); } catch (err) { /* bỏ qua */ }
    }
    state.objectUrls = [];
  }

  /* ------------------------------- Giao diện ---------------------------- */

  function currentTheme() {
    try {
      var saved = window.localStorage.getItem(THEME_KEY);
      if (saved === 'light' || saved === 'dark') return saved;
    } catch (err) { /* bỏ qua */ }
    return 'auto';
  }

  function applyTheme(theme) {
    if (theme === 'light' || theme === 'dark') {
      document.documentElement.setAttribute('data-theme', theme);
    } else {
      document.documentElement.removeAttribute('data-theme');
    }
    setText(dom.themeLabel, THEME_LABEL[theme]);
    try {
      if (theme === 'auto') window.localStorage.removeItem(THEME_KEY);
      else window.localStorage.setItem(THEME_KEY, theme);
    } catch (err) { /* bỏ qua */ }
  }

  function cycleTheme() {
    var next = THEMES[(THEMES.indexOf(currentTheme()) + 1) % THEMES.length];
    applyTheme(next);
  }

  function setBusy(busy) {
    state.busy = busy;
    dom.dropzone.classList.toggle('is-dragover', false);
    if (busy) {
      dom.unlockBtn.disabled = true;
      setText(dom.unlockBtn, 'Đang xử lý…');
    } else {
      setText(dom.unlockBtn, 'Gỡ khóa đã chọn & tải file');
      updateUnlockState();
    }
  }

  function updateUnlockState() {
    if (state.busy) return;
    var boxes = dom.locksList.querySelectorAll('input[type="checkbox"]');
    var checked = 0;
    for (var i = 0; i < boxes.length; i++) {
      if (boxes[i].checked) checked++;
    }
    dom.unlockBtn.disabled = checked === 0;
    setText(dom.locksCount, boxes.length ? 'Đã chọn ' + checked + '/' + boxes.length + ' khóa' : '');
  }

  function setAllChecked(checked) {
    var boxes = dom.locksList.querySelectorAll('input[type="checkbox"]');
    for (var i = 0; i < boxes.length; i++) boxes[i].checked = checked;
    updateUnlockState();
  }

  function renderLocks(locks) {
    dom.locksList.textContent = '';

    if (!locks.length) {
      show(dom.toolbar, false);
      show(dom.noLocks, true);
      dom.unlockBtn.disabled = true;
      return;
    }

    show(dom.noLocks, false);
    show(dom.toolbar, true);

    locks.forEach(function (lock, index) {
      var id = 'lock-' + index;
      var item = document.createElement('li');
      item.className = 'lock-item';

      var checkbox = document.createElement('input');
      checkbox.className = 'lock-check';
      checkbox.type = 'checkbox';
      checkbox.id = id;
      checkbox.checked = true;
      checkbox.setAttribute('data-lock-id', lock.id);
      checkbox.addEventListener('change', updateUnlockState);

      var body = document.createElement('div');
      body.className = 'lock-body';

      var label = document.createElement('label');
      label.className = 'lock-label';
      label.setAttribute('for', id);
      label.textContent = lock.title;

      var detail = document.createElement('p');
      detail.className = 'lock-detail';
      detail.textContent = lock.detail;

      var part = document.createElement('span');
      part.className = 'lock-part';
      part.textContent = lock.part;

      body.appendChild(label);
      body.appendChild(detail);
      body.appendChild(part);
      item.appendChild(checkbox);
      item.appendChild(body);
      dom.locksList.appendChild(item);
    });

    updateUnlockState();
  }

  function defaultBaseName(file, ext) {
    var generated = U.outputFileName(file ? file.name : 'file', ext);
    return U.sanitizeBaseName(generated.replace(/\.[A-Za-z0-9]+$/, ''), 'file-mo-khoa');
  }

  function renderFileInfo(file, analysis, ext) {
    setText(dom.metaName, file.name);
    setText(dom.metaSize, formatBytes(file.size) + ' (' + file.size.toLocaleString('vi-VN') + ' byte)');
    var kindLabel = KIND_LABEL[analysis.kind] || 'Office';
    setText(dom.metaType, kindLabel + ' — ' + U.describeExtension(ext));
    if (dom.outputName) dom.outputName.value = defaultBaseName(file, ext);
    setText(dom.outputExt, '.' + ext);
    setText(dom.macroWarning, U.MESSAGES.MACRO);
    show(dom.macroWarning, !!analysis.hasMacro);
    show(dom.resultCard, true);
  }

  /* -------------------------------- Xử lý ------------------------------- */

  function clearResult() {
    releaseUrls();
    stopWorker();
    state.file = null;
    state.buffer = null;
    state.analysis = null;
    state.wasDecrypted = false;
    state.encryptionInfo = null;
    state.encryptedPackage = null;
    state.decryptBusy = false;
    dom.locksList.textContent = '';
    dom.fileInput.value = '';
    show(dom.resultCard, false);
    show(dom.toolbar, false);
    show(dom.noLocks, false);
    show(dom.summary, false);
    show(dom.macroWarning, false);
    show(dom.downloadDecryptedBtn, false);
    show(dom.decryptCard, false);
    show(dom.decryptProgress, false);
    show(dom.decryptError, false);
    setText(dom.decryptError, '');
    if (dom.passwordInput) {
      dom.passwordInput.value = '';
      dom.passwordInput.type = 'password';
      dom.passwordInput.disabled = false;
    }
    if (dom.passwordToggle) {
      dom.passwordToggle.disabled = false;
      setText(dom.passwordToggle, 'Hiện');
      dom.passwordToggle.setAttribute('aria-label', 'Hiện mật khẩu');
    }
    if (dom.decryptBtn) dom.decryptBtn.disabled = false;
    show(dom.decryptCancelBtn, false);
    setText(dom.decryptProgressText, '0%');
    if (dom.decryptProgressBar) dom.decryptProgressBar.value = 0;
    showError('');
    setText(dom.metaName, '—');
    setText(dom.metaSize, '—');
    setText(dom.metaType, '—');
    setText(dom.macroWarning, '');
    setText(dom.outputExt, '');
    if (dom.outputName) dom.outputName.value = '';
    setText(dom.summary, '');
    setText(dom.locksCount, '');
    dom.unlockBtn.disabled = true;
    setText(dom.unlockBtn, 'Gỡ khóa đã chọn & tải file');
  }

  /* ------------------------- Mật khẩu mở file --------------------------- */

  function stopWorker() {
    if (state.worker) {
      try { state.worker.terminate(); } catch (err) { /* bỏ qua */ }
      state.worker = null;
    }
  }

  function updateDecryptProgress(pct) {
    if (dom.decryptProgressBar) dom.decryptProgressBar.value = pct;
    setText(dom.decryptProgressText, pct + '%');
  }

  function setDecryptBusy(busy) {
    state.decryptBusy = busy;
    show(dom.decryptProgress, busy);
    if (busy) updateDecryptProgress(0);
    if (dom.decryptBtn) dom.decryptBtn.disabled = busy;
    if (dom.passwordInput) dom.passwordInput.disabled = busy;
    if (dom.passwordToggle) dom.passwordToggle.disabled = busy;
    show(dom.decryptCancelBtn, busy);
    show(dom.decryptError, false);
  }

  function showDecryptPanel(infoBytes, pkgBytes) {
    state.encryptionInfo = infoBytes;
    state.encryptedPackage = pkgBytes;
    show(dom.resultCard, false);
    show(dom.decryptCard, true);
    showError('');
    if (dom.passwordInput) {
      dom.passwordInput.value = '';
      dom.passwordInput.type = 'password';
      dom.passwordInput.focus();
    }
  }

  function routeOle2(buffer, file, ext) {
    if (!CFB || !Crypto) {
      showError('Thiếu mô-đun đọc file mã hoá. Hãy tải lại trang.');
      showToast('Thiếu mô-đun xử lý file mã hoá.', true);
      return;
    }

    var cfb;
    try {
      cfb = CFB.open(new Uint8Array(buffer));
    } catch (err) {
      showError('Không đọc được cấu trúc file OLE2 (có thể bị hỏng).');
      showToast('File OLE2 không hợp lệ.', true);
      return;
    }

    if (cfb.hasStream('EncryptionInfo') && cfb.hasStream('EncryptedPackage')) {
      var infoBytes;
      var pkgBytes;
      try {
        infoBytes = cfb.readStream('EncryptionInfo');
        pkgBytes = cfb.readStream('EncryptedPackage');
      } catch (err) {
        showError('Không đọc được dữ liệu mã hoá của file.');
        showToast('Không đọc được dữ liệu mã hoá.', true);
        return;
      }
      var desc = Crypto.describeEncryption(infoBytes);
      if (!desc.supported) {
        showError('File dùng kiểu mã hoá chưa được hỗ trợ (chỉ hỗ trợ Agile và Standard của Office 2007).');
        showToast('Kiểu mã hoá chưa được hỗ trợ.', true);
        return;
      }
      showDecryptPanel(infoBytes, pkgBytes);
      return;
    }

    for (var i = 0; i < LEGACY_STREAMS.length; i++) {
      if (cfb.hasStream(LEGACY_STREAMS[i])) {
        showError('Đây là định dạng Office cũ (.xls/.doc/.ppt) — hãy mở bằng Office/LibreOffice rồi Save As sang .xlsx/.docx/.pptx để xử lý.');
        showToast('Định dạng cũ .xls/.doc/.ppt không được hỗ trợ.', true);
        return;
      }
    }

    showError('File OLE2 không thuộc định dạng Office được hỗ trợ.');
    showToast('File OLE2 không được hỗ trợ.', true);
  }

  function handleDecryptError(code) {
    setDecryptBusy(false);
    stopWorker();
    var message = CRYPTO_ERROR[code] || 'Không giải mã được file.';
    setText(dom.decryptError, message);
    show(dom.decryptError, true);
    if (code === 'CRYPTO_PASSWORD') {
      showToast('Mật khẩu mở file không đúng.', true);
      if (dom.passwordInput) {
        dom.passwordInput.disabled = false;
        dom.passwordInput.focus();
      }
    } else {
      showToast(message, true);
    }
  }

  function onDecrypted(buffer) {
    stopWorker();
    setDecryptBusy(false);

    var bytes = new Uint8Array(buffer);
    if (bytes.length < 4 || bytes[0] !== 0x50 || bytes[1] !== 0x4b ||
      bytes[2] !== 0x03 || bytes[3] !== 0x04) {
      setText(dom.decryptError, 'Mật khẩu mở file không đúng hoặc dữ liệu không hợp lệ.');
      show(dom.decryptError, true);
      if (dom.passwordInput) {
        dom.passwordInput.disabled = false;
        dom.passwordInput.focus();
      }
      showToast('Không mở được nội dung sau khi giải mã.', true);
      return;
    }

    state.buffer = buffer;
    state.wasDecrypted = true;
    state.encryptedPackage = null;
    state.encryptionInfo = null;
    if (dom.passwordInput) dom.passwordInput.value = '';
    show(dom.decryptCard, false);
    show(dom.decryptError, false);

    var ext = U.extensionOf(state.file ? state.file.name : '');

    U.analyze(buffer).then(function (analysis) {
      state.analysis = analysis;
      renderFileInfo(state.file, analysis, ext);
      renderLocks(analysis.locks);
      show(dom.downloadDecryptedBtn, true);
      renderDecryptSummary(analysis);
      if (!analysis.locks.length) {
        showToast('Đã gỡ mật khẩu mở file. File không có khóa chỉnh sửa nào khác.');
      } else {
        showToast('Đã gỡ mật khẩu mở file. Chọn khóa cần gỡ thêm rồi tải về.');
      }
    }).catch(function (err) {
      var message = err && err.message ? err.message : 'Không đọc được nội dung đã giải mã.';
      showError(message);
      showToast(message, true);
    });
  }

  function renderDecryptSummary(analysis) {
    var text = 'Đã gỡ mật khẩu mở file. Nội dung đã giải mã chỉ nằm trong RAM.';
    if (analysis.locks && analysis.locks.length) {
      text += ' File vẫn còn khóa chỉnh sửa — tích chọn rồi bấm "Gỡ khóa đã chọn & tải file" để gỡ cùng lúc.';
    }
    setText(dom.summary, text);
    show(dom.summary, true);
  }

  function handleDecrypt() {
    if (state.decryptBusy || !state.encryptionInfo || !state.encryptedPackage) return;
    var password = dom.passwordInput ? dom.passwordInput.value : '';
    if (!password) {
      setText(dom.decryptError, 'Hãy nhập mật khẩu mở file.');
      show(dom.decryptError, true);
      if (dom.passwordInput) dom.passwordInput.focus();
      return;
    }
    if (!window.Worker) {
      showToast('Trình duyệt không hỗ trợ Web Worker để giải mã.', true);
      return;
    }

    stopWorker();
    setDecryptBusy(true);

    var worker;
    try {
      worker = new Worker('./js/decrypt-worker.js');
    } catch (err) {
      setDecryptBusy(false);
      setText(dom.decryptError, 'Không khởi tạo được tiến trình giải mã.');
      show(dom.decryptError, true);
      return;
    }
    state.worker = worker;

    worker.onmessage = function (event) {
      var data = event.data || {};
      if (data.type === 'progress') {
        updateDecryptProgress(data.value);
      } else if (data.type === 'done') {
        onDecrypted(data.buffer);
      } else if (data.type === 'error') {
        handleDecryptError(data.code);
      }
    };
    worker.onerror = function () {
      handleDecryptError('CRYPTO_CORRUPT');
    };

    var infoCopy = state.encryptionInfo.slice().buffer;
    var pkgCopy = state.encryptedPackage.slice().buffer;
    worker.postMessage({
      password: password,
      encryptionInfo: infoCopy,
      encryptedPackage: pkgCopy
    }, [infoCopy, pkgCopy]);
  }

  function cancelDecrypt() {
    stopWorker();
    setDecryptBusy(false);
    showToast('Đã hủy giải mã.');
  }

  function togglePassword() {
    if (!dom.passwordInput) return;
    var showPlain = dom.passwordInput.type === 'password';
    dom.passwordInput.type = showPlain ? 'text' : 'password';
    setText(dom.passwordToggle, showPlain ? 'Ẩn' : 'Hiện');
    dom.passwordToggle.setAttribute('aria-label', showPlain ? 'Ẩn mật khẩu' : 'Hiện mật khẩu');
    dom.passwordInput.focus();
  }

  function handleDownloadDecrypted() {
    if (state.busy || !state.buffer || !state.wasDecrypted) return;
    var ext = U.extensionOf(state.file ? state.file.name : '');
    var fallback = defaultBaseName(state.file, ext);
    var base = U.sanitizeBaseName(dom.outputName ? dom.outputName.value : '', fallback);
    if (dom.outputName) dom.outputName.value = base;
    var outName = base + '.' + ext;
    downloadResult(state.buffer, outName, ext);
    showToast('Đã tải file đã gỡ mật khẩu mở: ' + outName);
  }

  function handleFile(file) {
    if (state.busy) return;
    if (!file) return;

    var ext = U.extensionOf(file.name);
    if (ACCEPTED.indexOf(ext) === -1) {
      clearResult();
      showError('Chỉ hỗ trợ file .xlsx, .xlsm, .docx, .docm, .pptx hoặc .pptm.');
      showToast('Định dạng file không được hỗ trợ.', true);
      return;
    }

    clearResult();
    state.file = file;

    file.arrayBuffer().then(function (buffer) {
      state.buffer = buffer;
      if (U.sniff(new Uint8Array(buffer)) === 'ole2') {
        routeOle2(buffer, file, ext);
        return null;
      }
      return U.analyze(buffer).then(function (analysis) {
        state.analysis = analysis;
        renderFileInfo(file, analysis, ext);
        renderLocks(analysis.locks);
        if (!analysis.locks.length) {
          showToast('File này không có khóa chỉnh sửa.');
        }
      });
    }).catch(function (err) {
      state.buffer = null;
      state.analysis = null;
      show(dom.resultCard, false);
      var message = err && err.message ? err.message : 'Không đọc được file.';
      showError(message);
      showToast(message, true);
    });
  }

  function collectSelectedIds() {
    var boxes = dom.locksList.querySelectorAll('input[type="checkbox"]');
    var ids = [];
    for (var i = 0; i < boxes.length; i++) {
      if (boxes[i].checked) ids.push(boxes[i].getAttribute('data-lock-id'));
    }
    return ids;
  }

  function triggerDownload(blob, fileName) {
    var url = URL.createObjectURL(blob);
    trackUrl(url);

    var link = document.createElement('a');
    link.href = url;
    link.download = fileName;
    link.rel = 'noopener';
    link.className = 'visually-hidden';
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  }

  function downloadResult(buffer, fileName, ext) {
    var mime = U.MIME_TYPES[ext] || 'application/octet-stream';
    triggerDownload(new Blob([buffer], { type: mime }), fileName);
  }

  function handleUnlock() {
    if (state.busy || !state.buffer) return;

    var ids = collectSelectedIds();
    if (!ids.length) {
      showToast('Hãy chọn ít nhất một khóa để gỡ.', true);
      return;
    }

    var ext = U.extensionOf(state.file ? state.file.name : '');
    var fallback = defaultBaseName(state.file, ext);
    var base = U.sanitizeBaseName(dom.outputName ? dom.outputName.value : '', fallback);
    if (dom.outputName) dom.outputName.value = base;
    var outName = base + '.' + ext;

    setBusy(true);
    show(dom.summary, false);

    U.unlock(state.buffer, ids).then(function (result) {
      downloadResult(result.buffer, outName, ext);

      var removedCount = result.removed.reduce(function (sum, item) {
        return sum + item.count;
      }, 0);
      var text = 'Đã gỡ ' + removedCount + ' khóa trong ' + result.removed.length +
        ' phần XML. File tải về: ' + outName;
      if (state.wasDecrypted) text = 'Đã gỡ mật khẩu mở file. ' + text;
      if (result.warnings && result.warnings.length) {
        text += ' | Cảnh báo: ' + result.warnings.join(' ');
      }
      setText(dom.summary, text);
      show(dom.summary, true);
      showToast('Đã tạo file ' + outName);
    }).catch(function (err) {
      var message = err && err.message ? err.message : 'Không gỡ được khóa trên file này.';
      showToast(message, true);
      showError(message);
    }).then(function () {
      setBusy(false);
    });
  }

  /* ---------------------------- Chế độ hàng loạt ------------------------ */

  function setMode(mode) {
    batch.mode = mode === 'batch' ? 'batch' : 'single';
    var single = batch.mode === 'single';
    show(dom.singleMode, single);
    show(dom.batchMode, !single);
    if (dom.modeSingle) {
      dom.modeSingle.classList.toggle('is-active', single);
      dom.modeSingle.setAttribute('aria-selected', single ? 'true' : 'false');
    }
    if (dom.modeBatch) {
      dom.modeBatch.classList.toggle('is-active', !single);
      dom.modeBatch.setAttribute('aria-selected', single ? 'false' : 'true');
    }
  }

  function readBatchOptions() {
    return {
      removeProtection: !dom.optUnprotect || dom.optUnprotect.checked,
      showHidden: !dom.optHidden || dom.optHidden.checked,
      showVeryHidden: !!(dom.optVeryHidden && dom.optVeryHidden.checked)
    };
  }

  /**
   * Suy ra danh sách id khóa cần gỡ từ kết quả phân tích + tùy chọn của cả đợt.
   * Không viết lại logic XML: chỉ lọc trên các khóa mà office-unlock.js đã phát hiện.
   */
  function buildBatchIds(analysis, options) {
    var stateByName = {};
    (analysis.sheets || []).forEach(function (sheet) {
      stateByName[sheet.name] = sheet.state;
    });
    var ids = [];
    (analysis.locks || []).forEach(function (lock) {
      if (lock.type === 'sheetState') {
        var state = stateByName[lock.target];
        if (state === 'hidden' && options.showHidden) ids.push(lock.id);
        else if (state === 'veryHidden' && options.showVeryHidden) ids.push(lock.id);
        return;
      }
      if (EDIT_LOCK_TYPES[lock.type] && options.removeProtection) ids.push(lock.id);
    });
    return ids;
  }

  function shortError(err) {
    if (err && err.code && SHORT_ERROR[err.code]) return SHORT_ERROR[err.code];
    return 'Lỗi khi xử lý file.';
  }

  function makeAbortError() {
    var err = new Error('Đã hủy.');
    err.code = 'ABORT';
    return err;
  }

  function nextTick() {
    return new Promise(function (resolve) { window.setTimeout(resolve, 0); });
  }

  function addBatchFiles(fileList) {
    if (batch.running || !fileList || !fileList.length) return;
    var added = 0;
    var rejected = 0;
    for (var i = 0; i < fileList.length; i++) {
      var file = fileList[i];
      var ext = U.extensionOf(file.name);
      batch.seq += 1;
      var item = {
        id: 'q' + batch.seq,
        file: file,
        ext: ext,
        status: 'pending',
        note: '',
        hasMacro: false,
        outBuffer: null,
        outName: '',
        removedCount: 0
      };
      if (ACCEPTED.indexOf(ext) === -1) {
        item.status = 'error';
        item.note = 'Định dạng không được hỗ trợ (chỉ nhận .xlsx, .xlsm, .docx, .docm, .pptx, .pptm).';
        rejected++;
      } else {
        added++;
      }
      batch.items.push(item);
    }
    renderQueue();
    if (rejected) showToast('Đã bỏ qua ' + rejected + ' file không đúng định dạng.', true);
    else if (added) showToast('Đã thêm ' + added + ' file vào hàng đợi.');
  }

  function removeBatchItem(id) {
    if (batch.running) return;
    batch.items = batch.items.filter(function (item) { return item.id !== id; });
    renderQueue();
  }

  function clearBatch() {
    if (batch.running) return;
    batch.items = [];
    if (dom.batchFileInput) dom.batchFileInput.value = '';
    setText(dom.batchSummary, '');
    show(dom.batchSummary, false);
    renderQueue();
  }

  function updateBatchButtons() {
    var count = batch.items.length;
    var hasRunnable = false;
    for (var i = 0; i < batch.items.length; i++) {
      if (ACCEPTED.indexOf(batch.items[i].ext) !== -1) { hasRunnable = true; break; }
    }
    if (dom.batchRunBtn) dom.batchRunBtn.disabled = batch.running || !hasRunnable;
    if (dom.batchClearBtn) dom.batchClearBtn.disabled = batch.running || count === 0;
    show(dom.batchCancelBtn, batch.running);
    if (dom.batchDropzone) dom.batchDropzone.classList.toggle('is-disabled', batch.running);
  }

  function renderQueue() {
    if (!dom.queueList) return;
    dom.queueList.textContent = '';
    show(dom.queueEmpty, batch.items.length === 0);
    show(dom.queueProgress, batch.running);

    batch.items.forEach(function (item) {
      var li = document.createElement('li');
      li.className = 'queue-item';

      var main = document.createElement('div');
      main.className = 'queue-main';

      var nameRow = document.createElement('p');
      nameRow.className = 'queue-name';
      var nameText = document.createElement('span');
      nameText.className = 'queue-filename';
      nameText.textContent = item.file.name;
      nameRow.appendChild(nameText);
      if (item.hasMacro) {
        var badge = document.createElement('span');
        badge.className = 'queue-badge';
        badge.textContent = 'Macro';
        nameRow.appendChild(document.createTextNode(' '));
        nameRow.appendChild(badge);
      }

      var metaRow = document.createElement('p');
      metaRow.className = 'queue-meta';
      metaRow.appendChild(document.createTextNode(formatBytes(item.file.size) + ' · '));
      var status = document.createElement('span');
      status.className = 'queue-status is-' + item.status;
      status.textContent = STATUS_LABEL[item.status] || item.status;
      metaRow.appendChild(status);

      main.appendChild(nameRow);
      main.appendChild(metaRow);
      if (item.note) {
        var note = document.createElement('p');
        note.className = 'queue-note';
        note.textContent = item.note;
        main.appendChild(note);
      }

      li.appendChild(main);

      var remove = document.createElement('button');
      remove.className = 'queue-remove';
      remove.type = 'button';
      remove.setAttribute('aria-label', 'Bỏ file ' + item.file.name);
      remove.textContent = '✕';
      remove.disabled = batch.running;
      remove.addEventListener('click', function () { removeBatchItem(item.id); });
      li.appendChild(remove);

      dom.queueList.appendChild(li);
    });

    updateBatchButtons();
  }

  function setProgress(done, total) {
    setText(dom.progressText, done + ' / ' + total);
    if (dom.progressBar) {
      dom.progressBar.max = total || 1;
      dom.progressBar.value = done;
    }
  }

  function processOne(item, options, signal) {
    return nextTick().then(function () {
      if (signal.aborted) throw makeAbortError();
      return item.file.arrayBuffer();
    }).then(function (buffer) {
      if (signal.aborted) throw makeAbortError();
      return U.analyze(buffer).then(function (analysis) {
        item.hasMacro = !!analysis.hasMacro;
        var ids = buildBatchIds(analysis, options);
        if (!ids.length) {
          item.status = 'noprotect';
          item.note = 'Không có khóa khớp tùy chọn đang bật.';
          return null;
        }
        return U.unlock(buffer, ids);
      });
    }).then(function (result) {
      if (!result) return;
      if (signal.aborted) throw makeAbortError();
      var removedCount = result.removed.reduce(function (sum, entry) {
        return sum + entry.count;
      }, 0);
      item.status = 'done';
      item.outBuffer = result.buffer;
      item.removedCount = removedCount;
      item.note = 'Đã gỡ ' + removedCount + ' khóa trong ' + result.removed.length + ' phần XML.';
    });
  }

  function dedupeName(base, ext, used) {
    var name = base + '.' + ext;
    var n = 2;
    while (used[name.toLowerCase()]) {
      name = base + ' (' + n + ').' + ext;
      n++;
    }
    used[name.toLowerCase()] = true;
    return name;
  }

  function buildAndDownloadZip(items) {
    var Zip = window.JSZip;
    var zip = new Zip();
    var used = {};
    items.forEach(function (item) {
      var base = U.sanitizeBaseName(
        U.outputFileName(item.file.name, item.ext).replace(/\.[A-Za-z0-9]+$/, ''),
        'file-mo-khoa'
      );
      item.outName = dedupeName(base, item.ext, used);
      zip.file(item.outName, item.outBuffer);
    });
    return zip.generateAsync({
      type: 'blob',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 },
      platform: 'DOS'
    }).then(function (blob) {
      items.forEach(function (item) { item.outBuffer = null; });
      triggerDownload(blob, 'office-mo-khoa-hang-loat.zip');
    });
  }

  function buildBatchSummary(items, doneCount) {
    var noProtect = 0;
    var errors = 0;
    var macro = 0;
    items.forEach(function (item) {
      if (item.status === 'noprotect') noProtect++;
      else if (item.status === 'error') errors++;
      if (item.hasMacro) macro++;
    });
    var text = doneCount + ' file đã gỡ khóa · ' + noProtect + ' không có khóa · ' + errors + ' lỗi.';
    if (doneCount) text += ' File tải về: office-mo-khoa-hang-loat.zip.';
    if (macro) {
      text += ' Lưu ý: ' + macro + ' file trong đợt có chứa macro (VBA) — công cụ giữ nguyên macro, chỉ mở file từ nguồn bạn tin cậy.';
    }
    setText(dom.batchSummary, text);
    show(dom.batchSummary, true);
  }

  function cancelBatch() {
    if (batch.controller) batch.controller.abort();
  }

  async function runBatch() {
    if (batch.running || !batch.items.length) return;
    if (!window.JSZip) {
      showToast('Thiếu thư viện JSZip để đóng gói .zip.', true);
      return;
    }

    var options = readBatchOptions();
    var items = batch.items.slice();
    items.forEach(function (item) {
      if (ACCEPTED.indexOf(item.ext) === -1) return; // giữ nguyên dòng lỗi định dạng
      item.status = 'pending';
      item.note = '';
      item.hasMacro = false;
      item.outBuffer = null;
      item.outName = '';
      item.removedCount = 0;
    });

    var total = items.length;
    var processed = 0;
    var aborted = false;
    batch.running = true;
    batch.controller = ('AbortController' in window) ? new AbortController() : null;
    var signal = batch.controller ? batch.controller.signal : { aborted: false };

    setText(dom.batchSummary, '');
    show(dom.batchSummary, false);
    show(dom.queueProgress, true);
    setProgress(0, total);
    renderQueue();

    try {
      for (var i = 0; i < items.length; i++) {
        if (signal.aborted) { aborted = true; break; }
        var item = items[i];
        item.status = 'processing';
        renderQueue();
        setProgress(processed, total);
        try {
          await processOne(item, options, signal);
        } catch (err) {
          if (err && err.code === 'ABORT') {
            if (item.status === 'processing') { item.status = 'pending'; item.note = ''; }
            aborted = true;
            break;
          }
          item.status = 'error';
          item.note = shortError(err);
        }
        if (signal.aborted) aborted = true;
        processed++;
        setProgress(processed, total);
        renderQueue();
        if (aborted) break;
      }

      if (aborted) {
        setText(dom.batchSummary, 'Đã hủy. Dừng ở ' + processed + '/' + total + ' file.');
        show(dom.batchSummary, true);
      } else {
        var doneItems = items.filter(function (it) { return it.status === 'done'; });
        if (doneItems.length) {
          await buildAndDownloadZip(doneItems);
          buildBatchSummary(items, doneItems.length);
        } else {
          buildBatchSummary(items, 0);
        }
      }
    } catch (err) {
      showToast(shortError(err), true);
    } finally {
      batch.running = false;
      batch.controller = null;
      show(dom.queueProgress, false);
      renderQueue();
    }
  }

  function resetBatch() {
    if (batch.controller) batch.controller.abort();
    batch.items = [];
    if (dom.optUnprotect) dom.optUnprotect.checked = true;
    if (dom.optHidden) dom.optHidden.checked = true;
    if (dom.optVeryHidden) dom.optVeryHidden.checked = false;
    if (dom.batchFileInput) dom.batchFileInput.value = '';
    setText(dom.batchSummary, '');
    show(dom.batchSummary, false);
    show(dom.queueProgress, false);
    renderQueue();
    setMode('single');
    showToast('Đã làm mới và trở về chế độ 1 file.');
  }

  function bindBatch() {
    if (!dom.batchMode) return;

    dom.modeSingle.addEventListener('click', function () {
      if (!batch.running) setMode('single');
    });
    dom.modeBatch.addEventListener('click', function () {
      if (!batch.running) setMode('batch');
    });

    dom.batchDropzone.addEventListener('click', function () {
      if (!batch.running) dom.batchFileInput.click();
    });
    dom.batchDropzone.addEventListener('keydown', function (event) {
      if (event.key === 'Enter' || event.key === ' ' || event.key === 'Spacebar') {
        event.preventDefault();
        if (!batch.running) dom.batchFileInput.click();
      }
    });
    dom.batchFileInput.addEventListener('change', function () {
      var files = dom.batchFileInput.files;
      if (files && files.length) addBatchFiles(files);
      dom.batchFileInput.value = '';
    });

    ['dragenter', 'dragover'].forEach(function (type) {
      dom.batchDropzone.addEventListener(type, function (event) {
        event.preventDefault();
        if (!batch.running) dom.batchDropzone.classList.add('is-dragover');
      });
    });
    ['dragleave', 'dragend'].forEach(function (type) {
      dom.batchDropzone.addEventListener(type, function () {
        dom.batchDropzone.classList.remove('is-dragover');
      });
    });
    dom.batchDropzone.addEventListener('drop', function (event) {
      event.preventDefault();
      dom.batchDropzone.classList.remove('is-dragover');
      if (batch.running) return;
      var dt = event.dataTransfer;
      if (dt && dt.files && dt.files.length) addBatchFiles(dt.files);
    });

    dom.batchRunBtn.addEventListener('click', runBatch);
    dom.batchCancelBtn.addEventListener('click', cancelBatch);
    dom.batchClearBtn.addEventListener('click', clearBatch);
    dom.batchResetBtn.addEventListener('click', resetBatch);

    renderQueue();
  }

  /* ------------------------------- Sự kiện ------------------------------ */

  function bindDropzone() {
    dom.dropzone.addEventListener('click', function () {
      if (!state.busy) dom.fileInput.click();
    });

    dom.dropzone.addEventListener('keydown', function (event) {
      if (event.key === 'Enter' || event.key === ' ' || event.key === 'Spacebar') {
        event.preventDefault();
        if (!state.busy) dom.fileInput.click();
      }
    });

    dom.fileInput.addEventListener('change', function () {
      var files = dom.fileInput.files;
      if (files && files.length) handleFile(files[0]);
    });

    ['dragenter', 'dragover'].forEach(function (type) {
      dom.dropzone.addEventListener(type, function (event) {
        event.preventDefault();
        if (!state.busy) dom.dropzone.classList.add('is-dragover');
      });
    });

    ['dragleave', 'dragend'].forEach(function (type) {
      dom.dropzone.addEventListener(type, function () {
        dom.dropzone.classList.remove('is-dragover');
      });
    });

    dom.dropzone.addEventListener('drop', function (event) {
      event.preventDefault();
      dom.dropzone.classList.remove('is-dragover');
      if (state.busy) return;
      var dt = event.dataTransfer;
      if (dt && dt.files && dt.files.length) handleFile(dt.files[0]);
    });

    // Chặn trình duyệt mở file khi người dùng thả ra ngoài vùng kéo thả.
    window.addEventListener('dragover', function (event) { event.preventDefault(); });
    window.addEventListener('drop', function (event) { event.preventDefault(); });
  }

  function bindButtons() {
    dom.unlockBtn.addEventListener('click', handleUnlock);
    dom.downloadDecryptedBtn.addEventListener('click', handleDownloadDecrypted);
    if (dom.decryptBtn) dom.decryptBtn.addEventListener('click', handleDecrypt);
    if (dom.decryptCancelBtn) dom.decryptCancelBtn.addEventListener('click', cancelDecrypt);
    if (dom.passwordToggle) dom.passwordToggle.addEventListener('click', togglePassword);
    if (dom.passwordInput) {
      dom.passwordInput.addEventListener('keydown', function (event) {
        if (event.key === 'Enter') {
          event.preventDefault();
          handleDecrypt();
        }
      });
    }
    dom.resetBtn.addEventListener('click', function () {
      clearResult();
      showToast('Đã làm mới. Bộ nhớ tạm đã được xoá.');
    });
    dom.selectAll.addEventListener('click', function () { setAllChecked(true); });
    dom.selectNone.addEventListener('click', function () { setAllChecked(false); });
    dom.themeToggle.addEventListener('click', cycleTheme);
  }

  function registerServiceWorker() {
    if (!('serviceWorker' in navigator)) return;
    if (window.location.protocol !== 'https:' && window.location.hostname !== 'localhost' &&
      window.location.hostname !== '127.0.0.1') {
      return;
    }
    navigator.serviceWorker.register('./service-worker.js').catch(function () {
      /* Chế độ offline là tuỳ chọn, không chặn ứng dụng. */
    });
  }

  function init() {
    if (!U) {
      showError('Không nạp được module xử lý. Hãy tải lại trang.');
      return;
    }
    setText(dom.themeLabel, THEME_LABEL[currentTheme()]);
    setMode('single');
    bindDropzone();
    bindButtons();
    bindBatch();
    updateUnlockState();
    registerServiceWorker();
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})();
