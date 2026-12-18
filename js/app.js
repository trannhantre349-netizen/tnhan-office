/*!
 * app.js — lớp giao diện cho TNhan Gỡ Khóa Sửa Office.
 * Toàn bộ xử lý diễn ra trong RAM trên trình duyệt, không gửi file đi đâu.
 * Không dùng innerHTML, không eval, không inline style.
 */
(function () {
  'use strict';

  var U = window.OfficeUnlock;
  var ACCEPTED = ['xlsx', 'xlsm', 'docx', 'docm', 'pptx', 'pptm'];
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
    resetBtn: document.getElementById('reset-btn'),
    summary: document.getElementById('summary'),
    selectAll: document.getElementById('select-all'),
    selectNone: document.getElementById('select-none'),
    themeToggle: document.getElementById('theme-toggle'),
    themeLabel: document.getElementById('theme-label'),
    toast: document.getElementById('toast')
  };

  var state = {
    file: null,
    buffer: null,
    analysis: null,
    objectUrls: [],
    busy: false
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

  function formatSize(bytes) {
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
    setText(dom.metaSize, formatSize(file.size) + ' (' + file.size.toLocaleString('vi-VN') + ' byte)');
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
    state.file = null;
    state.buffer = null;
    state.analysis = null;
    dom.locksList.textContent = '';
    dom.fileInput.value = '';
    show(dom.resultCard, false);
    show(dom.toolbar, false);
    show(dom.noLocks, false);
    show(dom.summary, false);
    show(dom.macroWarning, false);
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
      return U.analyze(buffer);
    }).then(function (analysis) {
      state.analysis = analysis;
      renderFileInfo(file, analysis, ext);
      renderLocks(analysis.locks);
      if (!analysis.locks.length) {
        showToast('File này không có khóa chỉnh sửa.');
      }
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

  function downloadResult(buffer, fileName, ext) {
    var mime = U.MIME_TYPES[ext] || 'application/octet-stream';
    var blob = new Blob([buffer], { type: mime });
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
    bindDropzone();
    bindButtons();
    updateUnlockState();
    registerServiceWorker();
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})();
