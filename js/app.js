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
  var Inspect = window.OfficeInspect;
  var Optimize = window.OfficeOptimize;
  var VnEncoding = window.VnEncoding;
  var Repair = window.OfficeRepair;
  var Sanitize = window.OfficeSanitize;
  var Diff = window.OfficeDiff;
  var Merge = window.OfficeMerge;
  var ACCEPTED = ['xlsx', 'xlsm', 'docx', 'docm', 'pptx', 'pptm'];
  var LEGACY_STREAMS = ['Workbook', 'Book', 'WordDocument', 'PowerPoint Document'];
  var ENCRYPT_TAB_MSG = 'File này đặt mật khẩu mở file — hãy chuyển sang tab "Gỡ khóa & Sheet ẩn" và nhập mật khẩu gốc để xử lý.';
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
    recoveryCopyPassword: document.getElementById('recovery-copy-password'),
    decryptProgress: document.getElementById('decrypt-progress'),
    decryptProgressText: document.getElementById('decrypt-progress-text'),
    decryptProgressBar: document.getElementById('decrypt-progress-bar'),
    decryptError: document.getElementById('decrypt-error'),
    decryptBtn: document.getElementById('decrypt-btn'),
    decryptCancelBtn: document.getElementById('decrypt-cancel-btn'),
    recoveryWordlist: document.getElementById('recovery-wordlist'),
    recoveryFile: document.getElementById('recovery-file'),
    recoveryCapital: document.getElementById('recovery-capital'),
    recoverySuffix: document.getElementById('recovery-suffix'),
    recoveryDiacritics: document.getElementById('recovery-diacritics'),
    recoveryMask: document.getElementById('recovery-mask'),
    recoveryEstimate: document.getElementById('recovery-estimate'),
    recoveryThreads: document.getElementById('recovery-threads'),
    recoveryProgressWrap: document.getElementById('recovery-progress-wrap'),
    recoveryProgress: document.getElementById('recovery-progress'),
    recoveryStatus: document.getElementById('recovery-status'),
    recoveryHash: document.getElementById('recovery-hash'),
    recoveryHashCommand: document.getElementById('recovery-hash-command'),
    recoveryMask4: document.getElementById('recovery-mask-4'),
    recoveryMask6: document.getElementById('recovery-mask-6'),
    recoveryRunWordlist: document.getElementById('recovery-run-wordlist'),
    recoveryRunMask: document.getElementById('recovery-run-mask'),
    recoveryStop: document.getElementById('recovery-stop'),
    recoveryReset: document.getElementById('recovery-reset'),
    recoveryCopyHash: document.getElementById('recovery-copy-hash'),
    recoveryDownloadHash: document.getElementById('recovery-download-hash'),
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
    batchSummary: document.getElementById('batch-summary'),
    tabUnlockBtn: document.getElementById('tab-unlock-btn'),
    tabInspectBtn: document.getElementById('tab-inspect-btn'),
    tabMediaBtn: document.getElementById('tab-media-btn'),
    tabMetadataBtn: document.getElementById('tab-metadata-btn'),
    tabCompressBtn: document.getElementById('tab-compress-btn'),
    tabUnlock: document.getElementById('tab-unlock'),
    tabInspect: document.getElementById('tab-inspect'),
    tabMedia: document.getElementById('tab-media'),
    tabMetadata: document.getElementById('tab-metadata'),
    tabCompress: document.getElementById('tab-compress'),
    toInspectBtn: document.getElementById('to-inspect-btn'),
    toMediaBtn: document.getElementById('to-media-btn'),
    toMetadataBtn: document.getElementById('to-metadata-btn'),
    toCompressBtn: document.getElementById('to-compress-btn'),
    inspectDropzone: document.getElementById('inspect-dropzone'),
    inspectFileInput: document.getElementById('inspect-file-input'),
    inspectError: document.getElementById('inspect-error'),
    inspectToUnlockBtn: document.getElementById('inspect-to-unlock-btn'),
    inspectResult: document.getElementById('inspect-result'),
    inspectName: document.getElementById('inspect-name'),
    inspectEntries: document.getElementById('inspect-entries'),
    inspectCompressed: document.getElementById('inspect-compressed'),
    inspectUncompressed: document.getElementById('inspect-uncompressed'),
    inspectRatio: document.getElementById('inspect-ratio'),
    inspectGroups: document.getElementById('inspect-groups'),
    inspectTop: document.getElementById('inspect-top'),
    inspectSuggestions: document.getElementById('inspect-suggestions'),
    inspectToMetadataBtn: document.getElementById('inspect-to-metadata-btn'),
    inspectToCompressBtn: document.getElementById('inspect-to-compress-btn'),
    inspectResetBtn: document.getElementById('inspect-reset-btn'),
    inspectExtlinks: document.getElementById('inspect-extlinks'),
    inspectExtlinksList: document.getElementById('inspect-extlinks-list'),
    inspectExtlinksMore: document.getElementById('inspect-extlinks-more'),
    inspectExtlinksMoreBtn: document.getElementById('inspect-extlinks-more-btn'),
    inspectExtlinksCsv: document.getElementById('inspect-extlinks-csv'),
    inspectStripOption: document.getElementById('inspect-strip-option'),
    inspectStripExtlinks: document.getElementById('inspect-strip-extlinks'),
    inspectExtlinksRun: document.getElementById('inspect-extlinks-run'),
    inspectExtlinksError: document.getElementById('inspect-extlinks-error'),
    inspectExtlinksResult: document.getElementById('inspect-extlinks-result'),
    mediaDropzone: document.getElementById('media-dropzone'),
    mediaFileInput: document.getElementById('media-file-input'),
    mediaError: document.getElementById('media-error'),
    mediaToUnlockBtn: document.getElementById('media-to-unlock-btn'),
    mediaEmpty: document.getElementById('media-empty'),
    mediaToolbar: document.getElementById('media-toolbar'),
    mediaCount: document.getElementById('media-count'),
    mediaSelectAll: document.getElementById('media-select-all'),
    mediaSelectNone: document.getElementById('media-select-none'),
    mediaList: document.getElementById('media-list'),
    mediaDownloadZipBtn: document.getElementById('media-download-zip-btn'),
    mediaResetBtn: document.getElementById('media-reset-btn'),
    mediaSummary: document.getElementById('media-summary'),
    metadataDropzone: document.getElementById('metadata-dropzone'),
    metadataFileInput: document.getElementById('metadata-file-input'),
    metadataError: document.getElementById('metadata-error'),
    metadataToUnlockBtn: document.getElementById('metadata-to-unlock-btn'),
    metadataEmpty: document.getElementById('metadata-empty'),
    metadataResult: document.getElementById('metadata-result'),
    metadataName: document.getElementById('metadata-name'),
    metadataSize: document.getElementById('metadata-size'),
    metadataCount: document.getElementById('metadata-count'),
    metadataToolbar: document.getElementById('metadata-toolbar'),
    metadataSelected: document.getElementById('metadata-selected'),
    metadataSelectAll: document.getElementById('metadata-select-all'),
    metadataSelectNone: document.getElementById('metadata-select-none'),
    metadataList: document.getElementById('metadata-list'),
    metadataCleanBtn: document.getElementById('metadata-clean-btn'),
    metadataResetBtn: document.getElementById('metadata-reset-btn'),
    metadataSummary: document.getElementById('metadata-summary'),
    compressDropzone: document.getElementById('compress-dropzone'),
    compressFileInput: document.getElementById('compress-file-input'),
    compressError: document.getElementById('compress-error'),
    compressToUnlockBtn: document.getElementById('compress-to-unlock-btn'),
    compressEmpty: document.getElementById('compress-empty'),
    compressOptions: document.getElementById('compress-options'),
    compressMaxDim: document.getElementById('compress-maxdim'),
    compressQuality: document.getElementById('compress-quality'),
    compressConvert: document.getElementById('compress-convert'),
    compressProgress: document.getElementById('compress-progress'),
    compressProgressText: document.getElementById('compress-progress-text'),
    compressProgressBar: document.getElementById('compress-progress-bar'),
    compressResult: document.getElementById('compress-result'),
    compressName: document.getElementById('compress-name'),
    compressBefore: document.getElementById('compress-before'),
    compressAfter: document.getElementById('compress-after'),
    compressSaved: document.getElementById('compress-saved'),
    compressList: document.getElementById('compress-list'),
    compressRunBtn: document.getElementById('compress-run-btn'),
    compressCancelBtn: document.getElementById('compress-cancel-btn'),
    compressDownloadBtn: document.getElementById('compress-download-btn'),
    compressResetBtn: document.getElementById('compress-reset-btn'),
    compressSummary: document.getElementById('compress-summary'),
    tabVnBtn: document.getElementById('tab-vn-btn'),
    tabVn: document.getElementById('tab-vn'),
    vnDropzone: document.getElementById('vn-dropzone'),
    vnFileInput: document.getElementById('vn-file-input'),
    vnError: document.getElementById('vn-error'),
    vnToUnlock: document.getElementById('vn-to-unlock'),
    vnUseOpen: document.getElementById('vn-use-open'),
    vnFonts: document.getElementById('vn-fonts'),
    vnFontTarget: document.getElementById('vn-font-target'),
    vnForce: document.getElementById('vn-force'),
    vnSourceWrap: document.getElementById('vn-source-wrap'),
    vnSource: document.getElementById('vn-source'),
    vnPreview: document.getElementById('vn-preview'),
    vnConvert: document.getElementById('vn-convert'),
    vnExport: document.getElementById('vn-export'),
    vnReset: document.getElementById('vn-reset'),
    tabRepairBtn: document.getElementById('tab-repair-btn'),
    tabRepair: document.getElementById('tab-repair'),
    tabSanitizeBtn: document.getElementById('tab-sanitize-btn'),
    tabSanitize: document.getElementById('tab-sanitize'),
    tabDiffBtn: document.getElementById('tab-diff-btn'),
    tabDiff: document.getElementById('tab-diff'),
    tabMergeBtn: document.getElementById('tab-merge-btn'),
    tabMerge: document.getElementById('tab-merge'),
    tabBatchBtn: document.getElementById('tab-batch-btn'),
    tabBatch: document.getElementById('tab-batch'),
    guideOpen: document.getElementById('guide-open'),
    guideDialog: document.getElementById('guide-dialog'),
    guideClose: document.getElementById('guide-close')
  };

  var sanitizeDom = {};
  ['file','useOpen','fileName','error','findings','groups','macroGroup','macroOption','macros','linksOption','links','connectionsOption','connections','activeWarning','finalGroup','markFinal','wordGroup','trackOption','track','commentsOption','comments','fontsOption','fonts','notesOption','notes','extractNotes','run','reset','result','report','download','signatureWarning','linksCsv','linksTxt','linksList','removeExternalContent','removeExternalContentOption','removeWatermark','removeWatermarkOption','pptGroup','pptFindings','removeHiddenSlides','removeUnusedLayouts','pptRun','piiGroup','piiScan','piiSummary','piiTypes','piiTypeEmail','piiTypePhone','piiTypeCccd','piiTypeIp','piiTypeCmnd9','piiTypeMst','piiMode','piiModePartial','piiModeFull','piiTableWrap','piiTbody','piiPager','piiPrev','piiNext','piiPageInfo','piiActions','piiCsv','piiRedact','watermarkGroup','wmPreset','wmText','wmCustom','wmColor','wmAngle','wmOpacity','wmRun','commentsGroup','extractComments','commentsSummary','commentsWrap','commentsTable','commentsTbody','commentsPager','commentsPrev','commentsNext','commentsPageInfo','commentsActions','commentsCsv','commentsMd','preflight'].forEach(function (key) {
    var id = 'sanitize-' + key.replace(/[A-Z]/g, function (c) { return '-' + c.toLowerCase(); });
    sanitizeDom[key] = document.getElementById(id);
  });
  var sanitizeState = { file: null, buffer: null, found: null, blob: null, notesBlob: null, extension: '', outputExtension: '', pii: null, comments: null };
  var diffDom = {};
  ['beforeFile','beforeDrop','beforeName','afterFile','afterDrop','afterName','error','compareFormulas','run','reset','results','summary','note','filter','exportCsv','exportTxt','tableWrap','more'].forEach(function (key) {
    var id = 'diff-' + key.replace(/[A-Z]/g, function (c) { return '-' + c.toLowerCase(); });
    diffDom[key] = document.getElementById(id);
  });
  var diffState = { before: { file: null, buffer: null, seq: 0 }, after: { file: null, buffer: null, seq: 0 }, result: null, visibleCount: 300 };
  var mergeDom = {};
  ['modeBtn','exportModeBtn','extractModeBtn','mergeView','exportView','extractView','files','queue','headerRow','sheetMode','sheetNameWrap','sheetName','sourceColumn','skipEmpty','error','warning','progress','run','cancel','reset','result','exportFile','exportFileName','exportError','sheets','selectAll','selectNone','delimiter','exportHeaderRow','exportCsv','exportJson','exportReset','extractFile','extractFileName','extractSheets','extractSelectAll','extractSelectNone','extractNotes','extractFormat','extractSplitWrap','extractSplitMode','extractSplitFormat','extractSplitRendered','extractRun','extractSheetText','extractCancel','extractReset','extractProgress','extractError'].forEach(function (key) {
    var id = 'merge-' + key.replace(/[A-Z]/g, function (c) { return '-' + c.toLowerCase(); });
    if (key.indexOf('export') === 0) id = key === 'exportModeBtn' ? 'export-mode-btn' : key.replace(/[A-Z]/g, function (c) { return '-' + c.toLowerCase(); });
    if (key === 'extractModeBtn') id = 'extract-mode-btn';
    if (key.indexOf('extract') === 0 && key !== 'extractModeBtn') id = key.replace(/[A-Z]/g, function (c) { return '-' + c.toLowerCase(); });
    if (key === 'selectAll') id = 'export-select-all';
    if (key === 'selectNone') id = 'export-select-none';
    if (key === 'sheets') id = 'export-sheets';
    if (key === 'delimiter') id = 'export-delimiter';
    mergeDom[key] = document.getElementById(id);
  });
  var mergeState = { queue: [], controller: null, running: false, exportFile: null, exportBook: null, extractFile:null, extractBuffer:null, extractBook:null, csvFile:null,csvRows:null,csvBlob:null, jsonFileText:null, jsonBook:null, jsonCsvRows:null, jsonItems:null, jsonName:'' };

  var repairDom = {};
  ['bloatFile','bloatUseOpen','bloatFileName','removeCalcchain','removeRefnames','removePrintArea','dedupeStyles','unhide','delHiddenSheets','delHiddenRows','scanErrors','errorCsv','errorReport','errorMore','bloatAnalyze','bloatReset','bloatError','bloatReport','bloatDownload','cleanCf','deleteCf','cleanDv','freezeValues','freezeErrors','skippedCsv',
    'printFile','printUseOpen','printFileName','printSheets','printOrientation','printMargins','printFit','printArea','printBreaks','printEmptyP','printRun','printReset','printError','printSummary',
    'fixFile','fixUseOpen','fixFileName','fixXml','fixRels','fixExternal','fixCalc','fixDefaults','fixDiagnose','fixRun','fixSalvage','fixReset','fixError','fixReport','fixDownload','fixTextDownload','preflight'].forEach(function (key) {
    var id = 'repair-' + key.replace(/[A-Z]/g, function (c) { return '-' + c.toLowerCase(); });
    repairDom[key] = document.getElementById(id);
  });
  repairDom.subtabs = [document.getElementById('repair-sub-bloat-btn'), document.getElementById('repair-sub-print-btn'), document.getElementById('repair-sub-fix-btn')];
  repairDom.views = [document.getElementById('repair-view-bloat'), document.getElementById('repair-view-print'), document.getElementById('repair-view-fix')];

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
    decryptBusy: false,
    recoveryWorkers: [],
    recoveryTimer: 0,
    recoveryRun: null
  };

  var STATUS_LABEL = {
    pending: 'Chờ',
    processing: 'Đang xử lý',
    done: 'Xong',
    noprotect: 'Không có khóa',
    password: 'Cần mật khẩu',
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
    NO_ZIP_LIB: 'Thiếu thư viện JSZip để đọc file nén.',
    ENCRYPTED: 'File có mật khẩu mở — chuyển sang chế độ 1 file để nhập mật khẩu.',
    LEGACY: 'Định dạng Office cũ (.xls/.doc/.ppt) — hãy Save As sang .xlsx/.docx/.pptx.'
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

  var tabs = { active: 'unlock' };

  var inspectState = {
    file: null,
    buffer: null,
    pendingFile: null,
    loaded: false,
    busy: false,
    extlinks: null,
    extPage: 0
  };

  var mediaState = {
    file: null,
    buffer: null,
    pendingFile: null,
    items: [],
    selected: {},
    urls: [],
    loaded: false,
    busy: false
  };

  var metadataState = {
    file: null,
    buffer: null,
    pendingFile: null,
    info: null,
    selected: {},
    loaded: false,
    busy: false
  };

  var compressState = {
    file: null,
    buffer: null,
    pendingFile: null,
    loaded: false,
    busy: false,
    controller: null,
    blob: null,
    outName: ''
  };

  var toastTimer = null;
  var vnState = { file: null, buffer: null, blob: null, base: '', selectedFonts:[],suffix:'-unicode' };
  var repairState = { bloatFile: null, bloatBlob: null, printFile: null, printBlob: null, fixFile: null, fixBlob: null, textBlob: null, diagnosis: null, salvage: null, errors: [], errorVisible: 0, errorBody: null,freezeSkipped:[] };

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
    show(dom.toInspectBtn, true);
    show(dom.toMediaBtn, true);
    show(dom.toMetadataBtn, true);
    show(dom.toCompressBtn, true);
    show(dom.resultCard, true);
  }

  /* -------------------------------- Xử lý ------------------------------- */

  function clearResult() {
    recoveryStop();
    releaseUrls();
    stopWorker();
    resetInspect();
    resetMedia();
    resetMetadata();
    resetCompress();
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
    show(dom.toInspectBtn, false);
    show(dom.toMediaBtn, false);
    show(dom.toMetadataBtn, false);
    show(dom.toCompressBtn, false);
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
    show(dom.recoveryCopyPassword, false);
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
    refreshRecoveryHash();
    showError('');
    if (dom.passwordInput) {
      dom.passwordInput.value = '';
      dom.passwordInput.type = 'password';
      dom.passwordInput.focus();
    }
  }

  /**
   * Phân loại file OLE2/CFB: file có mật khẩu mở (EncryptionInfo + EncryptedPackage),
   * định dạng Office cũ (.xls/.doc/.ppt) hay container không được hỗ trợ.
   * Trả kèm thông báo tiếng Việt tương ứng và luồng mã hoá khi có.
   */
  function classifyOle2(buffer) {
    if (!CFB || !Crypto) {
      return { kind: 'other', supported: false, message: 'Thiếu mô-đun đọc file mã hoá. Hãy tải lại trang.' };
    }

    var cfb;
    try {
      cfb = CFB.open(new Uint8Array(buffer));
    } catch (err) {
      return { kind: 'broken', supported: false, message: 'Không đọc được cấu trúc file OLE2 (có thể bị hỏng).' };
    }

    if (cfb.hasStream('EncryptionInfo') && cfb.hasStream('EncryptedPackage')) {
      var infoBytes;
      var pkgBytes;
      try {
        infoBytes = cfb.readStream('EncryptionInfo');
        pkgBytes = cfb.readStream('EncryptedPackage');
      } catch (err) {
        return { kind: 'encrypted', supported: false, message: 'Không đọc được dữ liệu mã hoá của file.' };
      }
      var desc = Crypto.describeEncryption(infoBytes);
      return {
        kind: 'encrypted',
        supported: !!desc.supported,
        infoBytes: infoBytes,
        pkgBytes: pkgBytes,
        message: desc.supported
          ? ENCRYPT_TAB_MSG
          : 'File dùng kiểu mã hoá chưa được hỗ trợ (chỉ hỗ trợ Agile và Standard của Office 2007).'
      };
    }

    for (var i = 0; i < LEGACY_STREAMS.length; i++) {
      if (cfb.hasStream(LEGACY_STREAMS[i])) {
        return {
          kind: 'legacy',
          supported: false,
          message: 'Đây là định dạng Office cũ (.xls/.doc/.ppt) — hãy mở bằng Office/LibreOffice rồi Save As sang .xlsx/.docx/.pptx để xử lý.'
        };
      }
    }

    return { kind: 'other', supported: false, message: 'File OLE2 không thuộc định dạng Office được hỗ trợ.' };
  }

  function routeOle2(buffer) {
    var cls = classifyOle2(buffer);
    if (cls.kind === 'encrypted' && cls.supported && cls.infoBytes && cls.pkgBytes) {
      showDecryptPanel(cls.infoBytes, cls.pkgBytes);
      return;
    }
    showError(cls.message);
    showToast(cls.message, true);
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

  function recoveryStop() {
    state.recoveryWorkers.forEach(function (worker) { try { worker.terminate(); } catch (err) {} });
    state.recoveryWorkers = [];
    if (state.recoveryTimer) window.clearInterval(state.recoveryTimer);
    state.recoveryTimer = 0;
    state.recoveryRun = null;
    show(dom.recoveryProgressWrap, false);
  }

  function recoveryFinish() {
    state.recoveryWorkers.forEach(function (worker) { try { worker.terminate(); } catch (err) {} });
    state.recoveryWorkers = [];
    if (state.recoveryTimer) window.clearInterval(state.recoveryTimer);
    state.recoveryTimer = 0;
    state.recoveryRun = null;
    show(dom.recoveryProgressWrap, false);
  }

  function cleanCandidates(text, variants) {
    var lines = text.replace(/\r/g, '').split('\n'), out = [], seen = Object.create(null);
    var suffixes = ['1', '123', '2024', '2025', '2026', '01', '02', '03', '04', '05', '06', '07', '08', '09', '!', '@'];
    function add(value) { if (value && !seen['$' + value]) { seen['$' + value] = true; out.push(value); } }
    lines.forEach(function (value) {
      if (!value) return;
      add(value);
      if (variants.capital) { add(value.charAt(0).toUpperCase() + value.slice(1)); add(value.toUpperCase()); }
      if (variants.diacritics && value.normalize) add(value.normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').replace(/Đ/g, 'D'));
      if (variants.suffix) suffixes.forEach(function (suffix) { add(value + suffix); });
    });
    return out;
  }

  function maskSpec(mask) {
    var sets = { d: '0123456789', l: 'abcdefghijklmnopqrstuvwxyz', u: 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', s: '!@#$%^&*.-_' };
    var slots = [], literal = '', i = 0, total = 1;
    while (i < mask.length) {
      if (mask.charAt(i) === '?') {
        var type = mask.charAt(i + 1);
        if (!sets[type]) throw new Error('Mẫu ký tự không hợp lệ.');
        slots.push(sets[type]); total *= sets[type].length; i += 2;
      } else { slots.push(mask.charAt(i)); i++; }
    }
    if (!slots.length || total > 100000000) throw new Error('Mẫu ký tự rỗng hoặc vượt giới hạn 100.000.000 tổ hợp.');
    return { slots: slots, total: total };
  }

  function beginRecovery(candidates, total) {
    recoveryStop();
    if (!window.Worker || !state.encryptionInfo) return;
    var candidateCount = Array.isArray(candidates) ? candidates.length : candidates.total;
    if (Array.isArray(candidates) && candidateCount > 100000) { setText(dom.recoveryEstimate, 'Danh sách vượt 100.000 dòng; hãy thu hẹp phạm vi trước khi thử.'); return; }
    var n = Number(dom.recoveryThreads.value) || 1, workers = [], cursor = 0, tested = 0, found = false, completed = 0;
    var info = state.encryptionInfo.slice().buffer;
    show(dom.recoveryProgressWrap, true); dom.recoveryProgress.value = 0;
    setText(dom.recoveryStatus, 'Đang khởi tạo…');
    state.recoveryRun = { total: total, started: Date.now(), tested: 0 };
    function next(worker) {
      if (found || cursor >= candidateCount) return;
      var batch;
      if (Array.isArray(candidates)) { batch = candidates.slice(cursor, cursor + 32); cursor += batch.length; }
      else { batch = candidates.nextBatch(32); cursor += batch.length; }
      if (!batch.length) return;
      worker.postMessage({ batch: batch, encryptionInfo: info.slice(0) });
    }
    try {
      for (var i = 0; i < n; i++) {
        var w = new Worker('./js/recovery-worker.js'); workers.push(w);
        w.onmessage = function (event) {
          var d = event.data || {};
          tested += d.tested || 0;
          if (d.type === 'found' && !found) {
            found = true; recoveryFinish(); dom.passwordInput.value = d.password;
            dom.passwordInput.type = 'text'; setText(dom.passwordToggle, 'Ẩn');
            show(dom.recoveryCopyPassword, true);
            dom.decryptBtn.click(); return;
          }
          if (d.type === 'done') {
            if (cursor < candidateCount) next(event.currentTarget);
            else if (++completed >= workers.length) {
              recoveryFinish(); setText(dom.recoveryStatus, 'Đã kiểm tra hết danh sách gợi ý.');
              show(dom.recoveryProgressWrap, true); dom.recoveryProgress.value = 100;
            }
          }
          if (state.recoveryRun) state.recoveryRun.tested = tested;
        };
        w.onerror = function () { recoveryFinish(); setText(dom.recoveryStatus, 'Không thể kiểm tra lô ứng viên.'); };
      }
    } catch (err) { recoveryFinish(); setText(dom.recoveryStatus, 'Không thể khởi tạo các luồng CPU.'); return; }
    state.recoveryWorkers = workers;
    workers.forEach(next);
    state.recoveryTimer = window.setInterval(function () {
      if (!state.recoveryRun) return;
      var elapsed = Math.max(0.001, (Date.now() - state.recoveryRun.started) / 1000), rate = tested / elapsed;
      var remaining = rate ? Math.max(0, total - tested) / rate : 0;
      dom.recoveryProgress.value = total ? Math.min(100, tested * 100 / total) : 0;
      setText(dom.recoveryStatus, tested.toLocaleString() + ' / ' + total.toLocaleString() + ' · ' + rate.toFixed(1) + ' mật khẩu/giây · ETA ' + Math.ceil(remaining) + ' giây');
      if (tested >= total) recoveryFinish();
    }, 400);
  }

  function refreshRecoveryHash() {
    if (!state.encryptionInfo || !Crypto.formatOfficeHash) return;
    try {
      var hash = Crypto.formatOfficeHash(state.encryptionInfo);
      dom.recoveryHash.value = hash;
      var mode = hash.indexOf('$office$*2007*') === 0 ? '9400' : (hash.indexOf('$office$*2010*') === 0 ? '9500' : '9600');
      setText(dom.recoveryHashCommand, 'hashcat -m ' + mode + ' hash.txt wordlist.txt');
    } catch (err) { dom.recoveryHash.value = ''; setText(dom.recoveryHashCommand, 'Định dạng này chưa hỗ trợ xuất hash.'); }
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
        routeOle2(buffer);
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

  function downloadBlob(blob, fileName, ext) {
    var mime = U.MIME_TYPES[ext] || 'application/octet-stream';
    triggerDownload(new Blob([blob], { type: mime }), fileName);
  }

  function preflightIssues(blob) {
    if (!Inspect || !Inspect.preflightCheckBuffer || !blob || typeof blob.arrayBuffer !== 'function') return Promise.resolve([]);
    return blob.arrayBuffer().then(function (buf) { return Inspect.preflightCheckBuffer(buf); }).then(function (rep) {
      return ((rep && rep.parseErrors) || []).concat((rep && rep.warnings) || []);
    }).catch(function () { return []; });
  }

  function renderPreflightNote(el, issues) {
    if (!el) return;
    el.textContent = '';
    if (!issues || !issues.length) { show(el, false); return; }
    var head = document.createElement('p'); head.className = 'note'; head.textContent = 'Kiểm định nhanh file xuất (' + issues.length + ' mục):'; el.appendChild(head);
    issues.slice(0, 20).forEach(function (line) { var p = document.createElement('p'); p.className = 'breakdown-item'; p.textContent = line; el.appendChild(p); });
    if (issues.length > 20) { var more = document.createElement('p'); more.className = 'note'; more.textContent = '… và ' + (issues.length - 20) + ' mục khác.'; el.appendChild(more); }
    show(el, true);
  }

  function baseNameOf(file, fallback) {
    var stem = file ? String(file.name).replace(/\.[A-Za-z0-9]+$/, '') : '';
    return U.sanitizeBaseName(stem, fallback || 'file');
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
      if (U.sniff(new Uint8Array(buffer)) === 'ole2') {
        var cls = classifyOle2(buffer);
        if (cls.kind === 'encrypted' && cls.supported) {
          item.status = 'password';
          item.note = SHORT_ERROR.ENCRYPTED;
        } else if (cls.kind === 'legacy') {
          item.status = 'error';
          item.note = SHORT_ERROR.LEGACY;
        } else {
          item.status = 'error';
          item.note = cls.message;
        }
        return null;
      }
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
    var locked = 0;
    items.forEach(function (item) {
      if (item.status === 'noprotect') noProtect++;
      else if (item.status === 'error') errors++;
      else if (item.status === 'password') locked++;
      if (item.hasMacro) macro++;
    });
    var text = doneCount + ' file đã gỡ khóa · ' + noProtect + ' không có khóa · ' + errors + ' lỗi.';
    if (locked) {
      text += ' ' + locked + ' file có mật khẩu mở — chuyển sang chế độ 1 file để nhập mật khẩu.';
    }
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

  /* -------------------- Tab: Soi dung lượng & Trích xuất ảnh ------------- */

  function toggleTabButton(button, active) {
    if (!button) return;
    button.classList.toggle('is-active', active);
    button.setAttribute('aria-selected', active ? 'true' : 'false');
  }

  function setTab(tab) {
    if (['inspect', 'media', 'metadata', 'compress', 'vn', 'repair', 'sanitize', 'diff', 'merge', 'batch'].indexOf(tab) === -1) tab = 'unlock';
    var previous = tabs.active;
    tabs.active = tab;
    if (previous === 'media' && tab !== 'media') releaseMediaUrls();

    var isUnlock = tab === 'unlock';
    var isInspect = tab === 'inspect';
    var isMedia = tab === 'media';
    var isMetadata = tab === 'metadata';
    var isCompress = tab === 'compress';
    var isVn = tab === 'vn';
    var isRepair = tab === 'repair';
    var isSanitize = tab === 'sanitize';
    var isDiff = tab === 'diff';
    var isMerge = tab === 'merge';
    var isBatch = tab === 'batch';

    show(dom.tabUnlock, isUnlock);
    show(dom.tabInspect, isInspect);
    show(dom.tabMedia, isMedia);
    show(dom.tabMetadata, isMetadata);
    show(dom.tabCompress, isCompress);
    show(dom.tabVn, isVn);
    show(dom.tabRepair, isRepair);
    show(dom.tabSanitize, isSanitize);
    show(dom.tabDiff, isDiff);
    show(dom.tabMerge, isMerge);
    show(dom.tabBatch, isBatch);

    toggleTabButton(dom.tabUnlockBtn, isUnlock);
    toggleTabButton(dom.tabInspectBtn, isInspect);
    toggleTabButton(dom.tabMediaBtn, isMedia);
    toggleTabButton(dom.tabMetadataBtn, isMetadata);
    toggleTabButton(dom.tabCompressBtn, isCompress);
    toggleTabButton(dom.tabVnBtn, isVn);
    toggleTabButton(dom.tabRepairBtn, isRepair);
    toggleTabButton(dom.tabSanitizeBtn, isSanitize);
    toggleTabButton(dom.tabDiffBtn, isDiff);
    toggleTabButton(dom.tabMergeBtn, isMerge);
    toggleTabButton(dom.tabBatchBtn, isBatch);

    if (isMedia && mediaState.loaded) renderMediaList();
  }

  function bindFileDropzone(dropzone, input, onFile) {
    if (!dropzone || !input) return;

    dropzone.addEventListener('click', function () { input.click(); });
    dropzone.addEventListener('keydown', function (event) {
      if (event.key === 'Enter' || event.key === ' ' || event.key === 'Spacebar') {
        event.preventDefault();
        input.click();
      }
    });
    input.addEventListener('change', function () {
      var files = input.files;
      if (files && files.length) onFile(files[0]);
    });

    ['dragenter', 'dragover'].forEach(function (type) {
      dropzone.addEventListener(type, function (event) {
        event.preventDefault();
        dropzone.classList.add('is-dragover');
      });
    });
    ['dragleave', 'dragend'].forEach(function (type) {
      dropzone.addEventListener(type, function () {
        dropzone.classList.remove('is-dragover');
      });
    });
    dropzone.addEventListener('drop', function (event) {
      event.preventDefault();
      dropzone.classList.remove('is-dragover');
      var dt = event.dataTransfer;
      if (dt && dt.files && dt.files.length) onFile(dt.files[0]);
    });
  }

  function makeBarItem(labelText, valueText, percent, isWarn) {
    var item = document.createElement('li');
    item.className = 'breakdown-item';
    if (isWarn) item.classList.add('is-warn');

    var head = document.createElement('div');
    head.className = 'breakdown-head';

    var label = document.createElement('span');
    label.className = 'breakdown-label';
    label.textContent = labelText;

    var value = document.createElement('span');
    value.className = 'breakdown-value';
    value.textContent = valueText;

    head.appendChild(label);
    head.appendChild(value);

    var bar = document.createElement('progress');
    bar.className = 'breakdown-bar';
    bar.max = 100;
    bar.value = Math.max(0, Math.min(100, percent || 0));

    item.appendChild(head);
    item.appendChild(bar);
    return item;
  }

  function appendBreakdownEmpty(list, text) {
    var empty = document.createElement('li');
    empty.className = 'breakdown-empty';
    empty.textContent = text;
    list.appendChild(empty);
  }

  /* --------------------------- Soi dung lượng ---------------------------- */

  function showInspectError(message) {
    setText(dom.inspectError, message || '');
    show(dom.inspectError, !!message);
  }

  function resetInspect() {
    inspectState.file = null;
    inspectState.buffer = null;
    inspectState.pendingFile = null;
    inspectState.loaded = false;
    inspectState.busy = false;
    inspectState.extlinks = null;
    inspectState.extPage = 0;
    if (dom.inspectFileInput) dom.inspectFileInput.value = '';
    showInspectError('');
    show(dom.inspectToUnlockBtn, false);
    show(dom.inspectResult, false);
    show(dom.inspectExtlinks, false);
    if (dom.inspectExtlinksList) dom.inspectExtlinksList.textContent = '';
    setText(dom.inspectExtlinksMore, '');
    show(dom.inspectExtlinksMore, false);
    show(dom.inspectExtlinksMoreBtn, false);
    show(dom.inspectExtlinksCsv, false);
    show(dom.inspectStripOption, false);
    show(dom.inspectExtlinksRun, false);
    setText(dom.inspectExtlinksError, ''); show(dom.inspectExtlinksError, false);
    setText(dom.inspectExtlinksResult, ''); show(dom.inspectExtlinksResult, false);
    if (dom.inspectStripExtlinks) dom.inspectStripExtlinks.checked = false;
    if (dom.inspectExtlinksRun) dom.inspectExtlinksRun.disabled = true;
    if (dom.inspectGroups) dom.inspectGroups.textContent = '';
    if (dom.inspectTop) dom.inspectTop.textContent = '';
    if (dom.inspectSuggestions) dom.inspectSuggestions.textContent = '';
    setText(dom.inspectName, '—');
    setText(dom.inspectEntries, '—');
    setText(dom.inspectCompressed, '—');
    setText(dom.inspectUncompressed, '—');
    setText(dom.inspectRatio, '—');
  }

  function renderInspect(file, info) {
    setText(dom.inspectName, file ? file.name : '—');
    setText(dom.inspectEntries, info.entryCount + ' entry (' + info.fileCount + ' tệp)');
    setText(dom.inspectCompressed, formatBytes(info.totalCompressed));
    setText(dom.inspectUncompressed, formatBytes(info.totalUncompressed));
    setText(dom.inspectRatio, info.ratioPct + '%');

    dom.inspectGroups.textContent = '';
    if (!info.groups.length) {
      appendBreakdownEmpty(dom.inspectGroups, 'Không có thành phần nào để phân nhóm.');
    } else {
      info.groups.forEach(function (group) {
        var valueText = formatBytes(group.size) + ' · ' + group.percent + '% · ' + group.count + ' tệp';
        dom.inspectGroups.appendChild(makeBarItem(group.label, valueText, group.percent, group.key === 'macro'));
      });
    }

    dom.inspectTop.textContent = '';
    if (!info.top.length) {
      appendBreakdownEmpty(dom.inspectTop, 'Không có entry nào.');
    } else {
      info.top.forEach(function (entry) {
        var isMacro = /vbaproject\.bin$/i.test(entry.path);
        var valueText = formatBytes(entry.uncompressed) + ' (nén ' + formatBytes(entry.compressed) + ') · ' + entry.percent + '%';
        dom.inspectTop.appendChild(makeBarItem(entry.path, valueText, entry.percent, isMacro));
      });
    }

    dom.inspectSuggestions.textContent = '';
    info.suggestions.forEach(function (text) {
      var li = document.createElement('li');
      li.textContent = text;
      dom.inspectSuggestions.appendChild(li);
    });

    show(dom.inspectResult, true);
  }

  var INSPECT_EXT_PAGE = 200;

  function inspectExtKindLabel(kind) {
    return { externalLink: 'Liên kết ngoài', connection: 'Kết nối', queryTable: 'Bảng truy vấn', powerQuery: 'Power Query', formula: 'Công thức' }[kind] || kind;
  }

  function renderInspectExtlinks() {
    var data = inspectState.extlinks;
    if (!data || !data.rows.length) { show(dom.inspectExtlinks, false); return; }
    show(dom.inspectExtlinks, true);
    var page = inspectState.extPage || 0;
    var start = page * INSPECT_EXT_PAGE;
    var slice = data.rows.slice(start, start + INSPECT_EXT_PAGE);
    dom.inspectExtlinksList.textContent = '';
    slice.forEach(function (row) {
      var p = document.createElement('p');
      p.className = 'breakdown-item';
      p.textContent = '[' + inspectExtKindLabel(row.kind) + '] ' + row.part + ' — ' + row.detail;
      dom.inspectExtlinksList.appendChild(p);
    });
    var totalPages = Math.ceil(data.rows.length / INSPECT_EXT_PAGE);
    var hasMore = start + INSPECT_EXT_PAGE < data.rows.length;
    show(dom.inspectExtlinksMoreBtn, hasMore);
    setText(dom.inspectExtlinksMore, data.rows.length > INSPECT_EXT_PAGE
      ? 'Hiển thị ' + (start + slice.length) + '/' + data.rows.length + ' mục'
      : data.rows.length + ' mục');
    show(dom.inspectExtlinksMore, data.rows.length > INSPECT_EXT_PAGE);
    show(dom.inspectExtlinksCsv, true);
    show(dom.inspectStripOption, true);
    show(dom.inspectExtlinksRun, true);
    dom.inspectExtlinksRun.disabled = !dom.inspectStripExtlinks.checked || !inspectState.buffer;
    setText(dom.inspectExtlinksError, ''); show(dom.inspectExtlinksError, false);
    setText(dom.inspectExtlinksResult, ''); show(dom.inspectExtlinksResult, false);
  }

  function inspectExtlinksCsv() {
    var data = inspectState.extlinks;
    if (!data || !data.file) return;
    var rows = [['Loai', 'Phan', 'Chi tiet']];
    data.rows.forEach(function (r) { rows.push([inspectExtKindLabel(r.kind), r.part, r.detail]); });
    var csv = '﻿' + rows.map(function (r) {
      return r.map(function (v) { var s = String(v === undefined || v === null ? '' : v); return /[",\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; }).join(',');
    }).join('\r\n');
    var base = U.sanitizeBaseName(data.file.name.replace(/\.[^.]+$/, ''), 'tai-lieu');
    downloadBlob(new Blob([csv], { type: 'text/csv;charset=utf-8' }), base + '-lien-ket-ngoai.csv', 'csv');
  }

  async function inspectStripExtlinksRun() {
    if (!inspectState.buffer || !inspectState.file || !Sanitize || !dom.inspectStripExtlinks.checked) return;
    var ext = U.extensionOf(inspectState.file.name);
    if (!/^(xlsx|xlsm)$/.test(ext)) {
      setText(dom.inspectExtlinksError, 'Chỉ hỗ trợ gỡ liên kết ngoài trên .xlsx/.xlsm.');
      show(dom.inspectExtlinksError, true);
      return;
    }
    if (!window.confirm('Gỡ toàn bộ External Links, connections.xml và queryTables. Công thức [1]... có thể trả về #REF! hoặc chỉ còn giá trị cache, và workbook sẽ không còn cập nhật dữ liệu từ nguồn ngoài. Tiếp tục?')) return;
    dom.inspectExtlinksRun.disabled = true;
    try {
      var result = await Sanitize.sanitizeOffice(inspectState.buffer, {
        sourceExtension: ext,
        removeExternalLinks: true,
        removeConnections: true
      });
      var base = U.sanitizeBaseName(inspectState.file.name.replace(/\.[^.]+$/, ''), 'tai-lieu');
      var outName = base + '-go-lien-ket-ngoai.' + result.extension;
      downloadBlob(result.blob, outName, result.extension);
      var issues = await preflightIssues(result.blob);
      var pfText = issues && issues.length ? ' · Kiểm định: ' + issues.length + ' cảnh báo' : ' · Kiểm định: 0 lỗi XML';
      setText(dom.inspectExtlinksResult, 'Đã xuất ' + outName + ' (' + result.changed.length + ' mục).' + pfText);
      show(dom.inspectExtlinksResult, true);
      setText(dom.inspectExtlinksError, ''); show(dom.inspectExtlinksError, false);
    } catch (err) {
      setText(dom.inspectExtlinksError, err && err.message || 'Không thể gỡ liên kết ngoài.');
      show(dom.inspectExtlinksError, true);
    } finally {
      dom.inspectExtlinksRun.disabled = !dom.inspectStripExtlinks.checked;
    }
  }

  function runInspect(file, buffer) {
    inspectState.file = file;
    inspectState.buffer = buffer;
    inspectState.busy = true;
    showInspectError('');
    show(dom.inspectToUnlockBtn, false);
    show(dom.inspectResult, false);

    return Inspect.inspectOffice(buffer).then(function (info) {
      inspectState.busy = false;
      inspectState.loaded = true;
      renderInspect(file, info);
      inspectState.extlinks = null;
      inspectState.extPage = 0;
      show(dom.inspectExtlinks, false);
      if (info.kind === 'excel' && Inspect.inspectExternalLinks) {
        return Inspect.inspectExternalLinks(buffer).then(function (ext) {
          ext.file = file;
          inspectState.extlinks = ext;
          inspectState.extPage = 0;
          renderInspectExtlinks();
        }).catch(function () { inspectState.extlinks = null; });
      }
    }).catch(function (err) {
      inspectState.busy = false;
      var message = err && err.message ? err.message : 'Không soi được file này.';
      showInspectError(message);
      showToast(message, true);
    });
  }

  function handleInspectFile(file) {
    if (!file) return;
    if (!Inspect) {
      showInspectError('Không nạp được mô-đun soi dung lượng. Hãy tải lại trang.');
      return;
    }

    var ext = U.extensionOf(file.name);
    if (ACCEPTED.indexOf(ext) === -1) {
      resetInspect();
      showInspectError('Chỉ hỗ trợ file .xlsx, .xlsm, .docx, .docm, .pptx hoặc .pptm.');
      showToast('Định dạng file không được hỗ trợ.', true);
      return;
    }

    resetInspect();
    inspectState.pendingFile = file;

    file.arrayBuffer().then(function (buffer) {
      if (U.sniff(new Uint8Array(buffer)) === 'ole2') {
        var cls = classifyOle2(buffer);
        showInspectError(cls.message);
        if (cls.kind === 'encrypted') show(dom.inspectToUnlockBtn, true);
        showToast(cls.message, true);
        return null;
      }
      return runInspect(file, buffer);
    }).catch(function (err) {
      var message = err && err.message ? err.message : 'Không đọc được file.';
      showInspectError(message);
      showToast(message, true);
    });
  }

  /* --------------------------- Trích xuất ảnh ---------------------------- */

  function releaseMediaUrls() {
    for (var i = 0; i < mediaState.urls.length; i++) {
      try { URL.revokeObjectURL(mediaState.urls[i]); } catch (err) { /* bỏ qua */ }
    }
    mediaState.urls = [];
  }

  function selectedMediaPaths() {
    var paths = [];
    mediaState.items.forEach(function (item) {
      if (mediaState.selected[item.path]) paths.push(item.path);
    });
    return paths;
  }

  function updateMediaButtons() {
    var total = mediaState.items.length;
    var chosen = selectedMediaPaths().length;
    if (dom.mediaDownloadZipBtn) dom.mediaDownloadZipBtn.disabled = chosen === 0;
    var totalBytes = 0;
    mediaState.items.forEach(function (item) { totalBytes += item.size || 0; });
    setText(dom.mediaCount, total ? 'Đã chọn ' + chosen + '/' + total + ' media · tổng ' + formatBytes(totalBytes) : '');
  }

  function resetMedia() {
    releaseMediaUrls();
    mediaState.file = null;
    mediaState.buffer = null;
    mediaState.pendingFile = null;
    mediaState.items = [];
    mediaState.selected = {};
    mediaState.loaded = false;
    mediaState.busy = false;
    if (dom.mediaFileInput) dom.mediaFileInput.value = '';
    setText(dom.mediaError, '');
    show(dom.mediaError, false);
    show(dom.mediaToUnlockBtn, false);
    show(dom.mediaEmpty, false);
    show(dom.mediaToolbar, false);
    if (dom.mediaList) dom.mediaList.textContent = '';
    setText(dom.mediaSummary, '');
    show(dom.mediaSummary, false);
    updateMediaButtons();
  }

  function renderMediaList() {
    if (!dom.mediaList) return;
    releaseMediaUrls();
    dom.mediaList.textContent = '';

    var items = mediaState.items;
    show(dom.mediaEmpty, items.length === 0);
    show(dom.mediaToolbar, items.length > 0);

    items.forEach(function (item) {
      var li = document.createElement('li');
      li.className = 'media-item';

      var check = document.createElement('input');
      check.className = 'media-check';
      check.type = 'checkbox';
      check.checked = !!mediaState.selected[item.path];
      check.setAttribute('aria-label', 'Chọn ảnh ' + item.name);
      check.addEventListener('change', function () {
        mediaState.selected[item.path] = check.checked;
        updateMediaButtons();
      });

      var thumb = document.createElement('div');
      thumb.className = 'media-thumb';
      if (item.previewable) {
        var url = URL.createObjectURL(item.blob);
        mediaState.urls.push(url);
        var img = document.createElement('img');
        img.className = 'media-thumb-img';
        img.src = url;
        img.alt = item.name;
        img.loading = 'lazy';
        thumb.appendChild(img);
      } else {
        var none = document.createElement('span');
        none.className = 'media-thumb-none';
        none.textContent = (item.ext || '?').toUpperCase();
        thumb.appendChild(none);
      }

      var body = document.createElement('div');
      body.className = 'media-body';

      var name = document.createElement('p');
      name.className = 'media-name';
      name.textContent = item.name;

      var meta = document.createElement('p');
      meta.className = 'media-meta';
      meta.textContent = formatBytes(item.size) + ' · ' + (item.ext || '?').toUpperCase() + ' · ' + item.path;

      body.appendChild(name);
      body.appendChild(meta);
      if (!item.previewable) {
        var badge = document.createElement('span');
        badge.className = 'media-badge';
        badge.textContent = 'Không xem trước được — vẫn tải bình thường';
        body.appendChild(badge);
      }

      var download = document.createElement('button');
      download.className = 'media-download';
      download.type = 'button';
      download.textContent = 'Tải';
      download.setAttribute('aria-label', 'Tải ảnh ' + item.name);
      download.addEventListener('click', function () { downloadSingleMedia(item); });

      li.appendChild(check);
      li.appendChild(thumb);
      li.appendChild(body);
      li.appendChild(download);
      dom.mediaList.appendChild(li);
    });

    updateMediaButtons();
  }

  function setAllMedia(checked) {
    mediaState.items.forEach(function (item) { mediaState.selected[item.path] = checked; });
    if (dom.mediaList) {
      var boxes = dom.mediaList.querySelectorAll('input[type="checkbox"]');
      for (var i = 0; i < boxes.length; i++) boxes[i].checked = checked;
    }
    updateMediaButtons();
  }

  function downloadSingleMedia(item) {
    triggerDownload(item.blob, item.name);
    showToast('Đã tải ảnh ' + item.name);
  }

  function downloadMediaZip() {
    if (!Inspect || mediaState.busy) return;
    var paths = selectedMediaPaths();
    if (!paths.length) {
      showToast('Hãy chọn ít nhất một ảnh để tải.', true);
      return;
    }

    var base = mediaState.file ? String(mediaState.file.name).replace(/\.[A-Za-z0-9]+$/, '') : 'file';
    if (!base) base = 'file';
    var zipName = base + '-media.zip';

    Inspect.exportMediaZip(mediaState.items, paths).then(function (blob) {
      triggerDownload(blob, zipName);
      setText(dom.mediaSummary, 'Đã tải ' + paths.length + ' ảnh gốc vào ' + zipName + '.');
      show(dom.mediaSummary, true);
      showToast('Đã tạo ' + zipName);
    }).catch(function (err) {
      var message = err && err.message ? err.message : 'Không đóng gói được ảnh.';
      showToast(message, true);
    });
  }

  function runMedia(file, buffer) {
    mediaState.file = file;
    mediaState.buffer = buffer;
    mediaState.busy = true;
    setText(dom.mediaError, '');
    show(dom.mediaError, false);
    show(dom.mediaToUnlockBtn, false);
    show(dom.mediaEmpty, false);
    show(dom.mediaToolbar, false);
    setText(dom.mediaSummary, '');
    show(dom.mediaSummary, false);
    if (dom.mediaList) dom.mediaList.textContent = '';

    return Inspect.listMedia(buffer).then(function (result) {
      mediaState.busy = false;
      mediaState.loaded = true;
      mediaState.items = result.items;
      mediaState.selected = {};
      result.items.forEach(function (item) { mediaState.selected[item.path] = true; });
      renderMediaList();
    }).catch(function (err) {
      mediaState.busy = false;
      var message = err && err.message ? err.message : 'Không đọc được ảnh trong file.';
      setText(dom.mediaError, message);
      show(dom.mediaError, true);
      showToast(message, true);
    });
  }

  function handleMediaFile(file) {
    if (!file) return;
    if (!Inspect) {
      setText(dom.mediaError, 'Không nạp được mô-đun trích xuất ảnh. Hãy tải lại trang.');
      show(dom.mediaError, true);
      return;
    }

    var ext = U.extensionOf(file.name);
    if (ACCEPTED.indexOf(ext) === -1) {
      resetMedia();
      setText(dom.mediaError, 'Chỉ hỗ trợ file .xlsx, .xlsm, .docx, .docm, .pptx hoặc .pptm.');
      show(dom.mediaError, true);
      showToast('Định dạng file không được hỗ trợ.', true);
      return;
    }

    resetMedia();
    mediaState.pendingFile = file;

    file.arrayBuffer().then(function (buffer) {
      if (U.sniff(new Uint8Array(buffer)) === 'ole2') {
        var cls = classifyOle2(buffer);
        setText(dom.mediaError, cls.message);
        show(dom.mediaError, true);
        if (cls.kind === 'encrypted') show(dom.mediaToUnlockBtn, true);
        showToast(cls.message, true);
        return null;
      }
      return runMedia(file, buffer);
    }).catch(function (err) {
      var message = err && err.message ? err.message : 'Không đọc được file.';
      setText(dom.mediaError, message);
      show(dom.mediaError, true);
      showToast(message, true);
    });
  }

  /* --------------------------- Xóa metadata ----------------------------- */

  function makeMetadataGroupHead(labelText, group) {
    var li = document.createElement('li');
    li.className = 'meta-group';

    var check = document.createElement('input');
    check.className = 'meta-group-check';
    check.type = 'checkbox';
    check.checked = true;
    check.setAttribute('aria-label', 'Chọn nhóm ' + labelText);
    check.addEventListener('change', function () {
      var target = check.checked;
      var boxes = dom.metadataList.querySelectorAll('.meta-check[data-group="' + group + '"]');
      for (var i = 0; i < boxes.length; i++) {
        boxes[i].checked = target;
        metadataState.selected[boxes[i].getAttribute('data-kind') + ':' + boxes[i].getAttribute('data-key')] = target;
      }
      updateMetadataButtons();
    });

    var span = document.createElement('span');
    span.textContent = labelText;

    li.appendChild(check);
    li.appendChild(span);
    return li;
  }

  function makeMetadataItem(kind, key, group, label, value) {
    var li = document.createElement('li');
    li.className = 'meta-item';

    var check = document.createElement('input');
    check.className = 'meta-check';
    check.type = 'checkbox';
    check.checked = true;
    check.setAttribute('data-kind', kind);
    check.setAttribute('data-key', key);
    check.setAttribute('data-group', group);
    check.setAttribute('aria-label', 'Xóa ' + label);
    check.addEventListener('change', function () {
      metadataState.selected[kind + ':' + key] = check.checked;
      updateMetadataButtons();
    });

    var body = document.createElement('div');
    body.className = 'meta-body';

    var labelEl = document.createElement('span');
    labelEl.className = 'meta-label';
    labelEl.textContent = label;

    var valueEl = document.createElement('p');
    valueEl.className = 'meta-value' + (value ? '' : ' is-empty');
    valueEl.textContent = value ? value : '(không có giá trị)';

    body.appendChild(labelEl);
    body.appendChild(valueEl);
    li.appendChild(check);
    li.appendChild(body);
    return li;
  }

  function updateMetadataButtons() {
    var boxes = dom.metadataList ? dom.metadataList.querySelectorAll('.meta-check') : [];
    var total = boxes.length;
    var checked = 0;
    for (var i = 0; i < total; i++) if (boxes[i].checked) checked++;
    if (dom.metadataCleanBtn) dom.metadataCleanBtn.disabled = checked === 0;
    setText(dom.metadataSelected, total ? 'Đã chọn ' + checked + '/' + total + ' trường' : '');
  }

  function setAllMetadata(checked) {
    var boxes = dom.metadataList ? dom.metadataList.querySelectorAll('.meta-check') : [];
    for (var i = 0; i < boxes.length; i++) {
      boxes[i].checked = checked;
      metadataState.selected[boxes[i].getAttribute('data-kind') + ':' + boxes[i].getAttribute('data-key')] = checked;
    }
    var groups = dom.metadataList ? dom.metadataList.querySelectorAll('.meta-group-check') : [];
    for (var j = 0; j < groups.length; j++) groups[j].checked = checked;
    updateMetadataButtons();
  }

  function collectMetadataSelection() {
    var sel = { core: [], app: [], custom: false };
    var boxes = dom.metadataList ? dom.metadataList.querySelectorAll('.meta-check') : [];
    for (var i = 0; i < boxes.length; i++) {
      if (!boxes[i].checked) continue;
      var kind = boxes[i].getAttribute('data-kind');
      var key = boxes[i].getAttribute('data-key');
      if (kind === 'core') sel.core.push(key);
      else if (kind === 'app') sel.app.push(key);
      else if (kind === 'custom') sel.custom = true;
    }
    return sel;
  }

  function renderMetadata(file, info) {
    metadataState.selected = {};
    if (dom.metadataList) dom.metadataList.textContent = '';

    setText(dom.metadataName, file ? file.name : '—');
    setText(dom.metadataSize, file ? formatBytes(file.size) : '—');
    setText(dom.metadataCount, info.totalPresent + ' trường');

    if (!info.totalPresent) {
      show(dom.metadataEmpty, true);
      show(dom.metadataResult, false);
      show(dom.metadataToolbar, false);
      return;
    }

    show(dom.metadataEmpty, false);

    var byGroup = {};
    info.core.forEach(function (field) {
      if (!field.present) return;
      if (!byGroup[field.group]) byGroup[field.group] = [];
      byGroup[field.group].push(field);
    });

    ['author', 'desc', 'time'].forEach(function (group) {
      var fields = byGroup[group];
      if (!fields || !fields.length) return;
      dom.metadataList.appendChild(makeMetadataGroupHead(fields[0].groupLabel, group));
      fields.forEach(function (field) {
        metadataState.selected['core:' + field.key] = true;
        dom.metadataList.appendChild(makeMetadataItem('core', field.key, group, field.label, field.value));
      });
    });

    var appFields = info.app.filter(function (field) { return field.present; });
    if (appFields.length) {
      dom.metadataList.appendChild(makeMetadataGroupHead('docProps/app.xml', 'app'));
      appFields.forEach(function (field) {
        metadataState.selected['app:' + field.key] = true;
        dom.metadataList.appendChild(makeMetadataItem('app', field.key, 'app', field.label, field.value));
      });
    }

    if (info.custom && info.custom.count > 0) {
      dom.metadataList.appendChild(makeMetadataGroupHead('docProps/custom.xml', 'custom'));
      metadataState.selected['custom:properties'] = true;
      dom.metadataList.appendChild(makeMetadataItem('custom', 'properties', 'custom',
        'Thuộc tính tùy chỉnh (' + info.custom.count + ')',
        'Xóa sạch nội dung bên trong thẻ <Properties> (giữ nguyên namespace).'));
    }

    show(dom.metadataResult, true);
    show(dom.metadataToolbar, true);
    updateMetadataButtons();
  }

  function resetMetadata() {
    metadataState.file = null;
    metadataState.buffer = null;
    metadataState.pendingFile = null;
    metadataState.info = null;
    metadataState.selected = {};
    metadataState.loaded = false;
    metadataState.busy = false;
    if (dom.metadataFileInput) dom.metadataFileInput.value = '';
    show(dom.metadataError, false);
    setText(dom.metadataError, '');
    show(dom.metadataToUnlockBtn, false);
    show(dom.metadataEmpty, false);
    show(dom.metadataResult, false);
    show(dom.metadataToolbar, false);
    show(dom.metadataSummary, false);
    setText(dom.metadataSummary, '');
    if (dom.metadataList) dom.metadataList.textContent = '';
    setText(dom.metadataName, '—');
    setText(dom.metadataSize, '—');
    setText(dom.metadataCount, '—');
    setText(dom.metadataSelected, '');
    if (dom.metadataCleanBtn) dom.metadataCleanBtn.disabled = true;
  }

  function runMetadata(file, buffer) {
    metadataState.file = file;
    metadataState.buffer = buffer;
    metadataState.info = null;
    metadataState.busy = true;
    show(dom.metadataError, false);
    show(dom.metadataToUnlockBtn, false);
    show(dom.metadataEmpty, false);
    show(dom.metadataResult, false);
    show(dom.metadataToolbar, false);
    show(dom.metadataSummary, false);
    setText(dom.metadataSummary, '');
    if (dom.metadataList) dom.metadataList.textContent = '';
    if (dom.metadataCleanBtn) dom.metadataCleanBtn.disabled = true;

    return Optimize.inspectMetadata(buffer).then(function (info) {
      metadataState.busy = false;
      metadataState.loaded = true;
      metadataState.info = info;
      renderMetadata(file, info);
      if (!info.totalPresent) showToast('File này không có thông tin metadata nào để xóa.');
    }).catch(function (err) {
      metadataState.busy = false;
      var message = err && err.message ? err.message : 'Không đọc được metadata của file.';
      setText(dom.metadataError, message);
      show(dom.metadataError, true);
      showToast(message, true);
    });
  }

  function handleMetadataFile(file) {
    if (!file) return;
    if (!Optimize) {
      setText(dom.metadataError, 'Không nạp được mô-đun xử lý metadata. Hãy tải lại trang.');
      show(dom.metadataError, true);
      return;
    }

    var ext = U.extensionOf(file.name);
    if (ACCEPTED.indexOf(ext) === -1) {
      resetMetadata();
      setText(dom.metadataError, 'Chỉ hỗ trợ file .xlsx, .xlsm, .docx, .docm, .pptx hoặc .pptm.');
      show(dom.metadataError, true);
      showToast('Định dạng file không được hỗ trợ.', true);
      return;
    }

    resetMetadata();
    metadataState.pendingFile = file;

    file.arrayBuffer().then(function (buffer) {
      if (U.sniff(new Uint8Array(buffer)) === 'ole2') {
        var cls = classifyOle2(buffer);
        setText(dom.metadataError, cls.message);
        show(dom.metadataError, true);
        if (cls.kind === 'encrypted') show(dom.metadataToUnlockBtn, true);
        showToast(cls.message, true);
        return null;
      }
      return runMetadata(file, buffer);
    }).catch(function (err) {
      var message = err && err.message ? err.message : 'Không đọc được file.';
      setText(dom.metadataError, message);
      show(dom.metadataError, true);
      showToast(message, true);
    });
  }

  function onCleanMetadata() {
    if (metadataState.busy || !metadataState.buffer || !Optimize) return;
    var selection = collectMetadataSelection();
    var chosen = selection.core.length + selection.app.length + (selection.custom ? 1 : 0);
    if (!chosen) {
      showToast('Hãy chọn ít nhất một trường để xóa.', true);
      return;
    }

    var ext = U.extensionOf(metadataState.file ? metadataState.file.name : '');
    var outName = baseNameOf(metadataState.file, 'file') + '-sach-meta.' + ext;

    metadataState.busy = true;
    if (dom.metadataCleanBtn) dom.metadataCleanBtn.disabled = true;
    show(dom.metadataSummary, false);

    Optimize.cleanMetadata(metadataState.buffer, selection).then(function (result) {
      if (!result.changed) {
        setText(dom.metadataSummary, 'File này không có thông tin metadata nào để xóa.');
        show(dom.metadataSummary, true);
        showToast('Không có metadata nào để xóa.', true);
        return;
      }
      downloadBlob(result.blob, outName, ext);
      setText(dom.metadataSummary, 'Đã xóa metadata trong ' + result.removed.length + ' phần docProps. File tải về: ' + outName);
      show(dom.metadataSummary, true);
      showToast('Đã tạo file ' + outName);
    }).catch(function (err) {
      var message = err && err.message ? err.message : 'Không xóa được metadata.';
      setText(dom.metadataError, message);
      show(dom.metadataError, true);
      showToast(message, true);
    }).then(function () {
      metadataState.busy = false;
      updateMetadataButtons();
    });
  }

  function bindMetadata() {
    bindFileDropzone(dom.metadataDropzone, dom.metadataFileInput, handleMetadataFile);
    if (dom.metadataSelectAll) dom.metadataSelectAll.addEventListener('click', function () { setAllMetadata(true); });
    if (dom.metadataSelectNone) dom.metadataSelectNone.addEventListener('click', function () { setAllMetadata(false); });
    if (dom.metadataCleanBtn) dom.metadataCleanBtn.addEventListener('click', onCleanMetadata);
    if (dom.metadataResetBtn) {
      dom.metadataResetBtn.addEventListener('click', function () {
        resetMetadata();
        showToast('Đã làm mới khu vực xóa metadata.');
      });
    }
  }

  /* ------------------------------ Nén ảnh ------------------------------- */

  function updateCompressProgress(pct, label) {
    if (dom.compressProgressBar) dom.compressProgressBar.value = pct;
    setText(dom.compressProgressText, label ? label + ' · ' + pct + '%' : pct + '%');
  }

  function resetCompress() {
    if (compressState.controller) {
      try { compressState.controller.abort(); } catch (err) { /* bỏ qua */ }
    }
    compressState.controller = null;
    compressState.file = null;
    compressState.buffer = null;
    compressState.pendingFile = null;
    compressState.loaded = false;
    compressState.busy = false;
    compressState.blob = null;
    compressState.outName = '';
    if (dom.compressFileInput) dom.compressFileInput.value = '';
    show(dom.compressError, false);
    setText(dom.compressError, '');
    show(dom.compressToUnlockBtn, false);
    show(dom.compressEmpty, false);
    show(dom.compressOptions, false);
    show(dom.compressProgress, false);
    show(dom.compressResult, false);
    show(dom.compressRunBtn, false);
    show(dom.compressCancelBtn, false);
    show(dom.compressDownloadBtn, false);
    show(dom.compressSummary, false);
    setText(dom.compressSummary, '');
    if (dom.compressList) dom.compressList.textContent = '';
    setText(dom.compressName, '—');
    setText(dom.compressBefore, '—');
    setText(dom.compressAfter, '—');
    setText(dom.compressSaved, '—');
    updateCompressProgress(0, '');
    if (dom.compressRunBtn) dom.compressRunBtn.disabled = false;
  }

  function loadCompress(file, buffer) {
    resetCompress();
    compressState.file = file;
    compressState.buffer = buffer;
    compressState.loaded = true;
    show(dom.compressOptions, true);
    show(dom.compressRunBtn, true);
    showToast('Đã nạp file. Chọn tùy chọn rồi bấm "Nén ảnh nhúng & tải file".');
  }

  function renderCompressResult(file, result) {
    setText(dom.compressName, file ? file.name : '—');
    setText(dom.compressBefore, formatBytes(result.totalOld));
    setText(dom.compressAfter, formatBytes(result.totalNew));
    var pct = result.totalOld ? Math.round((result.totalOld - result.totalNew) / result.totalOld * 1000) / 10 : 0;

    if (!result.changed) {
      setText(dom.compressSaved, '0 B (0%)');
      show(dom.compressEmpty, result.mediaCount === 0);
      setText(dom.compressSummary, result.mediaCount
        ? 'Không có ảnh nào giảm thêm dung lượng.'
        : 'File này không có ảnh nhúng nào để nén.');
      show(dom.compressSummary, true);
      show(dom.compressResult, true);
      showToast('Không có ảnh nào giảm thêm dung lượng.', true);
      return;
    }

    setText(dom.compressSaved, formatBytes(result.savedTotal) + ' (' + pct + '%)');

    if (dom.compressList) {
      dom.compressList.textContent = '';
      result.results.forEach(function (item) {
        var li = document.createElement('li');
        li.className = 'compress-item' +
          (item.action === 'reduced' || item.action === 'converted' ? '' : ' is-kept');

        var name = document.createElement('span');
        name.className = 'compress-name';
        var label = item.name;
        if (item.newName && item.newName !== item.name) label += ' → ' + item.newName;
        name.textContent = label;

        var meta = document.createElement('span');
        meta.className = 'compress-meta';
        meta.textContent = formatBytes(item.oldSize) + ' → ' + formatBytes(item.newSize) + ' · ' + item.label;

        li.appendChild(name);
        li.appendChild(meta);
        dom.compressList.appendChild(li);
      });
    }

    show(dom.compressResult, true);

    var ext = U.extensionOf(file ? file.name : '');
    var outName = baseNameOf(file, 'file') + '-nen-anh.' + ext;
    compressState.blob = result.blob;
    compressState.outName = outName;
    show(dom.compressDownloadBtn, true);
    downloadBlob(result.blob, outName, ext);
    setText(dom.compressSummary, 'Đã nén ảnh và tải file ' + outName + '.');
    show(dom.compressSummary, true);
    showToast('Đã tạo file ' + outName);
  }

  function startCompress() {
    if (compressState.busy || !compressState.buffer || !Optimize) return;
    var options = {
      maxDim: parseInt(dom.compressMaxDim ? dom.compressMaxDim.value : '1600', 10) || 0,
      quality: parseFloat(dom.compressQuality ? dom.compressQuality.value : '0.75') || 0.75,
      convertPngToJpeg: !!(dom.compressConvert && dom.compressConvert.checked)
    };

    compressState.busy = true;
    compressState.blob = null;
    compressState.outName = '';
    var controller = new AbortController();
    compressState.controller = controller;

    show(dom.compressResult, false);
    show(dom.compressEmpty, false);
    show(dom.compressError, false);
    setText(dom.compressError, '');
    show(dom.compressSummary, false);
    setText(dom.compressSummary, '');
    if (dom.compressList) dom.compressList.textContent = '';
    show(dom.compressDownloadBtn, false);
    show(dom.compressProgress, true);
    updateCompressProgress(0, 'Đang xử lý…');
    if (dom.compressRunBtn) dom.compressRunBtn.disabled = true;
    show(dom.compressCancelBtn, true);

    Optimize.compressOfficeMedia(compressState.buffer, options, function (info) {
      var pct = info.total ? Math.round(info.index / info.total * 100) : 0;
      updateCompressProgress(pct, info.name || '');
    }, controller.signal).then(function (result) {
      compressState.busy = false;
      compressState.controller = null;
      renderCompressResult(compressState.file, result);
    }, function (err) {
      compressState.busy = false;
      compressState.controller = null;
      if (err && err.code === 'ABORTED') {
        showToast('Đã hủy nén ảnh.', true);
        return;
      }
      var message = err && err.message ? err.message : 'Không nén được ảnh trong file.';
      setText(dom.compressError, message);
      show(dom.compressError, true);
      showToast(message, true);
    }).then(function () {
      show(dom.compressProgress, false);
      updateCompressProgress(0, '');
      if (dom.compressRunBtn) dom.compressRunBtn.disabled = false;
      show(dom.compressCancelBtn, false);
    });
  }

  function handleCompressFile(file) {
    if (!file) return;
    if (!Optimize) {
      setText(dom.compressError, 'Không nạp được mô-đun nén ảnh. Hãy tải lại trang.');
      show(dom.compressError, true);
      return;
    }

    var ext = U.extensionOf(file.name);
    if (ACCEPTED.indexOf(ext) === -1) {
      resetCompress();
      setText(dom.compressError, 'Chỉ hỗ trợ file .xlsx, .xlsm, .docx, .docm, .pptx hoặc .pptm.');
      show(dom.compressError, true);
      showToast('Định dạng file không được hỗ trợ.', true);
      return;
    }

    resetCompress();
    compressState.pendingFile = file;

    file.arrayBuffer().then(function (buffer) {
      if (U.sniff(new Uint8Array(buffer)) === 'ole2') {
        var cls = classifyOle2(buffer);
        setText(dom.compressError, cls.message);
        show(dom.compressError, true);
        if (cls.kind === 'encrypted') show(dom.compressToUnlockBtn, true);
        showToast(cls.message, true);
        return null;
      }
      loadCompress(file, buffer);
    }).catch(function (err) {
      var message = err && err.message ? err.message : 'Không đọc được file.';
      setText(dom.compressError, message);
      show(dom.compressError, true);
      showToast(message, true);
    });
  }

  function bindCompress() {
    bindFileDropzone(dom.compressDropzone, dom.compressFileInput, handleCompressFile);
    if (dom.compressRunBtn) dom.compressRunBtn.addEventListener('click', startCompress);
    if (dom.compressCancelBtn) {
      dom.compressCancelBtn.addEventListener('click', function () {
        if (compressState.controller) {
          try { compressState.controller.abort(); } catch (err) { /* bỏ qua */ }
        }
      });
    }
    if (dom.compressDownloadBtn) {
      dom.compressDownloadBtn.addEventListener('click', function () {
        if (!compressState.blob) return;
        var ext = U.extensionOf(compressState.file ? compressState.file.name : '');
        downloadBlob(compressState.blob, compressState.outName, ext);
      });
    }
    if (dom.compressResetBtn) {
      dom.compressResetBtn.addEventListener('click', function () {
        resetCompress();
        showToast('Đã làm mới khu vực nén ảnh.');
      });
    }
  }

  function resetVn() {
    vnState = { file: null, buffer: null, blob: null, base: '',selectedFonts:[],suffix:'-unicode' };
    if (dom.vnFileInput) dom.vnFileInput.value = '';
    setText(dom.vnError, ''); show(dom.vnError, false); setText(dom.vnFonts, '');
    show(dom.vnToUnlock, false);
    if (dom.vnForce) dom.vnForce.checked = false;
    if (dom.vnFontTarget) dom.vnFontTarget.value = 'Times New Roman';
    if (dom.vnSource) dom.vnSource.value = 'vni';
    show(dom.vnSourceWrap, false);
    if (dom.vnPreview) dom.vnPreview.textContent = '';
    if (dom.vnConvert) dom.vnConvert.disabled = true;
    if (dom.vnExport) dom.vnExport.disabled = true;
    ['vn-font-list','vn-normalize-run','vn-font-run','vn-scan-fonts','vn-normalize','vn-remove-joiner','vn-override-theme','vn-font-target-custom'].forEach(function(id){var el=document.getElementById(id);if(el&&el.type==='checkbox')el.checked=false;if(id==='vn-font-list')el.textContent='';if(/-run$/.test(id))el.disabled=true;});
  }
  function handleVnFile(file) {
    resetVn();
    if (!file) return;
    vnState.file = file; vnState.base = U.sanitizeBaseName(file.name.replace(/\.[^.]+$/, ''), 'tai-lieu');
    file.arrayBuffer().then(async function (buffer) {
      if (U.sniff(new Uint8Array(buffer)) === 'ole2') {
        var cls = classifyOle2(buffer); setText(dom.vnError, cls.message + (cls.kind === 'encrypted' ? ' Có thể mở ở tab Gỡ khóa & Sheet ẩn.' : ''));
        show(dom.vnError, true); show(dom.vnToUnlock, cls.kind === 'encrypted'); return;
      }
      if (ACCEPTED.indexOf(U.extensionOf(file.name)) < 0) { setText(dom.vnError, 'Đây là định dạng Office cũ hoặc không được hỗ trợ; hãy lưu tài liệu sang OOXML.'); show(dom.vnError, true); return; }
      vnState.buffer = buffer;
      var found = await VnEncoding.detectLegacyFonts(buffer);
      setText(dom.vnFonts, found.fonts.length ? 'Font cũ phát hiện: ' + found.fonts.map(function (x) { return x.font + ' (' + x.count + ')' + (x.uppercase ? ' — kiểu chữ hoa' : ''); }).join(', ') : 'Chưa phát hiện font VNI/TCVN3 trong tài liệu.');
      dom.vnConvert.disabled = false;
      document.getElementById('vn-scan-fonts').disabled=false;document.getElementById('vn-normalize-run').disabled=!document.getElementById('vn-normalize').checked;
    }).catch(function (err) { setText(dom.vnError, err && err.message || 'Không đọc được tài liệu.'); show(dom.vnError, true); });
  }
  async function previewVnConversion() {
    if (!vnState.buffer || !VnEncoding) return;
    try {
      var result = await VnEncoding.convertOfficeBuffer(vnState.buffer, { force: dom.vnForce.checked, source: dom.vnSource.value, target: dom.vnFontTarget.value });
      vnState.blob = result.blob;
      dom.vnPreview.textContent = '';
      result.previews.forEach(function (sample) { var p = document.createElement('p'); p.className = 'breakdown-item'; p.textContent = sample.before + ' → ' + sample.after; dom.vnPreview.appendChild(p); });
      if (!result.changes.length) setText(dom.vnError, 'Không tìm thấy nội dung cần chuyển mã.');
      else setText(dom.vnError, 'Xem trước: ' + result.changes.length + ' phần XML có thay đổi.' + (result.conflicts ? ' Đã bỏ qua ' + result.conflicts + ' mục shared-string được dùng chung bởi cell Unicode và font cũ.' : '') + ' Tên font cũ trong bảng styles được giữ nguyên.');
      show(dom.vnError, true); dom.vnExport.disabled = !result.changes.length;
    } catch (err) { setText(dom.vnError, err && err.message || 'Không thể chuyển mã tài liệu.'); show(dom.vnError, true); dom.vnExport.disabled = true; }
  }
  function bindVn() {
    bindFileDropzone(dom.vnDropzone, dom.vnFileInput, handleVnFile);
    dom.vnForce.addEventListener('change', function () { show(dom.vnSourceWrap, dom.vnForce.checked); });
    dom.vnConvert.addEventListener('click', previewVnConversion);
    var vnNormalize=document.getElementById('vn-normalize'),vnRemoveJoiner=document.getElementById('vn-remove-joiner'),vnNormalizeRun=document.getElementById('vn-normalize-run'),vnFontList=document.getElementById('vn-font-list'),vnFontRun=document.getElementById('vn-font-run'),vnScanFonts=document.getElementById('vn-scan-fonts'),vnTargetCustom=document.getElementById('vn-font-target-custom'),vnOverride=document.getElementById('vn-override-theme');
    vnScanFonts.addEventListener('click',async function(){if(!vnState.buffer)return;try{var fonts=await VnEncoding.scanOfficeFonts(vnState.buffer);vnFontList.textContent='';vnState.selectedFonts=[];var symbols=/^(symbol|wingdings|webdings|marlett|mt extra|cambria math)$/i;fonts.forEach(function(x){var label=document.createElement('label'),input=document.createElement('input'),span=document.createElement('span');input.type='checkbox';input.value=x.font;input.checked=!symbols.test(x.font);input.addEventListener('change',function(){vnState.selectedFonts=Array.prototype.map.call(vnFontList.querySelectorAll('input:checked'),function(e){return e.value;});vnFontRun.disabled=!vnState.selectedFonts.length;});span.textContent=x.font+' ('+x.count+')';label.className='option-label';label.appendChild(input);label.appendChild(span);vnFontList.appendChild(label);if(input.checked)vnState.selectedFonts.push(x.font);});var note=document.createElement('p');note.className='note';note.textContent='Font ký hiệu như Symbol, Wingdings, Webdings, Marlett, MT Extra và Cambria Math được bỏ chọn mặc định để tránh làm đổi ký hiệu.';vnFontList.appendChild(note);vnFontRun.disabled=!vnState.selectedFonts.length;}catch(err){setText(dom.vnError,err.message||'Không quét được font.');show(dom.vnError,true);}});
    vnNormalizeRun.addEventListener('click',async function(){if(!vnState.buffer)return;try{var r=await VnEncoding.normalizeUnicodeAndHidden(vnState.buffer,{removeJoiner:vnRemoveJoiner.checked});vnState.blob=r.blob;vnState.suffix='-chuan-unicode';setText(dom.vnError,'Đã chuẩn hóa '+r.stats.normalized+' chuỗi NFC, thay '+r.stats.nbsp+' NBSP, xóa '+r.stats.zeroWidth+' ký tự ẩn.');show(dom.vnError,true);dom.vnExport.disabled=false;}catch(err){setText(dom.vnError,err.message||'Không chuẩn hóa được tài liệu.');show(dom.vnError,true);}});
    vnFontRun.addEventListener('click',async function(){if(!vnState.buffer||!vnState.selectedFonts.length)return;try{var target=vnTargetCustom.value.trim()||dom.vnFontTarget.value,r=await VnEncoding.replaceOfficeFonts(vnState.buffer,vnState.selectedFonts,target,vnOverride.checked);vnState.blob=r.blob;vnState.suffix='-doi-font';setText(dom.vnError,'Đã đổi '+r.selected+' font đã chọn sang '+target+'.');show(dom.vnError,true);dom.vnExport.disabled=false;}catch(err){setText(dom.vnError,err.message||'Không đổi được font.');show(dom.vnError,true);}});
    vnNormalize.addEventListener('change',function(){vnNormalizeRun.disabled=!vnState.buffer||!vnNormalize.checked;});
    dom.vnExport.addEventListener('click', function () {
      if (!vnState.blob || !vnState.file) return;
      var ext = U.extensionOf(vnState.file.name), name = U.sanitizeBaseName(vnState.base, 'tai-lieu') + vnState.suffix + '.' + ext;
      downloadBlob(vnState.blob, name, ext);
    });
    dom.vnReset.addEventListener('click', resetVn);
    dom.vnToUnlock.addEventListener('click', function () { if (vnState.file) { setTab('unlock'); handleFile(vnState.file); } });
    dom.vnUseOpen.addEventListener('click', async function () {
      if (!state.file || !state.buffer || !state.wasDecrypted || !/^(xlsx|xlsm|docx|docm|pptx|pptm)$/.test(U.extensionOf(state.file.name))) { showToast('Hãy mở và giải mã tài liệu ở tab 1 trước.', true); return; }
      var file = new File([state.buffer], state.file.name, { type: state.file.type });
      handleVnFile(file);
    });
  }

  function repairSetView(index) {
    repairDom.views.forEach(function (view, i) { show(view, i === index); });
    repairDom.subtabs.forEach(function (button, i) { toggleTabButton(button, i === index); });
  }

  function repairRenderRows(container, headers, rows) {
    if (!container) return;
    container.textContent = '';
    var table = document.createElement('table'); table.className = 'repair-report-table';
    var thead = document.createElement('thead'), tr = document.createElement('tr');
    headers.forEach(function (value) { var th = document.createElement('th'); th.textContent = value; tr.appendChild(th); });
    thead.appendChild(tr); table.appendChild(thead);
    var tbody = document.createElement('tbody');
    rows.forEach(function (values) { var row = document.createElement('tr'); values.forEach(function (value) { var td = document.createElement('td'); td.textContent = String(value); row.appendChild(td); }); tbody.appendChild(row); });
    table.appendChild(tbody); container.appendChild(table);
  }

  function repairRenderErrorPage() {
    var errors=repairState.errors||[], start=repairState.errorVisible||0, end=Math.min(start+300,errors.length);
    if(start===0){repairDom.errorReport.textContent='';var table=document.createElement('table'),head=document.createElement('thead'),hr=document.createElement('tr');['Sheet','Ô','Loại lỗi','Công thức'].forEach(function(label){var th=document.createElement('th');th.textContent=label;hr.appendChild(th);});head.appendChild(hr);table.appendChild(head);var body=document.createElement('tbody');table.appendChild(body);repairDom.errorReport.appendChild(table);repairState.errorBody=body;}
    for(var i=start;i<end;i++){var item=errors[i],row=document.createElement('tr');[item.sheet,item.cell,item.type,item.formula].forEach(function(value){var cell=document.createElement('td');cell.textContent=value;row.appendChild(cell);});repairState.errorBody.appendChild(row);}
    repairState.errorVisible=end;show(repairDom.errorMore,end<errors.length);
  }

  function repairInputFile(file, kind) {
    if (!file) return;
    file.arrayBuffer().then(function (buffer) {
      if (U.sniff(new Uint8Array(buffer)) === 'ole2') {
        var cls = classifyOle2(buffer);
        if (cls.kind === 'encrypted' || cls.kind === 'legacy') { setTab('unlock'); handleFile(file); return; }
        setText(repairDom[kind + 'Error'], cls.message); show(repairDom[kind + 'Error'], true); return;
      }
      repairState[kind + 'File'] = file;
      setText(repairDom[kind + 'FileName'], file.name);
      if (kind === 'print' && /^(xlsx|xlsm)$/.test(U.extensionOf(file.name)) && Repair) {
        Repair.listSheets(buffer).then(function (sheets) {
          repairDom.printSheets.textContent = '';
          sheets.forEach(function (sheet) { var option = document.createElement('option'); option.value = sheet.name; option.textContent = sheet.name; repairDom.printSheets.appendChild(option); });
        }).catch(function () { repairDom.printSheets.textContent = ''; });
      }
    }).catch(function () { setText(repairDom[kind + 'Error'], 'Không đọc được file đã chọn.'); show(repairDom[kind + 'Error'], true); });
  }

  function repairUseOpen(kind) {
    if (!state.file || !state.buffer || !state.wasDecrypted || !/^(xlsx|xlsm|docx|docm|pptx|pptm)$/.test(U.extensionOf(state.file.name))) {
      showToast('Hãy mở và giải mã file ở tab 1 trước.', true); return;
    }
    var file = new File([state.buffer], state.file.name, { type: state.file.type });
    repairInputFile(file, kind);
  }

  function repairClear(kind) {
    if (kind === 'bloat') { repairState.bloatFile = null; repairState.bloatBlob = null; repairState.errors=[]; repairState.errorVisible=0; repairState.errorBody=null; repairState.freezeSkipped=[];repairDom.cleanCf.checked=false;repairDom.deleteCf.checked=false;repairDom.cleanDv.checked=false;repairDom.freezeValues.checked=false;repairDom.freezeErrors.checked=false;repairDom.delHiddenSheets.checked=false;repairDom.delHiddenRows.checked=false;repairState.bloatUsedDelete=false;show(repairDom.skippedCsv,false); repairDom.errorReport.textContent=''; show(repairDom.errorCsv,false); show(repairDom.errorMore,false); }
    if (kind === 'print') { repairState.printFile = null; repairState.printBlob = null; repairDom.printSheets.textContent = ''; repairDom.printOrientation.value = ''; repairDom.printMargins.value = ''; repairDom.printFit.checked = false; repairDom.printArea.checked = false; repairDom.printBreaks.checked = false; repairDom.printEmptyP.checked = false; }
    if (kind === 'fix') { repairState.fixFile = null; repairState.fixBlob = null; repairState.textBlob = null; repairState.diagnosis = null; repairState.salvage = null; repairDom.fixXml.checked = true; repairDom.fixRels.checked = false; repairDom.fixExternal.checked = false; repairDom.fixCalc.checked = false; repairDom.fixDefaults.checked = false; show(repairDom.fixRun, false); show(repairDom.fixSalvage, false); show(repairDom.fixDownload, false); show(repairDom.fixTextDownload, false); repairDom.fixReport.textContent = ''; }
    var input = repairDom[kind + 'File']; if (input) input.value = '';
    setText(repairDom[kind + 'FileName'], 'Chưa chọn file.');
    setText(repairDom[kind + 'Error'], ''); show(repairDom[kind + 'Error'], false);
    if (kind === 'bloat') { repairDom.bloatReport.textContent = ''; show(repairDom.bloatDownload, false); }
    if (kind === 'print') { setText(repairDom.printSummary, ''); show(repairDom.printSummary, false); }
  }

  function repairDownload(blob, file, suffix) {
    if (!blob || !file) return;
    var ext = U.extensionOf(file.name), base = U.sanitizeBaseName(file.name.replace(/\.[^.]+$/, ''), 'tai-lieu');
    downloadBlob(blob, base + suffix + '.' + ext, ext);
    renderPreflightNote(repairDom.preflight, []);
    preflightIssues(blob).then(function (issues) { renderPreflightNote(repairDom.preflight, issues); });
  }

  async function runBloatRepair() {
    var file = repairState.bloatFile;
    if (!file || !Repair) { setText(repairDom.bloatError, 'Chọn file .xlsx hoặc .xlsm trước.'); show(repairDom.bloatError, true); return; }
    if (!/^(xlsx|xlsm)$/.test(U.extensionOf(file.name))) { setText(repairDom.bloatError, 'Dọn phình chỉ hỗ trợ .xlsx/.xlsm.'); show(repairDom.bloatError, true); return; }
    try {
      var buffer = await file.arrayBuffer(), before = buffer.byteLength;
      var result = await Repair.trimExcelBloat(buffer, { removeCalcChain: repairDom.removeCalcchain.checked, removeRefNames: repairDom.removeRefnames.checked, removePrintArea: repairDom.removePrintArea.checked, dedupeStyles: repairDom.dedupeStyles.checked, unhide: repairDom.unhide.checked });
      var ruleReport=[]; if(repairDom.cleanCf.checked||repairDom.deleteCf.checked||repairDom.cleanDv.checked){var rules=await Repair.cleanExcelRules(result.blob,{cleanConditionalFormatting:repairDom.cleanCf.checked,deleteAllConditionalFormatting:repairDom.deleteCf.checked,cleanDataValidation:repairDom.cleanDv.checked});result.blob=rules.blob;ruleReport=rules.report;}
      var freeze=null;if(repairDom.freezeValues.checked){freeze=await Repair.freezeExcelValues(result.blob,{freezeErrors:repairDom.freezeErrors.checked});result.blob=freeze.blob;}
      var hiddenDel=null;if(repairDom.delHiddenSheets.checked||repairDom.delHiddenRows.checked){hiddenDel=await Repair.deleteHiddenExcelParts(result.blob,{deleteHiddenSheets:repairDom.delHiddenSheets.checked,deleteHiddenRows:repairDom.delHiddenRows.checked});result.blob=hiddenDel.blob;}
      repairState.bloatBlob = result.blob; repairState.bloatUsedDelete = !!(hiddenDel&&(hiddenDel.report.sheetsRemoved||hiddenDel.report.rowsRemoved));
      repairRenderRows(repairDom.bloatReport, ['Sheet', 'Dòng cuối: trước → sau', 'Cột cuối: trước → sau', 'Đã cắt row/cell'], result.report.map(function (r) { return [r.name, r.oldLastRow + ' → ' + r.newLastRow, r.oldLastCol + ' → ' + r.newLastCol, r.rowsRemoved + ' / ' + r.cellsRemoved]; }));
      var p = document.createElement('p'); p.className = 'note'; p.textContent = 'Dung lượng ZIP ước tính: ' + formatBytes(before) + ' → ' + formatBytes(result.blob.size) + '. cellXfs: ' + result.cellXfs + ', fonts: ' + result.fonts + (result.styleWarning ? ' — styles.xml có nhiều cellXfs; không tự sửa bảng kiểu.' : ''); repairDom.bloatReport.appendChild(p);
      if (result.styleCounts) { var s=result.styleCounts, sp=document.createElement('p'); sp.className='note'; sp.textContent='styles.xml trước → sau: cellXfs '+s.before.cellXfs+' → '+s.after.cellXfs+', fonts '+s.before.fonts+' → '+s.after.fonts+', fills '+s.before.fills+' → '+s.after.fills+', borders '+s.before.borders+' → '+s.after.borders+', numFmts '+s.before.numFmts+' → '+s.after.numFmts+'.'; repairDom.bloatReport.appendChild(sp); }
      if (result.unhidden) { var u=result.unhidden, up=document.createElement('p'); up.className='note'; up.textContent='Đã hiện '+u.rows+' hàng, '+u.columns+' cột; gỡ '+u.filters+' bộ lọc cột.'; repairDom.bloatReport.appendChild(up); }
      ruleReport.forEach(function(x){var p=document.createElement('p');p.className='note';p.textContent=x.sheet+': đã dọn '+x.conditionalFormatting+' Conditional Formatting và '+x.dataValidation+' Data Validation.';repairDom.bloatReport.appendChild(p);});
      if(freeze){var p=document.createElement('p');p.className='note';p.textContent='Đã chốt '+freeze.frozen+' ô công thức; bỏ qua '+(freeze.skipped.length+freeze.skippedNoCache.length)+' ô do thiếu cache, nhóm shared formula hoặc ô lỗi chưa chọn.';repairDom.bloatReport.appendChild(p);repairState.freezeSkipped=freeze.skipped.concat(freeze.skippedNoCache);show(repairDom.skippedCsv,repairState.freezeSkipped.length>0);}
      if(hiddenDel){var hp=document.createElement('p');hp.className='note';hp.textContent='Xóa phần ẩn: '+hiddenDel.report.sheetsRemoved+' sheet, '+hiddenDel.report.rowsRemoved+' dòng'+(hiddenDel.report.sheetsSkipped||hiddenDel.report.rowsSkipped?' (bỏ qua '+(hiddenDel.report.sheetsSkipped+hiddenDel.report.rowsSkipped)+')':'')+'. '+(hiddenDel.report.note||'Công thức tham chiếu vùng đã xóa có thể trả về #REF! — nên giữ bản sao gốc.');repairDom.bloatReport.appendChild(hp);}
      show(repairDom.bloatDownload, true); setText(repairDom.bloatError, ''); show(repairDom.bloatError, false);
    } catch (err) { setText(repairDom.bloatError, err && err.message || 'Không thể dọn file Excel.'); show(repairDom.bloatError, true); }
  }

  async function runPrintRepair() {
    var file = repairState.printFile;
    if (!file || !Repair) { setText(repairDom.printError, 'Chọn file Excel hoặc Word trước.'); show(repairDom.printError, true); return; }
    var ext = U.extensionOf(file.name), sheetNames = Array.prototype.filter.call(repairDom.printSheets.options, function (o) { return o.selected; }).map(function (o) { return o.value; });
    try {
      var result = await Repair.normalizePrint(await file.arrayBuffer(), { ext: ext, orientation: repairDom.printOrientation.value, margins: repairDom.printMargins.value, fitWidth: repairDom.printFit.checked, removePrintArea: repairDom.printArea.checked, removeBreaks: repairDom.printBreaks.checked, removeTrailingParagraphs: repairDom.printEmptyP.checked, sheetNames: sheetNames });
      repairState.printBlob = result.blob; repairDownload(result.blob, file, '-chuan-in');
      setText(repairDom.printSummary, 'Đã chuẩn hóa A4. ' + (result.sheets.length ? 'Áp dụng cho ' + (sheetNames.length || result.sheets.length) + '/' + result.sheets.length + ' sheet.' : '')); show(repairDom.printSummary, true); setText(repairDom.printError, ''); show(repairDom.printError, false);
    } catch (err) { setText(repairDom.printError, err && err.message || 'Không thể chuẩn hóa in ấn.'); show(repairDom.printError, true); }
  }

  function repairShowDiagnosis(diagnosis) {
    var container = repairDom.fixReport; container.textContent = '';
    var errors = diagnosis.errors.map(function (x) { return 'XML lỗi: ' + x.path; });
    var rels = diagnosis.brokenRels.map(function (x) { return 'Relationship thiếu: ' + x.rels + ' → ' + x.target; });
    [errors, rels].forEach(function (group) { group.forEach(function (line) { var p = document.createElement('p'); p.className = 'breakdown-item'; p.textContent = line; container.appendChild(p); }); });
    var plan = [];
    if (repairDom.fixXml.checked) plan.push('lọc ký tự XML cấm và escape dấu & trần');
    if (repairDom.fixRels.checked) plan.push('gỡ Relationship hỏng không thuộc quan hệ lõi');
    if (repairDom.fixExternal.checked) plan.push('dọn externalLinks cùng khai báo liên quan');
    if (repairDom.fixCalc.checked) plan.push('gỡ calcChain bị thiếu');
    if (repairDom.fixDefaults.checked) plan.push('bổ sung Default Content Type');
    var summary = document.createElement('p'); summary.className = 'note'; summary.textContent = 'Đã quét ' + diagnosis.fileCount + ' XML/RELS; parsererror: ' + errors.length + '; Relationship hỏng: ' + rels.length + '. Mục sẽ sửa: ' + (plan.join('; ') || 'không chọn mục nào.'); container.appendChild(summary);
  }

  async function runFixDiagnosis() {
    var file = repairState.fixFile;
    if (!file || !Repair) { setText(repairDom.fixError, 'Chọn file Office trước.'); show(repairDom.fixError, true); return; }
    var buffer = await file.arrayBuffer();
    try {
      repairState.diagnosis = await Repair.diagnoseOffice(buffer); repairShowDiagnosis(repairState.diagnosis);
      show(repairDom.fixRun, true); show(repairDom.fixSalvage, false); setText(repairDom.fixError, ''); show(repairDom.fixError, false);
    } catch (err) {
      repairState.diagnosis = null; show(repairDom.fixRun, false); show(repairDom.fixSalvage, true);
      setText(repairDom.fixError, 'JSZip không mở được gói. Có thể thử quét entry cục bộ: ' + (err && err.message || 'ZIP hỏng.')); show(repairDom.fixError, true);
    }
  }

  async function runFixRepair() {
    if (!repairState.fixFile || !Repair) return;
    try {
      var fixXml = repairDom.fixXml.checked;
      var result = await Repair.repairOffice(await repairState.fixFile.arrayBuffer(), { removeControlChars: fixXml, escapeAmpersands: fixXml, removeBrokenRels: repairDom.fixRels.checked, removeExternalLinks: repairDom.fixExternal.checked, removeBrokenCalcChain: repairDom.fixCalc.checked, addDefaults: repairDom.fixDefaults.checked });
      repairState.fixBlob = result.blob;
      repairDom.fixReport.textContent = '';
      var p = document.createElement('p'); p.className = 'note'; p.textContent = 'Đã sửa ' + result.changed.length + ' mục; XML parsererror còn lại: ' + result.errorsAfter.length + '; Relationship hỏng còn lại: ' + result.brokenRelsAfter.length + '.'; repairDom.fixReport.appendChild(p);
      result.changed.forEach(function (line) { var row = document.createElement('p'); row.className = 'breakdown-item'; row.textContent = line; repairDom.fixReport.appendChild(row); });
      result.errorsAfter.forEach(function (item) { var row = document.createElement('p'); row.className = 'breakdown-item'; row.textContent = 'Còn lỗi XML: ' + item.path; repairDom.fixReport.appendChild(row); });
      show(repairDom.fixDownload, true); setText(repairDom.fixError, ''); show(repairDom.fixError, false);
    } catch (err) { setText(repairDom.fixError, err && err.message || 'Không thể sửa file.'); show(repairDom.fixError, true); }
  }

  async function runFixSalvage() {
    if (!repairState.fixFile || !Repair) return;
    try {
      repairState.salvage = await Repair.salvageCorruptZip(await repairState.fixFile.arrayBuffer());
      repairState.fixBlob = repairState.salvage.zipBlob;
      repairState.textBlob = new Blob([repairState.salvage.text || 'Không tìm thấy đoạn chữ đọc được.'], { type: 'text/plain;charset=utf-8' });
      var lines = ['Entry đọc được: ' + repairState.salvage.entries.length, 'Đã khôi phục cấu trúc gói: ' + (repairState.salvage.recoverablePackage ? 'có' : 'không'), 'Đoạn văn bản tìm được: ' + repairState.salvage.textEntries.length];
      if (repairState.salvage.recoverablePackage) show(repairDom.fixDownload, true);
      show(repairDom.fixTextDownload, true);
      repairDom.fixReport.textContent = '';
      lines.concat(repairState.salvage.entries.map(function (e) { return e.name; })).forEach(function (line) { var p = document.createElement('p'); p.className = 'breakdown-item'; p.textContent = line; repairDom.fixReport.appendChild(p); });
    } catch (err) { setText(repairDom.fixError, err && err.message || 'Không thể quét nội dung ZIP.'); show(repairDom.fixError, true); }
  }

  function bindRepair() {
    if (!Repair) return;
    repairDom.subtabs.forEach(function (button, index) { button.addEventListener('click', function () { repairSetView(index); }); });
    [['bloat', repairDom.bloatFile], ['print', repairDom.printFile], ['fix', repairDom.fixFile]].forEach(function (pair) {
      pair[1].addEventListener('change', function () { if (pair[1].files && pair[1].files[0]) repairInputFile(pair[1].files[0], pair[0]); });
    });
    [['bloat', repairDom.views[0]], ['print', repairDom.views[1]], ['fix', repairDom.views[2]]].forEach(function (pair) {
      pair[1].addEventListener('dragover', function (event) { event.preventDefault(); });
      pair[1].addEventListener('drop', function (event) {
        event.preventDefault();
        var files = event.dataTransfer && event.dataTransfer.files;
        if (files && files.length) repairInputFile(files[0], pair[0]);
      });
    });
    repairDom.bloatUseOpen.addEventListener('click', function () { repairUseOpen('bloat'); });
    repairDom.printUseOpen.addEventListener('click', function () { repairUseOpen('print'); });
    repairDom.fixUseOpen.addEventListener('click', function () { repairUseOpen('fix'); });
    repairDom.bloatAnalyze.addEventListener('click', runBloatRepair); repairDom.bloatReset.addEventListener('click', function () { repairClear('bloat'); });
    repairDom.scanErrors.addEventListener('click', async function () {
      if (!repairState.bloatFile) { setText(repairDom.bloatError, 'Chọn file Excel trước.'); show(repairDom.bloatError, true); return; }
      try { repairState.errors = await Repair.scanExcelErrors(await repairState.bloatFile.arrayBuffer()); repairState.errorVisible=0; repairRenderErrorPage(); show(repairDom.errorCsv,repairState.errors.length>0); if(!repairState.errors.length){var note=document.createElement('p');note.className='note';note.textContent='Không tìm thấy ô lỗi công thức.';repairDom.errorReport.appendChild(note);}
      } catch(err){setText(repairDom.bloatError,err.message||'Không quét được lỗi.');show(repairDom.bloatError,true);}
    });
    repairDom.errorMore.addEventListener('click',function(){repairRenderErrorPage();});
    repairDom.skippedCsv.addEventListener('click',function(){var rows=[['Sheet!Ô']].concat((repairState.freezeSkipped||[]).map(function(x){return [x];}));var csv='\uFEFF'+rows.map(function(r){return r.map(function(v){var s=String(v);return /[",\r\n]/.test(s)?'"'+s.replace(/"/g,'""')+'"':s;}).join(',');}).join('\r\n');downloadBlob(new Blob([csv],{type:'text/csv;charset=utf-8'}),'cong-thuc-bo-qua.csv','csv');});
    repairDom.errorCsv.addEventListener('click',function(){var rows=[['Sheet','Ô','Loại lỗi','Công thức']].concat((repairState.errors||[]).map(function(x){return [x.sheet,x.cell,x.type,x.formula];}));var content='\uFEFF'+rows.map(function(row){return row.map(function(value){var s=String(value||'');return /[",\r\n]/.test(s)?'"'+s.replace(/"/g,'""')+'"':s;}).join(',');}).join('\r\n');downloadBlob(new Blob([content],{type:'text/csv;charset=utf-8'}),'loi-cong-thuc.csv','csv');});
    repairDom.printRun.addEventListener('click', runPrintRepair); repairDom.printReset.addEventListener('click', function () { repairClear('print'); });
    repairDom.fixDiagnose.addEventListener('click', runFixDiagnosis); repairDom.fixRun.addEventListener('click', runFixRepair); repairDom.fixSalvage.addEventListener('click', runFixSalvage); repairDom.fixReset.addEventListener('click', function () { repairClear('fix'); });
    repairDom.bloatDownload.addEventListener('click', function () { repairDownload(repairState.bloatBlob, repairState.bloatFile, repairState.bloatUsedDelete ? '-xoa-an' : '-don-gon'); });
    repairDom.fixDownload.addEventListener('click', function () { repairDownload(repairState.fixBlob, repairState.fixFile, '-da-sua'); });
    repairDom.fixTextDownload.addEventListener('click', function () { if (repairState.textBlob && repairState.fixFile) downloadBlob(repairState.textBlob, U.sanitizeBaseName(repairState.fixFile.name.replace(/\.[^.]+$/, ''), 'tai-lieu') + '-trich-xuat.txt', 'txt'); });
  }

  function sanitizeSetOption(row, input, visible) {
    show(row, visible);
    if (!visible) input.checked = false;
  }

  function sanitizeUpdateRun() {
    sanitizeDom.run.disabled = !sanitizeState.file || ![
      sanitizeDom.macros, sanitizeDom.links, sanitizeDom.connections, sanitizeDom.markFinal,
      sanitizeDom.track, sanitizeDom.comments, sanitizeDom.fonts, sanitizeDom.notes, sanitizeDom.removeExternalContent, sanitizeDom.removeWatermark
    ].some(function (input) { return input.checked; });
  }

  function sanitizeShowTargets(found) {
    var hasMacro = found.macros.length > 0;
    var hasLinks = found.externalLinks > 0;
    var hasConnections = found.connections > 0 || found.queryTables > 0;
    var hasFinal = found.markAsFinal;
    var hasTrack = found.insertions > 0 || found.deletions > 0 || found.trackRevisions > 0;
    var hasComments = found.comments > 0;
    var hasFonts = found.embeddedFonts > 0;
    var hasNotes = found.notesSlides > 0;
    var hasExternalContent = found.externalTargets.length > 0;
    var hasWatermark = found.watermarks.length > 0;
    var anyMacro = hasMacro || hasLinks || hasConnections || hasExternalContent;
    var anyWord = hasTrack || hasComments || hasFonts || hasNotes || hasWatermark;
    show(sanitizeDom.macroGroup, anyMacro);
    show(sanitizeDom.finalGroup, hasFinal);
    show(sanitizeDom.wordGroup, anyWord);
    show(sanitizeDom.groups, anyMacro || hasFinal || anyWord || found.digitalSignature);
    show(sanitizeDom.removeExternalContentOption,hasExternalContent); show(sanitizeDom.removeWatermarkOption,hasWatermark);
    sanitizeSetOption(sanitizeDom.macroOption, sanitizeDom.macros, hasMacro);
    sanitizeSetOption(sanitizeDom.linksOption, sanitizeDom.links, hasLinks);
    sanitizeSetOption(sanitizeDom.connectionsOption, sanitizeDom.connections, hasConnections);
    sanitizeSetOption(sanitizeDom.trackOption, sanitizeDom.track, hasTrack);
    sanitizeSetOption(sanitizeDom.commentsOption, sanitizeDom.comments, hasComments);
    sanitizeSetOption(sanitizeDom.fontsOption, sanitizeDom.fonts, hasFonts);
    sanitizeSetOption(sanitizeDom.notesOption, sanitizeDom.notes, hasNotes);
    show(sanitizeDom.activeWarning, hasMacro && (found.activeX.length || found.ctrlProps.length));
    show(sanitizeDom.extractNotes, hasNotes && found.notesWithText > 0);
    var lines = [
      'Macro: ' + found.macros.length + ' thành phần',
      'ActiveX: ' + found.activeX.length + '; ctrlProps: ' + found.ctrlProps.length,
      'Liên kết ngoài: ' + found.externalLinks + '; connections: ' + found.connections + '; queryTables: ' + found.queryTables,
      '_MarkAsFinal: ' + (found.markAsFinal ? 'có' : 'không'),
      'Track Changes: thêm ' + found.insertions + ', xóa ' + found.deletions + ', trackRevisions ' + found.trackRevisions,
      'Comments: ' + found.comments,
      'Font nhúng: ' + found.embeddedFonts + ' (' + formatBytes(found.embeddedFontBytes) + ')',
      'Speaker Notes: ' + found.notesWithText + '/' + found.notesSlides + ' có chữ'
    ];
    sanitizeDom.findings.textContent = '';
    lines.forEach(function (line) { var p = document.createElement('p'); p.className = 'breakdown-item'; p.textContent = line; sanitizeDom.findings.appendChild(p); });
    var ext = sanitizeState.extension || '';
    var isWord = ext === 'docx' || ext === 'docm';
    var isPpt = ext === 'pptx' || ext === 'pptm';
    show(sanitizeDom.watermarkGroup, isWord);
    show(sanitizeDom.piiGroup, true);
    show(sanitizeDom.pptGroup, isPpt);
    show(sanitizeDom.commentsGroup, true);
    if (isPpt) {
      setText(sanitizeDom.pptFindings, 'Tổng slide: ' + (found.totalSlides || 0) + ' — Slide ẩn: ' + (found.hiddenSlides || 0) + ' — Layout: ' + (found.totalLayouts || 0) + ' — Layout thừa: ' + (found.unusedLayouts || 0));
    }
    sanitizePptUpdate();
    sanitizeUpdateRun();
  }

  async function sanitizeLoadFile(file) {
    sanitizeReset();
    if (!file) return;
    sanitizeState.file = file;
    setText(sanitizeDom.fileName, file.name);
    try {
      var buffer = await file.arrayBuffer();
      if (U.sniff(new Uint8Array(buffer)) === 'ole2') {
        var cls = classifyOle2(buffer);
        if (cls.kind === 'encrypted' || cls.kind === 'legacy') { setTab('unlock'); handleFile(file); return; }
        sanitizeState.file = null; setText(sanitizeDom.error, cls.message); show(sanitizeDom.error, true); return;
      }
      var ext = U.extensionOf(file.name);
      if (ACCEPTED.indexOf(ext) < 0) throw new Error('Chỉ hỗ trợ tài liệu Office OOXML .xlsx/.xlsm/.docx/.docm/.pptx/.pptm.');
      sanitizeState.buffer = buffer;
      sanitizeState.extension = ext;
      sanitizeState.found = await Sanitize.inspectSanitizeTargets(buffer);
      sanitizeShowTargets(sanitizeState.found);
      show(sanitizeDom.signatureWarning, sanitizeState.found.digitalSignature);
      sanitizeDom.linksList.textContent = '';
      sanitizeState.found.externalTargets.forEach(function (item) { var p=document.createElement('p'); p.className='breakdown-item'; p.textContent=item.part+' — '+item.target; sanitizeDom.linksList.appendChild(p); });
      show(sanitizeDom.linksCsv, sanitizeState.found.externalTargets.length > 0); show(sanitizeDom.linksTxt, sanitizeState.found.externalTargets.length > 0);
      setText(sanitizeDom.error, ''); show(sanitizeDom.error, false);
    } catch (err) {
      sanitizeState.file = null;
      setText(sanitizeDom.error, err && err.message || 'Không thể kiểm tra file.'); show(sanitizeDom.error, true);
    }
  }

  function sanitizeReset() {
    sanitizeState = { file: null, buffer: null, found: null, blob: null, notesBlob: null, extension: '', outputExtension: '', pii: null, comments: null };
    sanitizeDom.file.value = '';
    setText(sanitizeDom.fileName, 'Chưa chọn file.');
    sanitizeDom.findings.textContent = ''; sanitizeDom.report.textContent = '';
    setText(sanitizeDom.error, ''); setText(sanitizeDom.result, '');
    show(sanitizeDom.error, false); show(sanitizeDom.result, false); show(sanitizeDom.groups, false); show(sanitizeDom.download, false); show(sanitizeDom.signatureWarning,false); show(sanitizeDom.linksCsv,false); show(sanitizeDom.linksTxt,false); sanitizeDom.linksList.textContent='';
    renderPreflightNote(sanitizeDom.preflight, []);
    [sanitizeDom.macroGroup, sanitizeDom.finalGroup, sanitizeDom.wordGroup, sanitizeDom.pptGroup, sanitizeDom.piiGroup, sanitizeDom.watermarkGroup, sanitizeDom.commentsGroup, sanitizeDom.macroOption, sanitizeDom.linksOption, sanitizeDom.connectionsOption, sanitizeDom.activeWarning, sanitizeDom.trackOption, sanitizeDom.commentsOption, sanitizeDom.fontsOption, sanitizeDom.notesOption, sanitizeDom.extractNotes].forEach(function (el) { show(el, false); });
    [sanitizeDom.commentsSummary, sanitizeDom.commentsWrap, sanitizeDom.commentsPager, sanitizeDom.commentsActions].forEach(function (el) { show(el, false); });
    sanitizeDom.commentsTbody.textContent = ''; setText(sanitizeDom.commentsPageInfo, ''); sanitizeState.comments = null;
    [sanitizeDom.macros,sanitizeDom.links,sanitizeDom.connections,sanitizeDom.markFinal,sanitizeDom.track,sanitizeDom.comments,sanitizeDom.fonts,sanitizeDom.notes,sanitizeDom.removeExternalContent,sanitizeDom.removeWatermark,sanitizeDom.removeHiddenSlides,sanitizeDom.removeUnusedLayouts].forEach(function (el) { el.checked = false; });
    [sanitizeDom.piiScan, sanitizeDom.piiSummary, sanitizeDom.piiTypes, sanitizeDom.piiMode, sanitizeDom.piiTableWrap, sanitizeDom.piiPager, sanitizeDom.piiActions].forEach(function (el) { show(el, false); });
    [sanitizeDom.piiTypeEmail,sanitizeDom.piiTypePhone,sanitizeDom.piiTypeCccd,sanitizeDom.piiTypeIp].forEach(function (el) { el.checked = true; });
    [sanitizeDom.piiTypeCmnd9,sanitizeDom.piiTypeMst].forEach(function (el) { el.checked = false; });
    sanitizeDom.piiModePartial.checked = true; sanitizeDom.piiModeFull.checked = false;
    sanitizeDom.piiTbody.textContent = ''; setText(sanitizeDom.piiPageInfo, '');
    sanitizeDom.wmPreset.value = 'preset';
    show(sanitizeDom.wmCustom, false); show(sanitizeDom.wmText, true);
    sanitizeDom.pptRun.disabled = true;
    sanitizeDom.run.disabled = true;
  }

  async function sanitizeRun() {
    if (!sanitizeState.file || !sanitizeState.buffer || !Sanitize) return;
    if (sanitizeState.found && sanitizeState.found.digitalSignature && !window.confirm('File có chứa chữ ký số Office. Chỉnh sửa và xuất lại có thể làm mất hiệu lực chữ ký số gốc. Bạn có muốn tiếp tục xuất không?')) return;
    sanitizeDom.run.disabled = true;
    try {
      var result = await Sanitize.sanitizeOffice(sanitizeState.buffer, {
        sourceExtension: sanitizeState.extension,
        removeMacros: sanitizeDom.macros.checked,
        removeExternalLinks: sanitizeDom.links.checked,
        removeConnections: sanitizeDom.connections.checked,
        removeMarkAsFinal: sanitizeDom.markFinal.checked,
        acceptChanges: sanitizeDom.track.checked,
        removeComments: sanitizeDom.comments.checked,
        removeFonts: sanitizeDom.fonts.checked,
        removeSpeakerNotes: sanitizeDom.notes.checked
        ,removeExternalContent: sanitizeDom.removeExternalContent.checked, removeWatermarks: sanitizeDom.removeWatermark.checked
      });
      sanitizeState.blob = result.blob;
      sanitizeState.outputExtension = result.extension;
      var base = U.sanitizeBaseName(sanitizeState.file.name.replace(/\.[^.]+$/, ''), 'tai-lieu');
      var outputName = base + '-gui-an-toan.' + result.extension;
      downloadBlob(result.blob, outputName, result.extension);
      preflightIssues(result.blob).then(function (issues) { renderPreflightNote(sanitizeDom.preflight, issues); });
      setText(sanitizeDom.result, (sanitizeState.found.digitalSignature ? 'File có chứa chữ ký số Office — chỉnh sửa và xuất lại có thể làm mất hiệu lực chữ ký số gốc. ' : '') + 'Đã dọn xong: ' + outputName + ' (' + result.changed.length + ' mục).'); show(sanitizeDom.result, true);
      sanitizeDom.report.textContent = '';
      result.changed.concat(result.warnings).forEach(function (line) { var p = document.createElement('p'); p.className = 'breakdown-item'; p.textContent = line; sanitizeDom.report.appendChild(p); });
      show(sanitizeDom.download, true);
    } catch (err) {
      setText(sanitizeDom.error, err && err.message || 'Không thể dọn file.'); show(sanitizeDom.error, true);
    } finally { sanitizeUpdateRun(); }
  }

  async function sanitizeExtractNotes() {
    if (!sanitizeState.buffer || !sanitizeState.file || !Sanitize) return;
    try {
      var notes = await Sanitize.extractSpeakerNotes(sanitizeState.buffer);
      sanitizeState.notesBlob = new Blob([notes], { type: 'text/plain;charset=utf-8' });
      var base = U.sanitizeBaseName(sanitizeState.file.name.replace(/\.[^.]+$/, ''), 'tai-lieu');
      downloadBlob(sanitizeState.notesBlob, base + '-speaker-notes.txt', 'txt');
      setText(sanitizeDom.result, notes ? 'Đã trích Speaker Notes theo thứ tự slide.' : 'Không tìm thấy Speaker Notes có chữ.'); show(sanitizeDom.result, true);
    } catch (err) { setText(sanitizeDom.error, err && err.message || 'Không thể trích Speaker Notes.'); show(sanitizeDom.error, true); }
  }

  var PII_PAGE_SIZE = 200;
  function sanitizePiiSelectedTypes() {
    return {
      email: sanitizeDom.piiTypeEmail.checked,
      phone: sanitizeDom.piiTypePhone.checked,
      cccd: sanitizeDom.piiTypeCccd.checked,
      ip: sanitizeDom.piiTypeIp.checked,
      cmnd9: sanitizeDom.piiTypeCmnd9.checked,
      mst: sanitizeDom.piiTypeMst.checked
    };
  }
  function sanitizePiiMode() { return sanitizeDom.piiModeFull.checked ? 'full' : 'partial'; }
  function sanitizePiiRender() {
    var pii = sanitizeState.pii;
    if (!pii) return;
    var pages = Math.max(1, Math.ceil(pii.items.length / PII_PAGE_SIZE));
    if (pii.page >= pages) pii.page = pages - 1;
    sanitizeDom.piiTbody.textContent = '';
    var start = pii.page * PII_PAGE_SIZE;
    pii.items.slice(start, start + PII_PAGE_SIZE).forEach(function (item) {
      var tr = document.createElement('tr');
      [item.label, sanitizePiiMode() === 'full' ? item.previewFull : item.previewPartial, item.location].forEach(function (text) {
        var td = document.createElement('td'); td.textContent = text; tr.appendChild(td);
      });
      sanitizeDom.piiTbody.appendChild(tr);
    });
    setText(sanitizeDom.piiPageInfo, 'Trang ' + (pii.page + 1) + '/' + pages + ' — ' + pii.items.length + ' mục');
    sanitizeDom.piiPrev.disabled = pii.page <= 0;
    sanitizeDom.piiNext.disabled = pii.page >= pages - 1;
  }
  async function sanitizePiiScan() {
    if (!sanitizeState.buffer || !Sanitize) return;
    var types = sanitizePiiSelectedTypes();
    if (!Object.keys(types).some(function (k) { return types[k]; })) { setText(sanitizeDom.error, 'Hãy chọn ít nhất một nhóm dữ liệu cần quét.'); show(sanitizeDom.error, true); return; }
    try {
      var result = await Sanitize.scanPii(sanitizeState.buffer, { types: types });
      sanitizeState.pii = { items: result.items, page: 0 };
      var parts = ['Email: ' + result.counts.email, 'SĐT: ' + result.counts.phone, 'CCCD: ' + result.counts.cccd, 'CMND 9 số: ' + result.counts.cmnd9, 'MST: ' + result.counts.mst, 'IP nội bộ: ' + result.counts.ip];
      setText(sanitizeDom.piiSummary, 'Tìm thấy ' + result.total + ' mục — ' + parts.join(' · '));
      show(sanitizeDom.piiSummary, true);
      show(sanitizeDom.piiTypes, true); show(sanitizeDom.piiMode, true);
      show(sanitizeDom.piiTableWrap, result.total > 0); show(sanitizeDom.piiPager, result.total > PII_PAGE_SIZE);
      show(sanitizeDom.piiActions, result.total > 0);
      sanitizePiiRender();
      setText(sanitizeDom.error, ''); show(sanitizeDom.error, false);
    } catch (err) { setText(sanitizeDom.error, err && err.message || 'Không thể quét PII.'); show(sanitizeDom.error, true); }
  }
  function sanitizePiiExportCsv() {
    var pii = sanitizeState.pii;
    if (!pii || !pii.items.length) return;
    function cell(v) { var s = String(v === undefined ? '' : v); return /[",\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; }
    var rows = [['ID', 'Loại', 'Xem trước (che một phần)', 'Xem trước (ẩn toàn bộ)', 'Vị trí']];
    pii.items.forEach(function (item) { rows.push([item.id, item.label, item.previewPartial, item.previewFull, item.location]); });
    var csv = '\uFEFF' + rows.map(function (r) { return r.map(cell).join(','); }).join('\r\n');
    var base = U.sanitizeBaseName(sanitizeState.file.name.replace(/\.[^.]+$/, ''), 'tai-lieu');
    downloadBlob(new Blob([csv], { type: 'text/csv;charset=utf-8' }), base + '-bao-cao-pii.csv', 'csv');
  }
  async function sanitizePiiRedact() {
    if (!sanitizeState.file || !sanitizeState.buffer || !Sanitize || !sanitizeState.pii) return;
    if (sanitizeState.found && sanitizeState.found.digitalSignature && !window.confirm('File có chứa chữ ký số Office. Chỉnh sửa và xuất lại có thể làm mất hiệu lực chữ ký số gốc. Bạn có muốn tiếp tục xuất không?')) return;
    var types = sanitizePiiSelectedTypes();
    if (!Object.keys(types).some(function (k) { return types[k]; })) { setText(sanitizeDom.error, 'Hãy chọn ít nhất một nhóm dữ liệu cần ẩn danh.'); show(sanitizeDom.error, true); return; }
    try {
      var result = await Sanitize.redactPii(sanitizeState.buffer, { types: types, mode: sanitizePiiMode() });
      var base = U.sanitizeBaseName(sanitizeState.file.name.replace(/\.[^.]+$/, ''), 'tai-lieu');
      var outputName = base + '-da-an-danh.' + sanitizeState.extension;
      downloadBlob(result.blob, outputName, sanitizeState.extension);
      preflightIssues(result.blob).then(function (issues) { renderPreflightNote(sanitizeDom.preflight, issues); });
      setText(sanitizeDom.result, 'Đã ẩn danh ' + result.changed.length + ' thành phần: ' + outputName); show(sanitizeDom.result, true);
    } catch (err) { setText(sanitizeDom.error, err && err.message || 'Không thể ẩn danh file.'); show(sanitizeDom.error, true); }
  }
  function sanitizePptUpdate() {
    var found = sanitizeState.found || {};
    sanitizeDom.pptRun.disabled = !sanitizeState.file || !((sanitizeDom.removeHiddenSlides.checked && (found.hiddenSlides || 0) > 0) || (sanitizeDom.removeUnusedLayouts.checked && (found.unusedLayouts || 0) > 0));
  }
  async function sanitizePptRun() {
    if (!sanitizeState.file || !sanitizeState.buffer || !Sanitize) return;
    if (sanitizeState.found && sanitizeState.found.digitalSignature && !window.confirm('File có chứa chữ ký số Office. Chỉnh sửa và xuất lại có thể làm mất hiệu lực chữ ký số gốc. Bạn có muốn tiếp tục xuất không?')) return;
    try {
      var result = await Sanitize.cleanPptxSlides(sanitizeState.buffer, {
        sourceExtension: sanitizeState.extension,
        removeHiddenSlides: sanitizeDom.removeHiddenSlides.checked,
        removeUnusedLayouts: sanitizeDom.removeUnusedLayouts.checked
      });
      var base = U.sanitizeBaseName(sanitizeState.file.name.replace(/\.[^.]+$/, ''), 'tai-lieu');
      var outputName = base + '-gui-an-toan.' + result.extension;
      downloadBlob(result.blob, outputName, result.extension);
      preflightIssues(result.blob).then(function (issues) { renderPreflightNote(sanitizeDom.preflight, issues); });
      setText(sanitizeDom.result, 'Đã dọn slide/layout: ' + outputName + ' (' + result.changed.length + ' mục).'); show(sanitizeDom.result, true);
      sanitizeDom.report.textContent = '';
      result.changed.forEach(function (line) { var p = document.createElement('p'); p.className = 'breakdown-item'; p.textContent = line; sanitizeDom.report.appendChild(p); });
    } catch (err) { setText(sanitizeDom.error, err && err.message || 'Không thể dọn slide/layout.'); show(sanitizeDom.error, true); }
  }
  async function sanitizeWatermarkRun() {
    if (!sanitizeState.file || !sanitizeState.buffer || !Sanitize) return;
    if (sanitizeState.found && sanitizeState.found.digitalSignature && !window.confirm('File có chứa chữ ký số Office. Chỉnh sửa và xuất lại có thể làm mất hiệu lực chữ ký số gốc. Bạn có muốn tiếp tục xuất không?')) return;
    var text = sanitizeDom.wmPreset.value === 'custom' ? sanitizeDom.wmCustom.value : sanitizeDom.wmText.value;
    try {
      var result = await Sanitize.addWordWatermark(sanitizeState.buffer, {
        sourceExtension: sanitizeState.extension,
        text: text,
        color: sanitizeDom.wmColor.value,
        angle: sanitizeDom.wmAngle.value,
        opacity: sanitizeDom.wmOpacity.value
      });
      var base = U.sanitizeBaseName(sanitizeState.file.name.replace(/\.[^.]+$/, ''), 'tai-lieu');
      var outputName = base + '-watermark.' + result.extension;
      downloadBlob(result.blob, outputName, result.extension);
      preflightIssues(result.blob).then(function (issues) { renderPreflightNote(sanitizeDom.preflight, issues); });
      setText(sanitizeDom.result, 'Đã đóng dấu watermark: ' + outputName); show(sanitizeDom.result, true);
    } catch (err) { setText(sanitizeDom.error, err && err.message || 'Không thể đóng dấu watermark.'); show(sanitizeDom.error, true); }
  }

  var COMMENTS_PAGE_SIZE = 200;
  function sanitizeCommentsRender() {
    var data = sanitizeState.comments;
    if (!data) return;
    var pages = Math.max(1, Math.ceil(data.items.length / COMMENTS_PAGE_SIZE));
    if (data.page >= pages) data.page = pages - 1;
    sanitizeDom.commentsTbody.textContent = '';
    var start = data.page * COMMENTS_PAGE_SIZE;
    data.items.slice(start, start + COMMENTS_PAGE_SIZE).forEach(function (item) {
      var tr = document.createElement('tr');
      [item.kind, item.author, item.date, item.location, item.text].forEach(function (v) {
        var td = document.createElement('td'); td.textContent = v || '—'; tr.appendChild(td);
      });
      sanitizeDom.commentsTbody.appendChild(tr);
    });
    setText(sanitizeDom.commentsPageInfo, 'Trang ' + (data.page + 1) + '/' + pages + ' — ' + data.items.length + ' mục');
    sanitizeDom.commentsPrev.disabled = data.page <= 0;
    sanitizeDom.commentsNext.disabled = data.page >= pages - 1;
    show(sanitizeDom.commentsWrap, data.items.length > 0);
    show(sanitizeDom.commentsPager, data.items.length > COMMENTS_PAGE_SIZE);
    show(sanitizeDom.commentsActions, data.items.length > 0);
  }
  async function sanitizeExtractCommentsRun() {
    if (!sanitizeState.buffer || !sanitizeState.file || !Sanitize) return;
    try {
      var result = await Sanitize.extractCommentsTrack(sanitizeState.buffer);
      sanitizeState.comments = { items: result.items, page: 0 };
      setText(sanitizeDom.commentsSummary, result.total ? 'Tìm thấy ' + result.total + ' mục bình luận/lịch sử sửa.' : 'Không tìm thấy bình luận hay Track Changes trong file.');
      show(sanitizeDom.commentsSummary, true);
      show(sanitizeDom.commentsWrap, result.total > 0); show(sanitizeDom.commentsPager, false); show(sanitizeDom.commentsActions, result.total > 0);
      sanitizeCommentsRender();
      setText(sanitizeDom.error, ''); show(sanitizeDom.error, false);
    } catch (err) { setText(sanitizeDom.error, err && err.message || 'Không thể trích bình luận.'); show(sanitizeDom.error, true); }
  }
  function sanitizeCommentsCsvCell(v) { var s = String(v === undefined || v === null ? '' : v); return /[",\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; }
  function sanitizeCommentsBase() { return U.sanitizeBaseName(sanitizeState.file.name.replace(/\.[^.]+$/, ''), 'tai-lieu'); }
  function sanitizeCommentsExportCsv() {
    var data = sanitizeState.comments; if (!data || !data.items.length) return;
    var rows = [['Loại', 'Tác giả', 'Ngày', 'Vị trí', 'Nội dung']];
    data.items.forEach(function (item) { rows.push([item.kind, item.author, item.date, item.location, item.text]); });
    var csv = '﻿' + rows.map(function (r) { return r.map(sanitizeCommentsCsvCell).join(','); }).join('\r\n');
    downloadBlob(new Blob([csv], { type: 'text/csv;charset=utf-8' }), sanitizeCommentsBase() + '-binh-luan.csv', 'csv');
  }
  function sanitizeCommentsExportMd() {
    var data = sanitizeState.comments; if (!data || !data.items.length) return;
    var lines = ['# Bình luận & lịch sử sửa — ' + sanitizeCommentsBase(), '', '| Loại | Tác giả | Ngày | Vị trí | Nội dung |', '|---|---|---|---|---|'];
    data.items.forEach(function (item) {
      lines.push('| ' + [item.kind, item.author, item.date, item.location, item.text].map(function (v) { return String(v || '').replace(/\|/g, '\\|').replace(/\r?\n/g, ' '); }).join(' | ') + ' |');
    });
    downloadBlob(new Blob([lines.join('\n')], { type: 'text/markdown;charset=utf-8' }), sanitizeCommentsBase() + '-binh-luan.md', 'md');
  }

  function bindSanitize() {
    sanitizeDom.file.addEventListener('change', function () { if (sanitizeDom.file.files && sanitizeDom.file.files[0]) sanitizeLoadFile(sanitizeDom.file.files[0]); });
    sanitizeDom.useOpen.addEventListener('click', function () {
      if (!state.file || !state.buffer || !state.wasDecrypted || ACCEPTED.indexOf(U.extensionOf(state.file.name)) < 0) { showToast('Hãy mở và giải mã file ở tab 1 trước.', true); return; }
      sanitizeLoadFile(new File([state.buffer], state.file.name, { type: state.file.type }));
    });
    [sanitizeDom.macros,sanitizeDom.links,sanitizeDom.connections,sanitizeDom.markFinal,sanitizeDom.track,sanitizeDom.comments,sanitizeDom.fonts,sanitizeDom.notes].forEach(function (el) { el.addEventListener('change', sanitizeUpdateRun); });
    [sanitizeDom.removeExternalContent,sanitizeDom.removeWatermark].forEach(function (el) { el.addEventListener('change', sanitizeUpdateRun); });
    [sanitizeDom.removeHiddenSlides,sanitizeDom.removeUnusedLayouts].forEach(function (el) { el.addEventListener('change', sanitizePptUpdate); });
    sanitizeDom.pptRun.addEventListener('click', sanitizePptRun);
    sanitizeDom.piiScan.addEventListener('click', sanitizePiiScan);
    [sanitizeDom.piiTypeEmail,sanitizeDom.piiTypePhone,sanitizeDom.piiTypeCccd,sanitizeDom.piiTypeIp,sanitizeDom.piiTypeCmnd9,sanitizeDom.piiTypeMst].forEach(function (el) { el.addEventListener('change', function () { if (sanitizeState.pii && sanitizeState.pii.items.length) sanitizePiiScan(); }); });
    [sanitizeDom.piiModePartial,sanitizeDom.piiModeFull].forEach(function (el) { el.addEventListener('change', sanitizePiiRender); });
    sanitizeDom.piiPrev.addEventListener('click', function () { if (sanitizeState.pii) { sanitizeState.pii.page--; sanitizePiiRender(); } });
    sanitizeDom.piiNext.addEventListener('click', function () { if (sanitizeState.pii) { sanitizeState.pii.page++; sanitizePiiRender(); } });
    sanitizeDom.piiCsv.addEventListener('click', sanitizePiiExportCsv);
    sanitizeDom.piiRedact.addEventListener('click', sanitizePiiRedact);
    sanitizeDom.wmPreset.addEventListener('change', function () { var custom = sanitizeDom.wmPreset.value === 'custom'; show(sanitizeDom.wmCustom, custom); show(sanitizeDom.wmText, !custom); });
    sanitizeDom.wmRun.addEventListener('click', sanitizeWatermarkRun);
    sanitizeDom.run.addEventListener('click', sanitizeRun);
    sanitizeDom.reset.addEventListener('click', sanitizeReset);
    sanitizeDom.extractNotes.addEventListener('click', sanitizeExtractNotes);
    sanitizeDom.extractComments.addEventListener('click', sanitizeExtractCommentsRun);
    sanitizeDom.commentsPrev.addEventListener('click', function () { if (sanitizeState.comments) { sanitizeState.comments.page--; sanitizeCommentsRender(); } });
    sanitizeDom.commentsNext.addEventListener('click', function () { if (sanitizeState.comments) { sanitizeState.comments.page++; sanitizeCommentsRender(); } });
    sanitizeDom.commentsCsv.addEventListener('click', sanitizeCommentsExportCsv);
    sanitizeDom.commentsMd.addEventListener('click', sanitizeCommentsExportMd);
    sanitizeDom.download.addEventListener('click', function () {
      if (!sanitizeState.blob || !sanitizeState.file) return;
      var ext = sanitizeState.outputExtension || sanitizeState.extension;
      downloadBlob(sanitizeState.blob, U.sanitizeBaseName(sanitizeState.file.name.replace(/\.[^.]+$/, ''), 'tai-lieu') + '-gui-an-toan.' + ext, ext);
    });
    sanitizeDom.linksTxt.addEventListener('click',function(){downloadBlob(new Blob([(sanitizeState.found.externalTargets||[]).map(function(x){return x.part+'\t'+x.target;}).join('\n')],{type:'text/plain;charset=utf-8'}),'lien-ket-ngoai.txt','txt');});
    sanitizeDom.linksCsv.addEventListener('click',function(){var rows=[['Thành phần','Đích']].concat((sanitizeState.found.externalTargets||[]).map(function(x){return [x.part,x.target];}));var csv='\uFEFF'+rows.map(function(r){return r.map(function(v){var s=String(v);return /[",\r\n]/.test(s)?'"'+s.replace(/"/g,'""')+'"':s;}).join(',');}).join('\r\n');downloadBlob(new Blob([csv],{type:'text/csv;charset=utf-8'}),'lien-ket-ngoai.csv','csv');});
  }

  function diffFamily(file) {
    if (!file) return '';
    var ext = U.extensionOf(file.name);
    if (/^(xlsx|xlsm)$/.test(ext)) return 'excel';
    if (/^(docx|docm)$/.test(ext)) return 'word';
    return '';
  }

  function diffRefreshRun() {
    var a = diffState.before, b = diffState.after;
    diffDom.run.disabled = !(a.file && b.file && a.buffer && b.buffer && diffFamily(a.file) && diffFamily(a.file) === diffFamily(b.file));
  }

  function diffClearResult() {
    diffState.result = null; diffState.visibleCount = 300;
    diffDom.tableWrap.textContent = '';
    show(diffDom.results, false); show(diffDom.more, false);
    setText(diffDom.error, ''); show(diffDom.error, false);
  }

  async function diffLoadFile(which, file) {
    var slot = diffState[which], input = diffDom[which + 'File'], nameNode = diffDom[which + 'Name'];
    slot.seq++; var seq = slot.seq;
    slot.file = file || null; slot.buffer = null;
    setText(nameNode, file ? file.name : 'Chưa chọn file.');
    diffClearResult(); diffRefreshRun();
    if (!file) return;
    try {
      var buffer = await file.arrayBuffer();
      if (seq !== slot.seq) return;
      if (U.sniff(new Uint8Array(buffer)) === 'ole2') {
        var cls = classifyOle2(buffer);
        var message = cls.kind === 'encrypted' ? 'File có mật khẩu mở; hãy nhập mật khẩu gốc ở tab Gỡ khóa & Sheet ẩn.' : cls.kind === 'legacy' ? 'Định dạng Office cũ (.xls/.doc/.ppt); hãy lưu sang .xlsx/.docx trước khi so sánh.' : cls.message;
        slot.file = null; setText(diffDom.error, message); show(diffDom.error, true); diffRefreshRun();
        if (cls.kind === 'encrypted' || cls.kind === 'legacy') { showToast(message, true); setTab('unlock'); handleFile(file); }
        return;
      }
      if (!diffFamily(file)) throw new Error('Chỉ hỗ trợ Excel (.xlsx/.xlsm) hoặc Word (.docx/.docm).');
      slot.buffer = buffer;
      diffRefreshRun();
      if (diffState.before.buffer && diffState.after.buffer && diffFamily(diffState.before.file) !== diffFamily(diffState.after.file)) {
        setText(diffDom.error, 'Hai file phải cùng họ: đều là Excel (.xlsx/.xlsm) hoặc đều là Word (.docx/.docm).'); show(diffDom.error, true); diffDom.run.disabled = true;
      }
    } catch (err) {
      if (seq !== slot.seq) return;
      slot.file = null; slot.buffer = null;
      setText(diffDom.error, err && err.message || 'Không thể đọc file để so sánh.'); show(diffDom.error, true); diffRefreshRun();
    }
  }

  function diffRowClass(type) {
    if (type === 'added') return 'diff-row-added';
    if (type === 'removed') return 'diff-row-removed';
    if (type === 'changed' || type === 'value-changed' || type === 'formula-changed') return 'diff-row-changed';
    return '';
  }

  function diffTypeLabel(type) {
    if (type === 'added') return '+ Thêm mới';
    if (type === 'removed') return '- Đã xóa';
    if (type === 'formula-changed') return '~ Công thức';
    if (type === 'value-changed') return '~ Giá trị';
    if (type === 'changed') return '~ Sửa';
    return 'Giống nhau';
  }

  function diffAppendWordTokens(cell, tokens, side, fallback) {
    if (!tokens) { cell.textContent = fallback || ''; return; }
    tokens.forEach(function (token) {
      if (side === 'old' && token.side === 'added') return;
      if (side === 'new' && token.side === 'removed') return;
      var node = document.createElement(token.changed ? 'mark' : 'span');
      node.textContent = token.text; cell.appendChild(node);
    });
  }

  function diffValueCell(value, formula) {
    var cell = document.createElement('td'), content = document.createElement('span');
    content.textContent = value === undefined || value === null ? '' : String(value); cell.appendChild(content);
    if (formula) { var f = document.createElement('small'); f.className = 'diff-formula'; f.textContent = 'Công thức: ' + formula; cell.appendChild(f); }
    return cell;
  }

  function diffRender() {
    var result = diffState.result;
    if (!result) return;
    show(diffDom.results, true);
    setText(diffDom.summary, '+thêm ' + result.summary.added + '  ·  -xóa ' + result.summary.removed + '  ·  ~sửa ' + result.summary.changed);
    setText(diffDom.note, result.note || ''); show(diffDom.note, !!result.note);
    var filtered = Diff.getDiffPage(result, 0, diffState.visibleCount, diffDom.filter.value);
    var table = document.createElement('table'); table.className = 'diff-table';
    var head = document.createElement('thead'), headRow = document.createElement('tr');
    var labels = result.kind === 'word' ? ['Thay đổi','Bản gốc (v1)','Bản mới (v2)'] : ['Thay đổi','Sheet / ô','Bản gốc (v1)','Bản mới (v2)'];
    labels.forEach(function (label) { var th = document.createElement('th'); th.textContent = label; headRow.appendChild(th); });
    head.appendChild(headRow); table.appendChild(head);
    var body = document.createElement('tbody');
    filtered.rows.forEach(function (item) {
      var row = document.createElement('tr'); row.className = diffRowClass(item.type);
      var type = document.createElement('td'); type.textContent = diffTypeLabel(item.type); row.appendChild(type);
      if (result.kind === 'word') {
        var oldText = document.createElement('td'), newText = document.createElement('td');
        diffAppendWordTokens(oldText, item.tokens, 'old', item.oldText);
        diffAppendWordTokens(newText, item.tokens, 'new', item.newText);
        row.appendChild(oldText); row.appendChild(newText);
      } else {
        var location = document.createElement('td'); location.textContent = item.sheet + (item.cell ? ' · ' + item.cell : ''); row.appendChild(location);
        row.appendChild(diffValueCell(item.oldValue, item.oldFormula)); row.appendChild(diffValueCell(item.newValue, item.newFormula));
      }
      body.appendChild(row);
    });
    table.appendChild(body); diffDom.tableWrap.textContent = ''; diffDom.tableWrap.appendChild(table);
    show(diffDom.more, filtered.total > filtered.rows.length);
  }

  async function diffRun() {
    if (diffDom.run.disabled || !Diff) return;
    diffDom.run.disabled = true;
    try {
      var family = diffFamily(diffState.before.file);
      diffState.result = family === 'word'
        ? await Diff.diffDocx(diffState.before.buffer, diffState.after.buffer)
        : await Diff.diffXlsx(diffState.before.buffer, diffState.after.buffer, { compareFormulas: diffDom.compareFormulas.checked });
      diffState.visibleCount = 300; diffRender();
    } catch (err) {
      setText(diffDom.error, err && err.message || 'Không thể so sánh hai file.'); show(diffDom.error, true);
    } finally { diffRefreshRun(); }
  }

  function diffExport(format) {
    if (!diffState.result) return;
    var base1 = U.sanitizeBaseName(diffState.before.file.name.replace(/\.[^.]+$/, ''), 'v1').slice(0, 40);
    var base2 = U.sanitizeBaseName(diffState.after.file.name.replace(/\.[^.]+$/, ''), 'v2').slice(0, 40);
    var base = U.sanitizeBaseName('so-sanh-' + base1 + '-vs-' + base2, 'so-sanh').slice(0, 112);
    var ext = format === 'csv' ? 'csv' : 'txt';
    var content = format === 'csv' ? Diff.exportDiffCsv(diffState.result) : Diff.exportDiffTxt(diffState.result);
    triggerDownload(new Blob([content], { type: format === 'csv' ? 'text/csv;charset=utf-8' : 'text/plain;charset=utf-8' }), base + '.' + ext);
  }

  function diffReset() {
    diffState.before.seq++; diffState.after.seq++;
    diffState.before.file = diffState.before.buffer = null; diffState.after.file = diffState.after.buffer = null;
    diffState.result = null; diffState.visibleCount = 300;
    diffDom.beforeFile.value = ''; diffDom.afterFile.value = '';
    setText(diffDom.beforeName, 'Chưa chọn file.'); setText(diffDom.afterName, 'Chưa chọn file.');
    diffDom.compareFormulas.checked = true; diffDom.filter.value = 'all';
    diffDom.tableWrap.textContent = ''; setText(diffDom.summary, ''); setText(diffDom.note, '');
    setText(diffDom.error, ''); show(diffDom.error, false); show(diffDom.results, false); show(diffDom.more, false);
    diffRefreshRun();
  }

  function bindDiff() {
    [['before', diffDom.beforeFile, diffDom.beforeDrop], ['after', diffDom.afterFile, diffDom.afterDrop]].forEach(function (entry) {
      var slot = entry[0], input = entry[1], drop = entry[2];
      input.addEventListener('change', function () { if (input.files && input.files[0]) diffLoadFile(slot, input.files[0]); });
      drop.addEventListener('click', function () { input.click(); });
      drop.addEventListener('keydown', function (event) { if (event.key === 'Enter' || event.key === ' ') { event.preventDefault(); input.click(); } });
      drop.addEventListener('dragover', function (event) { event.preventDefault(); });
      drop.addEventListener('drop', function (event) { event.preventDefault(); var files = event.dataTransfer && event.dataTransfer.files; if (files && files[0]) diffLoadFile(slot, files[0]); });
    });
    diffDom.run.addEventListener('click', diffRun);
    diffDom.reset.addEventListener('click', diffReset);
    diffDom.filter.addEventListener('change', function () { diffState.visibleCount = 300; diffRender(); });
    diffDom.more.addEventListener('click', function () { diffState.visibleCount += 300; diffRender(); });
    diffDom.exportCsv.addEventListener('click', function () { diffExport('csv'); });
    diffDom.exportTxt.addEventListener('click', function () { diffExport('txt'); });
  }

  function mergeSetMode(mode) {
    if (typeof mode === 'boolean') mode = mode ? 1 : 0;
    show(mergeDom.mergeView, mode === 0); show(mergeDom.exportView, mode === 1); show(mergeDom.extractView, mode === 2);show(document.getElementById('csv-repair-view'),mode===3);show(document.getElementById('json-view'),mode===4);
    toggleTabButton(mergeDom.modeBtn, mode === 0); toggleTabButton(mergeDom.exportModeBtn, mode === 1); toggleTabButton(mergeDom.extractModeBtn, mode === 2);toggleTabButton(document.getElementById('csv-repair-mode-btn'),mode===3);toggleTabButton(document.getElementById('json-mode-btn'),mode===4);
  }

  function mergeRenderQueue() {
    mergeDom.queue.textContent = '';
    mergeState.queue.forEach(function (file, index) {
      var item = document.createElement('li'), label = document.createElement('span');
      label.textContent = file.name + ' (' + Math.round(file.size / 1024) + ' KB)'; item.appendChild(label);
      [['Lên', -1], ['Xuống', 1], ['Xóa', 0]].forEach(function (action) {
        var button = document.createElement('button'); button.type = 'button'; button.className = 'btn btn-ghost'; button.textContent = action[0];
        button.disabled = action[1] < 0 ? index === 0 : action[1] > 0 ? index === mergeState.queue.length - 1 : false;
        button.addEventListener('click', function () { if (action[1] === 0) mergeState.queue.splice(index, 1); else { var target = index + action[1]; var swap = mergeState.queue[index]; mergeState.queue[index] = mergeState.queue[target]; mergeState.queue[target] = swap; } mergeRenderQueue(); });
        item.appendChild(button);
      }); mergeDom.queue.appendChild(item);
    });
  }

  function mergeRenderSheets() {
    mergeDom.sheets.textContent = '';
    if (!mergeState.exportBook) return;
    mergeState.exportBook.sheets.forEach(function (sheet, index) {
      var label = document.createElement('label'), input = document.createElement('input'), text = document.createElement('span');
      input.type = 'checkbox'; input.checked = true; input.dataset.sheetIndex = String(index);
      text.textContent = sheet.name + ' · khoảng ' + sheet.rowCount + ' dòng × ' + sheet.columnCount + ' cột';
      label.appendChild(input); label.appendChild(text); mergeDom.sheets.appendChild(label);
    });
    mergeDom.exportCsv.disabled = false; mergeDom.exportJson.disabled = false;
  }

  function mergeSelectedSheets() {
    return Array.prototype.filter.call(mergeDom.sheets.querySelectorAll('input[type="checkbox"]'), function (input) { return input.checked; }).map(function (input) { return mergeState.exportBook.sheets[Number(input.dataset.sheetIndex)]; });
  }

  function mergeUniqueName(base, extension, used) {
    var clean = U.sanitizeBaseName(base, 'sheet').slice(0, 100), name = clean + '.' + extension, number = 2;
    while (used[name.toLowerCase()]) { name = clean.slice(0, 94) + '-' + number + '.' + extension; number++; }
    used[name.toLowerCase()] = true; return name;
  }

  async function mergeExport(format) {
    var sheets = mergeSelectedSheets();
    if (!sheets.length) { setText(mergeDom.exportError, 'Hãy chọn ít nhất một sheet.'); show(mergeDom.exportError, true); return; }
    try {
      var entries = [], used = Object.create(null), delimiter = mergeDom.delimiter.value;
      sheets.forEach(function (sheet) {
        var ext = format === 'csv' ? 'csv' : 'json';
        var content = format === 'csv' ? Merge.toCsv(sheet.rows, delimiter) : JSON.stringify(Merge.toJson(sheet.rows, mergeDom.exportHeaderRow.value), null, 2);
        entries.push({ name: mergeUniqueName(sheet.name, ext, used), content: content });
      });
      var stem = U.sanitizeBaseName(mergeState.exportFile.name.replace(/\.[^.]+$/, ''), 'bang-tinh').slice(0, 100);
      if (entries.length === 1) triggerDownload(new Blob([entries[0].content], { type: format === 'csv' ? 'text/csv;charset=utf-8' : 'application/json;charset=utf-8' }), entries[0].name);
      else { var zip = new JSZip(); entries.forEach(function (entry) { zip.file(entry.name, entry.content); }); triggerDownload(await zip.generateAsync({ type: 'blob' }), stem + '-' + format + '.zip'); }
      setText(mergeDom.exportError, 'Đã xuất ' + entries.length + ' sheet.'); show(mergeDom.exportError, true); mergeDom.exportError.classList.remove('alert-error'); mergeDom.exportError.classList.add('alert-ok');
    } catch (err) { mergeDom.exportError.classList.remove('alert-ok'); mergeDom.exportError.classList.add('alert-error'); setText(mergeDom.exportError, err.message || 'Không thể xuất dữ liệu.'); show(mergeDom.exportError, true); }
  }

  async function mergeRun() {
    if (!Merge || mergeState.running || !mergeState.queue.length) return;
    mergeState.running = true; mergeState.controller = new AbortController();
    show(mergeDom.progress, true); show(mergeDom.cancel, true); mergeDom.run.disabled = true; mergeDom.progress.value = 0;
    setText(mergeDom.error, ''); show(mergeDom.error, false); setText(mergeDom.warning, ''); show(mergeDom.warning, false); show(mergeDom.result, false);
    try {
      var files = [];
      for (var i = 0; i < mergeState.queue.length; i++) {
        if (mergeState.controller.signal.aborted) throw new DOMException('Đã hủy thao tác.', 'AbortError');
        var file = mergeState.queue[i], buffer = await file.arrayBuffer();
        if (U.sniff(new Uint8Array(buffer)) === 'ole2') {
          var cls = classifyOle2(buffer);
          files.push({ name: file.name, buffer: new ArrayBuffer(0), invalidMessage: cls.kind === 'encrypted' ? 'File đặt mật khẩu mở; xử lý ở tab Gỡ khóa & Sheet ẩn.' : cls.kind === 'legacy' ? 'Định dạng Office cũ; hãy lưu sang .xlsx/.xlsm.' : cls.message });
        } else files.push({ name: file.name, buffer: buffer });
      }
      files.forEach(function (item) { if (item.invalidMessage) item.buffer = new ArrayBuffer(0); });
      var valid = files.filter(function (item) { return !item.invalidMessage; });
      var headerSets = [];
      for (var hi = 0; hi < valid.length; hi++) {
        try {
          var preflightBook = await Merge.readWorkbookData(valid[hi].buffer);
          var preflightSheet = mergeDom.sheetMode.value === 'name' ? preflightBook.sheets.find(function (sheet) { return sheet.name === mergeDom.sheetName.value; }) : preflightBook.sheets[0];
          if (!preflightSheet) { files.find(function (item) { return item.name === valid[hi].name; }).invalidMessage = 'Không có sheet phù hợp.'; continue; }
          headerSets.push({ name: valid[hi].name, values: (preflightSheet.rows[Math.max(0, Number(mergeDom.headerRow.value) - 1)] || []).map(function (value) { return String(value || ''); }) });
        } catch (fileError) {
          files.find(function (item) { return item.name === valid[hi].name; }).invalidMessage = fileError.message || 'Không đọc được file.';
        }
      }
      var referenceHeader = headerSets.length ? headerSets[0].values : [];
      var mismatches = headerSets.slice(1).filter(function (entry) { return entry.values.length !== referenceHeader.length || entry.values.some(function (value, index) { return value !== referenceHeader[index]; }); });
      if (mismatches.length) {
        var mismatchText = 'Cảnh báo: tiêu đề của ' + mismatches.map(function (entry) { return entry.name; }).join(', ') + ' lệch tên hoặc số cột so với file đầu tiên. Có thể tiếp tục gộp hoặc bấm Làm mới để bỏ file lệch.';
        setText(mergeDom.warning, mismatchText); show(mergeDom.warning, true);
        if (!window.confirm(mismatchText + '\n\nBạn có muốn tiếp tục gộp không?')) return;
      }
      valid = valid.filter(function (item) { return !item.invalidMessage; });
      if (!valid.length) throw new Error('Không có file Excel đọc được để gộp.');
      var result = await Merge.mergeExcel(valid, { headerRow: mergeDom.headerRow.value, sheetMode: mergeDom.sheetMode.value, sheetName: mergeDom.sheetName.value, sourceColumn: mergeDom.sourceColumn.checked, skipEmpty: mergeDom.skipEmpty.checked }, mergeState.controller.signal, function (done, total) { mergeDom.progress.value = total ? Math.round(done * 100 / total) : 0; });
      var warnings = files.filter(function (item) { return item.invalidMessage; }).map(function (item) { return item.name + ': ' + item.invalidMessage; }).concat(result.warnings);
      var base = U.sanitizeBaseName(mergeState.queue[0].name.replace(/\.[^.]+$/, ''), 'bang-tinh').slice(0, 90) + '-da-gop.xlsx';
      triggerDownload(result.blob, base);
      if (warnings.length) { setText(mergeDom.warning, warnings.join(' ')); show(mergeDom.warning, true); }
      setText(mergeDom.result, 'Đã gộp ' + result.rows + ' dòng dữ liệu.'); show(mergeDom.result, true);
    } catch (err) {
      if (err.name !== 'AbortError') { setText(mergeDom.error, err.message || 'Không thể gộp các file.'); show(mergeDom.error, true); }
    } finally {
      mergeState.running = false; mergeState.controller = null; show(mergeDom.progress, false); show(mergeDom.cancel, false); mergeDom.run.disabled = false;
    }
  }

  function mergeReset() {
    if (mergeState.controller) mergeState.controller.abort();
    mergeState.queue = []; mergeState.exportFile = null; mergeState.exportBook = null;
    mergeState.extractFile=null; mergeState.extractBuffer=null; mergeState.extractBook=null;
    mergeDom.files.value = ''; mergeDom.exportFile.value = ''; mergeDom.exportFileName.textContent = 'Chưa chọn file.'; mergeDom.queue.textContent = ''; mergeDom.sheets.textContent = '';
    mergeDom.headerRow.value = '1'; mergeDom.sheetMode.value = 'first'; mergeDom.sheetName.value = ''; mergeDom.sourceColumn.checked = true; mergeDom.skipEmpty.checked = true; mergeDom.delimiter.value = ','; mergeDom.exportHeaderRow.value = '1';
    [mergeDom.error, mergeDom.warning, mergeDom.result, mergeDom.exportError].forEach(function (node) { setText(node, ''); show(node, false); });
    mergeDom.exportError.classList.remove('alert-ok'); mergeDom.exportError.classList.add('alert-error');
    mergeDom.exportCsv.disabled = true; mergeDom.exportJson.disabled = true; show(mergeDom.progress, false); show(mergeDom.cancel, false);
    if(mergeDom.extractFile){mergeDom.extractFile.value='';mergeDom.extractFileName.textContent='Chưa chọn file.';mergeDom.extractSheets.textContent='';mergeDom.extractNotes.checked=false;mergeDom.extractFormat.value='md';show(mergeDom.extractSplitWrap,false);mergeDom.extractSplitMode.value='';mergeDom.extractSplitFormat.value='md';mergeDom.extractSplitRendered.checked=false;mergeDom.extractProgress.value=0;show(mergeDom.extractProgress,false);show(mergeDom.extractCancel,false);show(mergeDom.extractError,false);setText(mergeDom.extractError,'');mergeDom.extractRun.disabled=true;mergeDom.extractSheetText.disabled=true;}
    mergeState.jsonFileText=null;mergeState.jsonBook=null;mergeState.jsonCsvRows=null;mergeState.jsonItems=null;mergeState.jsonName='';
    if(jsonEls.file){jsonEls.file.value='';setText(jsonEls.fileName,'Chưa chọn file .json.');jsonEls.input.value='';jsonEls.srcFile.value='';setText(jsonEls.srcName,'Chưa chọn file.');jsonEls.sheet.textContent='';jsonEls.sheet.classList.add('is-hidden');jsonEls.preview.textContent='';jsonEls.export.disabled=true;jsonEls.direction.value='to-sheet';show(jsonEls.toSheetPane,true);show(jsonEls.toJsonPane,false);jsonSetError('');}
  }

  /* ---------------- Tab 10: JSON ↔ CSV / Excel ---------------- */
  var jsonEls = {};
  ['direction','toSheetPane','toJsonPane','file','fileName','input','toXlsx','toCsv','srcFile','srcName','sheet','preview','export','error'].forEach(function (key) {
    jsonEls[key] = document.getElementById('json-' + key.replace(/[A-Z]/g, function (c) { return '-' + c.toLowerCase(); }));
  });
  function jsonSetError(msg) { setText(jsonEls.error, msg || ''); show(jsonEls.error, !!msg); }
  function jsonToSheetText() {
    var t = jsonEls.input.value.trim();
    if (t) return t;
    if (mergeState.jsonFileText) return mergeState.jsonFileText;
    return '';
  }
  async function jsonExportSheet(format) {
    try {
      var text = jsonToSheetText();
      if (!text) { jsonSetError('Hãy dán JSON hoặc nạp file .json.'); return; }
      var rows = Merge.jsonToRows(JSON.parse(text));
      var stem = U.sanitizeBaseName((mergeState.jsonName || 'du-lieu'), 'du-lieu').replace(/\.[^.]+$/, '');
      if (format === 'csv') {
        triggerDownload(new Blob([Merge.toCsv(rows, ',')], { type: 'text/csv;charset=utf-8' }), stem + '-json.csv');
      } else {
        var blob = await Merge.rowsToWorkbook(rows);
        triggerDownload(blob, stem + '-json.xlsx');
      }
      jsonSetError('');
    } catch (err) { jsonSetError((err && err.message) || 'Không thể xuất JSON.'); }
  }
  function jsonCurrentRows() {
    if (mergeState.jsonBook) {
      var idx = Number(jsonEls.sheet.value);
      var sheet = mergeState.jsonBook.sheets[idx];
      return sheet ? sheet.rows : null;
    }
    return mergeState.jsonCsvRows;
  }
  function jsonRenderPreview() {
    jsonEls.preview.textContent = '';
    var rows = jsonCurrentRows();
    if (!rows) { jsonEls.export.disabled = true; return; }
    var items = Merge.toJson(rows, 1);
    mergeState.jsonItems = items;
    var p = document.createElement('p'); p.className = 'note';
    p.textContent = items.length + ' bản ghi — xem trước: ' + JSON.stringify(items.slice(0, 3));
    jsonEls.preview.appendChild(p);
    jsonEls.export.disabled = !items.length;
  }
  async function jsonSrcLoad() {
    var file = jsonEls.srcFile.files && jsonEls.srcFile.files[0];
    mergeState.jsonBook = null; mergeState.jsonCsvRows = null; mergeState.jsonItems = null;
    jsonEls.sheet.classList.add('is-hidden'); jsonEls.sheet.textContent = '';
    jsonRenderPreview(); jsonSetError('');
    if (!file) { setText(jsonEls.srcName, 'Chưa chọn file.'); return; }
    setText(jsonEls.srcName, file.name); mergeState.jsonName = file.name;
    try {
      var buf = await file.arrayBuffer(), ext = U.extensionOf(file.name);
      if (U.sniff(new Uint8Array(buf)) === 'ole2') throw new Error('Định dạng Office cũ — hãy lưu sang .xlsx/.csv.');
      if (/^(xlsx|xlsm)$/.test(ext)) {
        mergeState.jsonBook = await Merge.readWorkbookData(buf);
        mergeState.jsonBook.sheets.forEach(function (sheet, i) {
          var opt = document.createElement('option'); opt.value = String(i); opt.textContent = sheet.name + ' (' + sheet.rowCount + '×' + sheet.columnCount + ')';
          jsonEls.sheet.appendChild(opt);
        });
        jsonEls.sheet.classList.remove('is-hidden');
      } else if (/^(csv|tsv|txt)$/.test(ext)) {
        var dec = await Merge.decodeDelimited(buf, 'auto');
        var delim = Merge.detectDelimiter(dec.text);
        mergeState.jsonCsvRows = Merge.parseDelimited(dec.text, delim);
      } else throw new Error('Chỉ hỗ trợ .xlsx/.xlsm/.csv/.tsv/.txt.');
      jsonRenderPreview();
    } catch (err) { jsonSetError((err && err.message) || 'Không đọc được file.'); }
  }
  function bindMergeJson() {
    jsonEls.direction.addEventListener('change', function () {
      var toJson = jsonEls.direction.value === 'to-json';
      show(jsonEls.toSheetPane, !toJson); show(jsonEls.toJsonPane, toJson);
    });
    jsonEls.file.addEventListener('change', async function () {
      var file = jsonEls.file.files && jsonEls.file.files[0];
      mergeState.jsonFileText = null; mergeState.jsonName = '';
      if (!file) { setText(jsonEls.fileName, 'Chưa chọn file .json.'); return; }
      setText(jsonEls.fileName, file.name); mergeState.jsonName = file.name;
      try { mergeState.jsonFileText = await file.text(); jsonSetError(''); }
      catch (err) { jsonSetError('Không đọc được file .json.'); }
    });
    jsonEls.input.addEventListener('input', function () { mergeState.jsonFileText = null; });
    jsonEls.toXlsx.addEventListener('click', function () { jsonExportSheet('xlsx'); });
    jsonEls.toCsv.addEventListener('click', function () { jsonExportSheet('csv'); });
    jsonEls.srcFile.addEventListener('change', jsonSrcLoad);
    jsonEls.sheet.addEventListener('change', jsonRenderPreview);
    jsonEls.export.addEventListener('click', function () {
      if (!mergeState.jsonItems || !mergeState.jsonItems.length) return;
      var stem = U.sanitizeBaseName((mergeState.jsonName || 'du-lieu').replace(/\.[^.]+$/, ''), 'du-lieu');
      triggerDownload(new Blob([JSON.stringify(mergeState.jsonItems, null, 2)], { type: 'application/json;charset=utf-8' }), stem + '.json');
    });
  }

  function bindMerge() {
    mergeDom.modeBtn.addEventListener('click', function () { mergeSetMode(0); }); mergeDom.exportModeBtn.addEventListener('click', function () { mergeSetMode(1); }); mergeDom.extractModeBtn.addEventListener('click', function () { mergeSetMode(2); });
    document.getElementById('csv-repair-mode-btn').addEventListener('click',function(){mergeSetMode(3);});
    document.getElementById('json-mode-btn').addEventListener('click',function(){mergeSetMode(4);});
    bindMergeJson();
    var csvFile=document.getElementById('csv-repair-file'),csvName=document.getElementById('csv-repair-name'),csvPreview=document.getElementById('csv-repair-preview'),csvEncoding=document.getElementById('csv-repair-encoding'),csvDelimiter=document.getElementById('csv-repair-delimiter'),csvOutDelim=document.getElementById('csv-repair-out-delimiter'),csvError=document.getElementById('csv-repair-error'),csvOut=document.getElementById('csv-repair-export-csv'),xlsxOut=document.getElementById('csv-repair-export-xlsx');
    async function loadCsvRepair(){var f=csvFile.files&&csvFile.files[0];mergeState.csvFile=f||null;mergeState.csvRows=null;csvPreview.textContent='';show(csvError,false);if(!f){csvOut.disabled=true;xlsxOut.disabled=true;return;}csvName.textContent=f.name;try{var decoded=await Merge.decodeDelimited(await f.arrayBuffer(),csvEncoding.value),delim=csvDelimiter.value==='auto'?Merge.detectDelimiter(decoded.text):csvDelimiter.value,rows=Merge.parseDelimited(decoded.text,delim);mergeState.csvRows=rows;csvOut.disabled=!rows.length;xlsxOut.disabled=!rows.length;var table=document.createElement('table'),body=document.createElement('tbody');rows.slice(0,10).forEach(function(row){var tr=document.createElement('tr');row.forEach(function(value){var td=document.createElement('td');td.textContent=value;tr.appendChild(td);});body.appendChild(tr);});table.appendChild(body);csvPreview.appendChild(table);var note=document.createElement('p');note.className='note';note.textContent='Bảng mã: '+decoded.encoding+'; dấu phân tách: '+(delim==='\t'?'Tab':delim)+'. Đã đọc '+rows.length+' dòng.';csvPreview.appendChild(note);}catch(err){setText(csvError,err.message||'Không đọc được tệp văn bản.');show(csvError,true);}}
    csvFile.addEventListener('change',loadCsvRepair);csvEncoding.addEventListener('change',function(){if(csvFile.files&&csvFile.files[0])loadCsvRepair();});csvDelimiter.addEventListener('change',function(){if(csvFile.files&&csvFile.files[0])loadCsvRepair();});
    csvOut.addEventListener('click',function(){if(!mergeState.csvRows)return;var content='\uFEFF'+mergeState.csvRows.map(function(row){return row.map(function(v){var s=String(v);return /["\r\n]/.test(s)||s.includes(csvOutDelim.value)?'"'+s.replace(/"/g,'""')+'"':s;}).join(csvOutDelim.value);}).join('\r\n');triggerDownload(new Blob([content],{type:'text/csv;charset=utf-8'}),U.sanitizeBaseName((mergeState.csvFile.name||'du-lieu').replace(/\.[^.]+$/,''),'du-lieu')+'-utf8.csv');});
    xlsxOut.addEventListener('click',async function(){if(!mergeState.csvRows)return;try{var blob=await Merge.rowsToWorkbook(mergeState.csvRows),name=U.sanitizeBaseName((mergeState.csvFile.name||'du-lieu').replace(/\.[^.]+$/,''),'du-lieu')+'.xlsx';triggerDownload(blob,name);}catch(err){setText(csvError,err.message||'Không tạo được bảng tính.');show(csvError,true);}});
    mergeDom.sheetMode.addEventListener('change', function () { show(mergeDom.sheetNameWrap, mergeDom.sheetMode.value === 'name'); });
    mergeDom.files.addEventListener('change', function () { Array.prototype.forEach.call(mergeDom.files.files, function (file) { if (!mergeState.queue.some(function (x) { return x.name === file.name && x.size === file.size && x.lastModified === file.lastModified; })) mergeState.queue.push(file); }); mergeDom.files.value = ''; mergeRenderQueue(); });
    mergeDom.run.addEventListener('click', mergeRun); mergeDom.cancel.addEventListener('click', function () { if (mergeState.controller) mergeState.controller.abort(); }); mergeDom.reset.addEventListener('click', mergeReset);
    mergeDom.exportFile.addEventListener('change', async function () {
      var file = mergeDom.exportFile.files && mergeDom.exportFile.files[0]; mergeState.exportBook = null; mergeState.exportFile = null; mergeDom.sheets.textContent = ''; mergeDom.exportCsv.disabled = true; mergeDom.exportJson.disabled = true; show(mergeDom.exportError, false);
      if (!file) return;
      mergeDom.exportFileName.textContent = file.name;
      try { var buffer = await file.arrayBuffer(); if (U.sniff(new Uint8Array(buffer)) === 'ole2') { var cls = classifyOle2(buffer); if (cls.kind === 'encrypted' || cls.kind === 'legacy') { routeOle2(buffer); setTab('unlock'); } throw new Error(cls.message); } mergeState.exportBook = await Merge.readWorkbookData(buffer); mergeState.exportFile = file; mergeRenderSheets(); }
      catch (err) { setText(mergeDom.exportError, err.message || 'Không thể đọc bảng tính.'); show(mergeDom.exportError, true); }
    });
    mergeDom.selectAll.addEventListener('click', function () { mergeDom.sheets.querySelectorAll('input[type="checkbox"]').forEach(function (input) { input.checked = true; }); });
    mergeDom.selectNone.addEventListener('click', function () { mergeDom.sheets.querySelectorAll('input[type="checkbox"]').forEach(function (input) { input.checked = false; }); });
    mergeDom.exportCsv.addEventListener('click', function () { mergeExport('csv'); }); mergeDom.exportJson.addEventListener('click', function () { mergeExport('json'); }); mergeDom.exportReset.addEventListener('click', mergeReset);
    mergeDom.extractFile.addEventListener('change',async function(){var file=mergeDom.extractFile.files&&mergeDom.extractFile.files[0];mergeState.extractFile=file||null;mergeState.extractBuffer=null;mergeState.extractBook=null;mergeDom.extractSheets.textContent='';mergeDom.extractFileName.textContent=file?file.name:'Chưa chọn file.';mergeDom.extractRun.disabled=!file;mergeDom.extractSheetText.disabled=true;if(!file)return;try{var buf=await file.arrayBuffer();if(U.sniff(new Uint8Array(buf))==='ole2'){var cls=classifyOle2(buf);if(cls.kind==='encrypted'||cls.kind==='legacy'){routeOle2(buf);setTab('unlock');}throw new Error(cls.message);}mergeState.extractBuffer=buf;var ext=U.extensionOf(file.name);if(/^(xlsx|xlsm)$/.test(ext)){mergeState.extractBook=await Merge.readWorkbookData(buf);mergeDom.extractSheetText.disabled=false;mergeState.extractBook.sheets.forEach(function(sheet,i){var label=document.createElement('label'),input=document.createElement('input'),span=document.createElement('span');input.type='checkbox';input.checked=true;input.dataset.sheetIndex=String(i);span.textContent=sheet.name+' · '+sheet.rowCount+' dòng × '+sheet.columnCount+' cột';label.appendChild(input);label.appendChild(span);mergeDom.extractSheets.appendChild(label);});}else if(!/^(docx|docm|pptx|pptm)$/.test(ext))throw new Error('Chỉ hỗ trợ Excel, Word và PowerPoint OOXML.');show(mergeDom.extractSplitWrap,/^(docx|docm)$/.test(ext));}catch(err){setText(mergeDom.extractError,err.message||'Không đọc được file.');show(mergeDom.extractError,true);}});
    mergeDom.extractSelectAll.addEventListener('click',function(){mergeDom.extractSheets.querySelectorAll('input').forEach(function(x){x.checked=true;});});mergeDom.extractSelectNone.addEventListener('click',function(){mergeDom.extractSheets.querySelectorAll('input').forEach(function(x){x.checked=false;});});
    mergeDom.extractRun.addEventListener('click',async function(){var file=mergeState.extractFile,ext=file&&U.extensionOf(file.name);if(!file||!mergeState.extractBuffer)return;mergeState.controller=new AbortController();show(mergeDom.extractProgress,true);show(mergeDom.extractCancel,true);mergeDom.extractProgress.value=0;try{var base=U.sanitizeBaseName(file.name.replace(/\.[^.]+$/,''),'tai-lieu');if(/^(xlsx|xlsm)$/.test(ext)){var picks=Array.prototype.filter.call(mergeDom.extractSheets.querySelectorAll('input:checked'),function(){return true;}).map(function(x){return Number(x.dataset.sheetIndex);});if(!picks.length)throw new Error('Chọn ít nhất một sheet.');var result=await Merge.splitExcel(mergeState.extractBuffer,picks,mergeState.controller.signal,function(d,t){mergeDom.extractProgress.value=Math.round(d*100/t);});if(result.length===1)triggerDownload(result[0].blob,U.sanitizeBaseName(result[0].name,'sheet')+'.xlsx');else{var z=new JSZip(),used=Object.create(null);result.forEach(function(x){z.file(mergeUniqueName(x.name,'xlsx',used),x.blob);});triggerDownload(await z.generateAsync({type:'blob'}),base+'-tach-sheet.zip');}}else{var splitMode=mergeDom.extractSplitMode&&mergeDom.extractSplitMode.value;if(splitMode&&/^(docx|docm)$/.test(ext)){var sres=await Merge.splitDocxSections(mergeState.extractBuffer,{mode:splitMode==='page'?'page':splitMode,includeRendered:!!(mergeDom.extractSplitRendered&&mergeDom.extractSplitRendered.checked),format:mergeDom.extractSplitFormat?mergeDom.extractSplitFormat.value:'md'});triggerDownload(sres.blob,base+'-da-tach.zip');}else{var content=await Merge.extractText(mergeState.extractBuffer,ext,{markdown:mergeDom.extractFormat.value==='md',notes:mergeDom.extractNotes.checked});var suffix=mergeDom.extractFormat.value;triggerDownload(new Blob([content],{type:'text/plain;charset=utf-8'}),base+'.'+suffix);}} }catch(err){if(err.name!=='AbortError'){setText(mergeDom.extractError,err.message||'Không thể xử lý file.');show(mergeDom.extractError,true);}}finally{mergeState.controller=null;show(mergeDom.extractProgress,false);show(mergeDom.extractCancel,false);}});
    mergeDom.extractSheetText.addEventListener('click',function(){if(!mergeState.extractBook)return;var ids=Array.prototype.filter.call(mergeDom.extractSheets.querySelectorAll('input:checked'),function(){return true;}).map(function(x){return Number(x.dataset.sheetIndex);});if(!ids.length){setText(mergeDom.extractError,'Chọn ít nhất một sheet.');show(mergeDom.extractError,true);return;}var text=Merge.workbookText(mergeState.extractBook,ids,mergeDom.extractFormat.value==='md'),stem=U.sanitizeBaseName(mergeState.extractFile.name.replace(/\.[^.]+$/,''),'bang-tinh');triggerDownload(new Blob([text],{type:'text/plain;charset=utf-8'}),stem+'.'+mergeDom.extractFormat.value);});
    mergeDom.extractCancel.addEventListener('click',function(){if(mergeState.controller)mergeState.controller.abort();});mergeDom.extractReset.addEventListener('click',mergeReset);
  }

  /* ---------------- Tab Hàng loạt ---------------- */
  var Batch = window.OfficeBatch;
  var batchDom = {};
  ['modeFindBtn','modeAuditBtn','viewFind','viewAudit','drop','files','count','queue','clearAll','error','pairs','pairAdd','whole','includeExtra','includeRels','progress','run','cancel','reset','result','log','kpi','auditWrap','auditTable','pager','prev','next','pageInfo','downloadZip','downloadCsv','downloadAuditCsv','downloadAuditHtml'].forEach(function (key) {
    batchDom[key] = document.getElementById('batch-' + key.replace(/[A-Z]/g, function (c) { return '-' + c.toLowerCase(); }));
  });
  batchDom.caseSensitive = document.getElementById('batch-case');
  var batchState = { mode: 'find', files: [], controller: null, results: null, auditRows: null, auditPage: 0 };
  var BATCH_PAGE_SIZE = 50;
  var BATCH_ACCEPT = { docx: 1, docm: 1, xlsx: 1, xlsm: 1, pptx: 1, pptm: 1 };

  function batchFormatSize(bytes) {
    if (bytes < 1024) return bytes + ' B';
    if (bytes < 1048576) return (bytes / 1024).toFixed(1) + ' KB';
    return (bytes / 1048576).toFixed(1) + ' MB';
  }
  function batchRenderQueue() {
    batchDom.queue.textContent = '';
    var total = 0;
    batchState.files.forEach(function (entry, idx) {
      total += entry.size;
      var li = document.createElement('li');
      var span = document.createElement('span');
      span.textContent = entry.file.name + ' — ' + batchFormatSize(entry.size);
      var btn = document.createElement('button');
      btn.type = 'button'; btn.className = 'btn btn-ghost'; btn.textContent = 'Xóa';
      btn.addEventListener('click', function () {
        batchState.files.splice(idx, 1);
        batchRenderQueue(); batchUpdateRun();
      });
      li.appendChild(span); li.appendChild(btn);
      batchDom.queue.appendChild(li);
    });
    setText(batchDom.count, batchState.files.length + ' file — ' + batchFormatSize(total));
    batchUpdateRun();
  }
  function batchUpdateRun() {
    var hasFiles = batchState.files.length > 0;
    batchDom.run.disabled = !hasFiles || !Batch || !!batchState.controller;
    if (batchState.mode === 'find' && !batchReadPairs().length) batchDom.run.disabled = true;
  }
  function batchAddFiles(fileList) {
    var added = 0;
    Array.prototype.forEach.call(fileList || [], function (file) {
      var ext = U.extensionOf(file.name);
      if (!BATCH_ACCEPT[ext]) return;
      var dup = batchState.files.some(function (e) { return e.file.name === file.name && e.size === file.size; });
      if (dup) return;
      batchState.files.push({ file: file, name: file.name, size: file.size });
      added++;
    });
    if (added) batchRenderQueue();
  }
  function batchReadPairs() {
    var rows = batchDom.pairs.querySelectorAll('.batch-pair');
    var out = [];
    rows.forEach(function (row) {
      var find = row.querySelector('.batch-find').value;
      if (find) out.push({ find: find, replace: row.querySelector('.batch-replace').value });
    });
    return out.slice(0, 20);
  }
  function batchAddPairRow(findVal, replaceVal) {
    if (batchDom.pairs.querySelectorAll('.batch-pair').length >= 20) return;
    var row = document.createElement('div');
    row.className = 'batch-pair merge-options';
    var fi = document.createElement('input'); fi.type = 'text'; fi.className = 'output-name-input batch-find'; fi.placeholder = 'Tìm'; fi.value = findVal || ''; fi.maxLength = 500;
    var ri = document.createElement('input'); ri.type = 'text'; ri.className = 'output-name-input batch-replace'; ri.placeholder = 'Thay bằng'; ri.value = replaceVal || ''; ri.maxLength = 500;
    var del = document.createElement('button'); del.type = 'button'; del.className = 'btn btn-ghost'; del.textContent = 'Xóa';
    del.addEventListener('click', function () { row.remove(); batchUpdateRun(); });
    row.appendChild(fi); row.appendChild(ri); row.appendChild(del);
    batchDom.pairs.appendChild(row);
  }
  function batchSetMode(mode) {
    batchState.mode = mode;
    var isFind = mode === 'find';
    batchDom.modeFindBtn.classList.toggle('is-active', isFind);
    batchDom.modeAuditBtn.classList.toggle('is-active', !isFind);
    batchDom.modeFindBtn.setAttribute('aria-selected', isFind ? 'true' : 'false');
    batchDom.modeAuditBtn.setAttribute('aria-selected', isFind ? 'false' : 'true');
    show(batchDom.viewFind, isFind); show(batchDom.viewAudit, !isFind);
    batchUpdateRun();
  }
  function batchClearOutputs() {
    batchDom.log.textContent = ''; batchDom.kpi.textContent = '';
    show(batchDom.log, false); show(batchDom.kpi, false); show(batchDom.auditWrap, false); show(batchDom.pager, false);
    show(batchDom.downloadZip, false); show(batchDom.downloadCsv, false); show(batchDom.downloadAuditCsv, false); show(batchDom.downloadAuditHtml, false);
    setText(batchDom.result, ''); show(batchDom.result, false);
    batchState.results = null; batchState.auditRows = null; batchState.auditPage = 0;
  }
  function batchLogLine(text, isWarn) {
    var p = document.createElement('p');
    p.className = 'breakdown-item' + (isWarn ? ' is-warn' : '');
    p.textContent = text;
    batchDom.log.appendChild(p);
    show(batchDom.log, true);
  }
  function batchCsvCell(v) { var s = String(v === undefined || v === null ? '' : v); return /[",\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; }
  function batchCsvDownload(name, rows) {
    var csv = '\uFEFF' + rows.map(function (r) { return r.map(batchCsvCell).join(','); }).join('\r\n');
    triggerDownload(new Blob([csv], { type: 'text/csv;charset=utf-8' }), name);
  }
  function batchUniqueName(base, ext, used) {
    var name = base + '.' + ext, i = 2;
    while (used[name]) { name = base + '-' + i + '.' + ext; i++; }
    used[name] = true;
    return name;
  }

  async function batchRunFind() {
    var pairs = batchReadPairs();
    if (!pairs.length) { setText(batchDom.error, 'Hãy thêm ít nhất một cặp Tìm/Thay.'); show(batchDom.error, true); return; }
    if (!Batch) { setText(batchDom.error, 'Thiếu module xử lý hàng loạt.'); show(batchDom.error, true); return; }
    batchState.controller = new AbortController();
    batchClearOutputs();
    show(batchDom.progress, true); show(batchDom.cancel, true);
    batchDom.run.disabled = true;
    var opts = {
      pairs: pairs,
      caseSensitive: batchDom.caseSensitive.checked,
      wholeWord: batchDom.whole.checked,
      includeHeaders: batchDom.includeExtra.checked,
      includeRels: batchDom.includeRels.checked
    };
    var files = [];
    for (var i = 0; i < batchState.files.length; i++) {
      if (batchState.controller.signal.aborted) break;
      files.push({ name: batchState.files[i].name, buffer: await batchState.files[i].file.arrayBuffer() });
    }
    try {
      var results = await Batch.batchFindReplace(files, opts, {
        signal: batchState.controller.signal,
        onProgress: function (d, t) { batchDom.progress.value = Math.round(d * 100 / t); },
        onFile: function (r) { batchLogLine(r.name + ': ' + (r.ok ? (r.changed ? 'đã thay ' + r.count + ' chỗ' : 'không có thay đổi') : 'lỗi — ' + r.error), !r.ok || (r.warnings && r.warnings.length)); (r.warnings || []).forEach(function (w) { batchLogLine('  ⚠ ' + w, true); }); }
      });
      batchState.results = results;
      results.forEach(function (r) {
        if (!r.ok || !r.changed || !r.blob) return;
        preflightIssues(r.blob).then(function (issues) {
          issues.forEach(function (line) { batchLogLine(r.name + ' — ' + line, true); });
        });
      });
      var changedFiles = results.filter(function (r) { return r.ok && r.changed && r.blob; });
      var errors = results.filter(function (r) { return !r.ok; });
      var csvRows = [['Tên file', 'Trạng thái', 'Số lần thay', 'Liên kết .rels đổi', 'Ghi chú']];
      results.forEach(function (r) {
        csvRows.push([r.name, r.ok ? (r.changed ? 'Đã thay' : 'Không đổi') : (r.skipped ? 'Đã hủy' : 'Lỗi'), r.count || 0, r.relsCount || 0, r.error || (r.warnings || []).join('; ')]);
      });
      batchCsvDownload('log-thay-the.csv', csvRows);
      show(batchDom.downloadCsv, true);
      if (changedFiles.length === 1) {
        var r0 = changedFiles[0], ext = r0.ext || U.extensionOf(r0.name);
        triggerDownload(r0.blob, U.sanitizeBaseName(r0.name.replace(/\.[^.]+$/, ''), 'file') + '-da-thay.' + ext);
        setText(batchDom.result, 'Đã thay ' + r0.count + ' chỗ trong ' + r0.name + ' và tải file kết quả.');
      } else if (changedFiles.length > 1) {
        var z = new JSZip(), used = Object.create(null);
        changedFiles.forEach(function (r) {
          var ext = r.ext || U.extensionOf(r.name);
          z.file(batchUniqueName(U.sanitizeBaseName(r.name.replace(/\.[^.]+$/, ''), 'file') + '-da-thay', ext, used), r.blob);
        });
        var zipBlob = await z.generateAsync({ type: 'blob', compression: 'DEFLATE', compressionOptions: { level: 6 } });
        triggerDownload(zipBlob, 'thay-the-hang-loat.zip');
        setText(batchDom.result, 'Đã thay trong ' + changedFiles.length + ' file — đã tải thay-the-hang-loat.zip.');
      } else {
        setText(batchDom.result, 'Không file nào có thay đổi' + (errors.length ? ' (' + errors.length + ' file lỗi, xem log).' : '.') );
      }
      if (batchState.controller.signal.aborted) setText(batchDom.result, (batchDom.result.textContent ? batchDom.result.textContent + ' ' : '') + 'Đã hủy giữa chừng.');
      show(batchDom.result, true);
      if (changedFiles.length > 1) show(batchDom.downloadZip, true);
    } catch (err) {
      if (err && err.name !== 'AbortError') { setText(batchDom.error, err.message || 'Lỗi xử lý hàng loạt.'); show(batchDom.error, true); }
    } finally {
      batchState.controller = null;
      show(batchDom.progress, false); show(batchDom.cancel, false);
      batchUpdateRun();
    }
  }

  var BATCH_AUDIT_PAGE = 50;
  function batchRenderAudit() {
    var rows = batchState.auditRows || [];
    var pages = Math.max(1, Math.ceil(rows.length / BATCH_AUDIT_PAGE));
    if (batchState.auditPage >= pages) batchState.auditPage = pages - 1;
    if (!Batch) return;
    var thead = batchDom.auditTable.querySelector('thead');
    var tbody = batchDom.auditTable.querySelector('tbody');
    thead.textContent = ''; tbody.textContent = '';
    var htr = document.createElement('tr');
    Batch.AUDIT_HEADER.forEach(function (h) { var th = document.createElement('th'); th.textContent = h; htr.appendChild(th); });
    thead.appendChild(htr);
    var start = batchState.auditPage * BATCH_AUDIT_PAGE;
    rows.slice(start, start + BATCH_AUDIT_PAGE).forEach(function (row) {
      var tr = document.createElement('tr');
      Batch.AUDIT_COLUMNS.forEach(function (key) { var td = document.createElement('td'); td.textContent = row[key] === undefined || row[key] === null ? '' : row[key]; tr.appendChild(td); });
      tbody.appendChild(tr);
    });
    setText(batchDom.pageInfo, 'Trang ' + (batchState.auditPage + 1) + '/' + pages + ' — ' + rows.length + ' file');
    batchDom.prev.disabled = batchState.auditPage <= 0;
    batchDom.next.disabled = batchState.auditPage >= pages - 1;
    show(batchDom.auditWrap, rows.length > 0);
    show(batchDom.pager, rows.length > BATCH_AUDIT_PAGE);
  }
  function batchAuditCsv() {
    var rows = batchState.auditRows || [];
    if (!rows.length || !Batch) return;
    var out = [Batch.AUDIT_HEADER.slice()];
    rows.forEach(function (r) { out.push(Batch.AUDIT_COLUMNS.map(function (k) { return r[k]; })); });
    batchCsvDownload('kiem-toan-office.csv', out);
  }
  function batchAuditHtml() {
    var rows = batchState.auditRows || [];
    if (!rows.length || !Batch) return;
    function esc(s) { return String(s === null || s === undefined ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;'); }
    var kpi = batchKpiCounts(rows);
    var kpiRows = [['Tổng file', kpi.total], ['Có mật khẩu/mã hóa', kpi.crypto], ['Có macro', kpi.macro], ['Có chữ ký số', kpi.signature], ['Có lỗi', kpi.errors]];
    var html = '<!DOCTYPE html><html lang="vi"><head><meta charset="utf-8">' +
      '<meta http-equiv="Content-Security-Policy" content="default-src \'none\'; style-src \'unsafe-inline\';">' +
      '<title>Báo cáo kiểm toán Office</title><style>' +
      'body{font-family:system-ui,sans-serif;margin:24px;color:#1a1a1a}h1{font-size:1.4rem}table{border-collapse:collapse;width:100%;font-size:0.8rem}th,td{border:1px solid #ccc;padding:4px 6px;text-align:left;vertical-align:top}th{background:#f0f0f0}.kpi{display:flex;gap:16px;flex-wrap:wrap;margin:12px 0}.kpi div{border:1px solid #ccc;border-radius:6px;padding:8px 14px}.kpi b{display:block;font-size:1.2rem}@media print{body{margin:8mm}.kpi div{break-inside:avoid}}</style></head><body>' +
      '<h1>Báo cáo kiểm toán Office</h1><p>Ngày xuất: ' + esc(new Date().toLocaleString('vi-VN')) + ' — ' + rows.length + ' file.</p>' +
      '<div class="kpi">' + kpiRows.map(function (p) { return '<div><span>' + esc(p[0]) + '</span><b>' + esc(p[1]) + '</b></div>'; }).join('') + '</div>' +
      '<table><thead><tr>' + Batch.AUDIT_HEADER.map(function (h) { return '<th>' + esc(h) + '</th>'; }).join('') + '</tr></thead><tbody>' +
      rows.map(function (r) { return '<tr>' + Batch.AUDIT_COLUMNS.map(function (k) { return '<td>' + esc(r[k]) + '</td>'; }).join('') + '</tr>'; }).join('') +
      '</tbody></table></body></html>';
    triggerDownload(new Blob([html], { type: 'text/html;charset=utf-8' }), 'bao-cao-kiem-toan.html');
  }
  function batchKpiCounts(rows) {
    var kpi = { total: rows.length, crypto: 0, macro: 0, signature: 0, errors: 0 };
    rows.forEach(function (r) {
      if (r.crypto && r.crypto !== '—' && r.crypto.indexOf('OLE2') !== 0) kpi.crypto++;
      if (r.macro && String(r.macro).indexOf('Có') === 0) kpi.macro++;
      if (r.signature === 'Có') kpi.signature++;
      if (r.xmlStatus === 'Lỗi' || (r.note && r.note.indexOf('Lỗi') === 0)) kpi.errors++;
    });
    return kpi;
  }
  function batchKpi(rows) {
    var kpi = batchKpiCounts(rows);
    batchDom.kpi.textContent = '';
    [['Tổng file', kpi.total], ['Có mật khẩu/mã hóa', kpi.crypto], ['Có macro', kpi.macro], ['Có chữ ký số', kpi.signature], ['Có lỗi', kpi.errors]].forEach(function (pair) {
      var p = document.createElement('p'); p.className = 'breakdown-item'; p.textContent = pair[0] + ': ' + pair[1]; batchDom.kpi.appendChild(p);
    });
    show(batchDom.kpi, true);
  }
  async function batchRunAudit() {
    if (!Batch) { setText(batchDom.error, 'Thiếu module xử lý hàng loạt.'); show(batchDom.error, true); return; }
    batchState.controller = new AbortController();
    batchClearOutputs();
    show(batchDom.progress, true); show(batchDom.cancel, true);
    batchDom.run.disabled = true;
    var files = [];
    for (var i = 0; i < batchState.files.length; i++) {
      if (batchState.controller.signal.aborted) break;
      files.push({ name: batchState.files[i].name, buffer: await batchState.files[i].file.arrayBuffer() });
    }
    try {
      var rows = await Batch.batchAuditOffice(files, {
        signal: batchState.controller.signal,
        onProgress: function (d, t) { batchDom.progress.value = Math.round(d * 100 / t); },
        onFile: function (r, d, t) { batchLogLine(r.name + ': ' + (r.note || r.xmlStatus || 'OK')); }
      });
      batchState.auditRows = rows;
      batchState.auditPage = 0;
      batchKpi(rows);
      batchRenderAudit();
      show(batchDom.downloadAuditCsv, true); show(batchDom.downloadAuditHtml, true);
      setText(batchDom.result, 'Đã quét ' + rows.length + ' file.'); show(batchDom.result, true);
    } catch (err) {
      if (err && err.name !== 'AbortError') { setText(batchDom.error, err.message || 'Lỗi quét kiểm toán.'); show(batchDom.error, true); }
    } finally {
      batchState.controller = null;
      show(batchDom.progress, false); show(batchDom.cancel, false);
      batchUpdateRun();
    }
  }
  function batchReset() {
    if (batchState.controller) { try { batchState.controller.abort(); } catch (_) {} }
    batchState.files = []; batchState.results = null; batchState.auditRows = null; batchState.auditPage = 0; batchState.controller = null;
    batchDom.files.value = '';
    batchRenderQueue(); batchClearOutputs();
    show(batchDom.progress, false); show(batchDom.cancel, false);
    batchDom.pairs.textContent = ''; batchAddPairRow();
    setText(batchDom.error, ''); show(batchDom.error, false);
    batchUpdateRun();
  }

  function bindBatchTab() {
    if (!batchDom.drop || !batchDom.files) return;
    batchAddPairRow();
    batchDom.modeFindBtn.addEventListener('click', function () { batchSetMode('find'); });
    batchDom.modeAuditBtn.addEventListener('click', function () { batchSetMode('audit'); });
    batchDom.files.addEventListener('change', function () { batchAddFiles(batchDom.files.files); batchDom.files.value = ''; });
    batchDom.drop.addEventListener('click', function () { batchDom.files.click(); });
    batchDom.drop.addEventListener('keydown', function (e) { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); batchDom.files.click(); } });
    ['dragover', 'dragenter'].forEach(function (ev) { batchDom.drop.addEventListener(ev, function (e) { e.preventDefault(); }); });
    batchDom.drop.addEventListener('drop', function (e) {
      e.preventDefault();
      if (e.dataTransfer && e.dataTransfer.files) batchAddFiles(e.dataTransfer.files);
    });
    batchDom.pairAdd.addEventListener('click', function () { batchAddPairRow(); batchUpdateRun(); });
    batchDom.clearAll.addEventListener('click', function () { batchState.files = []; batchRenderQueue(); });
    [batchDom.caseSensitive, batchDom.whole, batchDom.includeExtra, batchDom.includeRels].forEach(function (el) { el.addEventListener('change', batchUpdateRun); });
    batchDom.pairs.addEventListener('input', batchUpdateRun);
    batchDom.run.addEventListener('click', function () { if (batchState.mode === 'find') batchRunFind(); else batchRunAudit(); });
    batchDom.cancel.addEventListener('click', function () { if (batchState.controller) batchState.controller.abort(); });
    batchDom.reset.addEventListener('click', batchReset);
    batchDom.prev.addEventListener('click', function () { batchState.auditPage--; batchRenderAudit(); });
    batchDom.next.addEventListener('click', function () { batchState.auditPage++; batchRenderAudit(); });
    batchDom.downloadCsv.addEventListener('click', function () {
      var rows = batchState.results || [];
      var out = [['Tên file', 'Trạng thái', 'Số lần thay', 'Liên kết .rels đổi', 'Ghi chú']];
      rows.forEach(function (r) { out.push([r.name, r.ok ? (r.changed ? 'Đã thay' : 'Không đổi') : (r.skipped ? 'Đã hủy' : 'Lỗi'), r.count || 0, r.relsCount || 0, r.error || (r.warnings || []).join('; ')]); });
      batchCsvDownload('log-thay-the.csv', out);
    });
    batchDom.downloadAuditCsv.addEventListener('click', batchAuditCsv);
    batchDom.downloadAuditHtml.addEventListener('click', batchAuditHtml);
    batchDom.downloadZip.addEventListener('click', async function () {
      var changedFiles = (batchState.results || []).filter(function (r) { return r.ok && r.changed && r.blob; });
      if (!changedFiles.length) return;
      var z = new JSZip(), used = Object.create(null);
      changedFiles.forEach(function (r) {
        var ext = r.ext || U.extensionOf(r.name);
        z.file(batchUniqueName(U.sanitizeBaseName(r.name.replace(/\.[^.]+$/, ''), 'file') + '-da-thay', ext, used), r.blob);
      });
      triggerDownload(await z.generateAsync({ type: 'blob', compression: 'DEFLATE', compressionOptions: { level: 6 } }), 'thay-the-hang-loat.zip');
    });
    batchUpdateRun();
  }

  function bindTabs() {
    if (dom.tabUnlockBtn) dom.tabUnlockBtn.addEventListener('click', function () { setTab('unlock'); });
    if (dom.tabInspectBtn) dom.tabInspectBtn.addEventListener('click', function () { setTab('inspect'); });
    if (dom.tabMediaBtn) dom.tabMediaBtn.addEventListener('click', function () { setTab('media'); });
    if (dom.tabMetadataBtn) dom.tabMetadataBtn.addEventListener('click', function () { setTab('metadata'); });
    if (dom.tabCompressBtn) dom.tabCompressBtn.addEventListener('click', function () { setTab('compress'); });
    if (dom.tabVnBtn) dom.tabVnBtn.addEventListener('click', function () { setTab('vn'); });
    if (dom.tabRepairBtn) dom.tabRepairBtn.addEventListener('click', function () { setTab('repair'); });
    if (dom.tabSanitizeBtn) dom.tabSanitizeBtn.addEventListener('click', function () { setTab('sanitize'); });
    if (dom.tabDiffBtn) dom.tabDiffBtn.addEventListener('click', function () { setTab('diff'); });
    if (dom.tabMergeBtn) dom.tabMergeBtn.addEventListener('click', function () { setTab('merge'); });
    if (dom.tabBatchBtn) dom.tabBatchBtn.addEventListener('click', function () { setTab('batch'); });

    if (dom.guideOpen) dom.guideOpen.addEventListener('click', function () {
      if (!dom.guideDialog) return;
      if (typeof dom.guideDialog.showModal === 'function' && !dom.guideDialog.open) dom.guideDialog.showModal();
      else dom.guideDialog.setAttribute('open', '');
    });
    if (dom.guideClose) dom.guideClose.addEventListener('click', function () {
      if (dom.guideDialog && dom.guideDialog.open) dom.guideDialog.close();
      else if (dom.guideDialog) dom.guideDialog.removeAttribute('open');
    });
    if (dom.guideDialog) {
      dom.guideDialog.addEventListener('click', function (event) {
        if (event.target === dom.guideDialog) {
          if (dom.guideDialog.open) dom.guideDialog.close();
          else dom.guideDialog.removeAttribute('open');
          return;
        }
        var link = event.target && event.target.closest ? event.target.closest('.guide-link') : null;
        if (link && dom.guideDialog.contains(link)) {
          var target = link.getAttribute('data-goto');
          if (target) {
            if (dom.guideDialog.open) dom.guideDialog.close();
            else dom.guideDialog.removeAttribute('open');
            setTab(target);
          }
        }
      });
    }

    if (dom.toInspectBtn) dom.toInspectBtn.addEventListener('click', function () {
      if (!state.buffer || !Inspect) return;
      setTab('inspect');
      runInspect(state.file, state.buffer);
    });
    if (dom.toMediaBtn) dom.toMediaBtn.addEventListener('click', function () {
      if (!state.buffer || !Inspect) return;
      setTab('media');
      runMedia(state.file, state.buffer);
    });
    if (dom.toMetadataBtn) dom.toMetadataBtn.addEventListener('click', function () {
      if (!state.buffer || !Optimize) return;
      setTab('metadata');
      runMetadata(state.file, state.buffer);
    });
    if (dom.toCompressBtn) dom.toCompressBtn.addEventListener('click', function () {
      if (!state.buffer || !Optimize) return;
      setTab('compress');
      loadCompress(state.file, state.buffer);
    });

    if (dom.inspectToMetadataBtn) dom.inspectToMetadataBtn.addEventListener('click', function () {
      if (!inspectState.buffer || !Optimize) return;
      setTab('metadata');
      runMetadata(inspectState.file, inspectState.buffer);
    });
    if (dom.inspectToCompressBtn) dom.inspectToCompressBtn.addEventListener('click', function () {
      if (!inspectState.buffer || !Optimize) return;
      setTab('compress');
      loadCompress(inspectState.file, inspectState.buffer);
    });

    if (dom.inspectToUnlockBtn) dom.inspectToUnlockBtn.addEventListener('click', function () {
      var file = inspectState.pendingFile;
      setTab('unlock');
      if (file) handleFile(file);
    });
    if (dom.inspectStripExtlinks) dom.inspectStripExtlinks.addEventListener('change', function () {
      if (dom.inspectExtlinksRun) dom.inspectExtlinksRun.disabled = !dom.inspectStripExtlinks.checked || !inspectState.buffer;
    });
    if (dom.inspectExtlinksMoreBtn) dom.inspectExtlinksMoreBtn.addEventListener('click', function () {
      inspectState.extPage = (inspectState.extPage || 0) + 1;
      renderInspectExtlinks();
    });
    if (dom.inspectExtlinksCsv) dom.inspectExtlinksCsv.addEventListener('click', inspectExtlinksCsv);
    if (dom.inspectExtlinksRun) dom.inspectExtlinksRun.addEventListener('click', inspectStripExtlinksRun);
    if (dom.mediaToUnlockBtn) dom.mediaToUnlockBtn.addEventListener('click', function () {
      var file = mediaState.pendingFile;
      setTab('unlock');
      if (file) handleFile(file);
    });
    if (dom.metadataToUnlockBtn) dom.metadataToUnlockBtn.addEventListener('click', function () {
      var file = metadataState.pendingFile;
      setTab('unlock');
      if (file) handleFile(file);
    });
    if (dom.compressToUnlockBtn) dom.compressToUnlockBtn.addEventListener('click', function () {
      var file = compressState.pendingFile;
      setTab('unlock');
      if (file) handleFile(file);
    });
  }

  function bindInspect() {
    bindFileDropzone(dom.inspectDropzone, dom.inspectFileInput, handleInspectFile);
    if (dom.inspectResetBtn) {
      dom.inspectResetBtn.addEventListener('click', function () {
        resetInspect();
        showToast('Đã làm mới khu vực soi dung lượng.');
      });
    }
  }

  function bindMedia() {
    bindFileDropzone(dom.mediaDropzone, dom.mediaFileInput, handleMediaFile);
    if (dom.mediaSelectAll) dom.mediaSelectAll.addEventListener('click', function () { setAllMedia(true); });
    if (dom.mediaSelectNone) dom.mediaSelectNone.addEventListener('click', function () { setAllMedia(false); });
    if (dom.mediaDownloadZipBtn) dom.mediaDownloadZipBtn.addEventListener('click', downloadMediaZip);
    if (dom.mediaResetBtn) {
      dom.mediaResetBtn.addEventListener('click', function () {
        resetMedia();
        showToast('Đã làm mới khu vực trích xuất ảnh.');
      });
    }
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
    if (dom.recoveryCopyPassword) dom.recoveryCopyPassword.addEventListener('click', function () {
      if (dom.passwordInput && navigator.clipboard) navigator.clipboard.writeText(dom.passwordInput.value);
    });
    var maxThreads = Math.min(8, navigator.hardwareConcurrency || 4);
    var safeThreads = Math.max(1, Math.min(4, (navigator.hardwareConcurrency || 4) - 1));
    if (dom.recoveryThreads) {
      for (var ti = 1; ti <= maxThreads; ti++) {
        var option = document.createElement('option'); option.value = String(ti); option.textContent = String(ti);
        option.selected = ti === safeThreads; dom.recoveryThreads.appendChild(option);
      }
    }
    if (dom.recoveryFile) dom.recoveryFile.addEventListener('change', function () {
      var file = dom.recoveryFile.files && dom.recoveryFile.files[0]; if (!file) return;
      var reader = new FileReader(); reader.onload = function () {
        var rows = String(reader.result || '').replace(/\r/g, '').split('\n');
        if (rows.length > 100000) setText(dom.recoveryEstimate, 'Tệp có hơn 100.000 dòng; danh sách đã được giới hạn.');
        dom.recoveryWordlist.value = Array.from(new Set(rows.slice(0, 100000))).join('\n');
      }; reader.readAsText(file, 'UTF-8');
    });
    if (dom.recoveryRunWordlist) dom.recoveryRunWordlist.addEventListener('click', function () {
      var list = cleanCandidates(dom.recoveryWordlist.value, { capital: dom.recoveryCapital.checked, suffix: dom.recoverySuffix.checked, diacritics: dom.recoveryDiacritics.checked });
      if (!list.length) { setText(dom.recoveryEstimate, 'Hãy nhập danh sách gợi ý.'); return; }
      beginRecovery(list, list.length);
    });
    if (dom.recoveryMask) dom.recoveryMask.addEventListener('input', function () {
      try {
        var spec = maskSpec(dom.recoveryMask.value); setText(dom.recoveryEstimate, 'Ước tính: ' + spec.total.toLocaleString() + ' tổ hợp.');
        dom.recoveryEstimate.classList.toggle('recovery-warning', spec.total > 50000);
        if (spec.total > 50000) setText(dom.recoveryEstimate, 'Ước tính sẽ chạy rất lâu trên trình duyệt — khuyến nghị dùng nút Xuất hash cho hashcat trên GPU (' + spec.total.toLocaleString() + ' tổ hợp).');
      } catch (err) { setText(dom.recoveryEstimate, err.message); }
    });
    if (dom.recoveryMask4) dom.recoveryMask4.addEventListener('click', function () { dom.recoveryMask.value = '?d?d?d?d'; dom.recoveryMask.dispatchEvent(new Event('input')); });
    if (dom.recoveryMask6) dom.recoveryMask6.addEventListener('click', function () { dom.recoveryMask.value = '?d?d?d?d?d?d'; dom.recoveryMask.dispatchEvent(new Event('input')); });
    if (dom.recoveryRunMask) dom.recoveryRunMask.addEventListener('click', function () {
      try {
        var spec = maskSpec(dom.recoveryMask.value), digits = spec.slots.map(function () { return 0; });
        var provider = { total: spec.total, nextBatch: function (size) {
          var out = [];
          while (out.length < size && out.length < spec.total) {
            var value = '';
            for (var p = 0; p < spec.slots.length; p++) value += spec.slots[p].charAt(digits[p]);
            out.push(value);
            for (var q = digits.length - 1; q >= 0; q--) {
              digits[q]++;
              if (digits[q] < spec.slots[q].length) break;
              digits[q] = 0;
            }
          }
          return out;
        } };
        beginRecovery(provider, spec.total);
      } catch (err) { setText(dom.recoveryEstimate, err.message); }
    });
    if (dom.recoveryStop) dom.recoveryStop.addEventListener('click', recoveryStop);
    if (dom.recoveryReset) dom.recoveryReset.addEventListener('click', function () {
      recoveryStop(); dom.recoveryWordlist.value = ''; dom.recoveryMask.value = ''; dom.recoveryHash.value = '';
      dom.recoveryEstimate.textContent = ''; dom.recoveryStatus.textContent = ''; dom.recoveryProgress.value = 0;
      dom.recoveryCapital.checked = false; dom.recoverySuffix.checked = false; dom.recoveryDiacritics.checked = false;
    });
    if (dom.recoveryCopyHash) dom.recoveryCopyHash.addEventListener('click', function () { if (dom.recoveryHash.value) navigator.clipboard.writeText(dom.recoveryHash.value); });
    if (dom.recoveryDownloadHash) dom.recoveryDownloadHash.addEventListener('click', function () {
      var blob = new Blob([dom.recoveryHash.value + '\n'], { type: 'text/plain;charset=us-ascii' });
      var url = URL.createObjectURL(blob), a = document.createElement('a'); a.href = url; a.download = 'hash.txt'; a.click(); URL.revokeObjectURL(url);
    });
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
    bindTabs();
    bindInspect();
    bindMedia();
    bindMetadata();
    bindCompress();
    bindVn();
    bindRepair();
    bindSanitize();
    bindDiff();
    bindMerge();
    bindBatchTab();
    setTab('unlock');
    updateUnlockState();
    registerServiceWorker();
    if ('launchQueue' in window && typeof window.launchQueue.setConsumer === 'function') {
      window.launchQueue.setConsumer(async function (launchParams) {
        try {
          var handles = launchParams && launchParams.files;
          if (!handles || !handles.length) return;
          var files = [];
          for (var i = 0; i < handles.length; i++) files.push(await handles[i].getFile());
          setTab('unlock');
          if (batch.mode === 'batch' && files.length > 1) addBatchFiles(files);
          else handleFile(files[0]);
        } catch (err) { showToast('Không thể nạp file được mở từ hệ thống.', true); }
      });
    }
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})();
