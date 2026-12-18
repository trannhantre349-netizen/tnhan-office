/* theme-init.js — đặt giao diện trước khi vẽ để tránh nhấp nháy. */
(function () {
  'use strict';
  var KEY = 'tnhan-office-theme';
  try {
    var saved = window.localStorage.getItem(KEY);
    if (saved === 'light' || saved === 'dark') {
      document.documentElement.setAttribute('data-theme', saved);
    }
  } catch (err) {
    /* Trình duyệt chặn localStorage: giữ giao diện theo hệ thống. */
  }
})();
