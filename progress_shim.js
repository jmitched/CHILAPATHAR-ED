window.__EDProgress = (function () {
  'use strict';

  var panel = null;
  var labelEl = null;
  var metaEl = null;
  var fillEl = null;
  var ready = false;
  var visible = false;
  var holdCount = 0;
  var currentText = 'Fetching from Google Drive…';
  var currentPercent = -1;
  var explicitPercent = -1;
  var currentMeta = '0% · estimating…';
  var startedAt = 0;
  var expectedMs = 15000;
  var ticker = null;

  function bridge() {
    return window.AndroidBridge ||
      (window.parent && window.parent.AndroidBridge) ||
      null;
  }

  function nativeCall(names, args) {
    var list = Array.isArray(names) ? names : [names];
    try {
      var b = bridge();
      if (!b) return;
      for (var i = 0; i < list.length; i++) {
        if (typeof b[list[i]] === 'function') {
          b[list[i]].apply(b, args || []);
          return;
        }
      }
    } catch (e) {}
  }

  function formatDuration(ms) {
    var seconds = Math.max(0, Math.ceil((Number(ms) || 0) / 1000));
    if (seconds < 60) return seconds + 's';
    return Math.floor(seconds / 60) + ':' + String(seconds % 60).padStart(2, '0');
  }

  function clamp(value) {
    return Math.max(0, Math.min(100, Number(value) || 0));
  }

  function compute() {
    var elapsed = Math.max(0, Date.now() - startedAt);
    var percent;

    if (explicitPercent >= 0) {
      percent = clamp(explicitPercent);
      if (percent >= 100) {
        currentMeta = '100% · done';
      } else if (percent > 0) {
        var remaining = elapsed * (100 - percent) / percent;
        currentMeta = Math.round(percent) + '% · ~' + formatDuration(remaining) + ' remaining';
      } else {
        currentMeta = '0% · calculating…';
      }
    } else {
      if (elapsed <= expectedMs) {
        percent = Math.min(95, Math.round(elapsed / expectedMs * 95));
        if (percent >= 90) {
          currentMeta = percent + '% · finishing…';
        } else {
          currentMeta = percent + '% · ~' + formatDuration(expectedMs - elapsed) + ' remaining';
        }
      } else {
        // The estimate has been reached but the real fetch may still be
        // running. Keep advancing slowly instead of freezing at 95%.
        var overrun = elapsed - expectedMs;
        percent = Math.min(99.9, 95 + 4.9 * (1 - Math.exp(-overrun / 20000)));
        currentMeta = percent.toFixed(1) + '% · still fetching…';
      }
    }

    currentPercent = percent;
    return percent;
  }

  function applyPercent(percent) {
    if (!fillEl) return;
    fillEl.style.width = clamp(percent) + '%';
    if (panel) {
      panel.classList.toggle('ed-fetch-working',
        !!visible && explicitPercent < 0 && currentPercent >= 95);
    }
  }

  function syncOffset() {
    if (!panel || !document.body) return;
    var root = document.documentElement;
    var header = document.querySelector('header.topbar');
    var progressH = Math.ceil(panel.getBoundingClientRect().height || 44);
    var headerH = header ? Math.ceil(header.getBoundingClientRect().height || 73) : 73;
    document.body.classList.add('ed-progress');
    root.style.setProperty('--ed-progress-h', progressH + 'px');
    root.style.setProperty('--ed-header-h', headerH + 'px');
  }

  function render() {
    if (labelEl) labelEl.textContent = currentText;
    if (metaEl) metaEl.textContent = currentMeta;
    applyPercent(currentPercent);
    nativeCall(['setFetchProgressDetail', 'setFetchProgress'],
      [currentText, Math.round(currentPercent), currentMeta]);
  }

  function tick() {
    if (!visible) return;
    compute();
    render();
  }

  function startTimer() {
    if (ticker !== null) return;
    ticker = setInterval(tick, 1000);
  }

  function stopTimer() {
    if (ticker === null) return;
    clearInterval(ticker);
    ticker = null;
  }

  function ensure() {
    if (ready || !document.body) return ready;

    var style = document.createElement('style');
    style.textContent =
      '#edFetchProgress{position:fixed;top:0;left:0;right:0;z-index:2147483647;' +
      'background:rgba(235,248,253,.98);color:#0b4f6c;padding:7px 12px 8px;' +
      'box-shadow:0 2px 10px rgba(0,0,0,.18);font:600 13px/1.35 system-ui,sans-serif}' +
      '#edFetchProgress .ed-fetch-row{display:flex;justify-content:space-between;' +
      'gap:14px;align-items:baseline}' +
      '#edFetchProgress .ed-fetch-meta{font-size:11px;font-weight:700;color:#39788f;' +
      'white-space:nowrap;font-variant-numeric:tabular-nums}' +
      '#edFetchProgress .ed-fetch-track{height:5px;margin-top:6px;background:#cfe6f0;' +
      'border-radius:3px;overflow:hidden}' +
      '#edFetchProgress .ed-fetch-fill{height:100%;width:0;background:#0b4f6c;' +
      'border-radius:3px;transition:width .35s ease}' +
      '#edFetchProgress.ed-fetch-working .ed-fetch-fill{' +
      'background:linear-gradient(90deg,#0b4f6c 0 60%,#2e9fc4 80%,#0b4f6c 100%);' +
      'background-size:200% 100%;animation:edFetchSlide 1.4s linear infinite}' +
      '@keyframes edFetchSlide{from{background-position:0 0}to{background-position:-200% 0}}' +
      'body.ed-progress .app{padding-top:var(--ed-progress-h,44px)!important}' +
      'body.ed-progress .topbar{top:var(--ed-progress-h,44px)!important}' +
      'body.ed-progress .tabs{top:calc(var(--ed-progress-h,44px) + var(--ed-header-h,73px))!important}';

    if (!document.getElementById('edFetchProgressStyle')) {
      style.id = 'edFetchProgressStyle';
      document.head.appendChild(style);
    }

    panel = document.createElement('div');
    panel.id = 'edFetchProgress';
    panel.style.display = 'none';
    panel.innerHTML =
      '<div class="ed-fetch-row"><span id="edFetchLabel">Fetching from Google Drive…</span>' +
      '<span id="edFetchMeta" class="ed-fetch-meta">0% · estimating…</span></div>' +
      '<div class="ed-fetch-track"><div class="ed-fetch-fill"></div></div>';
    document.body.appendChild(panel);

    labelEl = panel.querySelector('#edFetchLabel');
    metaEl = panel.querySelector('#edFetchMeta');
    fillEl = panel.querySelector('.ed-fetch-fill');
    ready = true;

    if (visible) {
      compute();
      render();
      panel.style.display = 'block';
    }
    return true;
  }

  function mode() {
    var b = bridge();
    try {
      return b && typeof b.getMode === 'function' ? b.getMode() : '';
    } catch (e) {
      return '';
    }
  }

  function show(text, expected) {
    currentText = text || 'Fetching from Google Drive…';
    expectedMs = Math.max(1000, Number(expected) || 15000);
    explicitPercent = -1;
    currentPercent = 0;
    currentMeta = '0% · estimating…';
    startedAt = Date.now();
    visible = true;
    ensure();
    if (panel) panel.style.display = 'block';
    syncOffset();
    compute();
    render();
    nativeCall(['showFetchProgressDetail', 'showFetchProgress'],
      [currentText, currentMeta]);
    startTimer();
  }

  function set(text, percent) {
    if (!visible) {
      show(text, 15000);
    }
    currentText = text || currentText;
    explicitPercent = clamp(percent);
    compute();
    render();
  }

  function hold() {
    holdCount += 1;
  }

  function release() {
    holdCount = Math.max(0, holdCount - 1);
  }

  function hide() {
    if (holdCount > 0) return;
    // Keep the bar on screen instead of fading it away. A completed fetch is
    // shown as a full, stable bar until the next show() replaces it.
    visible = false;
    stopTimer();
    currentText = 'Dashboard ready';
    explicitPercent = 100;
    currentPercent = 100;
    currentMeta = '100% · done';
    ensure();
    if (panel) panel.style.display = 'block';
    render();
    syncOffset();
  }

  function dismiss() {
    visible = false;
    stopTimer();
    if (panel) panel.style.display = 'none';
    if (document.body) document.body.classList.remove('ed-progress');
    document.documentElement.style.removeProperty('--ed-progress-h');
    nativeCall('hideFetchProgress', []);
  }

  window.addEventListener('resize', syncOffset);

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', ensure, { once: true });
  } else {
    ensure();
  }

  return {
    show: show, set: set, hide: hide, dismiss: dismiss,
    hold: hold, release: release, mode: mode
  };
})();
