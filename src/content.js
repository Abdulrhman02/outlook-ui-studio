/**
 * Outlook UI Studio — Content Script
 * Runs on Outlook Web (outlook.live.com, outlook.office.com, outlook.office365.com, outlook.cloud.microsoft).
 * Applies visual CSS toggles, dynamic DOM classification, interactive element picker,
 * and an optional floating quick-control pill inside an isolated Shadow DOM.
 */
(function () {
  'use strict';

  const { STORAGE_KEY, DEFAULT_SETTINGS, mergeSettings } = window.OutlookUIStudioDefaults;
  const { classifyOutlookRegions, generateResilientSelector, describeElement } =
    window.OutlookUIStudioClassifier;

  let currentSettings = mergeSettings(DEFAULT_SETTINGS);
  let detectedRegions = {};
  let customStyleEl = null;
  let classifyTimer = null;
  let pickerState = null;
  let pillHost = null;
  let pillShadow = null;
  let pillExpanded = false;

  // =========================================================================
  // 1. Apply Settings to <html> Attributes & Custom Selector Stylesheet
  // =========================================================================

  function ensureCustomStyleEl() {
    if (customStyleEl && customStyleEl.isConnected) return customStyleEl;
    customStyleEl = document.createElement('style');
    customStyleEl.id = 'oui-custom-hidden-style';
    customStyleEl.setAttribute('data-oui-ui', 'true');
    (document.head || document.documentElement).appendChild(customStyleEl);
    return customStyleEl;
  }

  function applyCustomHiddenRules(settings) {
    const styleEl = ensureCustomStyleEl();
    if (!settings.enabled || !settings.customHidden || settings.customHidden.length === 0) {
      styleEl.textContent = '';
      return;
    }

    const lines = settings.customHidden
      .map((item) => {
        if (!item || !item.selector) return '';
        // Guard against invalid selector syntax breaking other rules
        try {
          document.querySelector(item.selector);
        } catch {
          return '';
        }
        return `${item.selector} { display: none !important; }`;
      })
      .filter(Boolean);

    styleEl.textContent = lines.join('\n');
  }

  function applySettingsToDocument(settings) {
    const html = document.documentElement;
    if (!html) return;

    html.setAttribute('data-oui-enabled', String(Boolean(settings.enabled)));

    // Hide toggles
    const hideMap = settings.hide || {};
    for (const [key, val] of Object.entries(hideMap)) {
      html.setAttribute(`data-oui-hide-${key}`, String(Boolean(val)));
    }

    // Polish controls
    const polish = settings.polish || {};
    html.setAttribute('data-oui-compact', String(Boolean(polish.compactDensity)));
    html.setAttribute('data-oui-soft-corners', String(Boolean(polish.softCorners)));
    html.setAttribute('data-oui-dim-sidebar', String(Boolean(polish.dimSidebar)));

    const scale = Number(polish.fontScale) || 100;
    if (scale !== 100) {
      html.setAttribute('data-oui-font-scale', 'custom');
      html.style.setProperty('--oui-font-scale', String(scale / 100));
    } else {
      html.removeAttribute('data-oui-font-scale');
      html.style.removeProperty('--oui-font-scale');
    }

    const folderWidth = Number(polish.folderPaneWidth) || 0;
    if (folderWidth >= 140 && folderWidth <= 420) {
      html.setAttribute('data-oui-folder-width', 'custom');
      html.style.setProperty('--oui-folder-width', `${folderWidth}px`);
    } else {
      html.removeAttribute('data-oui-folder-width');
      html.style.removeProperty('--oui-folder-width');
    }

    applyCustomHiddenRules(settings);
    syncFloatingPill();
  }

  function saveSettings(nextSettings) {
    currentSettings = mergeSettings(nextSettings);
    applySettingsToDocument(currentSettings);
    chrome.storage.sync.set({ [STORAGE_KEY]: currentSettings });
  }

  // =========================================================================
  // 2. DOM Region Classification & MutationObserver
  // =========================================================================

  function runClassification() {
    if (!document.body) return;
    try {
      detectedRegions = classifyOutlookRegions(document, window);
    } catch {
      // Never break Outlook if a transient DOM node throws
    }
  }

  function scheduleClassification(delayMs = 200) {
    if (classifyTimer) clearTimeout(classifyTimer);
    classifyTimer = setTimeout(() => {
      classifyTimer = null;
      runClassification();
    }, delayMs);
  }

  function startObserver() {
    if (!document.body) return;
    runClassification();

    const observer = new MutationObserver((mutations) => {
      for (const m of mutations) {
        if (m.target && m.target.closest && m.target.closest('[data-oui-ui="true"]')) {
          continue;
        }
        if (m.addedNodes && m.addedNodes.length > 0) {
          scheduleClassification(250);
          return;
        }
      }
    });

    observer.observe(document.body, {
      childList: true,
      subtree: true
    });

    window.addEventListener('resize', () => scheduleClassification(300), { passive: true });
  }

  // =========================================================================
  // 3. Interactive Element Picker ("Click Anything to Hide")
  // =========================================================================

  function stopPicker() {
    if (!pickerState) return;
    document.removeEventListener('mousemove', pickerState.onMove, true);
    document.removeEventListener('click', pickerState.onClick, true);
    document.removeEventListener('keydown', pickerState.onKeyDown, true);
    if (pickerState.host && pickerState.host.parentNode) {
      pickerState.host.parentNode.removeChild(pickerState.host);
    }
    pickerState = null;
    syncFloatingPill();
  }

  function startPicker() {
    if (pickerState) {
      stopPicker();
      return;
    }
    if (!document.body) return;

    const host = document.createElement('div');
    host.setAttribute('data-oui-ui', 'true');
    host.style.cssText =
      'position:fixed;inset:0;z-index:2147483646;pointer-events:none;font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,sans-serif;';
    const shadow = host.attachShadow({ mode: 'open' });

    shadow.innerHTML = `
      <style>
        .highlight {
          position: fixed;
          border: 2px solid #0078d4;
          background: rgba(0, 120, 212, 0.16);
          border-radius: 4px;
          box-shadow: 0 0 0 1px rgba(255,255,255,0.85);
          pointer-events: none;
          transition: all 60ms ease-out;
          display: none;
        }
        .tooltip {
          position: fixed;
          background: #1b1a19;
          color: #ffffff;
          font-size: 12px;
          line-height: 1.3;
          padding: 5px 9px;
          border-radius: 6px;
          box-shadow: 0 4px 14px rgba(0,0,0,0.28);
          pointer-events: none;
          white-space: nowrap;
          max-width: 340px;
          overflow: hidden;
          text-overflow: ellipsis;
          display: none;
        }
        .hud {
          position: fixed;
          top: 12px;
          left: 50%;
          transform: translateX(-50%);
          background: #1b1a19;
          color: #ffffff;
          padding: 8px 14px;
          border-radius: 999px;
          font-size: 12.5px;
          display: flex;
          align-items: center;
          gap: 10px;
          box-shadow: 0 6px 22px rgba(0,0,0,0.32);
          pointer-events: auto;
        }
        .hud kbd {
          background: rgba(255,255,255,0.16);
          border-radius: 4px;
          padding: 1px 5px;
          font-family: inherit;
          font-size: 11px;
        }
        .hud button {
          background: rgba(255,255,255,0.15);
          color: #fff;
          border: none;
          border-radius: 999px;
          padding: 3px 10px;
          cursor: pointer;
          font-size: 12px;
        }
        .hud button:hover {
          background: rgba(255,255,255,0.28);
        }
      </style>
      <div class="highlight" id="hl"></div>
      <div class="tooltip" id="tip"></div>
      <div class="hud">
        <span><strong>Pick to hide</strong> &bull; Click element &bull; <kbd>&uarr;</kbd>/<kbd>&darr;</kbd> expand/shrink &bull; <kbd>Esc</kbd> cancel</span>
        <button id="cancelBtn" type="button">Cancel</button>
      </div>
    `;

    document.body.appendChild(host);

    const hl = shadow.getElementById('hl');
    const tip = shadow.getElementById('tip');
    const cancelBtn = shadow.getElementById('cancelBtn');
    cancelBtn.addEventListener('click', (e) => {
      e.preventDefault();
      e.stopPropagation();
      stopPicker();
    });

    let currentTarget = null;
    let historyStack = [];

    function updateHighlight(target) {
      if (
        !target ||
        target === document.body ||
        target === document.documentElement ||
        (target.closest && target.closest('[data-oui-ui="true"]'))
      ) {
        hl.style.display = 'none';
        tip.style.display = 'none';
        currentTarget = null;
        return;
      }

      currentTarget = target;
      const r = target.getBoundingClientRect();
      hl.style.display = 'block';
      hl.style.top = `${r.top}px`;
      hl.style.left = `${r.left}px`;
      hl.style.width = `${Math.max(0, r.width)}px`;
      hl.style.height = `${Math.max(0, r.height)}px`;

      const desc = describeElement(target);
      tip.textContent = `${desc} (${Math.round(r.width)}x${Math.round(r.height)})`;
      tip.style.display = 'block';
      const tipTop = r.top > 36 ? r.top - 30 : Math.min(window.innerHeight - 34, r.bottom + 8);
      const tipLeft = Math.max(8, Math.min(window.innerWidth - 260, r.left));
      tip.style.top = `${tipTop}px`;
      tip.style.left = `${tipLeft}px`;
    }

    function onMove(e) {
      const el = document.elementFromPoint(e.clientX, e.clientY);
      if (el && el !== currentTarget) {
        historyStack = [];
        updateHighlight(el);
      }
    }

    function onKeyDown(e) {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        stopPicker();
        return;
      }
      if (e.key === 'ArrowUp' && currentTarget && currentTarget.parentElement) {
        const parent = currentTarget.parentElement;
        if (parent !== document.body && parent !== document.documentElement) {
          e.preventDefault();
          e.stopPropagation();
          historyStack.push(currentTarget);
          updateHighlight(parent);
        }
        return;
      }
      if (e.key === 'ArrowDown' && historyStack.length > 0) {
        e.preventDefault();
        e.stopPropagation();
        const prev = historyStack.pop();
        updateHighlight(prev);
      }
    }

    function onClick(e) {
      // Allow clicking the HUD Cancel button
      if (e.composedPath && e.composedPath().includes(host)) return;
      e.preventDefault();
      e.stopPropagation();
      e.stopImmediatePropagation();

      if (!currentTarget) {
        stopPicker();
        return;
      }

      const selector = generateResilientSelector(currentTarget, document);
      if (selector) {
        const label = describeElement(currentTarget);
        const alreadyExists = currentSettings.customHidden.some((x) => x.selector === selector);
        if (!alreadyExists) {
          const next = mergeSettings(currentSettings);
          next.enabled = true;
          next.customHidden.push({
            id: `${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
            selector,
            label
          });
          saveSettings(next);
        }
      }
      stopPicker();
    }

    document.addEventListener('mousemove', onMove, true);
    document.addEventListener('click', onClick, true);
    document.addEventListener('keydown', onKeyDown, true);

    pickerState = { host, onMove, onClick, onKeyDown };
    syncFloatingPill();
  }

  // =========================================================================
  // 4. Floating Quick-Control Pill (Shadow DOM)
  // =========================================================================

  function ensureFloatingPill() {
    if (pillHost && pillHost.isConnected) return;
    if (!document.body) return;

    pillHost = document.createElement('div');
    pillHost.setAttribute('data-oui-ui', 'true');
    pillHost.style.cssText = 'position:fixed;bottom:14px;right:14px;z-index:2147483645;';
    pillShadow = pillHost.attachShadow({ mode: 'open' });

    pillShadow.innerHTML = `
      <style>
        :host {
          font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
        }
        .fab {
          width: 34px;
          height: 34px;
          border-radius: 999px;
          border: 1px solid rgba(0, 120, 212, 0.35);
          background: rgba(255, 255, 255, 0.92);
          color: #0078d4;
          box-shadow: 0 3px 12px rgba(0, 0, 0, 0.16);
          cursor: pointer;
          display: flex;
          align-items: center;
          justify-content: center;
          opacity: 0.55;
          transition: opacity 0.16s ease, transform 0.16s ease, background 0.16s ease;
          padding: 0;
        }
        .fab:hover, .fab.open {
          opacity: 1;
          transform: translateY(-1px);
          background: #0078d4;
          color: #fff;
        }
        .fab.paused {
          color: #605e5c;
          border-color: rgba(96, 94, 92, 0.3);
        }
        .panel {
          position: absolute;
          bottom: 42px;
          right: 0;
          width: 224px;
          background: #ffffff;
          color: #201f1e;
          border: 1px solid rgba(0,0,0,0.1);
          border-radius: 12px;
          box-shadow: 0 10px 30px rgba(0,0,0,0.18);
          padding: 10px;
          display: none;
          font-size: 12.5px;
        }
        .panel.open {
          display: block;
        }
        .head {
          display: flex;
          align-items: center;
          justify-content: space-between;
          margin-bottom: 8px;
          padding-bottom: 6px;
          border-bottom: 1px solid #edebe9;
        }
        .title {
          font-weight: 600;
          font-size: 12.5px;
          color: #0078d4;
        }
        .row {
          display: flex;
          align-items: center;
          justify-content: space-between;
          padding: 4px 2px;
          cursor: pointer;
          user-select: none;
        }
        .row:hover {
          background: #f3f2f1;
          border-radius: 6px;
        }
        .row input[type="checkbox"] {
          accent-color: #0078d4;
          cursor: pointer;
        }
        .actions {
          display: flex;
          gap: 6px;
          margin-top: 8px;
          padding-top: 8px;
          border-top: 1px solid #edebe9;
        }
        .btn {
          flex: 1;
          border: 1px solid #d2d0ce;
          background: #faf9f8;
          color: #201f1e;
          border-radius: 6px;
          padding: 5px 8px;
          font-size: 11.5px;
          font-weight: 500;
          cursor: pointer;
        }
        .btn:hover {
          background: #edebe9;
        }
        .btn.primary {
          background: #0078d4;
          border-color: #0078d4;
          color: #fff;
        }
        .btn.primary:hover {
          background: #106ebe;
        }
      </style>
      <div class="panel" id="panel">
        <div class="head">
          <span class="title">Outlook UI Studio</span>
          <label style="display:flex;align-items:center;gap:4px;font-size:11px;cursor:pointer;">
            <input type="checkbox" id="masterToggle" />
            Active
          </label>
        </div>
        <label class="row"><span>Hide Top Bar</span><input type="checkbox" data-hide="topBar" /></label>
        <label class="row"><span>Hide Left App Rail</span><input type="checkbox" data-hide="leftAppRail" /></label>
        <label class="row"><span>Hide Ribbon</span><input type="checkbox" data-hide="ribbon" /></label>
        <label class="row"><span>Hide Folder Sidebar</span><input type="checkbox" data-hide="folderPane" /></label>
        <label class="row"><span>Hide Ads &amp; Upsells</span><input type="checkbox" data-hide="adsAndPromos" /></label>
        <div class="actions">
          <button class="btn primary" id="pickBtn" type="button">Pick Element</button>
          <button class="btn" id="hidePillBtn" type="button" title="Re-enable anytime from the toolbar icon">Hide</button>
        </div>
      </div>
      <button class="fab" id="fab" type="button" title="Outlook UI Studio — Quick Controls (Alt+Shift+O to toggle)">
        <svg width="16" height="16" viewBox="0 0 16 16" fill="none" aria-hidden="true">
          <rect x="1.5" y="2" width="13" height="2.6" rx="1" fill="currentColor" opacity="0.45"/>
          <rect x="1.5" y="6" width="3.2" height="8" rx="1" fill="currentColor" opacity="0.45"/>
          <rect x="6" y="6" width="8.5" height="8" rx="1.2" fill="currentColor"/>
        </svg>
      </button>
    `;

    document.body.appendChild(pillHost);

    const fab = pillShadow.getElementById('fab');
    const panel = pillShadow.getElementById('panel');
    const masterToggle = pillShadow.getElementById('masterToggle');
    const pickBtn = pillShadow.getElementById('pickBtn');
    const hidePillBtn = pillShadow.getElementById('hidePillBtn');

    fab.addEventListener('click', (e) => {
      e.stopPropagation();
      pillExpanded = !pillExpanded;
      panel.classList.toggle('open', pillExpanded);
      fab.classList.toggle('open', pillExpanded);
    });

    document.addEventListener('click', (e) => {
      if (!pillExpanded) return;
      if (e.composedPath && e.composedPath().includes(pillHost)) return;
      pillExpanded = false;
      panel.classList.remove('open');
      fab.classList.remove('open');
    });

    masterToggle.addEventListener('change', () => {
      const next = mergeSettings(currentSettings);
      next.enabled = masterToggle.checked;
      saveSettings(next);
    });

    pillShadow.querySelectorAll('input[data-hide]').forEach((input) => {
      input.addEventListener('change', () => {
        const key = input.getAttribute('data-hide');
        const next = mergeSettings(currentSettings);
        next.enabled = true;
        next.hide[key] = input.checked;
        saveSettings(next);
      });
    });

    pickBtn.addEventListener('click', () => {
      pillExpanded = false;
      panel.classList.remove('open');
      fab.classList.remove('open');
      startPicker();
    });

    hidePillBtn.addEventListener('click', () => {
      pillExpanded = false;
      const next = mergeSettings(currentSettings);
      next.ui.showFloatingPill = false;
      saveSettings(next);
    });
  }

  function syncFloatingPill() {
    const shouldShow = Boolean(currentSettings.ui && currentSettings.ui.showFloatingPill);
    if (!shouldShow) {
      if (pillHost && pillHost.parentNode) {
        pillHost.parentNode.removeChild(pillHost);
      }
      pillHost = null;
      pillShadow = null;
      pillExpanded = false;
      return;
    }

    if (!document.body) return;
    ensureFloatingPill();
    if (!pillShadow) return;

    const fab = pillShadow.getElementById('fab');
    const masterToggle = pillShadow.getElementById('masterToggle');
    fab.classList.toggle('paused', !currentSettings.enabled);
    masterToggle.checked = Boolean(currentSettings.enabled);

    pillShadow.querySelectorAll('input[data-hide]').forEach((input) => {
      const key = input.getAttribute('data-hide');
      input.checked = Boolean(currentSettings.hide[key]);
    });
  }

  // =========================================================================
  // 5. Keyboard Shortcuts & Messaging with Popup
  // =========================================================================

  document.addEventListener('keydown', (e) => {
    if (e.altKey && e.shiftKey && (e.key === 'P' || e.key === 'p')) {
      e.preventDefault();
      startPicker();
    } else if (e.altKey && e.shiftKey && (e.key === 'O' || e.key === 'o')) {
      e.preventDefault();
      const next = mergeSettings(currentSettings);
      next.enabled = !next.enabled;
      saveSettings(next);
    }
  });

  chrome.runtime.onMessage.addListener((msg, _sender, sendResponse) => {
    if (!msg || !msg.type) return;

    if (msg.type === 'GET_STATUS') {
      runClassification();
      sendResponse({
        ok: true,
        url: location.href,
        detectedRegions,
        pickerActive: Boolean(pickerState)
      });
      return true;
    }

    if (msg.type === 'START_PICKER') {
      startPicker();
      sendResponse({ ok: true, pickerActive: Boolean(pickerState) });
      return true;
    }

    if (msg.type === 'STOP_PICKER') {
      stopPicker();
      sendResponse({ ok: true, pickerActive: false });
      return true;
    }

    if (msg.type === 'RESCAN') {
      runClassification();
      sendResponse({ ok: true, detectedRegions });
      return true;
    }
  });

  chrome.storage.onChanged.addListener((changes, area) => {
    if (area !== 'sync' || !changes[STORAGE_KEY]) return;
    currentSettings = mergeSettings(changes[STORAGE_KEY].newValue);
    applySettingsToDocument(currentSettings);
  });

  // =========================================================================
  // 6. Boot Sequence (at document_start for minimal layout flash)
  // =========================================================================

  chrome.storage.sync.get(STORAGE_KEY, (data) => {
    currentSettings = mergeSettings(data ? data[STORAGE_KEY] : null);
    applySettingsToDocument(currentSettings);
  });

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', () => {
      applySettingsToDocument(currentSettings);
      startObserver();
      syncFloatingPill();
    });
  } else {
    applySettingsToDocument(currentSettings);
    startObserver();
    syncFloatingPill();
  }

  window.addEventListener('load', () => {
    scheduleClassification(300);
    scheduleClassification(1500);
  });
})();
