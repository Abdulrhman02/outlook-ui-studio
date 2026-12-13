/**
 * Outlook UI Studio — Popup Controller
 */
(function () {
  'use strict';

  const { STORAGE_KEY, REGIONS, DEFAULT_SETTINGS, PRESETS, mergeSettings } =
    window.OutlookUIStudioDefaults;

  let settings = mergeSettings(DEFAULT_SETTINGS);
  let activeTabId = null;
  let isOutlookTab = false;
  let detectedRegions = {};

  const appEl = document.querySelector('.app');
  const statusText = document.getElementById('statusText');
  const masterToggle = document.getElementById('masterToggle');
  const presetGrid = document.getElementById('presetGrid');
  const regionsContainer = document.getElementById('regionsContainer');
  const customCountBadge = document.getElementById('customCountBadge');
  const customList = document.getElementById('customList');
  const clearCustomBtn = document.getElementById('clearCustomBtn');
  const startPickerBtn = document.getElementById('startPickerBtn');
  const resetBtn = document.getElementById('resetBtn');

  const polishCompact = document.getElementById('polishCompact');
  const polishSoftCorners = document.getElementById('polishSoftCorners');
  const polishDimSidebar = document.getElementById('polishDimSidebar');
  const uiFloatingPill = document.getElementById('uiFloatingPill');
  const folderWidthRange = document.getElementById('folderWidthRange');
  const folderWidthVal = document.getElementById('folderWidthVal');
  const fontScaleRange = document.getElementById('fontScaleRange');
  const fontScaleVal = document.getElementById('fontScaleVal');

  function persist(next) {
    settings = mergeSettings(next);
    chrome.storage.sync.set({ [STORAGE_KEY]: settings });
    render();
  }

  function isPresetActive(presetKey) {
    const preset = PRESETS[presetKey];
    if (!preset) return false;
    for (const [k, v] of Object.entries(preset.hide)) {
      if (Boolean(settings.hide[k]) !== Boolean(v)) return false;
    }
    return true;
  }

  function buildPresets() {
    presetGrid.innerHTML = '';
    for (const [key, preset] of Object.entries(PRESETS)) {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'preset-btn';
      btn.dataset.preset = key;
      btn.textContent = preset.name;
      btn.title = preset.description;
      btn.addEventListener('click', () => {
        const next = mergeSettings(settings);
        next.enabled = true;
        next.hide = Object.assign({}, preset.hide);
        next.polish = Object.assign({}, next.polish, preset.polish);
        persist(next);
      });
      presetGrid.appendChild(btn);
    }
  }

  function buildRegions() {
    const groups = [
      { id: 'chrome', title: 'Bars & Navigation Chrome' },
      { id: 'panes', title: 'Workspace Panes' },
      { id: 'clutter', title: 'Clutter & Extras' }
    ];

    regionsContainer.innerHTML = '';
    for (const group of groups) {
      const heading = document.createElement('div');
      heading.className = 'group-title';
      heading.textContent = group.title;
      regionsContainer.appendChild(heading);

      const items = REGIONS.filter((r) => r.group === group.id);
      for (const region of items) {
        const label = document.createElement('label');
        label.className = 'toggle-row';

        const info = document.createElement('div');
        info.className = 'row-info';

        const title = document.createElement('span');
        title.className = 'row-title';
        title.textContent = region.label;

        const dot = document.createElement('span');
        dot.className = 'detected-dot';
        dot.dataset.regionDot = region.id;
        dot.title = 'Detected on this Outlook tab';
        dot.hidden = true;
        title.appendChild(dot);

        const desc = document.createElement('span');
        desc.className = 'row-desc';
        desc.textContent = region.description;

        info.appendChild(title);
        info.appendChild(desc);

        const sw = document.createElement('span');
        sw.className = 'switch small';

        const input = document.createElement('input');
        input.type = 'checkbox';
        input.dataset.hideKey = region.id;
        input.addEventListener('change', () => {
          const next = mergeSettings(settings);
          next.enabled = true;
          next.hide[region.id] = input.checked;
          persist(next);
        });

        const slider = document.createElement('span');
        slider.className = 'slider';

        sw.appendChild(input);
        sw.appendChild(slider);

        label.appendChild(info);
        label.appendChild(sw);
        regionsContainer.appendChild(label);
      }
    }
  }

  function renderCustomList() {
    const list = settings.customHidden || [];
    customCountBadge.textContent = String(list.length);
    customCountBadge.hidden = list.length === 0;
    clearCustomBtn.hidden = list.length === 0;

    customList.innerHTML = '';
    if (list.length === 0) {
      const empty = document.createElement('div');
      empty.className = 'custom-empty';
      empty.textContent = 'No custom elements hidden yet. Click "Pick Element on Page" above.';
      customList.appendChild(empty);
      return;
    }

    for (const item of list) {
      const row = document.createElement('div');
      row.className = 'custom-item';

      const meta = document.createElement('div');
      meta.className = 'custom-item-meta';

      const lbl = document.createElement('div');
      lbl.className = 'custom-item-label';
      lbl.textContent = item.label || 'Custom Element';

      const sel = document.createElement('div');
      sel.className = 'custom-item-sel';
      sel.textContent = item.selector;
      sel.title = item.selector;

      meta.appendChild(lbl);
      meta.appendChild(sel);

      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'restore-btn';
      btn.textContent = 'Restore';
      btn.addEventListener('click', () => {
        const next = mergeSettings(settings);
        next.customHidden = next.customHidden.filter((x) => x.id !== item.id);
        persist(next);
      });

      row.appendChild(meta);
      row.appendChild(btn);
      customList.appendChild(row);
    }
  }

  function render() {
    masterToggle.checked = Boolean(settings.enabled);
    appEl.classList.toggle('disabled', !settings.enabled);

    // Preset highlight
    presetGrid.querySelectorAll('.preset-btn').forEach((btn) => {
      btn.classList.toggle('active', settings.enabled && isPresetActive(btn.dataset.preset));
    });

    // Region toggles + live detection dots
    regionsContainer.querySelectorAll('input[data-hide-key]').forEach((input) => {
      const key = input.dataset.hideKey;
      input.checked = Boolean(settings.hide[key]);
    });
    regionsContainer.querySelectorAll('[data-region-dot]').forEach((dot) => {
      const key = dot.dataset.regionDot;
      dot.hidden = !(isOutlookTab && detectedRegions[key] > 0);
    });

    // Polish controls
    polishCompact.checked = Boolean(settings.polish.compactDensity);
    polishSoftCorners.checked = Boolean(settings.polish.softCorners);
    polishDimSidebar.checked = Boolean(settings.polish.dimSidebar);
    uiFloatingPill.checked = Boolean(settings.ui.showFloatingPill);

    const fw = Number(settings.polish.folderPaneWidth) || 0;
    folderWidthRange.value = String(fw >= 160 ? fw : 150);
    folderWidthVal.textContent = fw >= 160 ? `${fw}px` : 'Default';

    const scale = Number(settings.polish.fontScale) || 100;
    fontScaleRange.value = String(scale);
    fontScaleVal.textContent = `${scale}%`;

    startPickerBtn.disabled = !isOutlookTab;
    startPickerBtn.textContent = isOutlookTab
      ? 'Pick Element on Page'
      : 'Open Outlook Web to Pick Elements';

    renderCustomList();
  }

  function wireEvents() {
    masterToggle.addEventListener('change', () => {
      const next = mergeSettings(settings);
      next.enabled = masterToggle.checked;
      persist(next);
    });

    // Tabs
    document.querySelectorAll('.tab').forEach((tab) => {
      tab.addEventListener('click', () => {
        const target = tab.dataset.tab;
        document.querySelectorAll('.tab').forEach((t) => {
          const active = t === tab;
          t.classList.toggle('active', active);
          t.setAttribute('aria-selected', String(active));
        });
        document.querySelectorAll('.tab-panel').forEach((panel) => {
          const active = panel.id === `panel-${target}`;
          panel.classList.toggle('active', active);
          panel.hidden = !active;
        });
      });
    });

    // Polish switches
    polishCompact.addEventListener('change', () => {
      const next = mergeSettings(settings);
      next.enabled = true;
      next.polish.compactDensity = polishCompact.checked;
      persist(next);
    });

    polishSoftCorners.addEventListener('change', () => {
      const next = mergeSettings(settings);
      next.enabled = true;
      next.polish.softCorners = polishSoftCorners.checked;
      persist(next);
    });

    polishDimSidebar.addEventListener('change', () => {
      const next = mergeSettings(settings);
      next.enabled = true;
      next.polish.dimSidebar = polishDimSidebar.checked;
      persist(next);
    });

    uiFloatingPill.addEventListener('change', () => {
      const next = mergeSettings(settings);
      next.ui.showFloatingPill = uiFloatingPill.checked;
      persist(next);
    });

    folderWidthRange.addEventListener('input', () => {
      const raw = Number(folderWidthRange.value);
      const val = raw <= 150 ? 0 : raw;
      const next = mergeSettings(settings);
      next.enabled = true;
      next.polish.folderPaneWidth = val;
      persist(next);
    });

    fontScaleRange.addEventListener('input', () => {
      const next = mergeSettings(settings);
      next.enabled = true;
      next.polish.fontScale = Number(fontScaleRange.value);
      persist(next);
    });

    startPickerBtn.addEventListener('click', () => {
      if (!activeTabId || !isOutlookTab) return;
      chrome.tabs.sendMessage(activeTabId, { type: 'START_PICKER' }, () => {
        window.close();
      });
    });

    clearCustomBtn.addEventListener('click', () => {
      const next = mergeSettings(settings);
      next.customHidden = [];
      persist(next);
    });

    resetBtn.addEventListener('click', () => {
      persist(mergeSettings(DEFAULT_SETTINGS));
    });
  }

  function probeActiveTab() {
    chrome.tabs.query({ active: true, currentWindow: true }, (tabs) => {
      const tab = tabs && tabs[0];
      if (!tab || !tab.id) {
        statusText.textContent = 'Open Outlook Web to customize live';
        render();
        return;
      }

      activeTabId = tab.id;
      chrome.tabs.sendMessage(tab.id, { type: 'GET_STATUS' }, (resp) => {
        if (chrome.runtime.lastError || !resp || !resp.ok) {
          isOutlookTab = false;
          statusText.textContent = 'Open outlook.live.com / office.com';
          statusText.classList.remove('connected');
          render();
          return;
        }

        isOutlookTab = true;
        detectedRegions = resp.detectedRegions || {};
        const count = Object.values(detectedRegions).filter((n) => n > 0).length;
        statusText.textContent = `Connected · ${count} UI regions detected`;
        statusText.classList.add('connected');
        render();
      });
    });
  }

  // Init
  buildPresets();
  buildRegions();
  wireEvents();

  chrome.storage.sync.get(STORAGE_KEY, (data) => {
    settings = mergeSettings(data ? data[STORAGE_KEY] : null);
    render();
    probeActiveTab();
  });
})();
