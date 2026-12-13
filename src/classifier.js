/**
 * Outlook UI Studio — Resilient DOM Region Classifier & Selector Generator.
 *
 * Uses a hybrid strategy:
 *   1. Stable semantic selectors (IDs, data-app-section, ARIA roles/labels)
 *   2. Layout & semantic heuristics (for obfuscated Fluent UI / React trees)
 *
 * Purely tags elements with `data-oui-region="<name>"` so CSS rules handle
 * all visual hiding/polishing non-destructively.
 */
(function (global) {
  'use strict';

  const APP_RAIL_LABELS =
    /^(mail|calendar|people|contacts|to\s*do|tasks|groups|apps|more\s*apps|onedrive|org\s*explorer|bookings|notes|word|excel|powerpoint|teams|yammer|engage)\b/i;

  const FOLDER_LABELS =
    /^(inbox|drafts|sent\s*items|deleted\s*items|junk\s*email|archive|favorites|folders|notes|clutter|scheduled)\b/i;

  const RIBBON_TAB_LABELS = /^(file|home|view|help|insert|format\s*text|options|message)\b/i;

  const TOP_BAR_EXTRA_PATTERNS = [
    /meet\s*now/i,
    /\bteams\b/i,
    /onenote/i,
    /my\s*day/i,
    /\btips\b/i,
    /what'?s\s*new/i,
    /notification/i,
    /\bcopilot\b/i,
    /\bhelp\b/i,
    /chat/i,
    /skype/i,
    /feed/i
  ];

  const TOP_BAR_PROTECTED_PATTERNS = [
    /app\s*launcher/i,
    /account\s*manager/i,
    /\bsettings\b/i,
    /\bsearch\b/i,
    /mainlink_navmenu/i,
    /mainlink_me/i,
    /mainlink_settings/i
  ];

  function isOwnUI(el) {
    return !!(el && el.closest && el.closest('[data-oui-ui="true"]'));
  }

  function safeRect(el) {
    if (!el || typeof el.getBoundingClientRect !== 'function') {
      return { top: 0, left: 0, right: 0, bottom: 0, width: 0, height: 0 };
    }
    return el.getBoundingClientRect();
  }

  function getLabel(el) {
    if (!el || !el.getAttribute) return '';
    return (
      el.getAttribute('aria-label') ||
      el.getAttribute('title') ||
      (el.textContent || '').trim().slice(0, 60)
    ).trim();
  }

  function tagRegion(el, regionName) {
    if (!el || isOwnUI(el)) return false;
    if (el === el.ownerDocument.documentElement || el === el.ownerDocument.body) return false;
    el.setAttribute('data-oui-region', regionName);
    return true;
  }

  function hasLiveRegion(doc, regionName) {
    const existing = doc.querySelector(`[data-oui-region="${regionName}"]`);
    return !!(existing && existing.isConnected);
  }

  function lowestCommonAncestor(elements, stopAt) {
    if (!elements || elements.length === 0) return null;
    let current = elements[0];
    while (current && current !== stopAt) {
      if (elements.every((el) => current.contains(el))) {
        return current;
      }
      current = current.parentElement;
    }
    return null;
  }

  /**
   * Walk up single-child wrappers that have nearly identical dimensions,
   * so collapsing the element cleanly reclaims layout space without empty gaps.
   */
  function unwrapSingleChildWrapper(el, constraints) {
    let curr = el;
    let steps = 0;
    const maxSteps = (constraints && constraints.maxSteps) || 2;
    while (curr && curr.parentElement && steps < maxSteps) {
      const parent = curr.parentElement;
      if (
        parent === curr.ownerDocument.body ||
        parent === curr.ownerDocument.documentElement ||
        parent.id === 'app' ||
        parent.id === 'MainModule'
      ) {
        break;
      }
      if (parent.children.length !== 1) break;
      const pr = safeRect(parent);
      if (constraints && constraints.maxWidth && pr.width > constraints.maxWidth) break;
      if (constraints && constraints.maxHeight && pr.height > constraints.maxHeight) break;
      curr = parent;
      steps++;
    }
    return curr;
  }

  function detectTopBar(doc, vw) {
    const directSelectors = [
      '#O365_NavHeader',
      '[data-app-section="SuiteHeader"]',
      '#HeaderRegion',
      'header[role="banner"]'
    ];
    for (const sel of directSelectors) {
      const el = doc.querySelector(sel);
      if (el && !isOwnUI(el)) {
        tagRegion(el, 'topBar');
        return el;
      }
    }

    // Heuristic: anchor from app launcher or profile button
    const anchor =
      doc.querySelector('#O365_MainLink_NavMenu') ||
      doc.querySelector('#O365_MainLink_Me') ||
      doc.querySelector('[aria-label*="App launcher" i]');
    if (!anchor || isOwnUI(anchor)) return null;

    let best = null;
    let curr = anchor.parentElement;
    while (curr && curr !== doc.body && curr.id !== 'app') {
      const r = safeRect(curr);
      if (r.top <= 12 && r.height >= 32 && r.height <= 84 && r.width >= vw * 0.8) {
        best = curr;
      }
      curr = curr.parentElement;
    }
    if (best) {
      tagRegion(best, 'topBar');
      return best;
    }
    return null;
  }

  function detectLeftAppRail(doc, vh) {
    const directSelectors = [
      '[data-app-section="LeftRail"]',
      '[data-app-section="AppRail"]',
      '[data-app-bar="true"]',
      '#LeftRail'
    ];
    for (const sel of directSelectors) {
      const el = doc.querySelector(sel);
      if (el && !isOwnUI(el)) {
        const wrapped = unwrapSingleChildWrapper(el, { maxWidth: 96, maxSteps: 4 });
        tagRegion(wrapped, 'leftAppRail');
        return wrapped;
      }
    }

    // Heuristic: vertical strip on far left containing Mail, Calendar, People, To Do, Apps...
    const candidates = Array.from(
      doc.querySelectorAll('button, a, [role="button"], [role="tab"]')
    ).filter((el) => {
      if (isOwnUI(el)) return false;
      const label = el.getAttribute('aria-label') || el.getAttribute('title') || '';
      if (!APP_RAIL_LABELS.test(label.trim())) return false;
      const r = safeRect(el);
      return r.width > 0 && r.height > 0 && r.left <= 64 && r.width <= 76;
    });

    if (candidates.length < 2) return null;

    // Require at least 2 distinct app labels so we don't match a single "Mail" logo
    const distinctLabels = new Set(
      candidates.map((el) =>
        (el.getAttribute('aria-label') || el.getAttribute('title') || '')
          .trim()
          .toLowerCase()
          .split(/\s+/)[0]
      )
    );
    if (distinctLabels.size < 2) return null;

    const lca = lowestCommonAncestor(candidates, doc.body);
    if (!lca || lca === doc.body || lca.id === 'app') return null;

    const r = safeRect(lca);
    if (r.left <= 24 && r.width >= 28 && r.width <= 92 && r.height >= Math.min(180, vh * 0.25)) {
      const target = unwrapSingleChildWrapper(lca, { maxWidth: 96, maxSteps: 2 });
      tagRegion(target, 'leftAppRail');
      return target;
    }
    return null;
  }

  function detectRibbonAndTabs(doc, vw) {
    let ribbonEl = null;
    const directSelectors = [
      '[data-app-section="Ribbon"]',
      '[aria-label="Ribbon" i]',
      '#innerRibbonContainer',
      '[data-app-section="CommandBar"]'
    ];
    for (const sel of directSelectors) {
      const el = doc.querySelector(sel);
      if (el && !isOwnUI(el)) {
        ribbonEl = el;
        tagRegion(ribbonEl, 'ribbon');
        break;
      }
    }

    // Detect Ribbon Tab Strip (File / Home / View / Help)
    let tabListEl = null;
    const tabLists = Array.from(doc.querySelectorAll('[role="tablist"], [role="menubar"]'));
    for (const tl of tabLists) {
      if (isOwnUI(tl)) continue;
      const tabs = Array.from(tl.querySelectorAll('[role="tab"], [role="menuitem"], button'));
      const matchedTabs = tabs.filter((t) => RIBBON_TAB_LABELS.test(getLabel(t)));
      if (matchedTabs.length >= 2) {
        const r = safeRect(tl);
        if (r.height === 0 || (r.top <= 140 && r.height <= 56)) {
          tabListEl = tl;
          break;
        }
      }
    }

    // Fallback: M365 Outlook Web often renders File / Home / View / Help as plain buttons
    if (!tabListEl) {
      const topButtons = Array.from(
        doc.querySelectorAll('button, [role="tab"], [role="menuitem"]')
      ).filter((el) => {
        if (isOwnUI(el)) return false;
        const lbl = getLabel(el);
        if (!/^(file|home|view|help)$/i.test(lbl)) return false;
        const r = safeRect(el);
        return r.width > 0 && r.height > 0 && r.top <= 120 && r.height <= 46;
      });

      const distinct = new Set(topButtons.map((b) => getLabel(b).toLowerCase()));
      if (distinct.size >= 2) {
        const lca = lowestCommonAncestor(topButtons, doc.body);
        if (lca && lca !== doc.body && lca.id !== 'app') {
          let row = lca;
          let curr = lca.parentElement;
          let steps = 0;
          while (curr && curr !== doc.body && curr.id !== 'app' && steps < 4) {
            if (curr === ribbonEl) break;
            const r = safeRect(curr);
            // Stop if this parent includes the action toolbar buttons below (taller than a single tab strip)
            if (r.height > 48 || r.height === 0) break;
            if (curr.querySelector('[aria-label*="New mail" i], [aria-label*="Delete" i]')) break;
            row = curr;
            curr = curr.parentElement;
            steps++;
          }
          tabListEl = row;
        }
      }
    }

    if (tabListEl) {
      const tabRow = unwrapSingleChildWrapper(tabListEl, { maxHeight: 48, maxSteps: 3 });
      if (tabRow !== ribbonEl) {
        tagRegion(tabRow, 'ribbonTabs');
      }
      // If we hadn't found the full ribbon directly, walk up from the tablist
      if (!ribbonEl) {
        let curr = tabRow.parentElement;
        let candidate = null;
        while (curr && curr !== doc.body && curr.id !== 'app') {
          const r = safeRect(curr);
          if (r.top <= 150 && r.height >= 40 && r.height <= 145 && r.width >= vw * 0.45) {
            candidate = curr;
          } else if (r.height > 180) {
            break;
          }
          curr = curr.parentElement;
        }
        if (candidate) {
          ribbonEl = candidate;
          tagRegion(ribbonEl, 'ribbon');
        }
      }
    }

    return ribbonEl;
  }

  function containsOtherMainRegion(el) {
    if (!el || !el.querySelector) return false;
    return Boolean(
      el.querySelector(
        [
          '[data-app-section="MessageList"]',
          '[data-app-section="ReadingPane"]',
          '[aria-label="Message list" i]',
          '[aria-label="Reading Pane" i]',
          '[aria-label="Reading pane" i]',
          '#MailList',
          '#ReadingPaneContainerId',
          '[data-oui-region="messageList"]',
          '[data-oui-region="readingPane"]',
          '[data-oui-region="leftAppRail"]',
          '[data-oui-region="ribbon"]',
          '[data-oui-region="topBar"]',
          '[role="listbox"]'
        ].join(', ')
      )
    );
  }

  /**
   * Climb from the inner NavigationPane/tree up to the outermost fixed-width
   * folder column wrapper so hiding or resizing it leaves ZERO empty black gap.
   */
  function findOuterFolderColumn(startEl, doc, vh) {
    let best = startEl;
    let curr = startEl.parentElement;
    let steps = 0;

    while (curr && curr !== doc.body && curr !== doc.documentElement && curr.id !== 'app' && curr.id !== 'MainModule' && steps < 7) {
      if (containsOtherMainRegion(curr)) break;

      const r = safeRect(curr);
      // Accept ancestors that still match a left sidebar column width (100..460px)
      if (r.width >= 100 && r.width <= 460 && r.left <= 140 && r.height >= Math.min(200, vh * 0.3)) {
        best = curr;
      } else if (r.width > 480) {
        break;
      }
      curr = curr.parentElement;
      steps++;
    }

    // Tag adjacent resize splitter (if Outlook places a drag handle right beside the folder column)
    const nextSib = best.nextElementSibling;
    if (nextSib && !isOwnUI(nextSib) && !containsOtherMainRegion(nextSib)) {
      const sr = safeRect(nextSib);
      const isSeparator =
        nextSib.getAttribute('role') === 'separator' ||
        /resize|splitter|divider/i.test((nextSib.getAttribute('aria-label') || '') + ' ' + (nextSib.className || ''));
      if (isSeparator || (sr.width > 0 && sr.width <= 14 && sr.height >= Math.min(200, vh * 0.3))) {
        tagRegion(nextSib, 'folderPaneSplitter');
      }
    }

    return best;
  }

  function detectFolderPane(doc, vh) {
    const directSelectors = [
      '[data-app-section="NavigationPane"]',
      '[aria-label="Navigation pane" i]'
    ];
    for (const sel of directSelectors) {
      const el = doc.querySelector(sel);
      if (el && !isOwnUI(el)) {
        const outerCol = findOuterFolderColumn(el, doc, vh);
        tagRegion(outerCol, 'folderPane');
        return outerCol;
      }
    }

    // Heuristic: [role="tree"] with Inbox / Drafts / Sent Items / Deleted Items
    const trees = Array.from(doc.querySelectorAll('[role="tree"]'));
    for (const tree of trees) {
      if (isOwnUI(tree)) continue;
      const items = Array.from(tree.querySelectorAll('[role="treeitem"]'));
      const folderMatches = items.filter((item) => FOLDER_LABELS.test(getLabel(item)));
      if (folderMatches.length < 2) continue;

      const outerCol = findOuterFolderColumn(tree, doc, vh);
      tagRegion(outerCol, 'folderPane');
      return outerCol;
    }

    return null;
  }

  function detectReadingPaneAndMessageList(doc) {
    const readingSelectors = [
      '[data-app-section="ReadingPane"]',
      '[aria-label="Reading Pane" i]',
      '[aria-label="Reading pane" i]',
      '#ReadingPaneContainerId'
    ];
    for (const sel of readingSelectors) {
      const el = doc.querySelector(sel);
      if (el && !isOwnUI(el)) {
        tagRegion(el, 'readingPane');
        break;
      }
    }

    const listSelectors = [
      '[data-app-section="MessageList"]',
      '[aria-label="Message list" i]',
      '#MailList'
    ];
    for (const sel of listSelectors) {
      const el = doc.querySelector(sel);
      if (el && !isOwnUI(el)) {
        tagRegion(el, 'messageList');
        break;
      }
    }
  }

  function detectAdsAndPromos(doc, vw) {
    const directSelectors = [
      '[aria-label*="advertisement" i]',
      '[data-app-section*="Ad" i]',
      '#O365_MainLink_Upsell',
      '[id*="Upsell" i]',
      '[aria-label*="Go ad-free" i]',
      '[aria-label*="Upgrade to Microsoft 365" i]',
      '[aria-label*="Buy Microsoft 365" i]',
      '[aria-label*="Get the Outlook app" i]'
    ];
    let count = 0;
    for (const sel of directSelectors) {
      doc.querySelectorAll(sel).forEach((el) => {
        if (!isOwnUI(el) && !el.closest('[data-oui-region="readingPane"]')) {
          if (tagRegion(el, 'adsAndPromos')) count++;
        }
      });
    }

    // Heuristic: right-edge ad column containing "Go ad-free" / "Hide ads" / ad iframe
    const adTriggers = Array.from(
      doc.querySelectorAll(
        'a, button, span, iframe[title*="ad" i], iframe[src*="ads"], [aria-label*="ad-free" i]'
      )
    ).filter((el) => {
      if (isOwnUI(el) || el.closest('[data-oui-region="readingPane"]')) return false;
      if (el.tagName === 'IFRAME') return true;
      const txt = (el.textContent || '').trim();
      return /^(go\s*ad-free|hide\s*ads|upgrade\s*to\s*remove\s*ads|advertisement)$/i.test(txt);
    });

    for (const trigger of adTriggers) {
      let curr = trigger.parentElement;
      let rail = null;
      while (curr && curr !== doc.body && curr.id !== 'app') {
        if (
          curr.querySelector(
            '[data-oui-region="readingPane"], [data-oui-region="messageList"], [role="main"]'
          )
        ) {
          break;
        }
        const r = safeRect(curr);
        if (r.right >= vw - 16 && r.width >= 120 && r.width <= 380 && r.height >= 200) {
          rail = curr;
        }
        curr = curr.parentElement;
      }
      if (rail && tagRegion(rail, 'adsAndPromos')) count++;
    }

    return count;
  }

  function detectTopBarSubRegions(doc, topBarEl) {
    const scope = topBarEl || doc.querySelector('#O365_NavHeader, [data-app-section="SuiteHeader"]');
    if (!scope || isOwnUI(scope)) return;

    // Search bar inside top bar
    const searchEl =
      scope.querySelector('[role="search"]') ||
      scope.querySelector('#searchBoxId-Mail') ||
      scope.querySelector('#topSearchInput')?.closest('div');
    if (searchEl && searchEl !== scope && !isOwnUI(searchEl)) {
      tagRegion(searchEl, 'searchBar');
    }

    // Extra icons inside top bar (Meet Now, Teams, OneNote, My Day, Tips, Copilot, Help)
    const buttons = scope.querySelectorAll('button, a, [role="button"]');
    buttons.forEach((btn) => {
      if (isOwnUI(btn)) return;
      const signature = [
        btn.id || '',
        btn.getAttribute('aria-label') || '',
        btn.getAttribute('title') || ''
      ].join(' ');
      if (!signature.trim()) return;
      if (TOP_BAR_PROTECTED_PATTERNS.some((rx) => rx.test(signature))) return;
      if (TOP_BAR_EXTRA_PATTERNS.some((rx) => rx.test(signature))) {
        // Tag the button's tight wrapper if it's a single-button slot in the header
        const slot =
          btn.parentElement &&
          btn.parentElement !== scope &&
          btn.parentElement.children.length === 1 &&
          safeRect(btn.parentElement).width <= 64
            ? btn.parentElement
            : btn;
        tagRegion(slot, 'topBarExtras');
      }
    });
  }

  /**
   * Main entry point: scan the document and return a map of detected regions.
   */
  function classifyOutlookRegions(doc, win) {
    const d = doc || document;
    const w = win || window;
    const vw = w.innerWidth || 1280;
    const vh = w.innerHeight || 800;

    let topBar = d.querySelector('[data-oui-region="topBar"]');
    if (!topBar || !topBar.isConnected) {
      topBar = detectTopBar(d, vw);
    }

    if (!hasLiveRegion(d, 'leftAppRail')) {
      detectLeftAppRail(d, vh);
    }

    if (!hasLiveRegion(d, 'ribbon') || !hasLiveRegion(d, 'ribbonTabs')) {
      detectRibbonAndTabs(d, vw);
    }

    if (!hasLiveRegion(d, 'readingPane') || !hasLiveRegion(d, 'messageList')) {
      detectReadingPaneAndMessageList(d);
    }

    if (!hasLiveRegion(d, 'folderPane')) {
      detectFolderPane(d, vh);
    }

    detectAdsAndPromos(d, vw);
    detectTopBarSubRegions(d, topBar);

    const detected = {};
    const names = [
      'topBar',
      'leftAppRail',
      'ribbon',
      'ribbonTabs',
      'folderPane',
      'readingPane',
      'messageList',
      'adsAndPromos',
      'topBarExtras',
      'searchBar'
    ];
    for (const name of names) {
      detected[name] = d.querySelectorAll(`[data-oui-region="${name}"]`).length;
    }
    return detected;
  }

  // =========================================================================
  // Resilient CSS Selector Generator (for the Interactive Element Picker)
  // =========================================================================

  function isObfuscatedToken(str) {
    if (!str || str.length < 2) return true;
    // React auto-generated IDs (:r1a:, id__123)
    if (/^:r[0-9a-z]+:$/i.test(str) || /^id__\d+/i.test(str)) return true;
    // Purely hashed / Fluent Griffel / CSS-in-JS classes (e.g. f1vx9l62, ___1a2b3c, css-19xyz, x12ab34)
    if (/^(f|x|c|_|css-|ms-[A-Za-z]+-\d+)/.test(str) && /\d/.test(str)) return true;
    if (/^[a-z0-9_-]{6,}$/i.test(str) && /[0-9]/.test(str) && /[a-z]/i.test(str) && !/[-_]/.test(str)) {
      return true;
    }
    return false;
  }

  function cssEscape(value) {
    if (typeof CSS !== 'undefined' && typeof CSS.escape === 'function') {
      return CSS.escape(value);
    }
    return String(value).replace(/([^\w-])/g, '\\$1');
  }

  function attrEscape(value) {
    return String(value).replace(/\\/g, '\\\\').replace(/"/g, '\\"');
  }

  function isUniqueSelector(doc, selector, target) {
    try {
      const matches = doc.querySelectorAll(selector);
      return matches.length === 1 && matches[0] === target;
    } catch {
      return false;
    }
  }

  function describeElement(el) {
    if (!el) return 'Element';
    const tag = el.tagName.toLowerCase();
    const region = el.getAttribute('data-oui-region');
    if (region) return `Region: ${region}`;
    const appSec = el.getAttribute('data-app-section');
    if (appSec) return `Section: ${appSec}`;
    const aria = el.getAttribute('aria-label') || el.getAttribute('title');
    if (aria && aria.trim()) {
      const clean = aria.trim().slice(0, 36);
      return `${tag}: ${clean}`;
    }
    if (el.id && !isObfuscatedToken(el.id)) {
      return `#${el.id.slice(0, 32)}`;
    }
    const role = el.getAttribute('role');
    if (role) return `${tag}[role="${role}"]`;
    return `<${tag}>`;
  }

  function generateResilientSelector(el, doc) {
    const d = doc || el.ownerDocument || document;
    if (!el || el === d.body || el === d.documentElement) return null;

    // 1. Stable ID
    if (el.id && !isObfuscatedToken(el.id)) {
      const sel = `#${cssEscape(el.id)}`;
      if (isUniqueSelector(d, sel, el)) return sel;
    }

    // 2. Stable semantic attributes
    const semanticAttrs = ['data-app-section', 'data-testid', 'data-app-bar', 'aria-label'];
    for (const attr of semanticAttrs) {
      const val = el.getAttribute(attr);
      if (val && val.trim().length > 0 && val.length <= 80) {
        const tag = el.tagName.toLowerCase();
        const sel = `${tag}[${attr}="${attrEscape(val)}"]`;
        if (isUniqueSelector(d, sel, el)) return sel;
      }
    }

    // 3. Build minimal structural path anchored at the nearest stable ancestor
    const parts = [];
    let curr = el;
    let depth = 0;

    while (curr && curr !== d.body && curr !== d.documentElement && depth < 7) {
      const tag = curr.tagName.toLowerCase();

      if (curr.id && !isObfuscatedToken(curr.id)) {
        parts.unshift(`#${cssEscape(curr.id)}`);
        const candidate = parts.join(' > ');
        if (isUniqueSelector(d, candidate, el)) return candidate;
        break;
      }

      const appSec = curr.getAttribute('data-app-section');
      if (appSec) {
        parts.unshift(`${tag}[data-app-section="${attrEscape(appSec)}"]`);
        const candidate = parts.join(' > ');
        if (isUniqueSelector(d, candidate, el)) return candidate;
        break;
      }

      let part = tag;
      const aria = curr.getAttribute('aria-label');
      const role = curr.getAttribute('role');
      if (aria && aria.length <= 60) {
        part += `[aria-label="${attrEscape(aria)}"]`;
      } else if (role) {
        part += `[role="${attrEscape(role)}"]`;
      } else {
        // Use non-obfuscated classes if any
        const cleanClasses = Array.from(curr.classList || []).filter((c) => !isObfuscatedToken(c));
        if (cleanClasses.length > 0) {
          part += `.${cssEscape(cleanClasses[0])}`;
        }
      }

      // Add :nth-of-type if siblings share the same tag
      if (curr.parentElement) {
        const sameTagSiblings = Array.from(curr.parentElement.children).filter(
          (child) => child.tagName === curr.tagName
        );
        if (sameTagSiblings.length > 1) {
          const idx = sameTagSiblings.indexOf(curr) + 1;
          part += `:nth-of-type(${idx})`;
        }
      }

      parts.unshift(part);
      const candidate = parts.join(' > ');
      if (isUniqueSelector(d, candidate, el)) return candidate;

      curr = curr.parentElement;
      depth++;
    }

    return parts.join(' > ') || null;
  }

  global.OutlookUIStudioClassifier = {
    classifyOutlookRegions,
    generateResilientSelector,
    describeElement,
    isObfuscatedToken
  };

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = global.OutlookUIStudioClassifier;
  }
})(typeof globalThis !== 'undefined' ? globalThis : window);
