import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const EXT_DIR = path.resolve(import.meta.dirname, '..');

const defaults = require(path.join(EXT_DIR, 'src', 'defaults.js'));
const classifier = require(path.join(EXT_DIR, 'src', 'classifier.js'));

// =========================================================================
// Lightweight Mock DOM for Heuristic & Selector Testing (zero dependencies)
// =========================================================================

class MockElement {
  constructor(tag, attrs = {}, rect = { top: 0, left: 0, width: 100, height: 40 }, text = '') {
    this.tagName = tag.toUpperCase();
    this.attrs = new Map();
    for (const [k, v] of Object.entries(attrs)) {
      this.attrs.set(k.toLowerCase(), String(v));
    }
    this._rect = {
      top: rect.top ?? 0,
      left: rect.left ?? 0,
      width: rect.width ?? 100,
      height: rect.height ?? 40,
      right: (rect.left ?? 0) + (rect.width ?? 100),
      bottom: (rect.top ?? 0) + (rect.height ?? 40)
    };
    this._ownText = text;
    this.children = [];
    this.parentElement = null;
    this.ownerDocument = null;
    this.isConnected = true;
  }

  get id() {
    return this.attrs.get('id') || '';
  }

  get classList() {
    const raw = this.attrs.get('class') || '';
    return raw.split(/\s+/).filter(Boolean);
  }

  get className() {
    return this.attrs.get('class') || '';
  }

  get nextElementSibling() {
    if (!this.parentElement) return null;
    const idx = this.parentElement.children.indexOf(this);
    return idx >= 0 ? this.parentElement.children[idx + 1] || null : null;
  }

  get textContent() {
    if (this.children.length === 0) return this._ownText;
    return [this._ownText, ...this.children.map((c) => c.textContent)].filter(Boolean).join(' ');
  }

  appendChild(child) {
    child.parentElement = this;
    child.ownerDocument = this.ownerDocument;
    this._propagateDoc(child, this.ownerDocument);
    this.children.push(child);
    return child;
  }

  _propagateDoc(node, doc) {
    node.ownerDocument = doc;
    for (const c of node.children) this._propagateDoc(c, doc);
  }

  getAttribute(name) {
    return this.attrs.has(name.toLowerCase()) ? this.attrs.get(name.toLowerCase()) : null;
  }

  setAttribute(name, val) {
    this.attrs.set(name.toLowerCase(), String(val));
  }

  getBoundingClientRect() {
    return this._rect;
  }

  contains(other) {
    let curr = other;
    while (curr) {
      if (curr === this) return true;
      curr = curr.parentElement;
    }
    return false;
  }

  closest(selector) {
    let curr = this;
    while (curr) {
      if (matchesSelector(curr, selector)) return curr;
      curr = curr.parentElement;
    }
    return null;
  }

  querySelectorAll(selector) {
    const results = [];
    const walk = (node) => {
      for (const child of node.children) {
        if (matchesSelector(child, selector)) results.push(child);
        walk(child);
      }
    };
    walk(this);
    return results;
  }

  querySelector(selector) {
    return this.querySelectorAll(selector)[0] || null;
  }
}

function matchesSimple(el, sel) {
  let s = sel.trim();
  if (!s) return false;

  // Handle :nth-of-type(n)
  const nthMatch = s.match(/:nth-of-type\((\d+)\)$/);
  if (nthMatch) {
    const expected = Number(nthMatch[1]);
    if (!el.parentElement) return false;
    const siblings = el.parentElement.children.filter((c) => c.tagName === el.tagName);
    if (siblings.indexOf(el) + 1 !== expected) return false;
    s = s.slice(0, nthMatch.index);
  }

  // Extract attribute selectors [...]
  const attrRegex = /\[([^\]=*^$]+)(?:([*^$]?=)"((?:\\.|[^"])*)")?\s*(i)?\]/g;
  const attrs = [];
  s = s.replace(attrRegex, (_m, name, op, val, flag) => {
    attrs.push({ name: name.trim().toLowerCase(), op, val: val?.replace(/\\"/g, '"'), ci: flag === 'i' });
    return '';
  });

  // Extract #id
  const idMatch = s.match(/#([A-Za-z0-9_\\:-]+)/);
  if (idMatch) {
    const wanted = idMatch[1].replace(/\\/g, '');
    if (el.id !== wanted) return false;
    s = s.replace(idMatch[0], '');
  }

  // Extract .class
  const classMatches = [...s.matchAll(/\.([A-Za-z0-9_\\-]+)/g)];
  for (const cm of classMatches) {
    const wanted = cm[1].replace(/\\/g, '');
    if (!el.classList.includes(wanted)) return false;
    s = s.replace(cm[0], '');
  }

  // Remaining tag name
  const tag = s.trim();
  if (tag && tag !== '*' && el.tagName !== tag.toUpperCase()) return false;

  // Verify attributes
  for (const a of attrs) {
    const actual = el.getAttribute(a.name);
    if (actual === null) return false;
    if (!a.op) continue;
    const lhs = a.ci ? actual.toLowerCase() : actual;
    const rhs = a.ci ? a.val.toLowerCase() : a.val;
    if (a.op === '=' && lhs !== rhs) return false;
    if (a.op === '*=' && !lhs.includes(rhs)) return false;
    if (a.op === '^=' && !lhs.startsWith(rhs)) return false;
    if (a.op === '$=' && !lhs.endsWith(rhs)) return false;
  }

  return true;
}

function matchesSelector(el, selector) {
  const groups = selector.split(',').map((g) => g.trim()).filter(Boolean);
  return groups.some((group) => {
    const parts = group.split(/\s*>\s*/);
    let curr = el;
    for (let i = parts.length - 1; i >= 0; i--) {
      if (!curr || !matchesSimple(curr, parts[i])) return false;
      curr = curr.parentElement;
    }
    return true;
  });
}

function createMockDocument() {
  const html = new MockElement('html', {}, { top: 0, left: 0, width: 1440, height: 900 });
  const body = new MockElement('body', {}, { top: 0, left: 0, width: 1440, height: 900 });
  const doc = {
    documentElement: html,
    body,
    querySelector: (s) => html.querySelector(s),
    querySelectorAll: (s) => html.querySelectorAll(s)
  };
  html.ownerDocument = doc;
  html.appendChild(body);
  return doc;
}

// =========================================================================
// 1. Manifest & Asset Integrity Tests
// =========================================================================

test('manifest.json is valid MV3 and all referenced files exist', () => {
  const manifestPath = path.join(EXT_DIR, 'manifest.json');
  const manifest = JSON.parse(fs.readFileSync(manifestPath, 'utf8'));

  assert.equal(manifest.manifest_version, 3);
  assert.ok(manifest.name);
  assert.ok(Array.isArray(manifest.content_scripts) && manifest.content_scripts.length === 1);

  const pathsToCheck = [
    ...Object.values(manifest.icons),
    ...Object.values(manifest.action.default_icon),
    manifest.action.default_popup,
    manifest.background.service_worker,
    ...manifest.content_scripts[0].js,
    ...manifest.content_scripts[0].css
  ];

  for (const rel of pathsToCheck) {
    const full = path.join(EXT_DIR, rel);
    assert.ok(fs.existsSync(full), `Missing file referenced in manifest: ${rel}`);
    assert.ok(fs.statSync(full).size > 0, `Empty file: ${rel}`);
  }
});

test('all JS files parse cleanly without syntax errors', () => {
  const jsFiles = ['defaults.js', 'classifier.js', 'content.js', 'popup.js', 'background.js'];
  for (const file of jsFiles) {
    const code = fs.readFileSync(path.join(EXT_DIR, 'src', file), 'utf8');
    assert.doesNotThrow(() => new vm.Script(code, { filename: file }), `Syntax error in ${file}`);
  }
});

// =========================================================================
// 2. Defaults & Presets Tests
// =========================================================================

test('mergeSettings handles null/partial values and preserves valid customHidden', () => {
  const merged = defaults.mergeSettings({
    enabled: false,
    hide: { leftAppRail: true },
    customHidden: [
      { id: '1', selector: '#promo', label: 'Promo' },
      { id: '2', selector: '', label: 'Invalid' }
    ]
  });

  assert.equal(merged.enabled, false);
  assert.equal(merged.hide.leftAppRail, true);
  assert.equal(merged.hide.topBar, false);
  assert.equal(merged.polish.fontScale, 100);
  assert.equal(merged.customHidden.length, 1);
  assert.equal(merged.customHidden[0].selector, '#promo');
});

test('all presets define every hide region key', () => {
  const expectedKeys = Object.keys(defaults.DEFAULT_SETTINGS.hide).sort();
  for (const [name, preset] of Object.entries(defaults.PRESETS)) {
    assert.deepEqual(Object.keys(preset.hide).sort(), expectedKeys, `Preset "${name}" key mismatch`);
  }
});

// =========================================================================
// 3. DOM Classifier Tests — Fully Obfuscated Outlook Web Fixture
// =========================================================================

test('classifier detects all regions even on heavily obfuscated Outlook DOM (no data-app-section)', () => {
  const doc = createMockDocument();
  const app = new MockElement('div', { id: 'app' }, { top: 0, left: 0, width: 1440, height: 900 });
  doc.body.appendChild(app);

  // Top bar (obfuscated class, anchor via App launcher + Search + Meet Now + Settings)
  const topBar = new MockElement('div', { class: 'f1vx9l62' }, { top: 0, left: 0, width: 1440, height: 48 });
  const waffle = new MockElement('button', { 'aria-label': 'App launcher' }, { top: 0, left: 0, width: 48, height: 48 });
  const search = new MockElement('div', { role: 'search' }, { top: 8, left: 260, width: 420, height: 32 });
  const meetNow = new MockElement('button', { 'aria-label': 'Meet Now' }, { top: 4, left: 1180, width: 40, height: 40 });
  const myDay = new MockElement('button', { 'aria-label': 'My Day' }, { top: 4, left: 1230, width: 40, height: 40 });
  const settings = new MockElement('button', { 'aria-label': 'Settings' }, { top: 4, left: 1320, width: 40, height: 40 });
  const me = new MockElement('button', { 'aria-label': 'Account manager' }, { top: 4, left: 1380, width: 48, height: 40 });
  [waffle, search, meetNow, myDay, settings, me].forEach((n) => topBar.appendChild(n));
  app.appendChild(topBar);

  // Main row container
  const shell = new MockElement('div', { class: 'css-99ab12' }, { top: 48, left: 0, width: 1440, height: 852 });
  app.appendChild(shell);

  // Far-left app rail (wrapped in a single-child 48px container, obfuscated classes!)
  const railOuter = new MockElement('div', { class: 'x81ab23' }, { top: 48, left: 0, width: 48, height: 852 });
  const railInner = new MockElement('div', { class: 'f99zz11' }, { top: 48, left: 0, width: 48, height: 852 });
  railInner.appendChild(new MockElement('button', { 'aria-label': 'Mail' }, { top: 56, left: 4, width: 40, height: 40 }));
  railInner.appendChild(new MockElement('button', { 'aria-label': 'Calendar' }, { top: 104, left: 4, width: 40, height: 40 }));
  railInner.appendChild(new MockElement('button', { 'aria-label': 'People' }, { top: 152, left: 4, width: 40, height: 40 }));
  railInner.appendChild(new MockElement('button', { 'aria-label': 'To Do' }, { top: 200, left: 4, width: 40, height: 40 }));
  railOuter.appendChild(railInner);
  shell.appendChild(railOuter);

  // Right workspace (ribbon + columns)
  const workspace = new MockElement('div', { class: 'css-44de12' }, { top: 48, left: 48, width: 1392, height: 852 });
  shell.appendChild(workspace);

  // Ribbon with tab strip (Home / View / Help) + command row
  const ribbon = new MockElement('div', { class: 'f12ab34' }, { top: 48, left: 48, width: 1392, height: 84 });
  const tabRow = new MockElement('div', { role: 'tablist' }, { top: 48, left: 48, width: 1392, height: 32 });
  tabRow.appendChild(new MockElement('button', { role: 'tab', 'aria-label': 'Home' }, { top: 48, left: 56, width: 60, height: 32 }, 'Home'));
  tabRow.appendChild(new MockElement('button', { role: 'tab', 'aria-label': 'View' }, { top: 48, left: 120, width: 60, height: 32 }, 'View'));
  tabRow.appendChild(new MockElement('button', { role: 'tab', 'aria-label': 'Help' }, { top: 48, left: 184, width: 60, height: 32 }, 'Help'));
  const cmdRow = new MockElement('div', { role: 'toolbar' }, { top: 80, left: 48, width: 1392, height: 52 });
  ribbon.appendChild(tabRow);
  ribbon.appendChild(cmdRow);
  workspace.appendChild(ribbon);

  // Columns: Folder pane + Message list + Reading pane + Right ad rail
  const cols = new MockElement('div', { class: 'css-cols1' }, { top: 132, left: 48, width: 1392, height: 768 });
  workspace.appendChild(cols);

  const folderPane = new MockElement('div', { class: 'f22folder' }, { top: 132, left: 48, width: 220, height: 768 });
  const tree = new MockElement('div', { role: 'tree' }, { top: 140, left: 48, width: 220, height: 600 });
  tree.appendChild(new MockElement('div', { role: 'treeitem', 'aria-label': 'Inbox' }, { top: 150, left: 48, width: 210, height: 32 }));
  tree.appendChild(new MockElement('div', { role: 'treeitem', 'aria-label': 'Drafts' }, { top: 184, left: 48, width: 210, height: 32 }));
  tree.appendChild(new MockElement('div', { role: 'treeitem', 'aria-label': 'Sent Items' }, { top: 218, left: 48, width: 210, height: 32 }));
  folderPane.appendChild(tree);
  cols.appendChild(folderPane);

  const msgList = new MockElement('div', { 'aria-label': 'Message list' }, { top: 132, left: 268, width: 360, height: 768 });
  const reading = new MockElement('div', { 'aria-label': 'Reading Pane' }, { top: 132, left: 628, width: 612, height: 768 });
  const adRail = new MockElement('div', { class: 'f88adrail' }, { top: 132, left: 1240, width: 200, height: 768 });
  adRail.appendChild(new MockElement('a', { href: '#upgrade' }, { top: 150, left: 1260, width: 160, height: 30 }, 'Go ad-free'));
  [msgList, reading, adRail].forEach((n) => cols.appendChild(n));

  const detected = classifier.classifyOutlookRegions(doc, { innerWidth: 1440, innerHeight: 900 });

  assert.equal(detected.topBar, 1);
  assert.equal(topBar.getAttribute('data-oui-region'), 'topBar');

  assert.equal(detected.leftAppRail, 1);
  // Verifies single-child wrapper unwrapping cleanly tagged railOuter!
  assert.equal(railOuter.getAttribute('data-oui-region'), 'leftAppRail');

  assert.equal(detected.ribbon, 1);
  assert.equal(ribbon.getAttribute('data-oui-region'), 'ribbon');

  assert.equal(detected.ribbonTabs, 1);
  assert.equal(tabRow.getAttribute('data-oui-region'), 'ribbonTabs');

  assert.equal(detected.folderPane, 1);
  assert.equal(folderPane.getAttribute('data-oui-region'), 'folderPane');

  assert.equal(detected.readingPane, 1);
  assert.equal(detected.messageList, 1);

  assert.equal(detected.adsAndPromos, 1);
  assert.equal(adRail.getAttribute('data-oui-region'), 'adsAndPromos');

  assert.equal(detected.searchBar, 1);
  assert.equal(search.getAttribute('data-oui-region'), 'searchBar');

  // Meet Now and My Day tagged as extras, while App launcher, Settings & Account Manager stay protected!
  assert.equal(detected.topBarExtras, 2);
  assert.equal(meetNow.getAttribute('data-oui-region'), 'topBarExtras');
  assert.equal(myDay.getAttribute('data-oui-region'), 'topBarExtras');
  assert.equal(waffle.getAttribute('data-oui-region'), null);
  assert.equal(settings.getAttribute('data-oui-region'), null);
  assert.equal(me.getAttribute('data-oui-region'), null);
});

// =========================================================================
// 4. Resilient Selector Generator Tests
// =========================================================================

test('generateResilientSelector prefers semantic attributes and avoids obfuscated hashes', () => {
  const doc = createMockDocument();
  const root = new MockElement('div', { id: 'MainModule' });
  doc.body.appendChild(root);

  const obfuscatedBtn = new MockElement('button', {
    id: ':r1a:',
    class: 'f1vx9l62 css-92ab12',
    'aria-label': 'Copilot Summary'
  });
  root.appendChild(obfuscatedBtn);

  const sel = classifier.generateResilientSelector(obfuscatedBtn, doc);
  assert.equal(sel, 'button[aria-label="Copilot Summary"]');
  assert.ok(!sel.includes(':r1a:'));
  assert.ok(!sel.includes('f1vx9l62'));

  const stableEl = new MockElement('div', { id: 'O365_MainLink_Upsell', class: 'f1vx9l62' });
  root.appendChild(stableEl);
  assert.equal(classifier.generateResilientSelector(stableEl, doc), '#O365_MainLink_Upsell');
});

// =========================================================================
// 5. Regression Tests for Real M365 Outlook Web Layout Quirks
// =========================================================================

test('folderPane tags outermost fixed-width column wrapper and adjacent splitter (no empty black gap)', () => {
  const doc = createMockDocument();
  const app = new MockElement('div', { id: 'app' }, { top: 0, left: 0, width: 1440, height: 900 });
  doc.body.appendChild(app);

  // Main horizontal row: [outerFolderCol (240px)] [splitter (4px)] [messageList] [readingPane]
  const mainRow = new MockElement('div', { class: 'mainRow' }, { top: 0, left: 0, width: 1440, height: 900 });
  app.appendChild(mainRow);

  const outerFolderCol = new MockElement('div', { class: 'folderColWrapper' }, { top: 0, left: 0, width: 240, height: 900 });
  const midFolderWrapper = new MockElement('div', { class: 'innerWrap' }, { top: 0, left: 0, width: 240, height: 900 });
  // Simulate Zen Focus already hiding NavigationPane via CSS (0x0 bounding rect!)
  const navPane = new MockElement('div', { 'data-app-section': 'NavigationPane' }, { top: 0, left: 0, width: 0, height: 0 });
  midFolderWrapper.appendChild(navPane);
  outerFolderCol.appendChild(midFolderWrapper);

  const splitter = new MockElement('div', { role: 'separator', 'aria-label': 'Resize folder pane' }, { top: 0, left: 240, width: 4, height: 900 });
  const msgList = new MockElement('div', { 'data-app-section': 'MessageList' }, { top: 0, left: 244, width: 340, height: 900 });
  const reading = new MockElement('div', { 'data-app-section': 'ReadingPane' }, { top: 0, left: 584, width: 856, height: 900 });

  [outerFolderCol, splitter, msgList, reading].forEach((n) => mainRow.appendChild(n));

  const detected = classifier.classifyOutlookRegions(doc, { innerWidth: 1440, innerHeight: 900 });

  assert.equal(detected.folderPane, 1);
  assert.equal(outerFolderCol.getAttribute('data-oui-region'), 'folderPane');
  assert.equal(mainRow.getAttribute('data-oui-region'), null);
  assert.equal(splitter.getAttribute('data-oui-region'), 'folderPaneSplitter');
});

test('ribbonTabs detects File / Home / View / Help plain buttons without swallowing action bar', () => {
  const doc = createMockDocument();
  const app = new MockElement('div', { id: 'app' }, { top: 0, left: 0, width: 1440, height: 900 });
  doc.body.appendChild(app);

  const ribbon = new MockElement('div', { 'data-app-section': 'Ribbon' }, { top: 0, left: 0, width: 1440, height: 84 });
  const tabRow = new MockElement('div', { class: 'topTabStrip' }, { top: 0, left: 0, width: 1440, height: 34 });
  tabRow.appendChild(new MockElement('button', {}, { top: 4, left: 40, width: 44, height: 26 }, 'File'));
  tabRow.appendChild(new MockElement('button', {}, { top: 4, left: 88, width: 52, height: 26 }, 'Home'));
  tabRow.appendChild(new MockElement('button', {}, { top: 4, left: 144, width: 48, height: 26 }, 'View'));
  tabRow.appendChild(new MockElement('button', {}, { top: 4, left: 196, width: 48, height: 26 }, 'Help'));

  const actionRow = new MockElement('div', { class: 'actionStrip' }, { top: 34, left: 0, width: 1440, height: 50 });
  actionRow.appendChild(new MockElement('button', { 'aria-label': 'New mail' }, { top: 42, left: 12, width: 96, height: 32 }, 'New mail'));

  ribbon.appendChild(tabRow);
  ribbon.appendChild(actionRow);
  app.appendChild(ribbon);

  const detected = classifier.classifyOutlookRegions(doc, { innerWidth: 1440, innerHeight: 900 });

  assert.equal(detected.ribbon, 1);
  assert.equal(detected.ribbonTabs, 1);
  assert.equal(tabRow.getAttribute('data-oui-region'), 'ribbonTabs');
  assert.equal(actionRow.getAttribute('data-oui-region'), null);
});
