/**
 * Outlook UI Studio — Shared defaults, presets, and region metadata.
 * Loaded by both the content script and the popup UI.
 */
(function (global) {
  'use strict';

  const STORAGE_KEY = 'outlookUiStudioSettings';

  const REGIONS = [
    {
      id: 'topBar',
      label: 'Top Bar (Suite Header)',
      description: 'App launcher waffle, Outlook title, search & profile strip',
      group: 'chrome'
    },
    {
      id: 'leftAppRail',
      label: 'Far-Left App Sidebar',
      description: 'Vertical rail with Mail, Calendar, People, To Do & Apps',
      group: 'chrome'
    },
    {
      id: 'ribbon',
      label: 'Command Ribbon',
      description: 'Top toolbar with Home/View tabs and action buttons',
      group: 'chrome'
    },
    {
      id: 'ribbonTabs',
      label: 'Ribbon Tab Strip Only',
      description: 'Hide Home / View / Help tabs while keeping action buttons',
      group: 'chrome'
    },
    {
      id: 'folderPane',
      label: 'Folder Sidebar',
      description: 'Favorites, Inbox, Drafts, Sent & folder tree column',
      group: 'panes'
    },
    {
      id: 'readingPane',
      label: 'Reading Pane',
      description: 'Hide preview pane for a full-width message list',
      group: 'panes'
    },
    {
      id: 'adsAndPromos',
      label: 'Ads & Upgrade Banners',
      description: 'Right ad rail, sponsored rows & Microsoft 365 upsells',
      group: 'clutter'
    },
    {
      id: 'topBarExtras',
      label: 'Top Bar Extra Icons',
      description: 'Meet Now, OneNote, My Day, Tips & Help icons in header',
      group: 'clutter'
    },
    {
      id: 'searchBar',
      label: 'Search Box',
      description: 'Hide only the search input inside the top bar',
      group: 'clutter'
    }
  ];

  const DEFAULT_SETTINGS = {
    enabled: true,
    hide: {
      topBar: false,
      leftAppRail: false,
      ribbon: false,
      ribbonTabs: false,
      folderPane: false,
      readingPane: false,
      adsAndPromos: true,
      topBarExtras: false,
      searchBar: false
    },
    polish: {
      compactDensity: false,
      softCorners: false,
      dimSidebar: false,
      fontScale: 100,
      folderPaneWidth: 0 // 0 = Outlook default
    },
    ui: {
      showFloatingPill: true
    },
    customHidden: [] // Array of { id, selector, label }
  };

  const PRESETS = {
    default: {
      name: 'Default',
      description: 'Stock Outlook UI',
      hide: {
        topBar: false,
        leftAppRail: false,
        ribbon: false,
        ribbonTabs: false,
        folderPane: false,
        readingPane: false,
        adsAndPromos: false,
        topBarExtras: false,
        searchBar: false
      },
      polish: {
        compactDensity: false,
        softCorners: false,
        dimSidebar: false,
        fontScale: 100,
        folderPaneWidth: 0
      }
    },
    clean: {
      name: 'Clean',
      description: 'No left rail, no ads, decluttered top bar',
      hide: {
        topBar: false,
        leftAppRail: true,
        ribbon: false,
        ribbonTabs: true,
        folderPane: false,
        readingPane: false,
        adsAndPromos: true,
        topBarExtras: true,
        searchBar: false
      },
      polish: {
        compactDensity: false,
        softCorners: true,
        dimSidebar: false,
        fontScale: 100,
        folderPaneWidth: 0
      }
    },
    minimal: {
      name: 'Minimal',
      description: 'Hide top bar, left rail & ads',
      hide: {
        topBar: true,
        leftAppRail: true,
        ribbon: false,
        ribbonTabs: true,
        folderPane: false,
        readingPane: false,
        adsAndPromos: true,
        topBarExtras: true,
        searchBar: false
      },
      polish: {
        compactDensity: true,
        softCorners: true,
        dimSidebar: false,
        fontScale: 100,
        folderPaneWidth: 0
      }
    },
    focus: {
      name: 'Zen Focus',
      description: 'Hide chrome & folders — pure inbox + reading',
      hide: {
        topBar: true,
        leftAppRail: true,
        ribbon: true,
        ribbonTabs: false,
        folderPane: true,
        readingPane: false,
        adsAndPromos: true,
        topBarExtras: true,
        searchBar: false
      },
      polish: {
        compactDensity: false,
        softCorners: true,
        dimSidebar: false,
        fontScale: 100,
        folderPaneWidth: 0
      }
    }
  };

  function mergeSettings(raw) {
    const src = raw && typeof raw === 'object' ? raw : {};
    return {
      enabled: typeof src.enabled === 'boolean' ? src.enabled : DEFAULT_SETTINGS.enabled,
      hide: Object.assign({}, DEFAULT_SETTINGS.hide, src.hide || {}),
      polish: Object.assign({}, DEFAULT_SETTINGS.polish, src.polish || {}),
      ui: Object.assign({}, DEFAULT_SETTINGS.ui, src.ui || {}),
      customHidden: Array.isArray(src.customHidden)
        ? src.customHidden.filter(
            (item) => item && typeof item.selector === 'string' && item.selector.trim().length > 0
          )
        : []
    };
  }

  global.OutlookUIStudioDefaults = {
    STORAGE_KEY,
    REGIONS,
    DEFAULT_SETTINGS,
    PRESETS,
    mergeSettings
  };

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = global.OutlookUIStudioDefaults;
  }
})(typeof globalThis !== 'undefined' ? globalThis : window);
