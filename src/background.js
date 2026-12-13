/**
 * Background service worker for keyboard shortcuts (Alt+Shift+O).
 */
chrome.commands.onCommand.addListener(async (command) => {
  if (command !== 'toggle-clean-mode') return;

  const STORAGE_KEY = 'outlookUiStudioSettings';
  const stored = await chrome.storage.sync.get(STORAGE_KEY);
  const current = stored[STORAGE_KEY] || {};
  const nextEnabled = current.enabled === false ? true : false;
  await chrome.storage.sync.set({
    [STORAGE_KEY]: Object.assign({}, current, { enabled: nextEnabled })
  });
});
