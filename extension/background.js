// Assigner: clicking the logo in Chrome's toolbar sends the current page to the app.
const APP = chrome.runtime.getURL('app.html');
const SITE = 'ninjascout.s4carlisle.in';

// The logo is active on Ninja Scout and on a New Tab page; everywhere else it is greyed out.
const isNewTab = (url) => /^chrome:\/\/(newtab|new-tab-page)\b/i.test(url || '');

function refresh(tabId, url, pending) {
  let ok = false;
  try { ok = new URL(url || '').hostname === SITE; } catch (err) { ok = false; }
  ok = ok || isNewTab(url) || isNewTab(pending);
  return ok ? chrome.action.enable(tabId) : chrome.action.disable(tabId);
}

async function refreshAll() {
  await chrome.action.disable();
  for (const t of await chrome.tabs.query({})) await refresh(t.id, t.url, t.pendingUrl);
}

chrome.runtime.onInstalled.addListener(refreshAll);
chrome.runtime.onStartup.addListener(refreshAll);
chrome.tabs.onUpdated.addListener((tabId, info, tab) => { refresh(tabId, tab.url, tab.pendingUrl); });
chrome.tabs.onActivated.addListener(({ tabId }) => { chrome.tabs.get(tabId).then((t) => refresh(t.id, t.url, t.pendingUrl)).catch(() => {}); });

// Bring the app tab to the front, or open it.
async function openApp() {
  const { appTabId } = await chrome.storage.session.get('appTabId');
  if (appTabId != null) {
    try {
      const tab = await chrome.tabs.update(appTabId, { active: true });
      await chrome.windows.update(tab.windowId, { focused: true });
      return;
    } catch (err) {
      // the app tab was closed
    }
  }
  await chrome.tabs.create({ url: APP });
}

// The page's HTML, plus any frames Chrome lets us read.
async function grab(tabId) {
  const run = (allFrames) => chrome.scripting.executeScript({
    target: { tabId, allFrames },
    func: () => (document.documentElement ? document.documentElement.outerHTML : '')
  });
  let results;
  try {
    results = await run(true);
  } catch (err) {
    results = await run(false);
  }
  return results.map((r) => r.result || '').filter(Boolean).join('\n');
}

async function sendPage(tab) {
  if (tab.url && tab.url.startsWith(APP)) return;
  // On a New Tab page the app opens right there, in that tab.
  if (isNewTab(tab.url) || isNewTab(tab.pendingUrl)) {
    await chrome.storage.session.set({ appTabId: tab.id });
    await chrome.tabs.update(tab.id, { url: APP });
    return;
  }
  let host = '';
  try { host = new URL(tab.url || '').hostname; } catch (err) { host = ''; }
  if (host !== SITE) return;   // only Ninja Scout pages are sent
  let html = '';
  try {
    html = await grab(tab.id);
  } catch (err) {
    html = '';   // Chrome's own pages can't be read: just open the app
  }
  if (html) {
    try {
      await chrome.storage.session.set({ capture: { html, title: tab.title || '', at: Date.now() } });
    } catch (err) {
      await chrome.storage.session.set({ captureError: 'too-large' });
    }
  }
  await openApp();
}

chrome.action.onClicked.addListener(sendPage);

// After an in-app update (the extension reloads itself), bring the open Assigner tab back to life.
chrome.runtime.onInstalled.addListener(async (details) => {
  if (details.reason !== 'update') return;
  try {
    for (const t of await chrome.tabs.query({ url: APP + '*' })) chrome.tabs.reload(t.id);
  } catch (err) { /* nothing to reload */ }
});

// Reminders: once a day (after 9 am) tell the person about courses that are due tomorrow, today or late.
const DUE_ALARM = 'assigner-due';
function ensureAlarm() {
  chrome.alarms.get(DUE_ALARM, (alarm) => {
    if (!alarm) chrome.alarms.create(DUE_ALARM, { delayInMinutes: 1, periodInMinutes: 60 });
  });
}
const ymd = (d) => d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
async function checkDue() {
  const now = new Date();
  if (now.getHours() < 9) return;
  const got = await chrome.storage.local.get(['assignerDue', 'assignerRemind', 'assignerNotified']);
  if (got.assignerRemind === false) return;
  const items = got.assignerDue || [];
  const seen = got.assignerNotified || {};
  const today = ymd(now);
  const next = {};
  for (const it of items) {
    next[it.id] = seen[it.id] === today ? today : seen[it.id] || '';
    if (seen[it.id] === today) continue;
    const when = it.days < 0 ? 'overdue by ' + (-it.days) + (it.days === -1 ? ' day' : ' days') : it.days === 0 ? 'due today' : 'due tomorrow';
    const left = it.pending !== null && it.pending !== undefined ? it.pending + ' of ' + it.total + ' files pending' : 'progress not checked yet';
    chrome.notifications.create('assigner-' + it.id, { type: 'basic', iconUrl: 'icons/128.png', title: 'Assigner: ' + when, message: it.title + ' - ' + left });
    next[it.id] = today;
  }
  await chrome.storage.local.set({ assignerNotified: next });
}
chrome.alarms.onAlarm.addListener((alarm) => { if (alarm.name === DUE_ALARM) checkDue(); });
chrome.notifications.onClicked.addListener((id) => { chrome.notifications.clear(id); openApp(); });
chrome.runtime.onInstalled.addListener(ensureAlarm);
chrome.runtime.onStartup.addListener(ensureAlarm);
