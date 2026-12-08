const SPO_PATTERN = "https://*.sharepoint.com/*";
const ONPREM_SCRIPT_ID = "spqp-onprem";

// ---- Toolbar button / Alt+Shift+P -------------------------------------------

async function resolveInTab(tabId) {
  await browser.scripting.executeScript({ target: { tabId }, files: ["lib/sp.js"] });
  const [res] = await browser.scripting.executeScript({
    target: { tabId },
    func: () => globalThis.SPQP.resolve(),
  });
  return res && res.result;
}

function flag(tabId, message) {
  browser.action.setBadgeBackgroundColor({ tabId, color: "#a4262c" });
  browser.action.setBadgeText({ tabId, text: "!" });
  browser.action.setTitle({ tabId, title: "SharePoint QuickPerms: " + message });
  setTimeout(() => {
    browser.action.setBadgeText({ tabId, text: "" });
    browser.action.setTitle({ tabId, title: null });
  }, 5000);
}

browser.action.onClicked.addListener(async (tab, info) => {
  let res;
  try {
    res = await resolveInTab(tab.id);
  } catch (e) {
    flag(tab.id, "can't run on this page.");
    return;
  }
  if (!res || !res.ok) {
    flag(tab.id, (res && res.reason) || "not a SharePoint page.");
    return;
  }
  const mods = (info && info.modifiers) || [];
  const newTab = (info && info.button === 1) || mods.includes("Ctrl") || mods.includes("Command");
  if (newTab) {
    browser.tabs.create({ url: res.webPermsUrl, index: tab.index + 1, openerTabId: tab.id });
  } else {
    browser.tabs.update(tab.id, { url: res.webPermsUrl });
  }
});

// ---- In-page button on on-prem hosts ------------------------------------------
// Hosts granted via the options page get the content script registered dynamically.

async function syncOnPremScripts() {
  const { origins = [] } = await browser.permissions.getAll();
  const extra = origins.filter((o) => o !== SPO_PATTERN && !o.startsWith("<all_urls>"));
  const existing = await browser.scripting.getRegisteredContentScripts({ ids: [ONPREM_SCRIPT_ID] });
  if (existing.length) {
    await browser.scripting.unregisterContentScripts({ ids: [ONPREM_SCRIPT_ID] });
  }
  if (extra.length) {
    await browser.scripting.registerContentScripts([
      {
        id: ONPREM_SCRIPT_ID,
        matches: extra,
        js: ["lib/sp.js", "content.js"],
        runAt: "document_idle",
        persistAcrossSessions: true,
      },
    ]);
  }
}

browser.runtime.onInstalled.addListener(syncOnPremScripts);
browser.runtime.onStartup.addListener(syncOnPremScripts);
browser.permissions.onAdded.addListener(syncOnPremScripts);
browser.permissions.onRemoved.addListener(syncOnPremScripts);
