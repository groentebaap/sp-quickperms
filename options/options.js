const SPO_PATTERN = "https://*.sharepoint.com/*";
const DEFAULTS = { showButton: true, position: "bottom-right" };

const $ = (id) => document.getElementById(id);
const msg = (t) => ($("msg").textContent = t);

async function loadSettings() {
  const cfg = await browser.storage.local.get(DEFAULTS);
  $("showButton").checked = cfg.showButton;
  $("position").value = cfg.position;
}

$("showButton").addEventListener("change", (e) => browser.storage.local.set({ showButton: e.target.checked }));
$("position").addEventListener("change", (e) => browser.storage.local.set({ position: e.target.value }));

function toPattern(input) {
  let s = input.trim();
  if (!/^https?:\/\//i.test(s)) s = "https://" + s;
  const u = new URL(s); // throws on garbage
  // Match patterns can't carry a port; the host pattern covers all ports.
  return `${u.protocol}//${u.hostname}/*`;
}

async function renderHosts() {
  const { origins = [] } = await browser.permissions.getAll();
  const ul = $("hosts");
  ul.textContent = "";
  for (const o of origins.filter((x) => x !== SPO_PATTERN && !x.startsWith("<all_urls>"))) {
    const li = document.createElement("li");
    li.textContent = o;
    const btn = document.createElement("button");
    btn.textContent = "Remove";
    btn.addEventListener("click", async () => {
      await browser.permissions.remove({ origins: [o] });
      renderHosts();
    });
    li.appendChild(btn);
    ul.appendChild(li);
  }
  if (!ul.children.length) ul.appendChild(document.createElement("li"));
}

$("addForm").addEventListener("submit", (e) => {
  e.preventDefault();
  let pattern;
  try {
    pattern = toPattern($("hostInput").value);
  } catch {
    msg("That is not a valid URL.");
    return;
  }
  // permissions.request must be called synchronously inside the user gesture.
  browser.permissions.request({ origins: [pattern] }).then((granted) => {
    msg(granted ? `Added ${pattern}. Reload open tabs on that host.` : "Permission was not granted.");
    if (granted) $("hostInput").value = "";
    renderHosts();
  });
});

browser.permissions.onAdded.addListener(renderHosts);
browser.permissions.onRemoved.addListener(renderHosts);
loadSettings();
renderHosts();
