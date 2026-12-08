// In-page floating button. Hrefs are recomputed on hover/focus so they stay
// correct after client-side navigation in modern SharePoint, and so that
// Ctrl+click / middle-click open in a new tab like any normal link.
(() => {
  if (window.top !== window) return; // skip iframes and classic dialog frames
  if (globalThis.__spqpMounted) return;
  globalThis.__spqpMounted = true;

  const DEFAULTS = { showButton: true, position: "bottom-right" };
  let host = null;

  const KEY_SVG =
    '<svg viewBox="0 0 32 32" aria-hidden="true"><path d="M16 2 4 6.5v8.2c0 7.3 5.1 13.6 12 15.3 6.9-1.7 12-8 12-15.3V6.5Z" fill="currentColor"/><circle cx="13" cy="14" r="4.2" fill="none" stroke="#fff" stroke-width="2.4"/><path d="M16.2 16.6 22.5 22.9M19.6 20l2-2M21.4 21.8l1.6-1.6" stroke="#fff" stroke-width="2.4" stroke-linecap="round"/></svg>';

  const CSS = `
    :host { all: initial; position: fixed; z-index: 2147483000; bottom: 16px; }
    :host([data-pos="bottom-right"]) { right: 16px; }
    :host([data-pos="bottom-left"]) { left: 60px; }
    @media print { :host { display: none !important; } }
    .bar {
      display: flex; align-items: stretch; overflow: hidden;
      font: 600 13px/1 "Segoe UI", system-ui, sans-serif;
      border-radius: 18px; box-shadow: 0 2px 8px rgba(0,0,0,.25);
      opacity: .6; transition: opacity .15s;
    }
    .bar:hover, .bar:focus-within { opacity: 1; }
    a {
      display: flex; align-items: center; gap: 6px; padding: 9px 14px;
      color: #fff; background: #03787c; text-decoration: none; white-space: nowrap;
    }
    a:hover { background: #025c5f; }
    a:focus-visible { outline: 2px solid #ffb900; outline-offset: -2px; }
    a.list { background: #035f63; border-left: 1px solid rgba(255,255,255,.35); max-width: 260px; }
    a.list span { overflow: hidden; text-overflow: ellipsis; }
    a.list[hidden] { display: none; }
    svg { width: 16px; height: 16px; flex: none; color: #fff; }
    svg path:first-child { color: rgba(255,255,255,.25); }
  `;

  function mount(cfg) {
    if (host) return;
    host = document.createElement("div");
    host.dataset.pos = cfg.position === "bottom-left" ? "bottom-left" : "bottom-right";
    const root = host.attachShadow({ mode: "closed" });
    root.innerHTML = `<style>${CSS}</style>
      <div class="bar">
        <a class="site">${KEY_SVG}<span>Permissions</span></a>
        <a class="list" hidden><span></span></a>
      </div>`;
    const site = root.querySelector("a.site");
    const list = root.querySelector("a.list");
    const listLabel = list.querySelector("span");

    const refresh = () => {
      const r = globalThis.SPQP.resolve();
      if (!r.ok) return;
      site.href = r.webPermsUrl;
      site.title = "Advanced permissions for this site\n" + r.webUrl;
      if (r.list) {
        list.hidden = false;
        list.href = r.list.permsUrl;
        listLabel.textContent = (r.list.kind === "doclib" ? "Library: " : "List: ") + r.list.title;
        list.title = `Advanced permissions for ${r.list.kind === "doclib" ? "library" : "list"} "${r.list.title}"`;
      } else {
        list.hidden = true;
        list.removeAttribute("href");
      }
    };

    const bar = root.querySelector(".bar");
    for (const ev of ["pointerenter", "focusin", "mousedown"]) {
      bar.addEventListener(ev, refresh, true);
    }
    refresh();
    document.documentElement.appendChild(host);
  }

  function unmount() {
    host?.remove();
    host = null;
  }

  function apply(cfg) {
    unmount();
    if (cfg.showButton) mount(cfg);
  }

  browser.storage.local.get(DEFAULTS).then(apply);
  browser.storage.onChanged.addListener((changes, area) => {
    if (area === "local") browser.storage.local.get(DEFAULTS).then(apply);
  });
})();
