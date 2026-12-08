// Shared resolver: works out the advanced-permissions URLs for the current page.
// Loaded as a content script on SharePoint hosts, and injected on demand by the
// toolbar button on any other host (on-prem farms).
(() => {
  if (globalThis.SPQP) return;

  // List templates that SharePoint treats as document libraries ("doclib" in user.aspx?obj=).
  const DOCLIB_TEMPLATES = new Set([
    101, 109, 110, 111, 113, 114, 115, 116, 119, 121, 122, 123, 130, 175, 433, 700, 850, 851, 1302, 10102,
  ]);

  const trimSlash = (s) => s.replace(/\/+$/, "");
  const lower = (s) => (s || "").toLowerCase();

  // True if `path` is `base` or lies below it (segment boundary aware).
  function isUnder(path, base) {
    const p = lower(path);
    const b = lower(trimSlash(base));
    return b === "" || p === b || p.startsWith(b + "/");
  }

  function safeDecode(s) {
    try {
      return decodeURIComponent(s);
    } catch {
      return s;
    }
  }

  // Read _spPageContextInfo from the page. In Firefox content scripts the page's
  // globals are only reachable through window.wrappedJSObject.
  function readContext() {
    try {
      const w = window.wrappedJSObject || window;
      const c = w._spPageContextInfo;
      if (!c) return null;
      const str = (k) => (c[k] == null || c[k] === "" ? null : String(c[k]));
      return {
        webServerRelativeUrl: str("webServerRelativeUrl"),
        listId: str("listId"),
        listTitle: str("listTitle"),
        listUrl: str("listUrl"),
        listBaseTemplate: c.listBaseTemplate == null ? null : Number(c.listBaseTemplate),
      };
    } catch {
      return null;
    }
  }

  function looksLikeSharePoint() {
    if (/\.sharepoint\.(com|us|de|cn)$/i.test(location.hostname)) return true;
    if (/\/_layouts\/|\/_vti_bin\//i.test(location.pathname)) return true;
    return !!document.querySelector(
      'meta[name="GENERATOR" i][content*="SharePoint" i], meta[name="Microsoft Theme" i], #s4-workspace, #SuiteNavWrapper, #spPageCanvasContent'
    );
  }

  // Fallback when no page context is available: best guess from the URL.
  function guessWebPath(pathname) {
    const m1 = pathname.match(/^(.*?)\/(_layouts|_vti_bin|_api)\//i);
    if (m1) return m1[1];
    const m2 = pathname.match(/^\/(sites|teams|personal|portals)\/[^/]+/i);
    if (m2) return m2[0];
    return "";
  }

  function resolve() {
    const ctx = readContext();
    if (!ctx && !looksLikeSharePoint()) {
      return { ok: false, reason: "This does not look like a SharePoint page." };
    }

    const pathname = location.pathname;
    const decodedPath = safeDecode(pathname);
    let webPath;
    let source;

    // Use location.origin + server-relative URL rather than webAbsoluteUrl, so a
    // wrong AAM / public URL (http vs https, internal name) can't send us elsewhere.
    // Guard against a stale context after client-side (SPA) navigation in modern UI.
    if (ctx && ctx.webServerRelativeUrl && isUnder(decodedPath, ctx.webServerRelativeUrl)) {
      webPath = trimSlash(ctx.webServerRelativeUrl);
      source = "context";
    } else {
      webPath = trimSlash(safeDecode(guessWebPath(pathname)));
      source = "url";
    }

    const webUrl = location.origin + encodeURI(webPath);
    const base = webUrl + "/_layouts/15/user.aspx";
    const result = { ok: true, source, webUrl, webPermsUrl: base, list: null };

    if (ctx && source === "context" && ctx.listId) {
      const listStillCurrent = !ctx.listUrl || isUnder(decodedPath, ctx.listUrl);
      if (listStillCurrent) {
        const id = "{" + ctx.listId.replace(/[{}]/g, "").toUpperCase() + "}";
        const kind = DOCLIB_TEMPLATES.has(ctx.listBaseTemplate) ? "doclib" : "list";
        const enc = encodeURIComponent(id);
        result.list = {
          id,
          title: ctx.listTitle || "this list",
          kind,
          permsUrl: `${base}?obj=${enc},${kind}&List=${enc}`,
        };
      }
    }
    return result;
  }

  globalThis.SPQP = { resolve };
})();
