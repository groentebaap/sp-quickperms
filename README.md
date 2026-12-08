# SharePoint QuickPerms (Firefox add-on)

One click from any SharePoint page to the advanced permissions page
(`<web>/_layouts/15/user.aspx`), for the current site/subsite or the current list/library.

## What you get

| Where | What it does |
|---|---|
| **Floating button** (bottom-right of every SharePoint Online page) | **Permissions** → `user.aspx` of the current web. A second segment **Library: …** / **List: …** appears when you're inside a list/library and opens that list's permissions (`user.aspx?obj={GUID},doclib&List={GUID}`). Ctrl+click / middle-click open in a new tab. |
| **Toolbar button** | Same as **Permissions**, for the active tab. Works on *any* SharePoint host, including on-prem farms, without extra setup. Ctrl+click or middle-click opens a new tab. A red **!** badge means the page isn't SharePoint. |
| **Alt+Shift+P** | Keyboard shortcut for the toolbar button. Change it in `about:addons` → gear icon → *Manage Extension Shortcuts*. |

The web is taken from the page's `_spPageContextInfo.webServerRelativeUrl` combined with the
URL you're actually on (so subsites resolve correctly and a misconfigured AAM/public URL can't
redirect you to the wrong host). If no page context is available it falls back to the URL
(`/sites/x`, `/teams/x`, or the path before `/_layouts/`).

### Options (`about:addons` → SharePoint QuickPerms → Options)

- Show/hide the floating button, bottom-right or bottom-left.
- **On-prem hosts**: add e.g. `https://sharepoint.contoso.local` to get the floating button there
  too (Firefox asks for permission for that host). The toolbar button/shortcut doesn't need this.

## Install

Release Firefox only installs add-ons signed by Mozilla. Pick one:

### A. Quick test (removed when Firefox restarts)

1. Download this repository (green **Code** button → **Download ZIP**) and extract it, e.g. to `C:\Tools\sp-quickperms`.
2. In Firefox open `about:debugging#/runtime/this-firefox`.
3. Click **Load Temporary Add-on…** and select `C:\Tools\sp-quickperms\manifest.json`.

### B. Permanent install: self-sign as "unlisted" (free, not published publicly)

1. Install Node.js LTS (PowerShell):
   ```powershell
   winget install OpenJS.NodeJS.LTS
   ```
   Close and reopen PowerShell afterwards so `npx` is on PATH.
2. Sign in / create an account at <https://addons.mozilla.org>, then open
   <https://addons.mozilla.org/developers/addon/api/key/> and click **Generate new credentials**.
   You get a *JWT issuer* (API key) and *JWT secret*.
3. Sign it (the keys are passed as environment variables so they don't end up in your history file):
   ```powershell
   cd C:\Tools\sp-quickperms
   $env:WEB_EXT_API_KEY    = Read-Host 'JWT issuer'
   $env:WEB_EXT_API_SECRET = Read-Host 'JWT secret'
   npx web-ext sign --channel=unlisted
   ```
   Mozilla's automated review usually finishes within a few minutes. The signed file lands in
   `C:\Tools\sp-quickperms\web-ext-artifacts\…xpi`.
4. Drag the `.xpi` onto a Firefox window (or *File → Open File…*) and click **Add**.

To publish a change later: bump `"version"` in `manifest.json` (e.g. `1.0.1`) and repeat step 3.

### C. Deploy to admin workstations by GPO

With the Firefox ADMX templates, set **Extensions → Extension Management** (`ExtensionSettings`)
to the signed XPI hosted on an internal web server:

```json
{
  "{44498f9f-6d7e-407b-81f5-8296cbced42e}": {
    "installation_mode": "force_installed",
    "install_url": "https://intranet.contoso.local/addons/sp-quickperms.xpi"
  }
}
```

## Permissions requested

- `https://*.sharepoint.com/*` – inject the floating button on SharePoint Online.
- `activeTab`, `scripting` – let the toolbar button read the current page when you click it.
- `storage` – remember the button settings.
- Optional host permissions – only for on-prem hosts you add yourself in Options.

No data leaves your browser; the add-on makes no network requests.

## Files

```
manifest.json        add-on definition
lib/sp.js            works out the web / list and builds the user.aspx URLs
content.js           floating in-page button
background.js        toolbar button, shortcut, on-prem content script registration
options/             options page
icons/icon.svg
```
