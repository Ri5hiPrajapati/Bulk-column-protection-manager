# Bulk Column Protection Manager for Google Sheets

A self-installing Google Apps Script tool that **locks or unlocks specific columns across every Google Sheet inside a Drive folder**, restricting edit access to a whitelist of users — driven from a sidebar GUI.

Built for admins who maintain many similar spreadsheets (rosters, trackers, submission sheets) and need consistent, repeatable column-level permissions without opening each file by hand.

---

## Features

- **Sidebar control panel (GUI)** — no need to touch the script editor to run it.
- **Apply** and **Remove** modes — lock columns, or strip protections back out.
- **Dry run** — preview what would change without modifying any file.
- **Idempotent** — re-running *Apply* refreshes locks instead of stacking duplicates.
- **Per-file error isolation** — one bad file won't abort the whole batch.
- **Self-lock guard** — the control-panel spreadsheet is skipped automatically.
- **Subfolder recursion** (optional) and email/column validation up front.
- Cell-based config (`B1–B4`) as an alternative to the GUI.

---

## Quick install (manual — no tools required)

1. Open your Google Sheet → **Extensions → Apps Script**.
2. Replace the default `Code.gs` with [`src/Code.gs`](src/Code.gs).
3. Add a new HTML file named exactly **`Sidebar`** and paste in [`src/Sidebar.html`](src/Sidebar.html).
4. Open the manifest (**Project Settings → "Show appsscript.json"**) and replace it with [`src/appsscript.json`](src/appsscript.json).
5. **Save**, then run any function once (e.g. `setupConfigSheet`) to trigger the authorization prompt and approve the scopes.
6. Reload the spreadsheet. A **🔒 Permissions Manager** menu appears → **Open Control Panel**.

> **Important:** do not add `@OnlyCurrentDoc` to the script. It overrides the manifest scopes and breaks both the sidebar (`script.container.ui`) and cross-folder Drive access.

---

## Deploy with clasp (recommended for development)

[clasp](https://github.com/google/clasp) lets you push/pull the project from your machine and keep it in version control.

```bash
# one-time
npm install
npm run login                 # opens browser, authorize clasp

# create a fresh container-bound project against a NEW sheet
npm run create                # writes .clasp.json with a scriptId

# OR connect to an EXISTING script:
cp .clasp.json.example .clasp.json
#   then paste your scriptId (Apps Script → Project Settings → Script ID)

npm run push                  # uploads src/ to Apps Script
npm run open                  # opens the project in the browser
```

`.clasp.json` is git-ignored because it contains your private `scriptId`. Commit `.clasp.json.example` instead.

---

## Usage

In the sidebar (or in cells `B1–B4` if running from the menu):

| Field | Example | Notes |
|-------|---------|-------|
| Drive Folder Link / ID | `https://drive.google.com/drive/folders/1AbC...` | Full URL or bare ID |
| Sheet Scope | `All Sheets` or a tab name | `All Sheets` covers every tab |
| Columns to Protect | `A, C, F` | Comma-separated letters |
| Authorized Emails | `alice@x.com, bob@x.com` | Only these users keep edit access |

- **Apply Protections** locks the listed columns to the whitelist across all matching sheets.
- **Remove Protections** clears them. By default it only removes locks this tool created; tick *clear ALL protections* to remove every protection.
- **Dry run** reports counts without changing anything.

---

## Required OAuth scopes

| Scope | Why |
|-------|-----|
| `.../auth/spreadsheets` | Read config, apply range protections |
| `.../auth/drive` | List and open sheets inside the target folder |
| `.../auth/script.container.ui` | Show the sidebar / menu |

---

## Limitations

- `SpreadsheetApp.open()` runs once per file and counts against the 6-minute execution limit; very large folders may need to be split into subfolders.
- Range protection is a *soft* guardrail in Google Sheets (it warns/blocks editors), not encryption.

---

## License

[MIT](LICENSE) © RiShiPrajapati
