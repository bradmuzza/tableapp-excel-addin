# Build TableApp: one prompt, end to end

Paste everything below the line into Claude Code (desktop app or CLI), in an empty folder.
It builds the add-in, tests it, hosts it on GitHub Pages and installs it in Excel.
You need: a Mac or PC with Excel (Microsoft 365), Node.js, git, and a GitHub account signed in with the `gh` CLI.

---

Build an Excel add-in called **TableApp** that turns any Excel Table into an app with a
create, read, update and delete (CRUD) interface, host it for free on GitHub Pages, and
install it in my Excel. Work through every step below yourself; stop only for the steps
marked **(me)**.

## 1. What the app does

- Lists every Excel Table in the workbook in a picker. If there are none, show a
  "Use Selection as Table" button that turns the current selection (with headers) into a table.
- **List view:** one row per record, with search across all columns, sort by any column
  (ascending/descending, blanks always last), and a record count ("3 of 12 records").
  Skip fully blank rows. The title is the first editable text/email column.
- **Form view (create and edit):** a form built from the table's columns, with a control per
  column type. Save writes straight back to the sheet. Delete removes the table row and
  needs a second click to confirm ("Tap Again to Delete"), because Office add-ins block
  `window.confirm()`. "Show in Sheet" selects the record's row in the grid.
- **Live sync:** subscribe to `table.onChanged` (debounced 300 ms) so edits made in the grid
  refresh the app automatically.
- **Calculated columns:** a column whose first data row holds a formula is read-only in
  the form (with a small "Calculated" badge). On save, pass `null` for that column and
  write the existing formula back, so a formula is never replaced by a fixed value.
  New rows get the formula filled in.
- **Demo mode:** outside Excel (plain browser), use a mock adapter with two sample tables
  (Customers with a calculated column, and Tasks) so the UI can be tested without Excel.

## 2. Column type inference (`schema.js`)

Decide each column's control from its values, its number format and its header:
- empty column → text
- all numbers and the number format contains d, m or y (after stripping quoted literals and
  `[...]` sections) → **date**. Excel stores dates as serial numbers (days since 1899-12-30;
  convert via 25569 offset to Unix days). Write dates back as ISO text (`2026-12-20`).
- all booleans → **switch**; all numbers → **number**
- text columns, checked in this order:
  - header matches /e-?mail/ or every value matches an email regex → **email**
  - header matches /url|website|link|site/ or every value starts with http(s):// → **url**
  - any value longer than 80 characters or containing a line break, or header matches
    /note|comment|description|details/ → **longtext** (multi-line)
  - at least 4 non-blank rows, 2–12 distinct values, and distinct values ≤ 60% of rows →
    **choice** (dropdown of the existing values, plus the current value)
  - otherwise **text**
- Always `String(v)` before regex tests; values can mix strings and numbers.
- Text that starts with `=` is saved with a leading `'` so it can't become a formula.

## 3. Architecture

Plain HTML/CSS/JS with ES modules, **no build step**:
```
manifest.xml          side-panel add-in, hosted URLs
manifest.content.xml  on-sheet (content) add-in, hosted URLs, its own GUID
manifest.local.xml    side-panel add-in pointing at https://localhost:3000, same GUID as manifest.xml
src/taskpane.html     markup (one page serves both add-ins)
src/taskpane.css      styles
src/app.js            controller: state, list, form, CRUD, layout()
src/data.js           ExcelAdapter (Office.js) + MockAdapter, same interface
src/schema.js         type inference and value conversion
src/commands.html     function file for ribbon commands
src/assets/icon-{16,32,64,80}.png   generate simple icons (e.g. with Python zlib)
```
- `createAdapter()` waits for `Office.onReady` with a 3-second timeout; host Excel →
  ExcelAdapter, otherwise MockAdapter.
- Adapter interface: `kind, listTables, read(name) → {headers, rows, formats, formulas},
  create, update(name, index, values), remove, select, onChange(name, cb) → unsubscribe,
  tableFromSelection`. Rows are addressed by position; reload after every write.
- When creating a row in a table that has only one completely blank row, fill that row
  instead of adding a new one.
- Requirements: `ExcelApi 1.7`. Permissions: `ReadWriteDocument`.

## 4. Two ways to show the app

- **Side panel (TaskPaneApp):** a custom ribbon tab "TableApp" (group "App", button
  "Open as App") **and** an "Open as App" button in a TableApp group on the Home tab.
  Both open the same task pane id.
- **On a sheet (ContentApp, "TableApp Sheet"):** the same page (`taskpane.html?view=sheet`)
  embedded on a worksheet like a chart, RequestedWidth 1000, RequestedHeight 680. It
  saves with the workbook, so the app can live on its own "App" sheet tab.
- **Responsive layout:** one `layout()` function decides what's visible. Under 720 px wide:
  list *or* form (form has a Back button). 720 px and wider: list on the left (300–400 px),
  form on the right, selected row highlighted, a "No Record Selected" placeholder when
  nothing is open, and Back becomes Close.

## 5. Design: premium "Iris" theme

Apple-quality feel, system font (SF Pro / Segoe UI Variable), automatic dark mode via
`prefers-color-scheme`.
- Sticky top bar with an indigo → violet → magenta gradient
  (`#4338ca → #6d28d9 → #a21caf`), large bold white table name as the picker, frosted
  round buttons (refresh, + new in solid white), frosted search field.
- Grouped white cards (16 px radius, soft layered shadows) on a pale lavender background
  with a faint violet glow; hairline separators; chevrons that nudge on hover.
- Each record gets a rounded-square **avatar** with its initials, coloured by hashing the
  title into 8 curated hues. **Tags** for dropdown values use the same hue method, but
  known status words get meaningful colours first: Active/Done/Won/Paid green;
  Lead/New/Open blue; In Progress/Pending/On Hold amber; Churned/Lost/Overdue/Blocked red.
  Drive each colour from a single `--h` CSS variable and adjust lightness for dark mode.
- Form: a header card with a big avatar, the record name and "Table · row N"; fields as
  label-left/value-right rows; gradient Save pill, gradient on/off switches, a gradient
  bar on the focused field, red Delete row.
- Dark mode: near-black navy background, `#16142b` cards, a deeper gradient.
- Toasts as a blurred pill at the bottom; respect `prefers-reduced-motion`.

## 6. Test before publishing

Serve `src` locally (`npx http-server src -p 3001`) and test in a browser in demo mode at
360 px and 1000 px wide, in light and dark mode: create, edit, save, delete (two-click),
search, sort, switch tables, and the wide side-by-side layout. Fix anything broken.

## 7. Validate the manifests (important)

Run `npx --yes office-addin-manifest validate` on **every** manifest and fix all errors.
Excel silently ignores an invalid manifest: the add-in just never appears. Known trap:
an empty `<AppDomains />` element is invalid; leave it out entirely.

## 8. Host on GitHub Pages

- Check `gh auth status`. **(me)** If not signed in, I'll run `gh auth login`.
- Create a **public** repo (free Pages needs public) named `tableapp-excel-addin`, add a
  `.nojekyll` file and a `.gitignore`, commit and push `main`.
- Enable Pages from `main` / root via `gh api`, wait until the build reports `built`, and
  check with curl that `taskpane.html`, `app.js` and an icon return 200.
- Point `manifest.xml` and `manifest.content.xml` at
  `https://<my-github-username>.github.io/tableapp-excel-addin/src/...`.
  The repo holds only code; workbook data never leaves Excel.

## 9. Install in Excel

- **Excel for Mac:** copy `manifest.xml` and `manifest.content.xml` into
  `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef/` (create it if missing).
  Add `package.json` scripts: `sideload:mac` (both hosted manifests),
  `sideload:mac:local` (local manifest only), `start` (HTTPS on 3000 with
  office-addin-dev-certs), `preview` (port 3001), `validate` (both manifests).
- **Excel on the web:** Home → Add-ins → More Add-ins → My Add-ins → Upload My Add-in.
- **Excel for Windows:** shared-folder catalog in Trust Center, or upload via the web.
- **(me)** Save my work and quit Excel with ⌘Q / close it fully, then reopen. Excel only
  reads new manifests at startup. Don't quit Excel for me.
- Side panel: **TableApp** ribbon tab → **Open as App**.
  On a sheet: add a sheet named "App", then Insert → Add-ins → My Add-ins →
  Developer Add-ins → **TableApp Sheet**, and drag its corners to fill the sheet.

## 10. Hand-over notes to include in your final message and the README

- Updates: push to `main`, wait about a minute, then close and reopen the panel. Manifest
  changes need a re-sideload and an Excel restart. If Excel shows an old version, quit it
  and clear `~/Library/Containers/com.microsoft.Excel/Data/Library/Caches/` and
  `.../Application Support/Microsoft/Office/16.0/Wef/`.
- Add-ins are per person, not per file. Colleagues each upload the manifest, or an admin
  deploys it to everyone via Microsoft 365 admin centre → Settings → Integrated apps.
  Some work tenants block self-installed add-ins; if TableApp never appears after a valid
  manifest and a restart, that policy is the likely cause.
- SharePoint can store the workbooks (the app works on them, including in Excel on the
  web), but it can't host the add-in's files.
- Data must be a real Excel Table (Ctrl/⌘ + T, "My table has headers"), with one header
  row, no merged cells and no subtotal rows inside the data. Date columns need a date
  number format, or they show as plain numbers.

Commit with clear messages as you go, and finish with a short summary, the live URL and
the exact steps I still need to do.
