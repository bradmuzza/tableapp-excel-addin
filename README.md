# Turn Excel into an app with Claude

Three example Excel add-ins, all built the same way: your data stays in Excel Tables, and a
web page (hosted free on GitHub Pages) gives you an app on top of it.

| App | What it shows | Folder |
|---|---|---|
| **TableApp** | Point it at *any* table and it builds the app for you | `src/` |
| **To-Do** | A purpose-built reminders app on a `Tasks` table | `todo/` |
| **CRM** | Contacts, a deal pipeline and follow-ups on `Contacts` and `Deals` tables | `crm/` |

To-Do and CRM share `shared/store.js` (reads and writes table rows as plain objects, and can
create its own tables in a blank workbook), `shared/ui.js` and `shared/base.css`. Each app
only adds its own screens and colours. Both have a **Set Up** button, so they work from a
blank workbook.

`npm run sideload:mac` installs all three in Excel for Mac (then quit and reopen Excel).
`npm run preview` serves everything at http://localhost:3001 for browser testing
(`/src/taskpane.html`, `/todo/`, `/crm/`), in demo mode.

---

## TableApp

Pick any Excel table and you get an app for it, in one of two places:

- **Side panel** (`manifest.xml`): opens from the **TableApp** ribbon tab or **Home > Open as App**, and stays open as you move between sheets.
- **On a sheet** (`manifest.content.xml`, "TableApp Sheet"): embedded on a worksheet like a chart, so the app can have its own sheet tab. It saves with the workbook. When it's wide, the list and form sit side by side.

Both use the same code, hosted on GitHub Pages at https://bradmuzza.github.io/tableapp-excel-addin/src/taskpane.html.

What the app does:

- **List**: one card per row, with search, sort by any column, and blanks sorted last.
- **Create / edit**: a form built from the table's columns. Each column gets a control that fits it (text, number, date picker, checkbox, dropdown, email, URL, multi-line).
- **Delete**: two-click confirm, removes the row from the sheet.
- **Calculated columns** show as read-only, and their formulas are kept when you save.
- **Live sync**: edits made in the grid refresh the app automatically.
- **No tables yet?** Select your data and click *Use selection as table*.

Plain HTML/JS with ES modules: no build step.

```
manifest.xml          side-panel add-in (TableApp ribbon tab + Home > Open as App), hosted URLs
manifest.content.xml  on-sheet add-in (TableApp Sheet), hosted URLs
manifest.local.xml    side-panel add-in pointing at https://localhost:3000, for development
src/taskpane.html   task pane markup
src/app.js          UI: list, form, CRUD flow
src/data.js         ExcelAdapter (Office.js) + MockAdapter (demo data for the browser)
src/schema.js       column-type inference and value conversion
```

## Run it in Excel

**Hosted (normal use).** No server needed:
- **Excel for Mac**: `npm run sideload:mac` installs both add-ins. Quit Excel (⌘Q) and reopen it.
  - Side panel: **TableApp** ribbon tab > **Open as App**.
  - On a sheet: add a sheet (e.g. "App"), then **Insert > Add-ins > My Add-ins > Developer Add-ins > TableApp Sheet**. Drag its corners to fill the sheet.
- **Excel on the web**: **Home > Add-ins > More Add-ins > My Add-ins > Upload My Add-in**, then pick `manifest.xml` or `manifest.content.xml`.
- **A whole team**: an admin uploads the manifests in Microsoft 365 admin centre > Settings > Integrated apps.

**Local development.** Serves `src` from this machine, so changes show up instantly:

1. Install the trusted localhost certificate (one time):
   ```bash
   npm run certs
   ```
2. Serve the add-in over HTTPS on port 3000:
   ```bash
   npm start
   ```
3. Load the manifest:
   - **Excel for Mac**: `npm run sideload:mac:local`, restart Excel, then Insert > Add-ins > My Add-ins > TableApp.
   - **Excel on the web**: Insert > Add-ins > Upload My Add-in > choose `manifest.local.xml`.
   - **Excel for Windows**: share a folder containing `manifest.xml`, add it under Trust Center > Trusted Add-in Catalogs, then Insert > My Add-ins > Shared Folder.
4. Click **Home > Open as App**.

## Try it in a browser

```bash
npm run preview
```
Open http://localhost:3001/taskpane.html. Make the window wider than 720px to see the side-by-side layout the sheet version uses. Outside Excel the app switches to demo mode with sample *Customers* and *Tasks* tables.

## Notes

- Rows are addressed by their position in the table. The app reloads after every write, so the positions stay correct, but sorting or filtering the sheet while a form is open can point that form at a different row.
- Dates are written as ISO text (`2026-12-20`), which Excel converts to a date.
- Text that starts with `=` is saved with a leading `'` so it can't turn into a formula.
