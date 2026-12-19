# TableApp: an Excel add-in that turns a table into a CRUD app

Open the task pane, pick any Excel table, and you get an app for it:

- **List**: one card per row, with search, sort by any column, and blanks sorted last.
- **Create / edit**: a form built from the table's columns. Each column gets a control that fits it (text, number, date picker, checkbox, dropdown, email, URL, multi-line).
- **Delete**: two-click confirm, removes the row from the sheet.
- **Calculated columns** show as read-only, and their formulas are kept when you save.
- **Live sync**: edits made in the grid refresh the app automatically.
- **No tables yet?** Select your data and click *Use selection as table*.

Plain HTML/JS with ES modules: no build step.

```
manifest.xml        Office add-in manifest (ribbon button: Home > Open as App)
src/taskpane.html   task pane markup
src/app.js          UI: list, form, CRUD flow
src/data.js         ExcelAdapter (Office.js) + MockAdapter (demo data for the browser)
src/schema.js       column-type inference and value conversion
```

## Run it in Excel

1. Install the trusted localhost certificate (one time):
   ```bash
   npm run certs
   ```
2. Serve the add-in over HTTPS on port 3000:
   ```bash
   npm start
   ```
3. Load the manifest:
   - **Excel for Mac**: `npm run sideload:mac`, restart Excel, then Insert > Add-ins > My Add-ins > TableApp.
   - **Excel on the web**: Insert > Add-ins > Upload My Add-in > choose `manifest.xml`.
   - **Excel for Windows**: share a folder containing `manifest.xml`, add it under Trust Center > Trusted Add-in Catalogs, then Insert > My Add-ins > Shared Folder.
4. Click **Home > Open as App**.

## Try it in a browser

```bash
npm run preview
```
Open http://localhost:3001/taskpane.html. Outside Excel the app switches to demo mode with sample *Customers* and *Tasks* tables.

## Notes

- Rows are addressed by their position in the table. The app reloads after every write, so the positions stay correct, but sorting or filtering the sheet while a form is open can point that form at a different row.
- Dates are written as ISO text (`2026-12-20`), which Excel converts to a date.
- Text that starts with `=` is saved with a leading `'` so it can't turn into a formula.
