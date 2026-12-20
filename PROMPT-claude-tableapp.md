# Build TableApp with Claude Code: video prompt

**Before you record:**
- Use Claude Code on your own computer (the Code tab in the Claude desktop app, or
  `claude` in a terminal), not a cloud session, because it needs your Excel and your
  GitHub sign-in.
- Start in an empty folder. Have Node.js, git and the GitHub CLI installed, and run
  `gh auth login` once before filming.
- Claude Code asks before running commands. Approve them as they come up, or switch to
  auto mode first so the build runs without stopping.

Paste everything below the line.

---

Build **TableApp**: an Excel add-in that turns any Excel Table into a simple app where I can
view, search, add, edit and delete records. Then host it free on GitHub Pages and install
it in my Excel for Mac. Do every step yourself and keep going until it's done; only stop
where a step says **(me)**.

**What it does**
- A picker lists the workbook's Excel Tables. If there are none, a button turns my
  selection into a table.
- List view: one row per record with search, sort by any column, and a record count.
- Form view: a form built from the columns. Save writes straight to the sheet. Delete
  needs a second click to confirm (Office add-ins block `window.confirm`).
- The app refreshes by itself when I edit the sheet (`table.onChanged`, debounced).
- Each column gets the right control: date picker (numbers with a date number format;
  Excel dates are serial numbers), on/off switch (booleans), number, email, link,
  multi-line text (long text or headers like "Notes"), and a dropdown when a text column
  has 4+ rows and few distinct values. Formula columns are read-only and keep their formulas.
- Outside Excel it runs in demo mode with sample Customers and Tasks tables, so it can be
  tested in a browser.

**Two ways to open it**
1. **Side panel:** a "TableApp" ribbon tab with an "Open as App" button, plus the same
   button on the Home tab.
2. **On its own sheet:** a second content add-in, "TableApp Sheet", that sits on a
   worksheet like a chart (1000×680), using the same page with `?view=sheet`. When wider
   than 720 px, show the list on the left and the form on the right.

**Look and feel:** premium and Apple-like. A gradient top bar (indigo `#4338ca` → violet
`#6d28d9` → magenta `#a21caf`) with a big white table name, frosted search and round
buttons. White rounded cards with soft shadows. Each record gets a coloured avatar with its
initials. Dropdown values show as coloured tags (Active green, Lead blue, In Progress
amber, Churned red). Gradient Save button and switches. Automatic dark mode.

**How to build it**
- Plain HTML, CSS and JavaScript modules, no build step: `src/taskpane.html`,
  `src/taskpane.css`, `src/app.js` (UI), `src/data.js` (an Excel adapter using Office.js
  ExcelApi 1.7 plus a demo adapter with the same functions), `src/schema.js` (column
  types), `src/commands.html`, and PNG icons at 16, 32, 64 and 80 px.
- Two manifests: `manifest.xml` (side panel, TaskPaneApp) and `manifest.content.xml`
  (TableApp Sheet, ContentApp, its own GUID). Permission: ReadWriteDocument.

**Check your work**
- Serve `src` locally and test demo mode in a browser at 360 px and 1000 px wide, in light
  and dark mode: add, edit, delete, search, sort and switch tables. Fix anything broken.
- Validate both manifests with `npx --yes office-addin-manifest validate`. Excel silently
  ignores an invalid manifest. Don't include an empty `<AppDomains />` element.

**Publish and install**
- Create a public GitHub repo called `tableapp-excel-addin` with `gh`, add a `.nojekyll`
  file, push, turn on GitHub Pages from `main`, and wait until it's live. Point both
  manifests at `https://<my-username>.github.io/tableapp-excel-addin/src/...` and confirm
  the URLs load.
- Copy both manifests into
  `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef/` and add an
  `npm run sideload:mac` script that does it.
- **(me)** I'll quit Excel with ⌘Q and reopen it. Don't quit it for me.

**Finish with** the live URL and the exact clicks I need: the **TableApp** tab → **Open as
App**; and for the sheet version, add a sheet called "App", then **Insert → Add-ins → My
Add-ins → Developer Add-ins → TableApp Sheet**, and drag its corners to fill the sheet.
Put the same steps in a README.
