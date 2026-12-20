# Build a simple CRM inside Excel with Claude Code: video prompt

**Before you record:**
- Use Claude Code on your own computer (the Code tab in the Claude desktop app, or
  `claude` in a terminal), not a cloud session, because it needs your Excel and your
  GitHub sign-in.
- Start in an empty folder. Have Node.js, git and the GitHub CLI installed, and run
  `gh auth login` once before filming.
- Claude Code asks before running commands. Approve them as they come up, or switch to
  auto mode first so the build runs without stopping.
- Have a blank Excel workbook open for the reveal. The app sets up its own tables.

Paste everything below the line.

---

Build **Excel CRM**: an Excel add-in that gives me a simple customer relationship manager
inside Excel, with contacts and deals stored as rows in Excel Tables. Then host it free on
GitHub Pages and install it in my Excel for Mac. Do every step yourself and keep going
until it's done; only stop where a step says **(me)**.

**The data**
- Excel Table `Contacts` on a sheet named `Contacts`: Name, Company, Email, Phone,
  Status (Lead / Prospect / Customer / Lost), Last Contacted (date), Next Follow-up (date),
  Notes.
- Excel Table `Deals` on a sheet named `Deals`: Deal, Contact (a contact's Name), Value
  (currency), Stage (New / Qualified / Proposal / Won / Lost), Close Date (date).
- If the tables are missing, show a "Set Up My CRM" button that creates both sheets and
  tables, applies date and currency formats, and adds 6 example contacts and 6 deals.
- Anything I change directly in the sheets shows up in the app straight away
  (`table.onChanged`, debounced), and anything I do in the app is written to the sheets.

**Three screens** (tabs at the top)
1. **Contacts:** search, filter by status, and one row per contact with a coloured
   initials avatar, company and a status tag. Tap a contact to see and edit their details,
   with their deals listed underneath and a "+ Deal" button. Buttons to email (`mailto:`)
   or call (`tel:`) them, and "Log Contact", which sets Last Contacted to today.
2. **Pipeline:** a board with one column per stage, showing deal cards with value and
   contact name, and each column's total value at the top. Moving a card to another stage
   (drag, or a stage dropdown on the card) updates the sheet.
3. **Follow-ups:** contacts whose Next Follow-up is today or earlier, overdue first in
   red, each with a "Done" button that logs the contact and clears the date.

- A summary strip above the tabs: total open pipeline value, deals won this month, and
  follow-ups due.
- Forms for adding and editing contacts and deals. Delete needs a second click to confirm,
  because Office add-ins block `window.confirm`. A deal's Contact field is a dropdown of
  existing contacts.
- Excel dates are serial numbers: convert them for display and write dates back as ISO
  text (`2026-12-20`). Show values as currency.
- Outside Excel it runs in demo mode with the same sample data, so it can be tested in a
  browser.

**Two ways to open it**
1. **Side panel:** a "CRM" ribbon tab with an "Open CRM" button, plus the same button on
   the Home tab.
2. **On its own sheet:** a second content add-in, "CRM Dashboard", that sits on a
   worksheet like a chart (1000×680), using the same page with `?view=sheet`. When wider
   than 720 px, show the list and the open record side by side, and the pipeline columns
   all in a row.

**Look and feel:** premium and Apple-like, like a modern sales app. A gradient top bar
(deep navy `#1e3a8a` → blue `#2563eb` → cyan `#06b6d4`) with a big white title and the
summary strip as frosted tiles. White rounded cards with soft shadows. Status and stage
tags in meaningful colours (Lead blue, Prospect amber, Customer green, Lost grey; Won
green, Lost red). Large, bold currency figures. Automatic dark mode.

**How to build it**
- Plain HTML, CSS and JavaScript modules, no build step: `src/taskpane.html`,
  `src/taskpane.css`, `src/app.js` (UI), `src/data.js` (an Excel adapter using Office.js
  ExcelApi 1.7 plus a demo adapter with the same functions), `src/commands.html`, and PNG
  icons at 16, 32, 64 and 80 px.
- Two manifests: `manifest.xml` (side panel, TaskPaneApp) and `manifest.content.xml`
  (CRM Dashboard, ContentApp, its own GUID). Permission: ReadWriteDocument.

**Check your work**
- Serve `src` locally and test demo mode in a browser at 360 px and 1000 px wide, in light
  and dark mode: add, edit and delete contacts and deals, move a deal between stages,
  complete a follow-up, search and filter. Check the summary numbers add up. Fix anything
  broken.
- Validate both manifests with `npx --yes office-addin-manifest validate`. Excel silently
  ignores an invalid manifest. Don't include an empty `<AppDomains />` element.

**Publish and install**
- Create a public GitHub repo called `excel-crm-addin` with `gh`, add a `.nojekyll` file,
  push, turn on GitHub Pages from `main`, and wait until it's live. Point both manifests at
  `https://<my-username>.github.io/excel-crm-addin/src/...` and confirm the URLs load. The
  repo only holds code; customer data stays in the workbook.
- Copy both manifests into
  `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef/` and add an
  `npm run sideload:mac` script that does it.
- **(me)** I'll quit Excel with ⌘Q and reopen it. Don't quit it for me.

**Finish with** the live URL and the exact clicks I need: the **CRM** tab → **Open CRM** →
**Set Up My CRM**; and for the dashboard, add a sheet called "Dashboard", then **Insert →
Add-ins → My Add-ins → Developer Add-ins → CRM Dashboard**, and drag its corners to fill
the sheet. Put the same steps in a README.
