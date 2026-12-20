# Turn Excel into an app with Claude: prompt template

Paste everything below the line into Claude Code (the Code tab in the Claude desktop app),
in an empty folder. Only fill in **"My app"** at the bottom; leave the rest as it is.

Before you start: Excel (Microsoft 365), Node.js, git, and the GitHub CLI signed in
(`gh auth login`). Tip: switch Claude Code to auto mode so it doesn't stop before each command.

---

Turn my Excel data into an app. Build it as an Excel add-in: the data stays in Excel Tables
in my workbook and the app sits on top of it, so I can view, search, add, edit and delete
records. Host it free on GitHub Pages and install it in my Excel. Do every step yourself,
testing as you go, and only stop where it says **(me)**.

**Requirements**
- **Its own ribbon tab:** a tab named after the app with an "Open [app name]" button (and the
  same button on the Home tab) that opens the app in a side panel. In the manifest, put
  `<OfficeTab id="TabHome">` before `<CustomTab>` (the schema requires that order).
- **Embedded in its own sheet tab:** a second, on-sheet version of the app (a content add-in
  with its own manifest and ID, using the same page, named "[app name] Sheet", with
  RequestedWidth 1000 and RequestedHeight 700) that I can place on a worksheet so the app
  has a sheet tab of its own. When the app is wider than about 720 px, show the list
  and the selected record side by side.
- **Set Up button:** if the tables don't exist yet, create the sheets and formatted tables
  with a few realistic sample rows, so the app works from a blank workbook. Never write over
  existing data.
- **Two-way sync:** edits in the app save straight to the sheet, and edits made in the sheet
  show up in the app automatically. Find rows by their key column, not just their position,
  so sorting the sheet never sends an edit to the wrong row.
- **Dates and numbers:** Excel stores dates as serial numbers; convert them for display and
  write them back as real dates. Give date, money and number columns matching Excel number
  formats (set one format per cell when formatting a range).
- **Linked tables:** if one table refers to another by name, carry a rename through to the
  linked rows. Deleting a record that others link to keeps those rows and warns me.
- **Delete:** needs a second click to confirm (Office add-ins block pop-up confirmations).
- **Demo mode:** outside Excel, run with sample data so it can be tested in a browser, with
  `?blank=1` to start empty (to test Set Up). Only fall back to demo mode when Office isn't
  present; never because Excel is slow to load.
- **Look:** premium and Apple-like: gradient header in my colours, rounded cards, coloured
  avatars and status tags, automatic dark mode. Designed for a narrow side panel (about
  360 px) first.
- **Build:** plain HTML, CSS and JavaScript with Office.js, no build step. Require ExcelApi 1.7
  in the manifest, and check `Office.context.requirements.isSetSupported` before using any
  newer Excel feature (errors from Excel only appear at `context.sync()`).
- **Test:** every feature in a browser at side-panel width and full width, in light and dark
  mode. Fix anything broken before publishing.
- **Manifests:** validate each one with `npx --yes office-addin-manifest validate` (Excel
  silently ignores an invalid manifest). Don't include an empty `<AppDomains />` element.
- **Publish:** a public GitHub repo with a `.nojekyll` file and GitHub Pages turned on. Point
  the manifests at it and check the live URLs load. Only code goes online; data stays in my
  workbook.
- **Install:** on a Mac, copy both manifests into
  `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef/`, with an
  `npm run sideload:mac` script that does it.
- **(me)** Excel only loads new add-ins when it starts. I'll save my work, quit Excel with ⌘Q
  and reopen it. Don't quit it for me.
- **Finish** by telling me exactly where to click: the ribbon tab → Open button → Set Up;
  and for the sheet version: add a sheet, then Insert → Add-ins → My Add-ins → Developer
  Add-ins → the sheet version, and drag its corners to fill the sheet. Put the same steps
  in a README, plus: pushing code updates (then close and reopen the panel), how to install
  on Mac, Windows and Excel on the web, and that an admin can deploy it to everyone via
  Microsoft 365 Integrated Apps.

**My app**

[Describe your app in plain English:
- Name and purpose: what it's called, what it's for, who uses it.
- The data: each table and its columns, starting with the column that identifies each row
  (e.g. Name or SKU). Mark types where they matter: (date), (Yes/No), (number), (money), or a
  fixed list like Option A / Option B. Say how tables link. Or: "Use my existing table called
  ___ and work out the columns from it."
- What I want to do in it: the main screens, actions and any special features.
- Currency, if there's money: e.g. AUD ($).
- Colours: two for the gradient, e.g. teal → indigo.
- GitHub repo name.]

---

## Examples of "My app"

**To-Do**
> To-Do: my personal task list. One table, **Tasks**: Done (Yes/No), Task, Due (date),
> Priority: High / Medium / Low, List, Notes. I want to quick-add a task by typing and pressing
> Enter, filter by Today, Upcoming, Overdue, All and Done, tick tasks off with a satisfying
> animation, see a progress ring for today, edit details and clear completed tasks.
> Teal → indigo. Repo: excel-todo.

**CRM**
> CRM: keeps track of my customers and sales. **Contacts**: Name, Company, Email, Phone,
> Status: Lead / Prospect / Customer / Lost, Last Contacted (date), Next Follow-up (date),
> Notes. **Deals**: Deal, Contact (a name from Contacts), Value (money), Stage: New /
> Qualified / Proposal / Won / Lost, Close Date (date). I want to browse and filter contacts
> and see their deals, email or call them in one click, drag deals through a pipeline board,
> see follow-ups that are due, and totals at the top. Navy → cyan. Repo: excel-crm.

**Any table**
> TableApp: turns any table into an app. Use whichever Excel Table I pick and work out the
> columns from it (dates, Yes/No, numbers, and dropdowns for columns with a few repeating
> values). Search, sort, and add, edit and delete rows in a form; formula columns are
> read-only. Indigo → violet. Repo: excel-tableapp.
