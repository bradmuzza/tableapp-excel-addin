# Turn Excel into an app with Claude: prompt template

Paste everything below the line into Claude Code (the Code tab in the Claude desktop app),
in an empty folder. Only change the middle part, **"My app"**. The first and last parts stay
the same for every app.

Before you start: Excel (Microsoft 365), Node.js, git, and the GitHub CLI signed in
(`gh auth login`). Tip: switch Claude Code to auto mode so it doesn't stop to ask before
each command.

---

## What I want

Turn my Excel data into an app. Build it as an Excel add-in that keeps all the data in
Excel Tables in my workbook and gives me an app on top of it, to view, search, add, edit
and delete records. Host it free on GitHub Pages and install it in my Excel. Do every step
yourself, testing as you go, and only stop where it says **(me)**. When you're done, tell me
exactly where to click to open it.

## My app

[Describe your app here, in plain English:
- **Name and purpose:** what it's called, what it's for, who uses it.
- **The data:** each table and its columns. Mark the type where it matters: (date),
  (Yes/No), (money), or a fixed list like Option A / Option B / Option C. Say how tables
  link, e.g. "Deals has a Contact column holding a name from Contacts". Or: "Use my existing
  table called ___ and work out the columns from it."
- **What I want to do in it:** the main screens and actions, plus any special feature
  (a board you drag cards between, a progress ring, totals at the top, follow-up reminders).
- **Look:** two colours for the gradient header, e.g. teal → indigo.
- **Where it opens:** a side panel from its own ribbon tab, and optionally a full-width
  version that sits on its own sheet tab.
- **GitHub repo name:** e.g. excel-my-app.]

## Things we've learned: follow these

**The data**
- Never write over existing data. If the tables don't exist yet, show a **Set Up** button
  that creates the sheets and formatted tables with a few realistic sample rows, so the app
  works from a blank workbook.
- Keep it in sync both ways: app edits save straight to the sheet, and sheet edits show up in
  the app automatically (`table.onChanged`).
- Excel stores dates as serial numbers. Convert them for display, write them back as dates,
  and give date columns a date format.
- If one table links to another by name, carry a rename through to the linked rows.

**The app**
- Office add-ins block pop-up confirmations, so Delete needs a second click to confirm.
- Outside Excel, run in demo mode with sample data so it can be tested in a browser.
- Make it look premium and Apple-like: gradient header, rounded cards, coloured avatars and
  status tags, automatic dark mode. Design for a narrow side panel (about 360 px) first;
  when it's wider than about 720 px, show the list and the detail side by side.
- Plain HTML, CSS and JavaScript with no build step, so it's simple to host and change.

**Testing**
- Test every feature in a browser at side-panel width and full width, in light and dark
  mode, and fix anything broken before publishing.
- Validate every manifest with `npx --yes office-addin-manifest validate`. Excel silently
  ignores an invalid manifest: the add-in just never appears. Don't include an empty
  `<AppDomains />` element.
- A side panel and an on-sheet version are two separate add-ins: two manifests with
  different IDs, sharing the same page.

**Publishing and installing**
- Use a public GitHub repo with a `.nojekyll` file, turn on Pages, wait until it's live and
  check the URLs load. Only the code goes online; the data stays in the workbook.
- On a Mac, install by copying the manifest(s) into
  `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef/`.
- **(me)** Excel only loads new add-ins when it starts. I'll save my work, quit Excel with
  ⌘Q and reopen it. Don't quit it for me.
- In the README, explain: code changes go live after a push (close and reopen the panel to
  see them); manifest changes need a reinstall and an Excel restart; if Excel shows an old
  version, clear its add-in cache. Add-ins are installed per person, not saved in the file,
  so colleagues add the manifest themselves or an admin deploys it via Microsoft 365
  Integrated Apps. Some work accounts block self-installed add-ins.

---

## Examples of "My app"

**To-Do**
> To-Do: my personal task list. One table, **Tasks**: Done (Yes/No), Task, Due (date),
> Priority: High / Medium / Low, List, Notes. I want to quick-add a task by typing and pressing
> Enter, filter by Today, Upcoming, Overdue, All and Done, tick tasks off with a satisfying
> animation, see a progress ring for today, edit details and clear completed tasks.
> Teal → indigo. Side panel. Repo: excel-todo.

**CRM**
> CRM: keeps track of my customers and sales. **Contacts**: Name, Company, Email, Phone,
> Status: Lead / Prospect / Customer / Lost, Last Contacted (date), Next Follow-up (date),
> Notes. **Deals**: Deal, Contact (a name from Contacts), Value (money), Stage: New /
> Qualified / Proposal / Won / Lost, Close Date (date). I want to browse and filter contacts
> and see their deals, email or call them in one click, drag deals through a pipeline board,
> see follow-ups that are due, and totals at the top. Navy → cyan. Side panel plus a sheet
> dashboard. Repo: excel-crm.

**TableApp (any table)**
> TableApp: turns any table into an app. Use whichever Excel Table I pick and work out the
> columns from it (dates, Yes/No, numbers, and dropdowns for columns with a few repeating
> values). Search, sort, and add, edit and delete rows in a form; formula columns are
> read-only. Indigo → violet. Side panel plus a sheet version. Repo: excel-tableapp.
