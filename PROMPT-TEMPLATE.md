# Turn Excel into an app with Claude: prompt template

Fill in the parts in **[brackets]**, then paste the prompt into Claude Code (the Code tab in the
Claude desktop app), in an empty folder. You only describe your data and the app you want;
the second half stays the same for every app.

You'll need Excel (Microsoft 365), Node.js, git, and the GitHub CLI signed in (`gh auth login`).

---

Turn Excel into an app for me.

**The app:** [App name]. [One sentence: what it's for and who uses it.]

**My data** lives in Excel Tables in my workbook:
- **[Table name]:** [Column], [Column (date)], [Column (Yes/No)], [Column: Option A / Option B / Option C], [Column (money)]
- **[Another table, if needed]:** [columns]. [How it links to the first table, e.g. "the Customer column holds a name from Customers".]

[Or, if the data already exists: "Use my existing table called [name] and work out the columns from it."]

**In the app I want to:**
- [The main list or screen, e.g. "see all records with search and filters by status"]
- [Adding and editing, e.g. "add and edit records in a simple form"]
- [The special feature, e.g. "a board with a column per stage I can drag cards between"]
- [A summary, e.g. "totals at the top: open value, won this month, items due"]

**Look and feel:** premium and Apple-like, with a [colour] → [colour] gradient header,
rounded cards, coloured avatars and status tags, and automatic dark mode.

**Where it opens:** in a side panel from its own **[App name]** ribbon tab
[, plus a full-width version that sits on its own sheet tab].

---

**How to build it (keep this part as it is):**
- Make it an Excel add-in: plain HTML, CSS and JavaScript, no build step, using Office.js
  to read and write the tables. Never write over my existing data.
- If the tables don't exist yet, show a **Set Up** button that creates the sheets and
  formatted tables with a few realistic sample rows.
- Keep the app in sync both ways: edits in the app save straight to the sheet, and edits in
  the sheet show up in the app automatically.
- Delete needs a second click to confirm (Office add-ins block pop-up confirmations).
- Outside Excel, run in demo mode with sample data so it can be tested in a browser.
- Test every feature in a browser at side-panel width (about 360 px) and full width, in
  light and dark mode, and fix anything broken.
- Validate every manifest with `npx --yes office-addin-manifest validate` (Excel silently
  ignores an invalid one; don't include an empty `<AppDomains />`).
- Publish it free on GitHub Pages in a public repo called **[repo-name]**, point the
  manifest at it and check the live URLs load. Only the code goes online; my data stays in
  the workbook.
- Install it in Excel for Mac by copying the manifest into
  `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef/`.
- **(me)** I'll quit Excel with ⌘Q and reopen it. Don't quit it for me.
- Finish by telling me exactly where to click to open the app.

---

## Worked examples

The three example apps in this repo, written as the top half of the template:

**TableApp (any table)**
> **The app:** TableApp. Turns any table in my workbook into an app.
> **My data:** use whichever Excel Table I pick, and work out the columns from it
> (dates, Yes/No, numbers, dropdowns for columns with a few repeating values).
> **In the app I want to:** pick a table; see its rows with search and sort; add, edit
> and delete rows in a form; keep formula columns read-only.
> **Look and feel:** indigo → violet gradient. **Where it opens:** side panel, plus a sheet version.

**To-Do**
> **The app:** To-Do. My personal task list.
> **My data:** **Tasks:** Done (Yes/No), Task, Due (date), Priority: High / Medium / Low, List, Notes.
> **In the app I want to:** quick-add a task by typing and pressing Enter; filter by Today,
> Upcoming, Overdue, All and Done; tick tasks off with a satisfying animation; see a
> progress ring for today; edit details; clear completed tasks.
> **Look and feel:** teal → indigo gradient. **Where it opens:** side panel.

**CRM**
> **The app:** CRM. Keeps track of my customers and sales.
> **My data:** **Contacts:** Name, Company, Email, Phone, Status: Lead / Prospect / Customer / Lost,
> Last Contacted (date), Next Follow-up (date), Notes. **Deals:** Deal, Contact (a name from
> Contacts), Value (money), Stage: New / Qualified / Proposal / Won / Lost, Close Date (date).
> **In the app I want to:** browse and filter contacts and see their deals; email or call
> them in one click; move deals through a pipeline board by dragging; see follow-ups that
> are due; summary totals at the top.
> **Look and feel:** navy → cyan gradient. **Where it opens:** side panel, plus a sheet dashboard.
