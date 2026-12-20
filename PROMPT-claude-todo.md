# Build a To-Do app inside Excel with Claude Code: video prompt

**Before you record:**
- Use Claude Code on your own computer (the Code tab in the Claude desktop app, or
  `claude` in a terminal), not a cloud session, because it needs your Excel and your
  GitHub sign-in.
- Start in an empty folder. Have Node.js, git and the GitHub CLI installed, and run
  `gh auth login` once before filming.
- Claude Code asks before running commands. Approve them as they come up, or switch to
  auto mode first so the build runs without stopping.
- Have a blank Excel workbook open for the reveal. The app sets up its own table.

Paste everything below the line.

---

Build **Excel To-Do**: an Excel add-in that gives me a clean to-do list app inside Excel,
with every task stored as a row in an Excel Table. Then host it free on GitHub Pages and
install it in my Excel for Mac. Do every step yourself and keep going until it's done;
only stop where a step says **(me)**.

**The data**
- One Excel Table named `Tasks` on a sheet named `Tasks`, with the columns:
  Done (TRUE/FALSE), Task, Due (date), Priority (High / Medium / Low), List (e.g. Work,
  Home), Notes.
- If the workbook has no `Tasks` table, show a "Set Up My To-Do List" button that creates
  the sheet and table, formats the Due column as a date, and adds 5 example tasks.
- Anything I change directly in the sheet shows up in the app straight away
  (`table.onChanged`, debounced), and anything I do in the app is written to the sheet.

**What it does**
- A quick-add bar at the top: type a task and press Enter to add it, due today.
- Each task is a row with a round checkbox. Ticking it sets Done to TRUE, crosses the task
  out and moves it to the bottom.
- Filter tabs with counts: **Today**, **Upcoming**, **Overdue**, **All**, **Done**.
  Overdue tasks show their date in red.
- A list picker built from the List column, and search.
- Tap a task to edit it: name, due date (date picker), priority, list (dropdown of
  existing lists plus "New list…"), notes. Delete needs a second click to confirm,
  because Office add-ins block `window.confirm`.
- A progress ring in the header showing today's tasks done, e.g. "3 of 5".
- "Clear Completed" removes all done tasks after a second-click confirm.
- Excel dates are serial numbers: convert them for display and write dates back as ISO
  text (`2026-12-20`).
- Outside Excel it runs in demo mode with sample tasks, so it can be tested in a browser.

**Look and feel:** premium and Apple-like, inspired by a polished reminders app. A
gradient top bar (teal `#0d9488` → sky blue `#0284c7` → indigo `#4f46e5`) with a big white
title and the progress ring. White rounded cards with soft shadows. Priority shows as a
small coloured flag (High red, Medium amber, Low grey). Each list gets its own colour dot.
A satisfying tick animation when a task is completed. Automatic dark mode.

**How to build it**
- Plain HTML, CSS and JavaScript modules, no build step: `src/taskpane.html`,
  `src/taskpane.css`, `src/app.js` (UI), `src/data.js` (an Excel adapter using Office.js
  ExcelApi 1.7 plus a demo adapter with the same functions), `src/commands.html`, and PNG
  icons at 16, 32, 64 and 80 px.
- `manifest.xml` (TaskPaneApp, permission ReadWriteDocument) with a "To-Do" ribbon tab
  and an "Open To-Do" button, plus the same button on the Home tab.

**Check your work**
- Serve `src` locally and test demo mode in a browser at 360 px wide, in light and dark
  mode: quick-add, tick and untick, each filter, edit, delete, clear completed, search.
  Fix anything broken.
- Validate the manifest with `npx --yes office-addin-manifest validate`. Excel silently
  ignores an invalid manifest. Don't include an empty `<AppDomains />` element.

**Publish and install**
- Create a public GitHub repo called `excel-todo-addin` with `gh`, add a `.nojekyll` file,
  push, turn on GitHub Pages from `main`, and wait until it's live. Point the manifest at
  `https://<my-username>.github.io/excel-todo-addin/src/...` and confirm the URLs load.
- Copy the manifest into `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef/`
  and add an `npm run sideload:mac` script that does it.
- **(me)** I'll quit Excel with ⌘Q and reopen it. Don't quit it for me.

**Finish with** the live URL and the exact clicks I need: the **To-Do** tab → **Open
To-Do** → **Set Up My To-Do List**. Put the same steps in a README.
