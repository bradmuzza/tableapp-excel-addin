// To-Do: a reminders-style app on top of an Excel Table called "Tasks".
import { createStore } from '../shared/store.js';
import { $, el, today, addDays, daysFromToday, friendlyDate, hueFor, toast, armed, run, debounce } from '../shared/ui.js';

const TABLE = 'Tasks';
const schema = {
  [TABLE]: {
    sheet: 'Tasks',
    style: 'TableStyleMedium6',
    columns: [
      { name: 'Done', type: 'bool' },
      { name: 'Task' },
      { name: 'Due', type: 'date' },
      { name: 'Priority' },
      { name: 'List' },
      { name: 'Notes' },
    ],
    sample: () => [
      { Done: false, Task: 'Reply to the accountant', Due: today(), Priority: 'High', List: 'Work' },
      { Done: true, Task: 'Book dentist appointment', Due: today(), Priority: 'Low', List: 'Personal' },
      { Done: false, Task: 'Call Sam about the proposal', Due: today(), Priority: 'Medium', List: 'Work' },
      { Done: false, Task: 'Renew car registration', Due: addDays(today(), -2), Priority: 'Medium', List: 'Personal' },
      { Done: false, Task: 'Prepare slides for Monday', Due: addDays(today(), 1), Priority: 'High', List: 'Work', Notes: 'Include the Q4 numbers.' },
      { Done: false, Task: 'Order printer ink', Due: addDays(today(), 4), Priority: 'Low', List: 'Home' },
    ],
  },
};

const PRIORITY_RANK = { High: 0, Medium: 1, Low: 2 };
const isOpen = (t) => !t.Done;
const FILTERS = [
  { id: 'today', label: 'Today', match: (t) => t.Due === today() },
  { id: 'upcoming', label: 'Upcoming', match: (t) => isOpen(t) && (!t.Due || t.Due > today()) },
  { id: 'overdue', label: 'Overdue', match: (t) => isOpen(t) && t.Due && t.Due < today(), alert: true },
  { id: 'all', label: 'All', match: () => true },
  { id: 'done', label: 'Done', match: (t) => t.Done },
];

const state = { store: null, tasks: [], filter: 'today', list: '', query: '', editing: null, priority: 'Medium' };

// ---------------------------------------------------------------------------

async function init() {
  state.store = await createStore(schema);
  $('mode').textContent = state.store.kind === 'excel'
    ? 'Saved in the Tasks sheet of this workbook.'
    : 'Demo mode: open in Excel to keep tasks in your workbook.';
  $('date-line').textContent = new Date().toLocaleDateString(undefined, { weekday: 'long', day: 'numeric', month: 'long' });

  $('setup').onclick = () => run(async () => { await state.store.setUp(); await start(); toast('Your to-do list is ready'); });
  $('quick-add').onsubmit = (e) => { e.preventDefault(); run(quickAdd); };
  $('list-filter').onchange = (e) => { state.list = e.target.value; render(); };
  $('search').oninput = (e) => { state.query = e.target.value.toLowerCase(); render(); };
  $('clear-done').onclick = () => run(clearDone);
  $('back').onclick = closeEdit;
  $('task-form').onsubmit = (e) => { e.preventDefault(); run(save); };
  $('delete').onclick = () => run(removeTask);
  $('locate').onclick = () => run(() => state.store.select(TABLE, state.editing._row));
  $('f-list').onchange = (e) => { $('new-list-row').hidden = e.target.value !== '__new'; if (!$('new-list-row').hidden) $('f-newlist').focus(); };
  $('f-priority').onclick = (e) => { if (e.target.dataset.p) setPriority(e.target.dataset.p); };
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && state.editing) closeEdit(); });

  await run(async () => ((await state.store.isSetUp()) ? start() : showSetup()));
}

function showSetup() {
  $('setup-view').hidden = false;
  $('quick-add').hidden = true;
  $('ring').hidden = true;
}

async function start() {
  $('setup-view').hidden = true;
  $('quick-add').hidden = false;
  $('ring').hidden = false;
  $('list-view').hidden = false;
  await reload();
  state.store.onChange([TABLE], debounce(() => run(reload), 300));
}

async function reload() {
  state.tasks = await state.store.all(TABLE);
  render();
}

// ---------------------------------------------------------------------------
// List

function lists() {
  return [...new Set(state.tasks.map((t) => t.List).filter(Boolean))].sort();
}

function sortTasks(a, b) {
  if (a.Done !== b.Done) return a.Done ? 1 : -1;
  const da = a.Due || '9999', db = b.Due || '9999';
  if (da !== db) return a.Done ? (da < db ? 1 : -1) : (da < db ? -1 : 1);
  return (PRIORITY_RANK[a.Priority] ?? 3) - (PRIORITY_RANK[b.Priority] ?? 3) || a.Task.localeCompare(b.Task);
}

function render() {
  const scoped = state.tasks.filter((t) =>
    (!state.list || t.List === state.list) &&
    (!state.query || `${t.Task} ${t.Notes} ${t.List}`.toLowerCase().includes(state.query)));

  // Filter chips with counts (open tasks, except the Done chip)
  $('filters').replaceChildren(...FILTERS.map((f) => {
    const hits = scoped.filter(f.match);
    const n = f.id === 'done' ? hits.length : hits.filter(isOpen).length;
    const chip = el('button', { className: 'chip' + (f.alert && n ? ' alert' : '') },
      f.label, el('span', { className: 'n', textContent: n }));
    chip.setAttribute('aria-pressed', String(state.filter === f.id));
    chip.onclick = () => { state.filter = f.id; render(); };
    return chip;
  }));

  // List picker
  const names = lists();
  if (state.list && !names.includes(state.list)) state.list = '';
  $('list-filter').replaceChildren(el('option', { value: '', textContent: 'All Lists' }),
    ...names.map((n) => el('option', { value: n, textContent: n })));
  $('list-filter').value = state.list;

  const filter = FILTERS.find((f) => f.id === state.filter);
  const shown = scoped.filter(filter.match).sort(sortTasks);
  $('tasks').replaceChildren(...(shown.length ? shown.map(taskRow) : [emptyRow()]));
  $('clear-done').hidden = !state.tasks.some((t) => t.Done) || !['all', 'done', 'today'].includes(state.filter);

  renderRing();
}

function emptyRow() {
  const text = {
    today: 'Nothing due today. Enjoy it, or add a task above.',
    upcoming: 'Nothing coming up.',
    overdue: "You're all caught up.",
    all: 'No tasks yet. Add one above.',
    done: 'Nothing completed yet.',
  }[state.filter];
  return el('li', { className: 'empty-list', textContent: state.query ? 'No matching tasks.' : text });
}

function taskRow(t) {
  const listHue = hueFor(t.List || 'Personal');
  const days = t.Due ? daysFromToday(t.Due) : null;
  const dueClass = t.Done ? '' : days < 0 ? 'overdue' : days === 0 ? 'today' : '';
  const dueText = t.Due ? (days < 0 && !t.Done ? `${friendlyDate(t.Due)} · ${-days}d overdue` : friendlyDate(t.Due)) : '';

  const check = el('button', { className: 'check', type: 'button', title: t.Done ? 'Mark not done' : 'Mark done' });
  check.setAttribute('aria-label', check.title);
  check.innerHTML = '<svg viewBox="0 0 20 20" aria-hidden="true"><path d="M5 10.5l3.2 3.2L15 6.8" /></svg>';
  check.onclick = (e) => { e.stopPropagation(); run(() => toggle(t, li)); };

  const li = el('li', { className: 'row task' + (t.Done ? ' done' : ''), tabIndex: 0, style: `--h:${listHue}` },
    check,
    el('div', { className: 'body' },
      el('div', { className: 'title', textContent: t.Task || '(untitled)' }),
      el('div', { className: 'meta' },
        dueText && el('span', { className: 'due ' + dueClass, textContent: dueText }),
        t.List && el('span', { className: 'list-tag' }, el('i'), t.List),
        t.Priority && t.Priority !== 'Medium' && !t.Done && flag(t.Priority),
        t.Notes && el('span', { className: 'note-dot', title: t.Notes, textContent: '¶' }))),
    el('span', { className: 'chev' }));
  li.onclick = () => openEdit(t);
  li.onkeydown = (e) => { if (e.key === 'Enter') openEdit(t); };
  return li;
}

function flag(priority) {
  const f = el('span', { className: `flag ${priority.toLowerCase()}`, title: `${priority} priority` });
  f.innerHTML = '<svg viewBox="0 0 16 16" aria-hidden="true"><path d="M4 14V2.5M4 3h7.5l-1.8 3 1.8 3H4" /></svg>';
  f.append(priority);
  return f;
}

function renderRing() {
  const due = state.tasks.filter((t) => t.Due === today());
  const done = due.filter((t) => t.Done).length;
  const pct = due.length ? done / due.length : 0;
  const c = 2 * Math.PI * 20;
  $('ring-arc').style.strokeDasharray = `${c * pct} ${c}`;
  $('ring-text').textContent = due.length ? `${done}/${due.length}` : '✓';
  $('ring').title = due.length ? `${done} of ${due.length} done today` : 'Nothing due today';
  $('ring').classList.toggle('complete', due.length > 0 && done === due.length);
}

// ---------------------------------------------------------------------------
// Actions

async function quickAdd() {
  const input = $('quick-input');
  const Task = input.value.trim();
  if (!Task) return;
  const Due = state.filter === 'upcoming' ? addDays(today(), 1) : today();
  await state.store.add(TABLE, { Done: false, Task, Due, Priority: 'Medium', List: state.list || lists()[0] || 'Personal' });
  input.value = '';
  if (['overdue', 'done'].includes(state.filter)) state.filter = 'today';
  await reload();
  toast(`Added to ${friendlyDate(Due)}`);
}

async function toggle(t, li) {
  li.classList.toggle('done', !t.Done);
  li.classList.add('ticking');
  await state.store.update(TABLE, t._row, { Done: !t.Done });
  if (!t.Done) toast('Nice work ✓');
  setTimeout(() => run(reload), 450);   // let the tick animation play before the list reorders
}

async function clearDone() {
  const done = state.tasks.filter((t) => t.Done);
  if (!armed($('clear-done'), `Clear ${done.length} Completed?`)) return;
  await state.store.removeMany(TABLE, done.map((t) => t._row));
  await reload();
  toast(`Cleared ${done.length} task${done.length === 1 ? '' : 's'}`);
}

// ---------------------------------------------------------------------------
// Edit screen

function setPriority(p) {
  state.priority = p;
  $('f-priority').querySelectorAll('button').forEach((b) => b.setAttribute('aria-checked', String(b.dataset.p === p)));
}

function openEdit(t) {
  const isNew = t === 'new';
  state.editing = t;
  const task = isNew ? { Task: '', Notes: '', Due: today(), Priority: 'Medium', List: state.list || lists()[0] || 'Personal', Done: false } : t;
  $('edit-title').textContent = isNew ? 'New Task' : 'Task Details';
  $('f-task').value = task.Task;
  $('f-notes').value = task.Notes;
  $('f-due').value = task.Due;
  $('f-done').checked = task.Done;
  setPriority(task.Priority || 'Medium');
  const names = [...new Set([...lists(), task.List].filter(Boolean))].sort();
  $('f-list').replaceChildren(...names.map((n) => el('option', { value: n, textContent: n })),
    el('option', { value: '__new', textContent: 'New List…' }));
  $('f-list').value = task.List || names[0] || '__new';
  $('new-list-row').hidden = $('f-list').value !== '__new';
  $('f-newlist').value = '';
  $('delete').hidden = isNew;
  $('locate').hidden = isNew || state.store.kind !== 'excel';
  $('list-view').hidden = true;
  $('edit-view').hidden = false;
  document.body.classList.add('editing');
  window.scrollTo(0, 0);
}

function closeEdit() {
  state.editing = null;
  $('edit-view').hidden = true;
  $('list-view').hidden = false;
  document.body.classList.remove('editing');
}

async function save() {
  const Task = $('f-task').value.trim();
  if (!Task) { $('f-task').focus(); toast('Give the task a name', true); return; }
  const List = $('f-list').value === '__new' ? $('f-newlist').value.trim() || 'Personal' : $('f-list').value;
  const values = { Task, Notes: $('f-notes').value.trim(), Due: $('f-due').value, Priority: state.priority, List, Done: $('f-done').checked };
  if (state.editing === 'new') await state.store.add(TABLE, values);
  else await state.store.update(TABLE, state.editing._row, values);
  closeEdit();
  await reload();
  toast('Saved');
}

async function removeTask() {
  if (!armed($('delete'), 'Tap Again to Delete')) return;
  await state.store.remove(TABLE, state.editing._row);
  closeEdit();
  await reload();
  toast('Task deleted');
}

init();
