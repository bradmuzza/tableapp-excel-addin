import { createAdapter } from './data.js';
import { inferSchema, toInput, toCell, toDisplay, sortKey } from './schema.js';

const $ = (id) => document.getElementById(id);
const el = (tag, props = {}, ...kids) => {
  const node = Object.assign(document.createElement(tag), props);
  node.append(...kids);
  return node;
};

const state = {
  adapter: null,
  table: null,      // current table name
  fields: [],       // inferred schema
  records: [],      // { index, values } — index is the row's position in the Excel table
  query: '',
  sortCol: -1,
  sortDir: 1,
  editing: null,    // record being edited, or 'new'
  hasTables: false,
  unsubscribe: null,
};

// ---------------------------------------------------------------------------
// Colour: avatars and tags get a hue from their text, so the same value is always the same colour.

const HUES = [248, 210, 172, 145, 32, 350, 282, 12];   // curated: indigo, sky, teal, green, amber, rose, violet, coral
const TONES = [                                       // well-known status words get meaningful colours
  [/^(active|done|complete|completed|won|paid|yes|approved|closed won)$/i, 145],
  [/^(lead|new|open|todo|to do|planned|prospect)$/i, 210],
  [/^(in progress|progress|review|pending|on hold|waiting|draft)$/i, 32],
  [/^(churned|lost|cancelled|canceled|overdue|blocked|rejected|no|closed lost)$/i, 350],
  [/^(high|urgent|critical)$/i, 12],
  [/^(medium|normal)$/i, 32],
  [/^(low)$/i, 172],
];

function hueFor(text) {
  const s = String(text).trim();
  const tone = TONES.find(([re]) => re.test(s));
  if (tone) return tone[1];
  let h = 0;
  for (const c of s) h = (h * 31 + c.codePointAt(0)) >>> 0;
  return HUES[h % HUES.length];
}

function initials(text) {
  const words = String(text).trim().split(/\s+/).filter(Boolean);
  if (!words.length) return '?';
  return (words.length > 1 ? words[0][0] + words[words.length - 1][0] : words[0].slice(0, 2)).toUpperCase();
}

const avatar = (text, cls = 'avatar') =>
  el('div', { className: cls, textContent: initials(text), style: `--h:${hueFor(text)}` });

// Wide enough for list and form side by side (the sheet version, or a widened pane).
const wide = matchMedia('(min-width: 720px)');
const sheetView = new URLSearchParams(location.search).get('view') === 'sheet';

// The one place that decides which views show. Narrow: list OR form. Wide: list AND form.
function layout() {
  const editing = state.editing !== null;
  document.body.classList.toggle('wide', wide.matches);
  $('empty-view').hidden = state.hasTables;
  $('list-view').hidden = !state.hasTables || (editing && !wide.matches);
  $('form-view').hidden = !state.hasTables || (!editing && !wide.matches);
  $('form-placeholder').hidden = editing;
  $('record-form').hidden = !editing;
  $('form-view').querySelector('.form-nav').hidden = !editing;
  $('back-label').textContent = wide.matches ? 'Close' : 'Back';
}

// ---------------------------------------------------------------------------
// Loading

async function init() {
  state.adapter = await createAdapter();
  $('mode').textContent = state.adapter.kind === 'excel'
    ? 'Connected to this workbook. Changes save straight to the sheet.'
    : 'Demo mode: open this in Excel to edit real tables.';
  document.body.classList.toggle('sheet', sheetView);
  wide.addEventListener('change', layout);
  layout();

  $('table-select').onchange = (e) => openTable(e.target.value);
  $('refresh').onclick = () => run(loadTables);
  $('new').onclick = () => openForm('new');
  $('back').onclick = closeForm;
  $('search').oninput = (e) => { state.query = e.target.value.toLowerCase(); renderList(); };
  $('sort').onchange = (e) => { state.sortCol = Number(e.target.value); renderList(); };
  $('sort-dir').onclick = () => { state.sortDir *= -1; $('sort-dir').textContent = state.sortDir > 0 ? '↑' : '↓'; renderList(); };
  $('record-form').onsubmit = (e) => { e.preventDefault(); run(save); };
  $('delete').onclick = () => run(remove);
  $('locate').onclick = () => run(() => state.adapter.select(state.table, state.editing.index));
  $('make-table').onclick = () => run(async () => loadTables(await state.adapter.tableFromSelection()));
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && state.editing) closeForm(); });

  await run(loadTables);
}

async function loadTables(preferred) {
  const tables = await state.adapter.listTables();
  const hasTables = tables.length > 0;
  state.hasTables = hasTables;
  layout();
  $('new').disabled = !hasTables;
  $('table-select').replaceChildren(...tables.map((t) => el('option', { value: t, textContent: t })));
  if (!hasTables) return;

  const pick = [preferred, state.table].find((t) => tables.includes(t)) ?? tables[0];
  $('table-select').value = pick;
  await openTable(pick);
}

async function openTable(name) {
  await state.unsubscribe?.();
  state.table = name;
  state.sortCol = -1;
  closeForm();
  await reload();
  state.unsubscribe = await state.adapter.onChange(name, debounce(() => run(reload), 300));
}

async function reload() {
  const data = await state.adapter.read(state.table);
  state.fields = inferSchema(data);
  state.records = data.rows
    .map((values, index) => ({ index, values }))
    .filter((r) => r.values.some((v) => v !== '' && v != null));

  $('sort').replaceChildren(
    el('option', { value: -1, textContent: 'Sheet order' }),
    ...state.fields.map((f) => el('option', { value: f.col, textContent: f.label })),
  );
  $('sort').value = state.sortCol;
  renderList();
}

// ---------------------------------------------------------------------------
// List view

function titleField() {
  return state.fields.find((f) => ['text', 'email'].includes(f.type) && !f.readOnly) ?? state.fields[0];
}

function visibleRecords() {
  let list = state.records;
  if (state.query) {
    list = list.filter((r) =>
      state.fields.some((f) => toDisplay(f, r.values[f.col]).toLowerCase().includes(state.query)));
  }
  if (state.sortCol >= 0) {
    const f = state.fields[state.sortCol];
    list = [...list].sort((a, b) => {
      const x = sortKey(f, a.values[f.col]);
      const y = sortKey(f, b.values[f.col]);
      if (x === y) return 0;
      if (x === null) return 1;   // blanks always last
      if (y === null) return -1;
      return (x < y ? -1 : 1) * state.sortDir;
    });
  }
  return list;
}

function renderList() {
  const list = visibleRecords();
  const title = titleField();
  const others = state.fields.filter((f) => f !== title && f.type !== 'longtext').slice(0, 4);

  $('count').textContent = state.query
    ? `${list.length} of ${state.records.length} records`
    : `${state.records.length} record${state.records.length === 1 ? '' : 's'}`;

  if (list.length === 0) {
    $('records').replaceChildren(el('li', { className: 'empty-list', textContent: state.query ? 'No matches.' : 'No records yet. Click + New to add one.' }));
    return;
  }

  $('records').replaceChildren(...list.map((r) => {
    const meta = others
      .map((f) => [f, toDisplay(f, r.values[f.col])])
      .filter(([, v]) => v !== '')
      .map(([f, v]) => f.type === 'choice'
        ? el('span', { className: 'pill', textContent: v, style: `--h:${hueFor(v)}` })
        : el('span', {}, el('b', { textContent: f.label + ': ' }), v));
    const selected = state.editing !== null && state.editing !== 'new' && state.editing.index === r.index;
    const name = toDisplay(title, r.values[title.col]) || '(untitled)';
    const li = el('li', { className: 'record' + (selected ? ' selected' : ''), tabIndex: 0 },
      avatar(name),
      el('div', { className: 'body' },
        el('div', { className: 'title', textContent: name }),
        el('div', { className: 'meta' }, ...meta)));
    li.onclick = () => openForm(r);
    li.onkeydown = (e) => { if (e.key === 'Enter') openForm(r); };
    return li;
  }));
}

// ---------------------------------------------------------------------------
// Form view

const INPUT_TYPES = { number: 'number', date: 'date', email: 'email', url: 'url', text: 'text' };

function buildControl(field, value) {
  const id = `f${field.col}`;
  if (field.type === 'boolean') {
    const box = el('input', { type: 'checkbox', id, name: id, checked: value, disabled: field.readOnly });
    return el('div', { className: 'field check' }, el('label', {}, box, field.label));
  }

  let input;
  if (field.type === 'longtext') {
    input = el('textarea', { value });
  } else if (field.type === 'choice') {
    const opts = new Set(field.options);
    if (value !== '') opts.add(String(value));
    input = el('select', {}, el('option', { value: '', textContent: '—' }),
      ...[...opts].map((o) => el('option', { value: o, textContent: o })));
    input.value = String(value);
  } else {
    input = el('input', { type: INPUT_TYPES[field.type] ?? 'text', value });
    if (field.type === 'number') input.step = 'any';
  }
  Object.assign(input, { id, name: id, disabled: field.readOnly });

  const hint = field.readOnly ? 'Calculated' : '';
  return el('div', { className: 'field' },
    el('label', { htmlFor: id }, field.label, el('span', { className: 'hint', textContent: hint })),
    input);
}

function openForm(record) {
  state.editing = record;
  const isNew = record === 'new';
  $('form-title').textContent = isNew ? `New ${singular(state.table)}` : `Edit ${singular(state.table)}`;
  const heroName = isNew ? '' : toDisplay(titleField(), record.values[titleField().col]);
  $('record-hero').replaceChildren(
    isNew ? el('div', { className: 'avatar big new', textContent: '+' }) : avatar(heroName || '?', 'avatar big'),
    el('div', { className: 'hero-name', textContent: isNew ? `New ${singular(state.table)}` : heroName || '(untitled)' }),
    el('div', { className: 'hero-sub', textContent: isNew ? `Adds a row to ${state.table}` : `${state.table} · row ${record.index + 1}` }));
  $('delete').hidden = isNew;
  $('locate').hidden = isNew || state.adapter.kind !== 'excel';
  $('fields').replaceChildren(...state.fields.map((f) =>
    buildControl(f, isNew ? toInput(f, '') : toInput(f, record.values[f.col]))));
  layout();
  renderList();
  $('fields').querySelector('input:not(:disabled),select,textarea')?.focus();
}

function closeForm() {
  state.editing = null;
  layout();
  if (state.fields.length) renderList();
}

function readForm() {
  return state.fields.map((f) => {
    const input = $(`f${f.col}`);
    return toCell(f, f.type === 'boolean' ? input.checked : input.value);
  });
}

async function save() {
  const form = $('record-form');
  if (!form.reportValidity()) return;
  const values = readForm();
  if (state.editing === 'new') {
    await state.adapter.create(state.table, values);
    toast('Record added');
  } else {
    await state.adapter.update(state.table, state.editing.index, values);
    toast('Changes saved');
  }
  closeForm();
  await reload();
}

async function remove() {
  const name = toDisplay(titleField(), state.editing.values[titleField().col]) || 'this record';
  if (!(await confirmDialog(`Delete “${name}”? This removes the row from the sheet.`))) return;
  await state.adapter.remove(state.table, state.editing.index);
  toast('Record deleted');
  closeForm();
  await reload();
}

// ---------------------------------------------------------------------------
// Helpers

// Office task panes block window.confirm, so use a two-click confirm on the button instead.
function confirmDialog(message) {
  const btn = $('delete');
  if (btn.dataset.armed) {
    delete btn.dataset.armed;
    btn.textContent = 'Delete Record';
    return Promise.resolve(true);
  }
  btn.dataset.armed = '1';
  btn.textContent = 'Tap Again to Delete';
  toast(message);
  setTimeout(() => { delete btn.dataset.armed; btn.textContent = 'Delete Record'; }, 4000);
  return Promise.resolve(false);
}

function singular(name) {
  return name.replace(/ies$/i, 'y').replace(/s$/i, '').toLowerCase();
}

function debounce(fn, ms) {
  let t;
  return (...args) => { clearTimeout(t); t = setTimeout(() => fn(...args), ms); };
}

let toastTimer;
function toast(message, isError = false) {
  const t = $('toast');
  t.textContent = message;
  t.className = 'show' + (isError ? ' error' : '');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => (t.className = ''), 3000);
}

async function run(fn) {
  try {
    await fn();
  } catch (err) {
    console.error(err);
    toast(err.message || String(err), true);
  }
}

init();
