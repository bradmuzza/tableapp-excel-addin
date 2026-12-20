// CRM: contacts, a deal pipeline and follow-ups, on top of two Excel Tables.
import { createStore } from '../shared/store.js';
import {
  $, el, today, addDays, daysFromToday, friendlyDate, money, moneyShort,
  avatar, tag, toast, armed, run, debounce,
} from '../shared/ui.js';

const STATUSES = ['Lead', 'Prospect', 'Customer', 'Lost'];
const STAGES = ['New', 'Qualified', 'Proposal', 'Won', 'Lost'];
const STATUS_TONES = [[/^lead$/i, 210], [/^prospect$/i, 32], [/^customer$/i, 145], [/^lost$/i, 350]];
const STAGE_TONES = [[/^new$/i, 248], [/^qualified$/i, 210], [/^proposal$/i, 32], [/^won$/i, 145], [/^lost$/i, 350]];
const isOpenDeal = (d) => d.Stage !== 'Won' && d.Stage !== 'Lost';

const schema = {
  Contacts: {
    sheet: 'Contacts',
    style: 'TableStyleMedium2',
    columns: [
      { name: 'Name' }, { name: 'Company' }, { name: 'Email' }, { name: 'Phone' }, { name: 'Status' },
      { name: 'Last Contacted', type: 'date' }, { name: 'Next Follow-up', type: 'date' }, { name: 'Notes' },
    ],
    sample: () => [
      { Name: 'Olivia Bennett', Company: 'Northwind Traders', Email: 'olivia@northwind.example', Phone: '0412 555 018', Status: 'Customer', 'Last Contacted': addDays(today(), -6), 'Next Follow-up': addDays(today(), 8), Notes: 'Happy with support. Ask about the licence upgrade.' },
      { Name: 'Marcus Chen', Company: 'Bluegum Logistics', Email: 'marcus@bluegum.example', Phone: '0423 555 207', Status: 'Prospect', 'Last Contacted': addDays(today(), -10), 'Next Follow-up': today(), Notes: 'Waiting on board approval for the fleet rollout.' },
      { Name: 'Priya Sharma', Company: 'Harbour Health', Email: 'priya@harbourhealth.example', Phone: '0434 555 316', Status: 'Lead', 'Last Contacted': addDays(today(), -9), 'Next Follow-up': addDays(today(), -2), Notes: '' },
      { Name: "Jack O'Connor", Company: 'Red Earth Mining', Email: 'jack@redearth.example', Phone: '0445 555 425', Status: 'Customer', 'Last Contacted': addDays(today(), -30), 'Next Follow-up': addDays(today(), 3), Notes: 'Prefers phone calls.' },
      { Name: 'Sofia Rossi', Company: 'Coastal Cafés', Email: 'sofia@coastalcafes.example', Phone: '0456 555 534', Status: 'Lead', 'Last Contacted': '', 'Next Follow-up': addDays(today(), 1), Notes: 'Met at the expo.' },
      { Name: 'Liam Walker', Company: 'Summit Builders', Email: 'liam@summit.example', Phone: '0467 555 643', Status: 'Lost', 'Last Contacted': addDays(today(), -60), 'Next Follow-up': '', Notes: 'Went with a cheaper supplier.' },
    ],
  },
  Deals: {
    sheet: 'Deals',
    style: 'TableStyleMedium9',
    columns: [
      { name: 'Deal' }, { name: 'Contact' }, { name: 'Value', type: 'currency' }, { name: 'Stage' }, { name: 'Close Date', type: 'date' },
    ],
    sample: () => [
      { Deal: 'Annual support plan', Contact: 'Olivia Bennett', Value: 24000, Stage: 'Won', 'Close Date': today() },
      { Deal: 'Licence upgrade', Contact: 'Olivia Bennett', Value: 12000, Stage: 'New', 'Close Date': addDays(today(), 21) },
      { Deal: 'Fleet tracking rollout', Contact: 'Marcus Chen', Value: 58000, Stage: 'Proposal', 'Close Date': addDays(today(), 14) },
      { Deal: 'Clinic booking system', Contact: 'Priya Sharma', Value: 32000, Stage: 'Qualified', 'Close Date': addDays(today(), 30) },
      { Deal: 'Site safety app', Contact: "Jack O'Connor", Value: 75000, Stage: 'Proposal', 'Close Date': addDays(today(), 7) },
      { Deal: 'Loyalty program', Contact: 'Sofia Rossi', Value: 9500, Stage: 'New', 'Close Date': addDays(today(), 45) },
      { Deal: 'Tender portal', Contact: 'Liam Walker', Value: 41000, Stage: 'Lost', 'Close Date': addDays(today(), -20) },
    ],
  },
};

const state = {
  store: null, contacts: [], deals: [],
  tab: 'contacts', status: 'All', query: '',
  detail: null,   // { kind: 'contact' | 'deal', rec: row object, or null for a new one }
};
const wide = matchMedia('(min-width: 760px)');

// ---------------------------------------------------------------------------
// Start-up

async function init() {
  state.store = await createStore(schema);
  $('mode').textContent = state.store.kind === 'excel'
    ? 'Saved in the Contacts and Deals sheets of this workbook.'
    : 'Demo mode: open in Excel to keep your CRM in a workbook.';

  $('setup').onclick = () => run(async () => { await state.store.setUp(); await start(); toast('Your CRM is ready'); });
  $('refresh').onclick = () => run(reload);
  $('new').onclick = () => (state.tab === 'pipeline' ? openDeal(null) : openContact(null));
  $('tabs').onclick = (e) => {
    const t = e.target.closest('[data-tab]');
    if (t) { state.tab = t.dataset.tab; state.detail = null; layout(); render(); }
  };
  $('search').oninput = (e) => { state.query = e.target.value.toLowerCase(); renderContacts(); };
  document.querySelectorAll('[data-close]').forEach((b) => (b.onclick = closeDetail));
  document.querySelectorAll('[data-locate]').forEach((b) => (b.onclick = () => run(locate)));
  $('contact-form').onsubmit = (e) => { e.preventDefault(); run(saveContact); };
  $('deal-form').onsubmit = (e) => { e.preventDefault(); run(saveDeal); };
  $('delete-contact').onclick = () => run(deleteContact);
  $('delete-deal').onclick = () => run(deleteDeal);
  $('qa-log').onclick = () => run(() => logContact(state.detail.rec));
  wide.addEventListener('change', layout);
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && state.detail) closeDetail(); });

  await run(async () => ((await state.store.isSetUp()) ? start() : showSetup()));
}

function showSetup() {
  $('setup-view').hidden = false;
  ['stats', 'tabs', 'refresh', 'new'].forEach((id) => ($(id).hidden = true));
}

async function start() {
  $('setup-view').hidden = true;
  ['stats', 'tabs', 'refresh', 'new'].forEach((id) => ($(id).hidden = false));
  $('app').hidden = false;
  await reload();
  layout();
  state.store.onChange(['Contacts', 'Deals'], debounce(() => run(reload), 300));
}

async function reload() {
  [state.contacts, state.deals] = await Promise.all([state.store.all('Contacts'), state.store.all('Deals')]);
  render();
}

// One place decides what is visible. Narrow: a list OR a detail screen. Wide: side by side.
function layout() {
  const d = state.detail;
  document.body.classList.toggle('wide', wide.matches);
  document.body.classList.toggle('editing', Boolean(d));
  for (const t of ['contacts', 'pipeline', 'followups']) $(`${t}-view`).hidden = state.tab !== t;
  document.querySelectorAll('#tabs [data-tab]').forEach((b) => b.setAttribute('aria-selected', String(b.dataset.tab === state.tab)));
  $('main-pane').hidden = !wide.matches && Boolean(d);
  $('detail-pane').hidden = wide.matches ? !d && state.tab === 'pipeline' : !d;
  $('placeholder').hidden = Boolean(d);
  $('contact-detail').hidden = d?.kind !== 'contact';
  $('deal-detail').hidden = d?.kind !== 'deal';
  document.querySelectorAll('.back-label').forEach((b) => (b.textContent = wide.matches ? 'Close' : 'Back'));
  document.body.dataset.tab = state.tab;
}

// ---------------------------------------------------------------------------
// Rendering

const dealsFor = (name) => state.deals.filter((d) => d.Contact === name);
const isSelected = (kind, rec) => state.detail?.kind === kind && state.detail.rec?._row === rec._row;
const followUpDue = (c) => c['Next Follow-up'] && c['Next Follow-up'] <= today();

function render() {
  renderStats();
  renderContacts();
  renderBoard();
  renderFollowups();
  if (state.detail?.kind === 'contact' && state.detail.rec) renderContactDeals(state.detail.rec.Name);
}

function renderStats() {
  const month = today().slice(0, 7);
  const open = state.deals.filter(isOpenDeal).reduce((s, d) => s + d.Value, 0);
  const won = state.deals.filter((d) => d.Stage === 'Won' && String(d['Close Date']).startsWith(month)).reduce((s, d) => s + d.Value, 0);
  const due = state.contacts.filter(followUpDue).length;
  $('stat-pipeline').textContent = moneyShort(open);
  $('stat-won').textContent = moneyShort(won);
  $('stat-follow').textContent = due;
  $('follow-badge').textContent = due;
  $('follow-badge').hidden = !due;
}

function renderContacts() {
  $('status-chips').replaceChildren(...['All', ...STATUSES].map((s) => {
    const n = s === 'All' ? state.contacts.length : state.contacts.filter((c) => c.Status === s).length;
    const chip = el('button', { className: 'chip' }, s, el('span', { className: 'n', textContent: n }));
    chip.setAttribute('aria-pressed', String(state.status === s));
    chip.onclick = () => { state.status = s; renderContacts(); };
    return chip;
  }));

  const list = state.contacts
    .filter((c) => state.status === 'All' || c.Status === state.status)
    .filter((c) => !state.query || `${c.Name} ${c.Company} ${c.Email}`.toLowerCase().includes(state.query))
    .sort((a, b) => a.Name.localeCompare(b.Name));

  if (!list.length) {
    $('contacts').replaceChildren(el('li', { className: 'empty-list', textContent: state.query ? 'No matching contacts.' : 'No contacts here yet. Press + to add one.' }));
    return;
  }
  $('contacts').replaceChildren(...list.map((c) => {
    const open = dealsFor(c.Name).filter(isOpenDeal).reduce((s, d) => s + d.Value, 0);
    const li = el('li', { className: 'row' + (isSelected('contact', c) ? ' selected' : ''), tabIndex: 0 },
      avatar(c.Name),
      el('div', { className: 'body' },
        el('div', { className: 'title', textContent: c.Name }),
        el('div', { className: 'meta' },
          c.Company && el('span', { textContent: c.Company }),
          open > 0 && el('span', { className: 'open-value', textContent: `${moneyShort(open)} open` }))),
      c.Status && tag(c.Status, STATUS_TONES));
    li.onclick = () => openContact(c);
    li.onkeydown = (e) => { if (e.key === 'Enter') openContact(c); };
    return li;
  }));
}

function renderBoard() {
  $('board').replaceChildren(...STAGES.map((stage) => {
    const deals = state.deals.filter((d) => (d.Stage || 'New') === stage)
      .sort((a, b) => (a['Close Date'] || '9999').localeCompare(b['Close Date'] || '9999'));
    const total = deals.reduce((s, d) => s + d.Value, 0);
    const col = el('div', { className: 'column', style: `--h:${STAGE_TONES.find(([re]) => re.test(stage))[1]}` },
      el('div', { className: 'col-head' },
        el('span', { className: 'col-name' }, el('i'), stage, el('span', { className: 'n', textContent: deals.length })),
        el('span', { className: 'col-total', textContent: money(total) })),
      el('div', { className: 'cards' }, ...(deals.length ? deals.map(dealCard) : [el('div', { className: 'drop-hint', textContent: 'Drop deals here' })])));

    col.ondragover = (e) => { e.preventDefault(); col.classList.add('over'); };
    col.ondragleave = (e) => { if (!col.contains(e.relatedTarget)) col.classList.remove('over'); };
    col.ondrop = (e) => {
      e.preventDefault();
      col.classList.remove('over');
      const deal = state.deals.find((d) => String(d._row) === e.dataTransfer.getData('text/plain'));
      if (deal && deal.Stage !== stage) run(() => moveDeal(deal, stage));
    };
    return col;
  }));
}

function dealCard(d) {
  const i = STAGES.indexOf(d.Stage);
  const arrow = (dir, label) => {
    const b = el('button', { className: 'arrow', type: 'button', title: label, textContent: dir < 0 ? '‹' : '›' });
    b.disabled = i + dir < 0 || i + dir >= STAGES.length;
    b.onclick = (e) => { e.stopPropagation(); run(() => moveDeal(d, STAGES[i + dir])); };
    return b;
  };
  const days = d['Close Date'] ? daysFromToday(d['Close Date']) : null;
  const card = el('div', { className: 'card' + (isSelected('deal', d) ? ' selected' : ''), draggable: true, tabIndex: 0 },
    el('div', { className: 'card-title', textContent: d.Deal }),
    el('div', { className: 'card-contact' }, avatar(d.Contact || '?', 'avatar tiny'), d.Contact || 'No contact'),
    el('div', { className: 'card-foot' },
      el('span', { className: 'card-value', textContent: money(d.Value) }),
      d['Close Date'] && el('span', { className: 'card-date' + (isOpenDeal(d) && days < 0 ? ' late' : ''), textContent: friendlyDate(d['Close Date']) }),
      el('span', { className: 'arrows' }, arrow(-1, 'Previous stage'), arrow(1, 'Next stage'))));
  card.ondragstart = (e) => { e.dataTransfer.setData('text/plain', String(d._row)); card.classList.add('dragging'); };
  card.ondragend = () => card.classList.remove('dragging');
  card.onclick = () => openDeal(d);
  card.onkeydown = (e) => { if (e.key === 'Enter') openDeal(d); };
  return card;
}

function renderFollowups() {
  const t = today();
  const due = state.contacts.filter(followUpDue).sort((a, b) => a['Next Follow-up'].localeCompare(b['Next Follow-up']));
  const soon = state.contacts
    .filter((c) => c['Next Follow-up'] > t && c['Next Follow-up'] <= addDays(t, 7))
    .sort((a, b) => a['Next Follow-up'].localeCompare(b['Next Follow-up']));

  const row = (c, isDue) => {
    const days = daysFromToday(c['Next Follow-up']);
    const when = days < 0 ? `${-days} day${days === -1 ? '' : 's'} overdue` : friendlyDate(c['Next Follow-up']);
    const lastDay = friendlyDate(c['Last Contacted']);
    const last = lastDay ? `Last contact ${/^(Today|Yesterday)$/.test(lastDay) ? lastDay.toLowerCase() : lastDay}` : 'Never contacted';
    const done = el('button', { className: 'done-btn', type: 'button', textContent: 'Done' });
    done.onclick = (e) => { e.stopPropagation(); run(() => completeFollowUp(c)); };
    const li = el('li', { className: 'row' + (isSelected('contact', c) ? ' selected' : ''), tabIndex: 0 },
      avatar(c.Name),
      el('div', { className: 'body' },
        el('div', { className: 'title', textContent: c.Name }),
        el('div', { className: 'meta' }, el('span', { className: 'when' + (days < 0 ? ' late' : days === 0 ? ' now' : ''), textContent: when }), el('span', { textContent: last }))),
      isDue && done);
    li.onclick = () => openContact(c);
    return li;
  };

  $('followups').replaceChildren(
    el('h3', { className: 'section-title', textContent: 'Due now' }),
    el('ul', { className: 'group' }, ...(due.length ? due.map((c) => row(c, true)) : [el('li', { className: 'empty-list', textContent: "You're all caught up." })])),
    el('h3', { className: 'section-title', textContent: 'Coming up this week' }),
    el('ul', { className: 'group' }, ...(soon.length ? soon.map((c) => row(c, false)) : [el('li', { className: 'empty-list', textContent: 'Nothing scheduled.' })])));
}

// ---------------------------------------------------------------------------
// Detail screens

function fillForm(form, values) {
  form.querySelectorAll('[data-col]').forEach((input) => { input.value = values[input.dataset.col] ?? ''; });
}
function readForm(form) {
  const out = {};
  form.querySelectorAll('[data-col]').forEach((input) => {
    out[input.dataset.col] = input.type === 'number' ? Number(input.value) || 0 : input.value.trim();
  });
  return out;
}

function openContact(rec) {
  state.detail = { kind: 'contact', rec };
  const c = rec ?? { Status: 'Lead' };
  $('contact-title').textContent = rec ? 'Contact' : 'New Contact';
  $('contact-hero').replaceChildren(
    rec ? avatar(c.Name, 'avatar big') : el('div', { className: 'avatar big new', textContent: '+' }),
    el('div', { className: 'hero-name', textContent: rec ? c.Name : 'New contact' }),
    el('div', { className: 'hero-sub' }, rec ? [c.Company || 'No company', ' ', c.Status && tag(c.Status, STATUS_TONES)] : 'Fill in their details below'));
  $('quick-actions').hidden = !rec;
  if (rec) {
    $('qa-email').href = c.Email ? `mailto:${c.Email}` : '';
    $('qa-email').classList.toggle('disabled', !c.Email);
    $('qa-call').href = c.Phone ? `tel:${c.Phone.replace(/\s+/g, '')}` : '';
    $('qa-call').classList.toggle('disabled', !c.Phone);
  }
  fillForm($('contact-form'), c);
  $('contact-deals-wrap').hidden = !rec;
  if (rec) renderContactDeals(c.Name);
  $('delete-contact').hidden = !rec;
  document.querySelector('#contact-detail [data-locate]').hidden = !rec || state.store.kind !== 'excel';
  layout();
  render();
  $('detail-pane').scrollTop = 0;
  if (!rec) $('contact-form').querySelector('[data-col=Name]').focus();
}

function renderContactDeals(name) {
  const deals = dealsFor(name);
  const add = el('li', { className: 'row add-row', tabIndex: 0 }, el('span', { className: 'plus', textContent: '+' }), el('div', { className: 'body', textContent: 'Add Deal' }));
  add.onclick = () => openDeal(null, { Contact: name });
  $('contact-deals').replaceChildren(...deals.map((d) => {
    const li = el('li', { className: 'row deal-row', tabIndex: 0 },
      el('div', { className: 'body' },
        el('div', { className: 'title', textContent: d.Deal }),
        el('div', { className: 'meta' }, tag(d.Stage || 'New', STAGE_TONES), d['Close Date'] && el('span', { textContent: friendlyDate(d['Close Date']) }))),
      el('span', { className: 'deal-value', textContent: money(d.Value) }));
    li.onclick = () => openDeal(d);
    return li;
  }), add);
}

function openDeal(rec, preset = {}) {
  state.detail = { kind: 'deal', rec };
  const d = rec ?? { Stage: 'New', Value: '', 'Close Date': addDays(today(), 30), ...preset };
  $('deal-title').textContent = rec ? 'Deal' : 'New Deal';
  const names = [...new Set([...state.contacts.map((c) => c.Name), d.Contact].filter(Boolean))].sort();
  $('deal-contact').replaceChildren(el('option', { value: '', textContent: '—' }), ...names.map((n) => el('option', { value: n, textContent: n })));
  $('deal-stage').replaceChildren(...STAGES.map((s) => el('option', { value: s, textContent: s })));
  $('deal-hero').replaceChildren(
    el('div', { className: 'hero-value', textContent: rec ? money(d.Value) : '$0' }),
    el('div', { className: 'hero-name', textContent: rec ? d.Deal : 'New deal' }),
    el('div', { className: 'hero-sub' }, rec ? [d.Contact || 'No contact', ' ', tag(d.Stage || 'New', STAGE_TONES)] : 'Fill in the deal below'));
  fillForm($('deal-form'), d);
  $('delete-deal').hidden = !rec;
  document.querySelector('#deal-detail [data-locate]').hidden = !rec || state.store.kind !== 'excel';
  layout();
  render();
  $('detail-pane').scrollTop = 0;
  if (!rec) $('deal-form').querySelector('[data-col=Deal]').focus();
}

function closeDetail() {
  state.detail = null;
  layout();
  render();
}

// After saving, keep the record open on wide screens (find it again: positions may have moved).
async function afterSave(kind, find) {
  await reload();
  if (!wide.matches) return closeDetail();
  const list = kind === 'contact' ? state.contacts : state.deals;
  const rec = list.find(find);
  if (rec) (kind === 'contact' ? openContact : openDeal)(rec); else closeDetail();
}

// ---------------------------------------------------------------------------
// Actions

async function saveContact() {
  const v = readForm($('contact-form'));
  if (!v.Name) { toast('Every contact needs a name', true); return; }
  const rec = state.detail.rec;
  if (!rec) {
    await state.store.add('Contacts', v);
  } else {
    await state.store.update('Contacts', rec._row, v);
    // Deals link to contacts by name, so carry a rename through to their deals.
    if (v.Name !== rec.Name) {
      for (const d of dealsFor(rec.Name)) await state.store.update('Deals', d._row, { Contact: v.Name });
    }
  }
  toast(rec ? 'Contact saved' : 'Contact added');
  await afterSave('contact', (c) => c.Name === v.Name);
}

async function saveDeal() {
  const v = readForm($('deal-form'));
  if (!v.Deal) { toast('Give the deal a name', true); return; }
  const rec = state.detail.rec;
  if (rec) await state.store.update('Deals', rec._row, v);
  else await state.store.add('Deals', v);
  toast(rec ? 'Deal saved' : 'Deal added');
  await afterSave('deal', (d) => d.Deal === v.Deal && d.Contact === v.Contact);
}

async function deleteContact() {
  if (!armed($('delete-contact'), 'Tap Again to Delete')) return;
  await state.store.remove('Contacts', state.detail.rec._row);
  toast('Contact deleted');
  state.detail = null;
  await reload();
  layout();
}

async function deleteDeal() {
  if (!armed($('delete-deal'), 'Tap Again to Delete')) return;
  await state.store.remove('Deals', state.detail.rec._row);
  toast('Deal deleted');
  state.detail = null;
  await reload();
  layout();
}

async function moveDeal(deal, stage) {
  const changes = { Stage: stage };
  // A won deal closes today, so it counts towards "Won this month".
  if (stage === 'Won') changes['Close Date'] = today();
  await state.store.update('Deals', deal._row, changes);
  toast(stage === 'Won' ? `Won! ${money(deal.Value)} 🎉` : `Moved to ${stage}`);
  await reload();
}

async function logContact(c) {
  await state.store.update('Contacts', c._row, { 'Last Contacted': today() });
  toast(`Logged contact with ${c.Name.split(' ')[0]}`);
  await reload();
  const fresh = state.contacts.find((x) => x.Name === c.Name);
  if (fresh && state.detail?.kind === 'contact') openContact(fresh);
}

async function completeFollowUp(c) {
  await state.store.update('Contacts', c._row, { 'Last Contacted': today(), 'Next Follow-up': '' });
  toast(`Follow-up with ${c.Name.split(' ')[0]} done`);
  await reload();
}

function locate() {
  const { kind, rec } = state.detail;
  return state.store.select(kind === 'contact' ? 'Contacts' : 'Deals', rec._row);
}

init();
