// Small UI helpers shared by the example apps.

export const $ = (id) => document.getElementById(id);

export const el = (tag, props = {}, ...kids) => {
  const node = Object.assign(document.createElement(tag), props);
  node.append(...kids.flat().filter((k) => k !== null && k !== undefined && k !== false));
  return node;
};

// ---- Dates (ISO strings, local calendar days) ------------------------------

const pad = (n) => String(n).padStart(2, '0');
export const iso = (d) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
export const today = () => iso(new Date());
export const addDays = (isoDate, n) => {
  const [y, m, d] = isoDate.split('-').map(Number);
  return iso(new Date(y, m - 1, d + n));
};
export const daysFromToday = (isoDate) => {
  const [y, m, d] = isoDate.split('-').map(Number);
  const [ty, tm, td] = today().split('-').map(Number);
  return Math.round((Date.UTC(y, m - 1, d) - Date.UTC(ty, tm - 1, td)) / 86400000);
};

export function friendlyDate(isoDate) {
  if (!isoDate) return '';
  const n = daysFromToday(isoDate);
  if (n === 0) return 'Today';
  if (n === 1) return 'Tomorrow';
  if (n === -1) return 'Yesterday';
  const [y, m, d] = isoDate.split('-').map(Number);
  const date = new Date(y, m - 1, d);
  const sameYear = y === new Date().getFullYear();
  if (n > 1 && n < 7) return date.toLocaleDateString(undefined, { weekday: 'long' });
  return date.toLocaleDateString(undefined, { day: 'numeric', month: 'short', ...(sameYear ? {} : { year: 'numeric' }) });
}

// ---- Money ----------------------------------------------------------------

export const money = (n) => '$' + Math.round(Number(n) || 0).toLocaleString();
export function moneyShort(n) {
  const v = Number(n) || 0;
  if (Math.abs(v) >= 1e6) return '$' + (v / 1e6).toFixed(v >= 1e7 ? 0 : 1).replace(/\.0$/, '') + 'M';
  if (Math.abs(v) >= 1e3) return '$' + (v / 1e3).toFixed(v >= 1e5 ? 0 : 1).replace(/\.0$/, '') + 'k';
  return '$' + Math.round(v);
}

// ---- Colour: the same text always gets the same colour ----------------------

const HUES = [248, 210, 172, 145, 32, 350, 282, 12];
export function hueFor(text, tones = []) {
  const s = String(text).trim();
  const tone = tones.find(([re]) => re.test(s));
  if (tone) return tone[1];
  let h = 0;
  for (const c of s) h = (h * 31 + c.codePointAt(0)) >>> 0;
  return HUES[h % HUES.length];
}

export function initials(text) {
  const words = String(text).trim().split(/\s+/).filter(Boolean);
  if (!words.length) return '?';
  return (words.length > 1 ? words[0][0] + words[words.length - 1][0] : words[0].slice(0, 2)).toUpperCase();
}

export const avatar = (text, cls = 'avatar') =>
  el('div', { className: cls, textContent: initials(text), style: `--h:${hueFor(text)}` });

export const tag = (text, tones) =>
  el('span', { className: 'pill', textContent: text, style: `--h:${hueFor(text, tones)}` });

// ---- Feedback ---------------------------------------------------------------

let toastTimer;
export function toast(message, isError = false) {
  const t = $('toast');
  t.textContent = message;
  t.className = 'show' + (isError ? ' error' : '');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => (t.className = ''), 2600);
}

// Office add-ins block window.confirm, so destructive buttons need a second click within 4 s.
export function armed(button, armedText) {
  if (button.dataset.armed) {
    delete button.dataset.armed;
    button.textContent = button.dataset.label;
    return true;
  }
  button.dataset.label ??= button.textContent;
  button.dataset.armed = '1';
  button.textContent = armedText;
  setTimeout(() => {
    if (button.dataset.armed) { delete button.dataset.armed; button.textContent = button.dataset.label; }
  }, 4000);
  return false;
}

export async function run(fn) {
  try {
    return await fn();
  } catch (err) {
    console.error(err);
    toast(err.message || String(err), true);
  }
}

export function debounce(fn, ms) {
  let t;
  return (...args) => { clearTimeout(t); t = setTimeout(() => fn(...args), ms); };
}
