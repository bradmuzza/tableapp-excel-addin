// A tiny data layer for apps built on Excel Tables.
//
// An app describes its tables once:
//   { Tasks: { sheet: 'Tasks', columns: [{ name: 'Due', type: 'date' }, ...], sample: () => [{...}] } }
// Column types: text (default), date, bool, number, currency.
//
// Then reads and writes rows as plain objects; dates are ISO strings ('2026-12-20'):
//   store.all('Tasks')            -> [{ _row: 0, Task: 'Call Sam', Due: '2026-12-20', Done: false }, ...]
//   store.add('Tasks', { Task: 'New' })
//   store.update('Tasks', row, { Done: true })   // only the given fields change
//   store.remove('Tasks', row) / store.removeMany('Tasks', [rows])
//   store.onChange(['Tasks'], cb) -> unsubscribe   // fires when the sheet is edited directly
//
// In Excel it uses Office.js; in a plain browser it falls back to an in-memory demo store.

const FORMATS = { date: 'd mmm yyyy', currency: '$#,##0', number: 'General' };
const isBlank = (v) => v === '' || v === null || v === undefined;

const serialToIso = (n) => new Date(Math.round((n - 25569) * 86400000)).toISOString().slice(0, 10);
const isoToSerial = (iso) => {
  const [y, m, d] = iso.split('-').map(Number);
  return Date.UTC(y, m - 1, d) / 86400000 + 25569;
};

// Excel cell value -> app value
function fromCell(type, v) {
  if (isBlank(v)) return type === 'bool' ? false : '';
  switch (type) {
    case 'date': return typeof v === 'number' ? serialToIso(v) : String(v);
    case 'bool': return v === true || String(v).toUpperCase() === 'TRUE';
    case 'number':
    case 'currency': return typeof v === 'number' ? v : Number(String(v).replace(/[^0-9.-]/g, '')) || 0;
    default: return String(v);
  }
}

// App value -> Excel cell value. Dates go in as serial numbers so they stay real dates in any locale.
function toCell(type, v) {
  if (isBlank(v)) return type === 'bool' ? false : '';
  switch (type) {
    case 'date': return /^\d{4}-\d{2}-\d{2}$/.test(v) ? isoToSerial(v) : v;
    case 'bool': return Boolean(v);
    case 'number':
    case 'currency': return Number(v) || 0;
    default: return String(v);
  }
}

export async function createStore(schema) {
  if (window.Office) {
    const info = await Promise.race([
      Office.onReady(),
      new Promise((resolve) => setTimeout(() => resolve({}), 15000)),   // only if Office never loads
    ]);
    if (info.host === Office.HostType.Excel) return new ExcelStore(schema);
  }
  return new DemoStore(schema);
}

// ---------------------------------------------------------------------------

class ExcelStore {
  kind = 'excel';
  constructor(schema) { this.schema = schema; }

  type(table, header) {
    return this.schema[table].columns.find((c) => c.name === header)?.type ?? 'text';
  }

  isSetUp() {
    return Excel.run(async (ctx) => {
      const found = Object.keys(this.schema).map((n) => ctx.workbook.tables.getItemOrNullObject(n));
      await ctx.sync();
      return found.every((t) => !t.isNullObject);
    });
  }

  setUp() {
    return Excel.run(async (ctx) => {
      for (const [name, def] of Object.entries(this.schema)) {
        const existing = ctx.workbook.tables.getItemOrNullObject(name);
        await ctx.sync();
        if (!existing.isNullObject) continue;

        // Use the named sheet if it's new or empty; never write over someone's data.
        let sheet = ctx.workbook.worksheets.getItemOrNullObject(def.sheet);
        await ctx.sync();
        if (!sheet.isNullObject) {
          const used = sheet.getUsedRangeOrNullObject(true);
          await ctx.sync();
          if (!used.isNullObject) sheet = ctx.workbook.worksheets.add(`${def.sheet} ${Date.now() % 1000}`);
        } else {
          sheet = ctx.workbook.worksheets.add(def.sheet);
        }

        const cols = def.columns;
        const rows = def.sample();
        const data = [cols.map((c) => c.name), ...rows.map((r) => cols.map((c) => toCell(c.type, r[c.name])))];
        const range = sheet.getRangeByIndexes(0, 0, data.length, cols.length);
        range.values = data;
        cols.forEach((c, i) => {
          if (FORMATS[c.type]) {
            sheet.getRangeByIndexes(1, i, rows.length, 1).numberFormat = rows.map(() => [FORMATS[c.type]]);
          }
        });
        const table = sheet.tables.add(range, true);
        table.name = name;
        table.style = def.style ?? 'TableStyleMedium2';
        sheet.freezePanes.freezeRows(1);
        range.format.autofitColumns();
        await ctx.sync();
      }
    });
  }

  all(table) {
    return Excel.run(async (ctx) => {
      const t = ctx.workbook.tables.getItem(table);
      const head = t.getHeaderRowRange().load('values');
      const body = t.getDataBodyRange().load('values');
      await ctx.sync();
      const headers = head.values[0].map(String);
      return body.values
        .map((row, _row) => {
          const obj = { _row };
          headers.forEach((h, i) => { obj[h] = fromCell(this.type(table, h), row[i]); });
          return { obj, blank: row.every(isBlank) };
        })
        .filter((r) => !r.blank)
        .map((r) => r.obj);
    });
  }

  add(table, values) {
    return Excel.run(async (ctx) => {
      const t = ctx.workbook.tables.getItem(table);
      const head = t.getHeaderRowRange().load('values');
      const body = t.getDataBodyRange().load('values,rowCount');
      await ctx.sync();
      const row = head.values[0].map((h) => toCell(this.type(table, h), values[h]));
      // A new, empty table has one blank placeholder row: fill it instead of adding below it.
      if (body.rowCount === 1 && body.values[0].every(isBlank)) body.getRow(0).values = [row];
      else t.rows.add(null, [row]);
      await ctx.sync();
    });
  }

  update(table, index, changes) {
    return Excel.run(async (ctx) => {
      const t = ctx.workbook.tables.getItem(table);
      const head = t.getHeaderRowRange().load('values');
      const range = t.rows.getItemAt(index).getRange().load('values');
      await ctx.sync();
      range.values = [head.values[0].map((h, i) =>
        h in changes ? toCell(this.type(table, h), changes[h]) : range.values[0][i])];
      await ctx.sync();
    });
  }

  remove(table, index) { return this.removeMany(table, [index]); }

  removeMany(table, indexes) {
    return Excel.run(async (ctx) => {
      const rows = ctx.workbook.tables.getItem(table).rows;
      // Delete bottom-up so earlier positions stay valid.
      [...indexes].sort((a, b) => b - a).forEach((i) => rows.getItemAt(i).delete());
      await ctx.sync();
    });
  }

  select(table, index) {
    return Excel.run(async (ctx) => {
      const t = ctx.workbook.tables.getItem(table);
      t.worksheet.activate();
      t.rows.getItemAt(index).getRange().select();
      await ctx.sync();
    });
  }

  async onChange(tables, cb) {
    const handles = await Excel.run(async (ctx) => {
      const hs = tables.map((n) => ctx.workbook.tables.getItem(n).onChanged.add(async () => cb()));
      await ctx.sync();
      return hs;
    });
    return () => Excel.run(handles[0].context, async (ctx) => {
      handles.forEach((h) => h.remove());
      await ctx.sync();
    }).catch(() => {});
  }
}

// ---------------------------------------------------------------------------
// In-browser stand-in so the apps can be developed and demoed outside Excel.

class DemoStore {
  kind = 'demo';
  data = null;
  constructor(schema) { this.schema = schema; }

  async isSetUp() { return this.data !== null; }

  async setUp() {
    this.data = Object.fromEntries(Object.entries(this.schema).map(([name, def]) =>
      [name, def.sample().map((r) => ({ ...this.blank(name), ...r }))]));
  }

  blank(table) {
    return Object.fromEntries(this.schema[table].columns.map((c) => [c.name, c.type === 'bool' ? false : '']));
  }

  async all(table) { return this.data[table].map((r, _row) => ({ ...r, _row })); }
  async add(table, values) { this.data[table].push({ ...this.blank(table), ...values }); }
  async update(table, i, changes) { Object.assign(this.data[table][i], changes); }
  async remove(table, i) { this.data[table].splice(i, 1); }
  async removeMany(table, idx) { [...idx].sort((a, b) => b - a).forEach((i) => this.data[table].splice(i, 1)); }
  async select() {}
  async onChange() { return () => {}; }
}
