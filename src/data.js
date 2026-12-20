// Data adapters. Both expose the same interface so the UI never touches Office.js directly:
//   kind, listTables(), read(name), create(name, values), update(name, index, values),
//   remove(name, index), select(name, index), onChange(name, cb) -> unsubscribe, tableFromSelection()
//
// `read` returns { headers, rows, formats, formulas }:
//   rows      2D array of raw cell values (dates are Excel serial numbers)
//   formats   one number format per column (from the first non-blank cell)
//   formulas  one formula per column from the first data row ('' if not a formula)
//
// In `create`/`update`, a value of `null` means "computed column: keep / fill the formula".

const isBlank = (v) => v === '' || v === null || v === undefined;

function columnFormats(values, numberFormat) {
  const cols = values[0]?.length ?? 0;
  return Array.from({ length: cols }, (_, c) => {
    const r = values.findIndex((row) => !isBlank(row[c]));
    return r >= 0 ? numberFormat[r][c] : 'General';
  });
}

export async function createAdapter() {
  if (window.Office) {
    const info = await Promise.race([
      Office.onReady(),
      new Promise((resolve) => setTimeout(() => resolve({}), 15000)),   // only if Office never loads
    ]);
    if (info.host === Office.HostType.Excel) return new ExcelAdapter();
  }
  return new MockAdapter();
}

class ExcelAdapter {
  kind = 'excel';

  listTables() {
    return Excel.run(async (ctx) => {
      const tables = ctx.workbook.tables.load('items/name');
      await ctx.sync();
      return tables.items.map((t) => t.name);
    });
  }

  read(name) {
    return Excel.run(async (ctx) => {
      const table = ctx.workbook.tables.getItem(name);
      const header = table.getHeaderRowRange().load('values');
      const body = table.getDataBodyRange().load('values,numberFormat,formulas');
      await ctx.sync();
      return {
        headers: header.values[0].map(String),
        rows: body.values,
        formats: columnFormats(body.values, body.numberFormat),
        formulas: body.formulas[0].map((f) => (typeof f === 'string' && f.startsWith('=') ? f : '')),
      };
    });
  }

  create(name, values) {
    return Excel.run(async (ctx) => {
      const table = ctx.workbook.tables.getItem(name);
      const body = table.getDataBodyRange().load('formulas,rowCount');
      await ctx.sync();
      const template = body.formulas[0];
      const isFormula = (f) => typeof f === 'string' && f.startsWith('=');
      const row = values.map((v, i) => (v === null ? (isFormula(template[i]) ? template[i] : '') : v));

      // A brand-new table has one empty placeholder row; fill it instead of appending below it.
      const onlyPlaceholder = body.rowCount === 1 && template.every((f) => isBlank(f) || isFormula(f));
      if (onlyPlaceholder) body.getRow(0).formulas = [row];
      else table.rows.add(null, [row]);
      await ctx.sync();
    });
  }

  update(name, index, values) {
    return Excel.run(async (ctx) => {
      const range = ctx.workbook.tables.getItem(name).rows.getItemAt(index).getRange().load('formulas');
      await ctx.sync();
      range.formulas = [range.formulas[0].map((f, i) => (values[i] === null ? f : values[i]))];
      await ctx.sync();
    });
  }

  remove(name, index) {
    return Excel.run(async (ctx) => {
      ctx.workbook.tables.getItem(name).rows.getItemAt(index).delete();
      await ctx.sync();
    });
  }

  select(name, index) {
    return Excel.run(async (ctx) => {
      const table = ctx.workbook.tables.getItem(name);
      table.worksheet.activate();
      table.rows.getItemAt(index).getRange().select();
      await ctx.sync();
    });
  }

  async onChange(name, cb) {
    const handle = await Excel.run(async (ctx) => {
      const h = ctx.workbook.tables.getItem(name).onChanged.add(async () => cb());
      await ctx.sync();
      return h;
    });
    return () =>
      Excel.run(handle.context, async (ctx) => {
        handle.remove();
        await ctx.sync();
      }).catch(() => {});
  }

  tableFromSelection() {
    return Excel.run(async (ctx) => {
      const range = ctx.workbook.getSelectedRange();
      const table = ctx.workbook.tables.add(range, true).load('name');
      await ctx.sync();
      return table.name;
    });
  }
}

// ---------------------------------------------------------------------------
// In-browser stand-in so the UI can be developed and tested outside Excel.

const isoToSerial = (iso) => {
  const [y, m, d] = iso.split('-').map(Number);
  return Date.UTC(y, m - 1, d) / 86400000 + 25569;
};

class MockAdapter {
  kind = 'mock';
  listeners = new Map();
  tables = {
    Customers: {
      headers: ['Name', 'Email', 'Company', 'Status', 'Deal Size', 'Signed', 'VIP', 'Notes', 'Deal (k)'],
      formats: ['General', 'General', 'General', 'General', '$#,##0', 'yyyy-mm-dd', 'General', 'General', '0.0'],
      formulas: ['', '', '', '', '', '', '', '', '=[@[Deal Size]]/1000'],
      compute: (r) => { r[8] = (Number(r[4]) || 0) / 1000; },
      rows: [
        ['Ada Lovelace', 'ada@analytical.io', 'Analytical Engines', 'Active', 48000, isoToSerial('2026-03-14'), true, 'Wants quarterly reviews.', 0],
        ['Grace Hopper', 'grace@cobol.dev', 'Compiler Co', 'Lead', 12500, '', false, '', 0],
        ['Alan Turing', 'alan@bletchley.uk', 'Enigma Labs', 'Active', 91000, isoToSerial('2025-11-02'), true, 'Renewal due in spring.', 0],
        ['Katherine Johnson', 'kj@orbit.space', 'Orbital Math', 'Churned', 7000, isoToSerial('2024-06-30'), false, 'Moved to in-house tooling.', 0],
        ['Linus Torvalds', 'linus@kernel.org', 'Kernel Works', 'Lead', 22000, '', false, '', 0],
        ['Margaret Hamilton', 'mh@apollo.nasa', 'Apollo Software', 'Active', 135000, isoToSerial('2026-01-20'), true, '', 0],
      ],
    },
    Tasks: {
      headers: ['Task', 'Owner', 'Priority', 'Due', 'Done'],
      formats: ['General', 'General', 'General', 'd mmm yyyy', 'General'],
      formulas: ['', '', '', '', ''],
      rows: [
        ['Send proposal', 'Ada', 'High', isoToSerial('2026-12-22'), false],
        ['Review contract', 'Alan', 'Medium', isoToSerial('2027-01-05'), false],
        ['Kickoff call', 'Grace', 'Low', isoToSerial('2026-12-18'), true],
      ],
    },
  };

  constructor() {
    Object.values(this.tables).forEach((t) => t.rows.forEach((r) => t.compute?.(r)));
  }

  #normalize(t, values, prev) {
    const row = values.map((v, i) => {
      if (v === null) return prev ? prev[i] : '';
      if (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(v)) return isoToSerial(v); // Excel parses dates
      return v;
    });
    t.compute?.(row);
    return row;
  }

  #emit(name) {
    setTimeout(() => this.listeners.get(name)?.forEach((cb) => cb()), 0);
  }

  async listTables() { return Object.keys(this.tables); }

  async read(name) {
    const { headers, rows, formats, formulas } = this.tables[name];
    return { headers, rows: rows.map((r) => [...r]), formats, formulas };
  }

  async create(name, values) {
    const t = this.tables[name];
    t.rows.push(this.#normalize(t, values));
    this.#emit(name);
  }

  async update(name, index, values) {
    const t = this.tables[name];
    t.rows[index] = this.#normalize(t, values, t.rows[index]);
    this.#emit(name);
  }

  async remove(name, index) {
    this.tables[name].rows.splice(index, 1);
    this.#emit(name);
  }

  async select() {}

  async onChange(name, cb) {
    if (!this.listeners.has(name)) this.listeners.set(name, new Set());
    this.listeners.get(name).add(cb);
    return () => this.listeners.get(name).delete(cb);
  }

  async tableFromSelection() {
    throw new Error('Select a range in Excel first (demo mode has no sheet).');
  }
}
