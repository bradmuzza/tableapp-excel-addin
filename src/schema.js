// Turns a table's raw data into a list of form fields, and converts values
// between Excel cells and form inputs.
//
// Field: { col, label, type, options, readOnly }
// type is one of: text | longtext | number | date | boolean | choice | email | url

const isBlank = (v) => v === '' || v === null || v === undefined;

/**
 * Decide which form control a column should get.
 * @param {Array} values        the column's non-blank cell values (numbers, strings, booleans)
 * @param {string} numberFormat Excel number format of the column, e.g. 'General', 'yyyy-mm-dd', '$#,##0'
 * @param {string} header       the column's header text, e.g. 'Email'
 * @returns {string} one of the field types listed above
 */
export function inferFieldType(values, numberFormat, header) {
  if (values.length === 0) return 'text';
  const fmt = numberFormat.replace(/"[^"]*"|\[[^\]]*\]/g, ''); // drop literals and [colour] codes
  if (values.every((v) => typeof v === 'number') && /[dmy]/i.test(fmt)) return 'date';
  if (values.every((v) => typeof v === 'boolean')) return 'boolean';
  if (values.every((v) => typeof v === 'number')) return 'number';

  // TODO(human): classify text-like columns. Return 'email', 'url', 'choice',
  // 'longtext' or 'text'. `values` is never empty here, but may mix strings and numbers.
  // 'choice' renders a dropdown whose options are the column's existing distinct values.
  return 'text';
}

export function inferSchema({ headers, rows, formats, formulas }) {
  return headers.map((label, col) => {
    const values = rows.map((r) => r[col]).filter((v) => !isBlank(v));
    const type = inferFieldType(values, formats[col] ?? 'General', label);
    const options = type === 'choice' ? [...new Set(values.map(String))].sort() : [];
    return { col, label, type, options, readOnly: Boolean(formulas?.[col]) };
  });
}

// --- conversions -----------------------------------------------------------

const serialToISO = (n) => new Date(Math.round((n - 25569) * 86400000)).toISOString().slice(0, 10);
const truthy = (v) => v === true || /^(true|yes|y|1|x|✓)$/i.test(String(v).trim());

/** Raw cell value -> value for a form input. */
export function toInput(field, raw) {
  if (isBlank(raw)) return field.type === 'boolean' ? false : '';
  switch (field.type) {
    case 'date': return typeof raw === 'number' ? serialToISO(raw) : String(raw);
    case 'boolean': return truthy(raw);
    default: return raw;
  }
}

/** Form input -> value to write into the cell. */
export function toCell(field, input) {
  if (field.readOnly) return null;
  switch (field.type) {
    case 'number': return input === '' ? '' : Number(input);
    case 'boolean': return Boolean(input);
    case 'date': return input; // ISO text; Excel parses it into a date
    default: {
      const s = String(input ?? '');
      return s.startsWith('=') ? "'" + s : s; // never let typed text become a formula
    }
  }
}

/** Raw cell value -> short text for the list view. */
export function toDisplay(field, raw) {
  if (isBlank(raw)) return '';
  switch (field.type) {
    case 'date':
      return typeof raw === 'number'
        ? new Date(Math.round((raw - 25569) * 86400000)).toLocaleDateString(undefined, { timeZone: 'UTC', dateStyle: 'medium' })
        : String(raw);
    case 'number': return typeof raw === 'number' ? raw.toLocaleString() : String(raw);
    case 'boolean': return truthy(raw) ? 'Yes' : 'No';
    default: return String(raw);
  }
}

/** Value used when sorting a column. */
export function sortKey(field, raw) {
  if (isBlank(raw)) return null;
  return typeof raw === 'number' || typeof raw === 'boolean' ? Number(raw) : String(raw).toLowerCase();
}
