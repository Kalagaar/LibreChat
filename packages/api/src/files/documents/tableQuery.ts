import { utils, SSF, read } from 'xlsx';
import type { CellObject, WorkBook } from 'xlsx';
import { prepareWorkbook, SPREADSHEET_LIMITS, SpreadsheetLimitError } from './workbook';
import { parseSpreadsheetBytes } from './excel';

export type TableSource = { csv: string } | { bytes: Buffer };
export interface TableQuery {
  op: 'describe' | 'rows' | 'aggregate' | 'compare';
  sheet?: number;
  otherSheet?: number;
  header?: number;
  columns?: string[];
  group?: string[];
  offset?: number;
  limit?: number;
  locale?: 'en' | 'it';
  filters?: { column: string; operator: 'eq' | 'prefix' | 'gt' | 'lt'; value: string }[];
}
export interface TableJob {
  inputs: TableSource[];
  query: TableQuery;
}

async function open(input: TableSource, index: number) {
  let book: WorkBook;
  if ('csv' in input) {
    if (Buffer.byteLength(input.csv) > SPREADSHEET_LIMITS.inputBytes)
      throw new SpreadsheetLimitError();
    book = read(input.csv, {
      type: 'string',
      raw: true,
      cellHTML: false,
      cellFormula: false,
      dense: false,
    });
  } else {
    book = await parseSpreadsheetBytes(input.bytes);
  }
  prepareWorkbook(book, utils, SSF.format);
  const name = book.SheetNames[index - 1];
  const sheet = book.Sheets[name];
  if (!name || !sheet?.['!ref']) throw new Error('Empty or missing sheet');
  const range = utils.decode_range(sheet['!ref']);
  const cell = (r: number, c: number): CellObject | undefined =>
    r < range.s.r || r > range.e.r || c < range.s.c || c > range.e.c
      ? undefined
      : sheet[utils.encode_cell({ r, c })];
  return {
    cell,
    range,
    info: {
      name,
      sheets: book.SheetNames,
      range: sheet['!ref'],
      hidden: !!book.Workbook?.Sheets?.[index - 1]?.Hidden,
      format: 'csv' in input ? 'csv' : 'xlsx',
    },
  };
}

function value(cell?: CellObject) {
  if (!cell || cell.t === 'e' || cell.t === 'z') return null;
  return cell.v ?? null;
}

function numeric(cell: CellObject | undefined, locale?: TableQuery['locale']) {
  const v = value(cell);
  if (typeof v === 'number') {
    if (cell?.z != null && SSF.is_date(String(cell.z))) return null;
    return Number.isFinite(v) ? v : null;
  }
  if (typeof v !== 'string' || !locale) return null;
  const text = v.trim();
  const pattern =
    locale === 'it'
      ? /^[+-]?(?:\d+|\d{1,3}(?:\.\d{3})+)(?:,\d+)?$/
      : /^[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?$/;
  if (!pattern.test(text)) return null;
  const n = Number(
    locale === 'it' ? text.replaceAll('.', '').replace(',', '.') : text.replaceAll(',', ''),
  );
  return Number.isFinite(n) ? n : null;
}

/** Add finite values using their decimal representation. Convert back only at the output boundary. */
function decimalTotal() {
  let units = BigInt(0);
  let scale = 0;
  return {
    add(n: number) {
      const [base, exponent = '0'] = String(n).split('e');
      const decimals = (base.split('.')[1]?.length ?? 0) - Number(exponent);
      if (decimals > scale) {
        units *= BigInt(10) ** BigInt(decimals - scale);
        scale = decimals;
      }
      units += BigInt(base.replace('.', '')) * BigInt(10) ** BigInt(scale - decimals);
    },
    value() {
      const result = Number(String(units) + 'e-' + scale);
      if (!Number.isFinite(result)) throw new SpreadsheetLimitError();
      return result;
    },
  };
}

function reply(data: unknown) {
  const json = JSON.stringify(data);
  // Fixed output ceiling, including untrusted cell contents and sheet names.
  return Buffer.byteLength(json) <= 16384
    ? json
    : JSON.stringify({ error: 'Reduce the number of rows or columns.' });
}

/** Runs only in the isolated spreadsheet worker. Never calculate workbook formulas. */
export async function executeTableQuery({ inputs, query: q }: TableJob): Promise<string> {
  const a = await open(inputs[0], q.sheet ?? 1);
  const { s, e } = a.range;
  const header = (q.header ?? s.r + 1) - 1;
  if (header < s.r || header > e.r) return reply({ error: 'Header is outside the sheet.' });
  const width = e.c - s.c + 1;
  const columns =
    q.columns?.map((c) => utils.decode_col(c)) ??
    Array.from({ length: Math.min(width, 16) }, (_, i) => i + s.c);
  const filters = (q.filters ?? []).map((f) => ({ ...f, c: utils.decode_col(f.column) }));
  const group = (q.group ?? []).map((c) => utils.decode_col(c));
  if ([...columns, ...group, ...filters.map((f) => f.c)].some((c) => c < s.c || c > e.c))
    return reply({ error: 'Column is outside the sheet.' });
  const meta = {
    ...a.info,
    header: header + 1,
    columns: columns.map((c) => utils.encode_col(c)),
    basis: 'Stored values. Cached formulas only. Includes hidden rows.',
  };
  if (q.op === 'describe')
    return reply({
      ...meta,
      width,
      headers: columns.map((c) => String(value(a.cell(header, c)) ?? '').slice(0, 128)),
    });
  if (q.op === 'compare') {
    const b = await open(inputs[1], q.otherSheet ?? 1);
    // Compare the union of populated rectangles, never the gap between distant ranges.
    const delta: Record<string, number> = {};
    const changed = new Set<number>();
    let uncached = 0;
    for (const sheet of [a, b]) {
      for (let r = sheet.range.s.r; r <= sheet.range.e.r; r++) {
        for (let c = sheet.range.s.c; c <= sheet.range.e.c; c++) {
          if (sheet === b && r >= s.r && r <= e.r && c >= s.c && c <= e.c) continue;
          const x = a.cell(r, c),
            y = b.cell(r, c);
          if ((x?.f && x.v == null) || (y?.f && y.v == null)) uncached++;
          if (value(x) === value(y) && x?.t === y?.t && x?.f === y?.f && x?.v === y?.v) continue;
          changed.add(r + 1);
          const key = utils.encode_col(c);
          delta[key] = (delta[key] ?? 0) + 1;
        }
      }
    }
    return reply({
      left: a.info,
      right: b.info,
      basis: 'By cell address, including headers, types and formulas. No formatting comparison.',
      changedRows: changed.size,
      differentCellsPerColumn: delta,
      uncached,
    });
  }
  const createMetrics = () =>
    columns.map((c) => ({
      column: utils.encode_col(c),
      numeric: 0,
      missing: 0,
      nonNumeric: 0,
      uncached: 0,
      errors: 0,
      sum: decimalTotal(),
      min: Infinity,
      max: -Infinity,
    }));
  const groups = new Map<string, ReturnType<typeof createMetrics>>();
  const overall = createMetrics();
  const rows: unknown[] = [];
  let matched = 0;
  for (let r = header + 1; r <= e.r; r++) {
    if (
      !filters.every((f) => {
        const cell = a.cell(r, f.c);
        if (f.operator === 'eq') return String(value(cell) ?? '') === f.value;
        if (f.operator === 'prefix') return String(value(cell) ?? '').startsWith(f.value);
        const n = numeric(cell, q.locale);
        const threshold = Number(f.value);
        if (n == null || !f.value.trim() || !Number.isFinite(threshold)) return false;
        return f.operator === 'gt' ? n > threshold : n < threshold;
      })
    )
      continue;
    matched++;
    if (q.op === 'rows') {
      if (matched > (q.offset ?? 0) && rows.length < (q.limit ?? 10)) {
        rows.push({
          row: r + 1,
          cells: columns.map((c) => {
            const x = a.cell(r, c);
            return {
              stored: value(x),
              display: x?.w,
              formula: x?.f != null || undefined,
              uncached: (x?.f != null && x.v == null) || undefined,
              error: (x?.t === 'e' && x.v != null) || undefined,
            };
          }),
        });
      }
      continue;
    }
    let metrics = overall;
    if (group.length) {
      const key = JSON.stringify(group.map((c) => value(a.cell(r, c))));
      if (!groups.has(key)) {
        if (groups.size >= 50 || key.length > 512)
          return reply({ error: 'Group limit exceeded. Narrow the selection.' });
        groups.set(key, createMetrics());
      }
      metrics = groups.get(key) ?? overall;
    }
    for (const [i, c] of columns.entries()) {
      const x = a.cell(r, c),
        m = metrics[i],
        n = numeric(x, q.locale);
      if (x?.f && x.v == null) m.uncached++;
      else if (x?.t === 'e') m.errors++;
      else if (value(x) == null || value(x) === '') m.missing++;
      else if (n === null) m.nonNumeric++;
      else {
        m.numeric++;
        m.min = Math.min(m.min, n);
        m.max = Math.max(m.max, n);
        m.sum.add(n);
      }
    }
  }
  if (q.op === 'rows') return reply({ ...meta, matched, rows });
  const summarize = (metrics: typeof overall) =>
    metrics.map((m) => ({
      ...m,
      sum: m.numeric ? m.sum.value() : null,
      mean: m.numeric ? m.sum.value() / m.numeric : null,
    }));
  if (group.length)
    return reply({
      ...meta,
      matched,
      group: q.group,
      groups: Array.from(groups, ([key, metrics]) => ({
        key: JSON.parse(key),
        metrics: summarize(metrics),
      })),
    });
  return reply({ ...meta, matched, metrics: summarize(overall) });
}
