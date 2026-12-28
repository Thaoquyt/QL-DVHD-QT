import * as XLSX from 'xlsx';
import {
  buildStyledWorksheet,
  writeStyledWorkbook,
  type ExcelColumnDropdown
} from '../utils/excelStyleHelper';

export type DataType = 'text' | 'number' | 'date' | 'coord' | 'select' | 'multiselect' | 'boolean';

export interface FieldRegistryItem {
  key: string;
  label: string;
  group_l1: string;
  group_l2: string;
  data_type: DataType;
  options?: string[];
  aliases?: string[];
  legacy_names?: string[];
  is_system_locked: boolean;
  required?: boolean;
  is_violation?: boolean;
}

export interface NewColumnSuggestion {
  header: string;
  col: number;
  group_l1: string;
  group_l2: string;
  suggested_key: string;
  suggested_type: DataType;
  samples: string[];
}

export interface ViolationRow {
  row: number;
  items: Record<string, any>[];
}

export interface RowError {
  row: number;
  key: string;
  message: string;
}

export interface RowWarning {
  row: number;
  key: string;
  label: string;
  rawValue: string;
  message: string;
}

export interface ImportPreviewResult {
  rows: Record<string, any>[];
  violations: ViolationRow[];
  newColumns: NewColumnSuggestion[];
  errors: RowError[];
  warnings: RowWarning[];
  mapped: Record<number, string>;
  total: number;
}

const SHEET = 'Dữ liệu';
const HR = 3;

const norm = (s: unknown): string =>
  String(s ?? '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').replace(/\s+/g, ' ').trim();

const clean = (s: unknown): string => String(s ?? '').replace(/\s+/g, ' ').trim();
const empty = (v: unknown): boolean => v === undefined || v === null || String(v).trim() === '';
const p2 = (n: number): string => String(n).padStart(2, '0');
const iso = (y: number, m: number, d: number): string | null => {
  const t = new Date(y, m - 1, d);
  return t.getFullYear() === y && t.getMonth() === m - 1 && t.getDate() === d ? `${y}-${p2(m)}-${p2(d)}` : null;
};

const parseDate = (v: unknown): string | null => {
  if (v instanceof Date) return isNaN(v.getTime()) ? null : iso(v.getFullYear(), v.getMonth() + 1, v.getDate());
  if (typeof v === 'number') {
    if (v <= 0 || v > 80000) return null;
    const o = XLSX.SSF.parse_date_code(v);
    return o ? iso(o.y, o.m, o.d) : null;
  }
  const s = String(v ?? '').trim();
  let m = s.match(/^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})$/);
  if (m) return iso(+m[3], +m[2], +m[1]);
  m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  return m ? iso(+m[1], +m[2], +m[3]) : null;
};

const parseNum = (v: unknown): number | null => {
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  let s = String(v ?? '').replace(/\s/g, '');
  if (!s) return null;
  s = s.includes(',') && s.includes('.') ? s.replace(/\./g, '').replace(',', '.') : s.replace(',', '.');
  const n = Number(s);
  return Number.isFinite(n) ? n : null;
};

const parseCoord = (s: string): { lat: number; lng: number } | null => {
  let p = s.trim().split(/\s*;\s*|\s*,\s+|\s+/);
  if (p.length === 1 && s.split(',').length === 2) p = s.split(',');
  if (p.length !== 2) return null;
  const lat = parseNum(p[0]);
  const lng = parseNum(p[1]);
  return lat !== null && lng !== null && Math.abs(lat) <= 90 && Math.abs(lng) <= 180 ? { lat, lng } : null;
};

type Conv = { v?: any; err?: string };

const conv = (f: FieldRegistryItem, raw: unknown): Conv => {
  const s = raw instanceof Date ? '' : String(raw ?? '').trim();
  const opts = f.options ?? [];
  const pick = (x: string): string | undefined => opts.find((o) => norm(o) === norm(x));
  switch (f.data_type) {
    case 'number': {
      const n = parseNum(raw);
      return n === null ? { err: 'Sai kiểu số' } : { v: n };
    }
    case 'date': {
      const d = parseDate(raw);
      return d ? { v: d } : { err: 'Sai định dạng ngày' };
    }
    case 'coord': {
      const c = parseCoord(s);
      return c ? { v: c } : { err: 'Sai tọa độ (lat, lng)' };
    }
    case 'select': {
      if (!opts.length) return { v: s };
      const o = pick(s);
      return o ? { v: o } : { err: 'Ngoài danh sách chọn' };
    }
    case 'multiselect': {
      const parts = s.split(/[;\n]/).map((x) => x.trim()).filter(Boolean);
      if (!opts.length) return { v: parts };
      const out = parts.map(pick);
      return out.every(Boolean) ? { v: out as string[] } : { err: 'Ngoài danh sách chọn' };
    }
    case 'boolean': {
      const n = norm(s);
      if (['co', 'x', 'true', '1', 'yes'].includes(n)) return { v: true };
      if (['khong', 'false', '0', 'no'].includes(n)) return { v: false };
      return { err: 'Sai giá trị Có/Không' };
    }
    default:
      return { v: s };
  }
};

const slug = (s: string): string => norm(s).replace(/[^a-z0-9]+/g, '_').replace(/^_|_$/g, '') || 'cot_moi';

const inferType = (vals: string[]): DataType => {
  if (!vals.length) return 'text';
  if (vals.every((v) => parseNum(v) !== null)) return 'number';
  if (vals.every((v) => parseDate(v) !== null)) return 'date';
  if (vals.every((v) => parseCoord(v) !== null)) return 'coord';
  return vals.length >= 8 && new Set(vals.map(norm)).size <= 5 ? 'select' : 'text';
};

export async function parseThreeTierExcel(file: File, registry: FieldRegistryItem[]): Promise<ImportPreviewResult> {
  const wb = XLSX.read(await file.arrayBuffer(), { type: 'array', cellDates: true });
  const ws = wb.Sheets[SHEET];
  if (!ws || !ws['!ref']) throw new Error(`Không tìm thấy sheet "${SHEET}"`);
  const rg = XLSX.utils.decode_range(ws['!ref']);
  const H0 = rg.s.r;
  const cellAt = (r: number, c: number): unknown => (ws[XLSX.utils.encode_cell({ r, c })] as XLSX.CellObject | undefined)?.v;

  const mm = new Map<string, unknown>();
  const bodyMergeVal = new Map<string, unknown>();
  for (const m of ws['!merges'] ?? []) {
    const v = cellAt(m.s.r, m.s.c);
    for (let r = m.s.r; r <= Math.min(m.e.r, H0 + HR - 1); r++) for (let c = m.s.c; c <= m.e.c; c++) mm.set(`${r},${c}`, v);
    if (m.e.r >= H0 + HR) {
      for (let r = Math.max(m.s.r, H0 + HR); r <= m.e.r; r++) {
        for (let c = m.s.c; c <= m.e.c; c++) bodyMergeVal.set(`${r},${c}`, v);
      }
    }
  }
  const hv = (r: number, c: number): string => clean(mm.get(`${r},${c}`) ?? cellAt(r, c));
  const bodyCellAt = (r: number, c: number): unknown => {
    const direct = cellAt(r, c);
    return !empty(direct) ? direct : bodyMergeVal.get(`${r},${c}`);
  };

  const tiers: Map<string, FieldRegistryItem[]>[] = [new Map(), new Map(), new Map()];
  const add = (t: number, n: string, f: FieldRegistryItem): void => {
    const k = norm(n);
    if (k) tiers[t].set(k, [...(tiers[t].get(k) ?? []), f]);
  };
  registry.forEach((f) => {
    add(0, f.label, f);
    f.aliases?.forEach((a) => add(1, a, f));
    f.legacy_names?.forEach((a) => add(2, a, f));
  });
  const find = (leaf: string, l1: string): FieldRegistryItem | undefined => {
    for (const t of tiers) {
      const l = t.get(norm(leaf));
      if (l?.length) return l.find((i) => norm(i.group_l1) === norm(l1)) ?? l[0];
    }
    return undefined;
  };

  const cols: { c: number; f: FieldRegistryItem }[] = [];
  const nc: { c: number; header: string; l1: string; l2: string; vals: string[] }[] = [];
  const mapped: Record<number, string> = {};
  const used = new Set<string>();

  for (let c = rg.s.c; c <= rg.e.c; c++) {
    const d: string[] = [];
    for (let i = 0; i < HR; i++) {
      const x = hv(H0 + i, c);
      if (x && x !== d[d.length - 1]) d.push(x);
    }
    if (!d.length) continue;
    const leaf = d[d.length - 1];
    const l1 = d.length > 1 ? d[0] : '';
    const l2 = d.length > 2 ? d[1] : '';
    const f = find(leaf, l1);
    if (f) {
      if (!used.has(f.key)) {
        used.add(f.key);
        cols.push({ c, f });
        mapped[c] = f.key;
      }
    } else nc.push({ c, header: leaf, l1, l2, vals: [] });
  }

  const rows: Record<string, any>[] = [];
  const violations: ViolationRow[] = [];
  const errors: RowError[] = [];
  const warnings: RowWarning[] = [];
  const OPTIONAL_AUTO_KEYS = new Set(['vn_classification', 'cites_classification', 'vn_priority']);
  const vcols = cols.filter((x) => x.f.is_violation);
  const keyOf = (n: { header: string }, i: number): string => {
    const base = slug(n.header);
    return registry.some((f) => f.key === base) || nc.some((o, j) => j < i && slug(o.header) === base) ? `${base}_${i + 2}` : base;
  };
  const ncKeys = nc.map(keyOf);

  for (let r = H0 + HR; r <= rg.e.r; r++) {
    const rn = r + 1;
    if (![...cols.map((x) => x.c), ...nc.map((x) => x.c)].some((c) => !empty(cellAt(r, c)))) continue;
    const row: Record<string, any> = { _row: rn };

    for (const { c, f } of cols) {
      if (f.is_violation) continue;
      const raw = bodyCellAt(r, c);
      if (empty(raw)) {
        if (f.required && !OPTIONAL_AUTO_KEYS.has(f.key)) {
          warnings.push({
            row: rn,
            key: f.key,
            label: f.label,
            rawValue: '',
            message: 'Thiếu trường bắt buộc — cần kiểm tra/bổ sung'
          });
        }
        continue;
      }
      const x = conv(f, raw);
      if (x.err) {
        // Keep raw value & surface as a verifiable warning instead of hard-blocking import
        row[f.key] = raw instanceof Date ? parseDate(raw) ?? String(raw) : String(raw).trim();
        warnings.push({
          row: rn,
          key: f.key,
          label: f.label,
          rawValue: String(row[f.key]),
          message: x.err
        });
      } else {
        row[f.key] = x.v;
      }
    }

    nc.forEach((n, i) => {
      const raw = bodyCellAt(r, n.c);
      if (empty(raw)) return;
      const s = raw instanceof Date ? parseDate(raw) ?? '' : String(raw).trim();
      row[ncKeys[i]] = s;
      if (n.vals.length < 20) n.vals.push(s);
    });

    if (vcols.length) {
      const lines: Record<string, string[]> = {};
      vcols.forEach(({ c, f }) => {
        const raw = cellAt(r, c);
        lines[f.key] = empty(raw) ? [] : String(raw).split(/\r?\n/).map((x) => x.trim()).filter(Boolean);
      });
      const counts = vcols.map(({ f }) => ({ k: f.key, n: lines[f.key].length })).filter((x) => x.n > 0);
      if (new Set(counts.map((x) => x.n)).size > 1) {
        errors.push({ row: rn, key: 'violations', message: `Lệch số dòng quyết định: ${counts.map((x) => `${x.k}=${x.n}`).join(', ')}` });
      } else if (counts.length) {
        const n = counts[0].n;
        const items: Record<string, any>[] = [];
        for (let i = 0; i < n; i++) {
          const it: Record<string, any> = {};
          for (const { f } of vcols) {
            const line = lines[f.key][i];
            if (line === undefined) {
              if (f.required) errors.push({ row: rn, key: `${f.key}[${i + 1}]`, message: 'Thiếu trường bắt buộc' });
              continue;
            }
            const x = conv(f, line);
            if (x.err) errors.push({ row: rn, key: `${f.key}[${i + 1}]`, message: x.err });
            else it[f.key] = x.v;
          }
          items.push(it);
        }
        violations.push({ row: rn, items });
      }
    }
    rows.push(row);
  }

  const newColumns: NewColumnSuggestion[] = nc.map((n, i) => ({
    header: n.header,
    col: n.c,
    group_l1: n.l1,
    group_l2: n.l2,
    suggested_key: ncKeys[i],
    suggested_type: inferType(n.vals),
    samples: n.vals.slice(0, 5),
  }));

  return { rows, violations, newColumns, errors, warnings, mapped, total: rows.length };
}

const cell = (v: any): any =>
  v == null ? '' : Array.isArray(v) ? v.join('; ') : typeof v === 'object' && 'lat' in v ? `${v.lat}, ${v.lng}` : v;

export function exportThreeTierTemplate(registry: FieldRegistryItem[], rows: Record<string, any>[] = []): void {
  const l1s = [...new Set(registry.map((f) => f.group_l1))];
  const sorted = l1s.flatMap((a) => {
    const g = registry.filter((f) => f.group_l1 === a);
    return [...new Set(g.map((f) => f.group_l2))].flatMap((b) => g.filter((f) => f.group_l2 === b));
  });

  const grid: string[][] = [0, 1, 2].map(() => Array<string>(sorted.length).fill(''));
  const merges: XLSX.Range[] = [];
  const depth: number[] = [];
  sorted.forEach((f, c) => {
    const t = [f.group_l1, f.group_l2, f.label].filter(Boolean);
    depth[c] = t.length;
    t.forEach((x, i) => (grid[i][c] = x));
    if (t.length < 3) merges.push({ s: { r: t.length - 1, c }, e: { r: 2, c } });
  });

  for (const r of [0, 1]) {
    let s = 0;
    for (let c = 1; c <= sorted.length; c++) {
      const same =
        c < sorted.length &&
        depth[c] > r + 1 &&
        depth[s] > r + 1 &&
        grid[r][c] === grid[r][s] &&
        (r === 0 || grid[0][c] === grid[0][s]);
      if (!same) {
        if (c - 1 > s && depth[s] > r + 1) merges.push({ s: { r, c: s }, e: { r, c: c - 1 } });
        s = c;
      }
    }
  }

  const SPECIES_KEYS = new Set([
    'species_vietnamese_name',
    'species_scientific_name',
    'species_farming_form',
    'vn_classification',
    'cites_classification',
    'quantity_total',
    'quantity_parent_male',
    'quantity_parent_female',
    'quantity_other_male',
    'quantity_other_female',
    'quantity_other_unknown'
  ]);

  const body: any[][] = [];
  let i = 0;
  while (i < rows.length) {
    const facKey = rows[i].__facility_id;
    let j = i + 1;
    if (facKey) {
      while (j < rows.length && rows[j].__facility_id === facKey) j++;
    }
    const span = j - i;
    const startRow = 3 + i;

    for (let k = i; k < j; k++) {
      const row = rows[k];
      body.push(
        sorted.map((f) => {
          if (k > i && facKey && !SPECIES_KEYS.has(f.key)) return '';
          return f.is_violation && Array.isArray(row.violations)
            ? row.violations.map((x: any) => cell(x[f.key])).join('\n')
            : cell(row[f.key]);
        })
      );
    }

    if (span > 1 && facKey) {
      sorted.forEach((f, cIdx) => {
        if (!SPECIES_KEYS.has(f.key)) {
          merges.push({ s: { r: startRow, c: cIdx }, e: { r: startRow + span - 1, c: cIdx } });
        }
      });
    }
    i = j;
  }

  // For blank template exports, include 20 crisp empty input rows & attach Excel dropdown validation up to row 300
  const isBlankTemplate = rows.length === 0;
  const blankRows: any[][] = isBlankTemplate
    ? Array.from({ length: 20 }, () => Array<string>(sorted.length).fill(''))
    : [];
  const aoa = [...grid, ...body, ...blankRows];
  const sttIdx = sorted.findIndex((f) => f.key === 'stt');
  const ws = buildStyledWorksheet({
    aoa,
    merges,
    headerStartRow: 0,
    headerRowCount: 3,
    dataStartRow: 3,
    dataEndRow: Math.max(2, aoa.length - 1),
    colCount: sorted.length,
    centerColIndices: sttIdx >= 0 ? [sttIdx] : []
  });

  const dropdowns: ExcelColumnDropdown[] = [];
  if (isBlankTemplate) {
    sorted.forEach((f, colIdx) => {
      const opts =
        f.data_type === 'boolean'
          ? ['Có', 'Không']
          : Array.isArray(f.options) && f.options.length > 0
            ? f.options
            : [];
      if (opts.length > 0) {
        dropdowns.push({
          colIndex: colIdx,
          startRow: 4, // 1-based Excel row right below 3-tier header
          endRow: 300,
          label: f.label,
          options: opts,
          allowCustomMulti: f.key === 'breeding_purpose' || f.data_type === 'multiselect'
        });
      }
    });
  }

  writeStyledWorkbook([{ name: SHEET, ws, dropdowns }], 'mau_nhap_lieu.xlsx');
}