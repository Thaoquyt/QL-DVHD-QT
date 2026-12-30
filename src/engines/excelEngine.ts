import * as XLSX from 'xlsx';
import {
  buildStyledWorksheet,
  writeStyledWorkbook,
  type ExcelColumnDropdown
} from '../utils/excelStyleHelper';
import { sanitizeFacilityCode } from '../utils/formatters';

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

export interface GroupedSpeciesImportItem {
  rowIdx: number;
  excelRowNum: number;
  species_vietnamese_name: string;
  species_scientific_name: string;
  species_other_name: string;
  vn_classification: string;
  cites_classification: string;
  species_farming_form: string;
  bm_duc: number;
  bm_cai: number;
  k_duc: number;
  k_cai: number;
  k_cxd: number;
  total: number;
}

export interface InternalDuplicateMatch {
  id: string;
  leftKey: string;
  rightKey: string;
  leftName: string;
  rightName: string;
  leftRows: number[];
  rightRows: number[];
  matchedFields: Array<{ label: string; value: string }>;
  differences: Array<{ label: string; left: string; right: string }>;
}

export interface ExistingDbDuplicateMatch {
  id: string;
  incomingKey: string;
  incomingName: string;
  incomingRows: number[];
  existingFacilityId: string;
  existingFacilityName: string;
  matchedFields: Array<{ label: string; value: string }>;
  differences: Array<{ label: string; incoming: string; existing: string }>;
}

export interface GroupedFacilityImport {
  identityKey: string;
  rowIndices: number[];
  excelRowNums: number[];
  facilityRow: Record<string, any>;
  breedingPurposes: string[];
  extraFields: Record<string, any>;
  speciesItems: GroupedSpeciesImportItem[];
  violations: Record<string, any>[];
}

const SHEET = 'Dữ liệu';
const HR = 3;

const norm = (s: unknown): string =>
  String(s ?? '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').replace(/\s+/g, ' ').trim();

const normIdPart = (s: unknown): string =>
  String(s ?? '')
    .normalize('NFC')
    .replace(/[\u00A0\u200B\u200C\u200D\uFEFF]/g, ' ')
    .replace(/[\r\n\t]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase()
    .replace(/^[.,;:\-–—_/\\|()[\]]+|[.,;:\-–—_/\\|()[\]]+$/g, '')
    .trim();

const SPECIES_ONLY_KEYS = new Set([
  '_row',
  'species_vietnamese_name',
  'species_scientific_name',
  'species_other_name',
  'vn_classification',
  'cites_classification',
  'vn_priority',
  'species_farming_form',
  'quantity_total',
  'quantity_parent_male',
  'quantity_parent_female',
  'quantity_other_male',
  'quantity_other_female',
  'quantity_other_unknown'
]);

const SUMMARY_ROW_REGEX = /^(tong(\s+cong)?|cong|total|grand\s+total|tong\s+so)\b/i;

export function isSummaryOrTotalRow(row: Record<string, any>): boolean {
  const hasSpeciesSci = !empty(row.species_scientific_name);
  if (hasSpeciesSci) return false;
  const checkFields = [row.facility_name, row.owner_name, row.species_vietnamese_name, row.stt, row.management_unit];
  for (const val of checkFields) {
    if (empty(val)) continue;
    const n = norm(val);
    if (SUMMARY_ROW_REGEX.test(n)) return true;
  }
  return false;
}

export function hasSpeciesInfoInRow(row: Record<string, any>): boolean {
  if (!empty(row.species_vietnamese_name) || !empty(row.species_scientific_name)) return true;
  const qtyKeys = [
    'quantity_total',
    'quantity_parent_male',
    'quantity_parent_female',
    'quantity_other_male',
    'quantity_other_female',
    'quantity_other_unknown'
  ];
  return qtyKeys.some((k) => {
    const n = Number(row[k]);
    return Number.isFinite(n) && n > 0;
  });
}

export function buildFacilityIdentityKey(row: Record<string, any>): string {
  const realCode = sanitizeFacilityCode(row.breeding_code_number ?? row.facility_code);
  const code = normIdPart(realCode);
  if (code) return `code::${code}`;
  const name = normIdPart(row.facility_name);
  const owner = normIdPart(row.owner_name || row.owner_phone || row.owner_id_number || row.owner_cccd);
  const addr = normIdPart(
    row.address_full ||
      row.facility_address_detail ||
      [row.facility_village ?? row.village, row.facility_commune ?? row.commune, row.facility_province ?? row.province]
        .filter((x) => !empty(x))
        .join(', ')
  );
  return `name::${name}||owner::${owner}||addr::${addr}`;
}

/**
 * Forward-fill facility identity & general fields for rows where Excel merged cells
 * or left facility columns blank on subsequent species rows, while skipping summary/total rows.
 */
export function forwardFillFacilityRows(rawRows: Record<string, any>[]): {
  rows: Record<string, any>[];
  inheritedRowNums: Set<number>;
} {
  const out: Record<string, any>[] = [];
  const inheritedRowNums = new Set<number>();
  let lastFacilityRow: Record<string, any> | null = null;

  for (const raw of rawRows) {
    if (isSummaryOrTotalRow(raw)) continue;

    const r: Record<string, any> = { ...raw };
    const hasIdentity =
      Boolean(sanitizeFacilityCode(r.breeding_code_number ?? r.facility_code)) ||
      !empty(r.facility_name) ||
      !empty(r.owner_name);

    if (!hasIdentity && hasSpeciesInfoInRow(r) && lastFacilityRow) {
      for (const [k, v] of Object.entries(lastFacilityRow)) {
        if (SPECIES_ONLY_KEYS.has(k)) continue;
        if (empty(r[k]) && !empty(v)) {
          r[k] = Array.isArray(v) ? [...v] : v;
        }
      }
      if (typeof r._row === 'number') inheritedRowNums.add(r._row);
    }

    const nowHasIdentity =
      Boolean(sanitizeFacilityCode(r.breeding_code_number ?? r.facility_code)) ||
      !empty(r.facility_name) ||
      !empty(r.owner_name);
    if (nowHasIdentity) {
      lastFacilityRow = r;
    }

    out.push(r);
  }

  return { rows: out, inheritedRowNums };
}

/**
 * Group multiple Excel species rows belonging to the same facility into 1 unique facility entry
 * globally across the entire sheet (even if rows of the same facility are non-adjacent).
 */
export function groupFacilityImportRows(
  rows: Record<string, any>[],
  options?: {
    selectedMap?: Record<number, boolean>;
    mergeMap?: Map<string, string>;
    extraKeys?: Set<string>;
    skippedKeys?: Set<string>;
    violationsByRow?: Map<number, Record<string, any>[]>;
  }
): GroupedFacilityImport[] {
  const selectedMap = options?.selectedMap;
  const mergeMap = options?.mergeMap;
  const extraKeys = options?.extraKeys ?? new Set<string>();
  const skippedKeys = options?.skippedKeys ?? new Set<string>();
  const violationsByRow = options?.violationsByRow;

  const groupsMap = new Map<string, GroupedFacilityImport>();
  const seenSpeciesByGroup = new Map<string, Set<string>>();
  const seenViolationsByGroup = new Map<string, Set<string>>();

  for (let rowIdx = 0; rowIdx < rows.length; rowIdx++) {
    if (selectedMap && selectedMap[rowIdx] === false) continue;
    const rawRow = rows[rowIdx];
    if (!rawRow || isSummaryOrTotalRow(rawRow)) continue;

    const r: Record<string, any> = {};
    for (const [k, v] of Object.entries(rawRow)) {
      if (skippedKeys.has(k)) continue;
      r[k] = v;
    }
    if (mergeMap) {
      for (const [srcKey, tgtKey] of mergeMap.entries()) {
        if (!empty(rawRow[srcKey]) && empty(r[tgtKey])) {
          r[tgtKey] = rawRow[srcKey];
        }
        delete r[srcKey];
      }
    }

    const facName = String(r.facility_name || '').trim();
    const facCode = sanitizeFacilityCode(r.breeding_code_number ?? r.facility_code);
    if (!facName && !facCode) continue;

    const identityKey = buildFacilityIdentityKey(r);
    const excelRowNum = typeof r._row === 'number' ? r._row : rowIdx + 4;

    const parsedPurposes = Array.isArray(r.breeding_purpose)
      ? r.breeding_purpose.map((x: any) => String(x).trim()).filter(Boolean)
      : String(r.breeding_purpose || '')
          .split(/[,;/]+/)
          .map((x) => x.trim())
          .filter(Boolean);

    let group = groupsMap.get(identityKey);
    if (!group) {
      group = {
        identityKey,
        rowIndices: [],
        excelRowNums: [],
        facilityRow: {},
        breedingPurposes: [],
        extraFields: {},
        speciesItems: [],
        violations: []
      };
      groupsMap.set(identityKey, group);
      seenSpeciesByGroup.set(identityKey, new Set());
      seenViolationsByGroup.set(identityKey, new Set());
    }

    group.rowIndices.push(rowIdx);
    group.excelRowNums.push(excelRowNum);

    // Merge facility-level fields: first non-empty wins (never overwrite non-empty with empty)
    for (const [k, v] of Object.entries(r)) {
      if (SPECIES_ONLY_KEYS.has(k)) continue;
      if (!empty(v) && empty(group.facilityRow[k])) {
        group.facilityRow[k] = v;
      }
      if (extraKeys.has(k) && !empty(v) && empty(group.extraFields[k])) {
        group.extraFields[k] = v;
      }
    }

    // Merge multi-value breeding_purposes without duplicates
    for (const p of parsedPurposes) {
      if (!group.breedingPurposes.some((x) => normIdPart(x) === normIdPart(p))) {
        group.breedingPurposes.push(p);
      }
    }

    // Add species item if present, deduplicating identical (species + numbers + farming_form) within same facility
    const spVn = String(r.species_vietnamese_name || '').trim();
    const spSci = String(r.species_scientific_name || '').trim();
    if (spVn || spSci) {
      const bm_duc = parseQuantityNumber(r.quantity_parent_male);
      const bm_cai = parseQuantityNumber(r.quantity_parent_female);
      const k_duc = parseQuantityNumber(r.quantity_other_male);
      const k_cai = parseQuantityNumber(r.quantity_other_female);
      let k_cxd = parseQuantityNumber(r.quantity_other_unknown);
      const rawTotal = parseQuantityNumber(r.quantity_total);
      const subSum = bm_duc + bm_cai + k_duc + k_cai + k_cxd;
      // Rule #3: If Excel supplied quantity_total > 0 while 5 sub-columns are empty/0, preserve total in k_cxd!
      if (subSum === 0 && rawTotal > 0) {
        k_cxd = rawTotal;
      }
      const finalTotal = bm_duc + bm_cai + k_duc + k_cai + k_cxd;
      const farmingForm = String(r.species_farming_form || '').trim();
      const spDedupKey = [
        normIdPart(spSci),
        normIdPart(spVn),
        normIdPart(farmingForm),
        bm_duc,
        bm_cai,
        k_duc,
        k_cai,
        k_cxd
      ].join('|');
      const seenSp = seenSpeciesByGroup.get(identityKey)!;
      if (!seenSp.has(spDedupKey)) {
        seenSp.add(spDedupKey);
        group.speciesItems.push({
          rowIdx,
          excelRowNum,
          species_vietnamese_name: spVn,
          species_scientific_name: spSci,
          species_other_name: String(r.species_other_name || '').trim(),
          vn_classification: String(r.vn_classification || '').trim(),
          cites_classification: String(r.cites_classification || 'Không').trim() || 'Không',
          species_farming_form: farmingForm,
          bm_duc,
          bm_cai,
          k_duc,
          k_cai,
          k_cxd,
          total: finalTotal
        });
      }
    }

    // Merge violations deduplicated
    const rowVios = violationsByRow?.get(excelRowNum) || [];
    const seenVio = seenViolationsByGroup.get(identityKey)!;
    for (const vItem of rowVios) {
      const vKey = [
        normIdPart(vItem.violation_decision_number),
        normIdPart(vItem.violation_decision_date),
        normIdPart(vItem.violation_act)
      ].join('|');
      if (!seenVio.has(vKey)) {
        seenVio.add(vKey);
        group.violations.push(vItem);
      }
    }
  }

  return [...groupsMap.values()];
}

const cleanMatchVal = (v: unknown, isCode = false): string => {
  const s = isCode ? sanitizeFacilityCode(String(v ?? '')) : clean(v);
  return normIdPart(s);
};

const stripVietnamesePersonPrefix = (s: string): string => {
  let out = normIdPart(s);
  if (!out) return '';
  // Bỏ các tiền tố phổ biến để bắt trùng "Hộ ông Nguyễn Văn A" <-> "Nguyễn Văn A" <-> "Ông Nguyễn Văn A"
  const prefixes = ['hộ gia đình ', 'ho gia dinh ', 'hộ ông ', 'ho ong ', 'hộ bà ', 'ho ba ', 'hộ ', 'ho ', 'ông ', 'ong ', 'bà ', 'ba '];
  let changed = true;
  while (changed) {
    changed = false;
    for (const p of prefixes) {
      if (out.startsWith(p)) {
        out = out.slice(p.length).trim();
        changed = true;
      }
    }
  }
  return out;
};

const normalizeCodeCompare = (v: unknown): string => {
  const sanitized = sanitizeFacilityCode(String(v ?? ''));
  return sanitized ? sanitized.replace(/\s+/g, '').toLowerCase() : '';
};

export interface DuplicateFacilityCandidate {
  facility_name?: string;
  owner_name?: string;
  facility_code?: string;
  breeding_code_number?: string;
  cites_code?: string;
  cites_code_number?: string;
}

export interface DuplicateFacilityHit<T = Record<string, any>> {
  existing: T;
  reasons: Array<{ field: 'facility_name' | 'owner_name' | 'code'; label: string; value: string }>;
}

/**
 * Hàm kiểm tra trùng cơ sở dùng chung cho cả Nhập Excel và Thêm cơ sở thủ công:
 * - Chỉ đối chiếu với các cơ sở đang hoạt động (bỏ qua cơ sở đang ở Thùng rác `is_deleted`).
 * - Chuẩn hóa NFC/lowercase/gộp khoảng trắng, bỏ tiền tố ("hộ ông", "hộ bà", "hộ gia đình", "hộ", "ông", "bà")
 *   cho Tên cơ sở & Tên chủ cơ sở; bỏ khoảng trắng & không phân biệt hoa thường cho Mã số.
 * - Kích hoạt đề xuất khi trùng ít nhất 1 trong 3 tiêu chí: Tên cơ sở, Tên chủ cơ sở, Mã số (mã nuôi trồng / mã CITES).
 */
export function findDuplicateFacilities<T extends Record<string, any>>(
  candidate: DuplicateFacilityCandidate,
  existingActiveFacilities: T[]
): DuplicateFacilityHit<T>[] {
  const cFacNameRaw = clean(candidate.facility_name);
  const cFacName = normIdPart(cFacNameRaw);
  const cFacNameCore = stripVietnamesePersonPrefix(cFacNameRaw);

  const cOwnerRaw = clean(candidate.owner_name);
  const cOwner = normIdPart(cOwnerRaw);
  const cOwnerCore = stripVietnamesePersonPrefix(cOwnerRaw);

  const cCodes = [
    normalizeCodeCompare(candidate.breeding_code_number ?? candidate.facility_code),
    normalizeCodeCompare(candidate.cites_code_number ?? candidate.cites_code)
  ].filter(Boolean);

  const hits: DuplicateFacilityHit<T>[] = [];

  for (const ef of existingActiveFacilities) {
    if (!ef || ef.is_deleted) continue;
    const reasons: DuplicateFacilityHit<T>['reasons'] = [];

    const eFacNameRaw = clean(ef.facility_name);
    const eFacName = normIdPart(eFacNameRaw);
    const eFacNameCore = stripVietnamesePersonPrefix(eFacNameRaw);
    if (
      (cFacName && eFacName && cFacName === eFacName) ||
      (cFacNameCore && eFacNameCore && cFacNameCore === eFacNameCore)
    ) {
      reasons.push({ field: 'facility_name', label: 'Tên cơ sở', value: eFacNameRaw || cFacNameRaw });
    }

    const eOwnerRaw = clean(ef.owner_name);
    const eOwner = normIdPart(eOwnerRaw);
    const eOwnerCore = stripVietnamesePersonPrefix(eOwnerRaw);
    if (
      (cOwner && eOwner && cOwner === eOwner) ||
      (cOwnerCore && eOwnerCore && cOwnerCore === eOwnerCore)
    ) {
      reasons.push({ field: 'owner_name', label: 'Tên chủ cơ sở', value: eOwnerRaw || cOwnerRaw });
    }

    const eCodeMainRaw = sanitizeFacilityCode(ef.breeding_code_number ?? ef.facility_code);
    const eCodeCitesRaw = sanitizeFacilityCode(ef.cites_code_number ?? ef.cites_code);
    const eCodes = [normalizeCodeCompare(eCodeMainRaw), normalizeCodeCompare(eCodeCitesRaw)].filter(Boolean);
    const matchedCode = cCodes.find((cc) => eCodes.includes(cc));
    if (matchedCode) {
      reasons.push({
        field: 'code',
        label: 'Mã số',
        value: eCodeMainRaw || eCodeCitesRaw || String(candidate.breeding_code_number || candidate.facility_code || candidate.cites_code || '')
      });
    }

    if (reasons.length > 0) {
      hits.push({ existing: ef, reasons });
    }
  }

  // Sort by highest number of matching reasons first
  hits.sort((a, b) => b.reasons.length - a.reasons.length);
  return hits;
}

const extract6MatchFields = (row: Record<string, any>) => ({
  facility_name: {
    label: 'Tên cơ sở',
    raw: clean(row.facility_name),
    norm: stripVietnamesePersonPrefix(clean(row.facility_name))
  },
  owner_name: {
    label: 'Tên chủ sở hữu',
    raw: clean(row.owner_name),
    norm: stripVietnamesePersonPrefix(clean(row.owner_name))
  },
  owner_phone: {
    label: 'SĐT chủ cơ sở',
    raw: clean(row.owner_phone),
    norm: cleanMatchVal(row.owner_phone).replace(/[^0-9]/g, '')
  },
  facility_code: {
    label: 'Mã số',
    raw: sanitizeFacilityCode(row.breeding_code_number ?? row.facility_code),
    norm: normalizeCodeCompare(row.breeding_code_number ?? row.facility_code)
  },
  license_code: {
    label: 'Mã CITES / Giấy phép',
    raw: sanitizeFacilityCode(row.cites_code_number || row.cites_code || row.business_reg_number),
    norm: normalizeCodeCompare(row.cites_code_number || row.cites_code || row.business_reg_number)
  },
  owner_cccd: {
    label: 'CCCD',
    raw: sanitizeFacilityCode(row.owner_id_number ?? row.owner_cccd),
    norm: normalizeCodeCompare(row.owner_id_number ?? row.owner_cccd)
  }
});

/**
 * Rule #1: Detect potential internal duplicates among grouped facilities in the same Excel file
 * sharing >= 1 normalized non-placeholder field among: Tên cơ sở, Chủ sở hữu, SĐT, Mã số, Giấy phép, CCCD.
 */
export function detectInternalFacilityDuplicates(groups: GroupedFacilityImport[]): InternalDuplicateMatch[] {
  const matches: InternalDuplicateMatch[] = [];
  const extracted = groups.map((g) => ({ g, fields: extract6MatchFields(g.facilityRow) }));

  for (let i = 0; i < extracted.length; i++) {
    for (let j = i + 1; j < extracted.length; j++) {
      const a = extracted[i];
      const b = extracted[j];
      const matchedFields: Array<{ label: string; value: string }> = [];
      const differences: Array<{ label: string; left: string; right: string }> = [];

      for (const k of ['facility_name', 'owner_name', 'owner_phone', 'facility_code', 'license_code', 'owner_cccd'] as const) {
        const fa = a.fields[k];
        const fb = b.fields[k];
        if (fa.norm && fb.norm && fa.norm === fb.norm) {
          matchedFields.push({ label: fa.label, value: fa.raw || fb.raw });
        } else if ((fa.raw || fb.raw) && fa.norm !== fb.norm) {
          differences.push({ label: fa.label, left: fa.raw || '(trống)', right: fb.raw || '(trống)' });
        }
      }

      if (matchedFields.length > 0) {
        matches.push({
          id: `${a.g.identityKey}|||${b.g.identityKey}`,
          leftKey: a.g.identityKey,
          rightKey: b.g.identityKey,
          leftName: a.fields.facility_name.raw || a.fields.facility_code.raw || '(Chưa có tên)',
          rightName: b.fields.facility_name.raw || b.fields.facility_code.raw || '(Chưa có tên)',
          leftRows: a.g.excelRowNums,
          rightRows: b.g.excelRowNums,
          matchedFields,
          differences
        });
      }
    }
  }
  return matches;
}

/**
 * Rule #1: Detect duplicates between incoming Excel facility groups and existing facilities in IndexedDB
 * so user ALWAYS gets 3 explicit choices: Gộp / Tách / Bỏ (never silent overwrite or silent skip).
 */
export function detectExistingFacilityDuplicates(
  groups: GroupedFacilityImport[],
  existingFacilities: Array<Record<string, any>>
): ExistingDbDuplicateMatch[] {
  const matches: ExistingDbDuplicateMatch[] = [];
  const existingExtracted = existingFacilities
    .filter((ef) => ef && !ef.is_deleted)
    .map((ef) => ({
      ef,
      idKey: buildFacilityIdentityKey(ef),
      fields: extract6MatchFields(ef)
    }));

  for (const grp of groups) {
    const incFields = extract6MatchFields(grp.facilityRow);
    let bestMatch: ExistingDbDuplicateMatch | null = null;
    let bestScore = 0;

    for (const ex of existingExtracted) {
      const matchedFields: Array<{ label: string; value: string }> = [];
      const differences: Array<{ label: string; incoming: string; existing: string }> = [];

      for (const k of ['facility_name', 'owner_name', 'owner_phone', 'facility_code', 'license_code', 'owner_cccd'] as const) {
        const fi = incFields[k];
        const fe = ex.fields[k];
        if (fi.norm && fe.norm && fi.norm === fe.norm) {
          matchedFields.push({ label: fi.label, value: fi.raw || fe.raw });
        } else if ((fi.raw || fe.raw) && fi.norm !== fe.norm) {
          differences.push({ label: fi.label, incoming: fi.raw || '(trống)', existing: fe.raw || '(trống)' });
        }
      }

      const exactIdMatch = ex.idKey === grp.identityKey;
      const score = (exactIdMatch ? 10 : 0) + matchedFields.length;
      if (score > bestScore && (exactIdMatch || matchedFields.length > 0)) {
        bestScore = score;
        bestMatch = {
          id: `${grp.identityKey}|||${ex.ef.id}`,
          incomingKey: grp.identityKey,
          incomingName: incFields.facility_name.raw || incFields.facility_code.raw || '(Chưa có tên)',
          incomingRows: grp.excelRowNums,
          existingFacilityId: String(ex.ef.id),
          existingFacilityName: ex.fields.facility_name.raw || ex.fields.facility_code.raw || '(Chưa có tên)',
          matchedFields:
            matchedFields.length > 0
              ? matchedFields
              : [{ label: 'Khóa định danh cơ sở', value: grp.identityKey }],
          differences
        };
      }
    }

    if (bestMatch) matches.push(bestMatch);
  }
  return matches;
}

const clean = (s: unknown): string =>
  String(s ?? '')
    .replace(/[\u00A0\u200B\u200C\u200D\uFEFF]/g, ' ')
    .replace(/[\r\n\t]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();

/**
 * Robust integer quantity parser for Excel cells:
 * Handles numeric values, formula cached values, thousands separators ("1.200", "1,200", "1 200"),
 * hidden NBSP (\u00A0), and trailing units ("50 con", "12 cá thể").
 */
export function parseQuantityNumber(v: unknown): number {
  if (typeof v === 'number') return Number.isFinite(v) && v > 0 ? Math.round(v) : 0;
  if (v === undefined || v === null) return 0;
  let s = String(v)
    .normalize('NFC')
    .replace(/[\u00A0\u200B\u200C\u200D\uFEFF]/g, ' ')
    .trim();
  if (!s) return 0;
  // Extract leading numeric token (strip trailing units like "con", "cá thể")
  const m = s.match(/[-+]?\d[\d\s.,]*/);
  if (!m) return 0;
  s = m[0].replace(/\s+/g, '');
  // Handle thousands separators: "1.200" or "1,200" or "1.200.000" or "1,200,000"
  if (/^\d{1,3}(\.\d{3})+$/.test(s)) {
    s = s.replace(/\./g, '');
  } else if (/^\d{1,3}(,\d{3})+$/.test(s)) {
    s = s.replace(/,/g, '');
  } else if (s.includes(',') && s.includes('.')) {
    // e.g. "1.200,5" or "1,200.5"
    if (s.lastIndexOf(',') > s.lastIndexOf('.')) {
      s = s.replace(/\./g, '').replace(',', '.');
    } else {
      s = s.replace(/,/g, '');
    }
  } else {
    s = s.replace(',', '.');
  }
  const n = Number(s);
  return Number.isFinite(n) && n > 0 ? Math.round(n) : 0;
}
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
      if (f.key.startsWith('quantity_')) {
        return { v: parseQuantityNumber(raw) };
      }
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
  const cellAt = (r: number, c: number): unknown => {
    const cellObj = ws[XLSX.utils.encode_cell({ r, c })] as XLSX.CellObject | undefined;
    if (!cellObj) return undefined;
    return cellObj.v !== undefined && cellObj.v !== null ? cellObj.v : cellObj.w;
  };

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
  const BUILTIN_QTY_ALIASES: Record<string, string[]> = {
    species_vietnamese_name: ['Tên tiếng Việt', 'Tên Việt Nam', 'Tên phổ thông', 'Tên loài'],
    species_scientific_name: ['Tên khoa học (CITES)', 'Tên khoa học', 'Tên Latin', 'Scientific name'],
    quantity_total: ['Tổng', 'Tổng số', 'Tổng loài', 'Tổng cá thể', 'Tổng số lượng', 'Số lượng', 'SL'],
    quantity_parent_male: ['BM Đực', 'Bố mẹ đực', 'Đực bố mẹ', 'Đực (Bố mẹ)'],
    quantity_parent_female: ['BM Cái', 'Bố mẹ cái', 'Cái bố mẹ', 'Cái (Bố mẹ)'],
    quantity_other_male: ['Khác Đực', 'Cá thể khác đực', 'Đực khác', 'Con khác đực'],
    quantity_other_female: ['Khác Cái', 'Cá thể khác cái', 'Cái khác', 'Con khác cái'],
    quantity_other_unknown: ['Chưa XĐ', 'Chưa xác định', 'CXĐ', 'Không rõ giới tính', 'Khác CXĐ']
  };
  registry.forEach((f) => {
    add(0, f.label, f);
    f.aliases?.forEach((a) => add(1, a, f));
    BUILTIN_QTY_ALIASES[f.key]?.forEach((a) => add(1, a, f));
    f.legacy_names?.forEach((a) => add(2, a, f));
  });
  const find = (leaf: string, l1: string, l2: string): FieldRegistryItem | undefined => {
    const nl1 = norm(l1);
    const nl2 = norm(l2);
    for (const t of tiers) {
      const l = t.get(norm(leaf));
      if (!l?.length) continue;
      // Match both L1 and L2 FIRST so "Số lượng > Bố mẹ > Đực" vs "Số lượng > Cá thể khác > Đực" never collide!
      if (nl1 && nl2) {
        const exactBoth = l.find((i) => norm(i.group_l1) === nl1 && norm(i.group_l2) === nl2);
        if (exactBoth) return exactBoth;
      }
      if (nl2) {
        const byL2 = l.find((i) => norm(i.group_l2) === nl2);
        if (byL2) return byL2;
      }
      if (nl1) {
        const byL1 = l.find((i) => norm(i.group_l1) === nl1 && (!nl2 || !i.group_l2));
        if (byL1) return byL1;
        const anyL1 = l.find((i) => norm(i.group_l1) === nl1);
        if (anyL1) return anyL1;
      }
      return l[0];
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
    const f = find(leaf, l1, l2);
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

  const { rows: filledRows, inheritedRowNums } = forwardFillFacilityRows(rows);
  const filteredWarnings = warnings.filter(
    (w) => !(inheritedRowNums.has(w.row) && !SPECIES_ONLY_KEYS.has(w.key) && w.rawValue === '')
  );

  const newColumns: NewColumnSuggestion[] = nc.map((n, i) => ({
    header: n.header,
    col: n.c,
    group_l1: n.l1,
    group_l2: n.l2,
    suggested_key: ncKeys[i],
    suggested_type: inferType(n.vals),
    samples: n.vals.slice(0, 5),
  }));

  return { rows: filledRows, violations, newColumns, errors, warnings: filteredWarnings, mapped, total: filledRows.length };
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