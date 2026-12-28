/**
 * Unified date formatting utilities (dd/mm/yyyy across entire app, UI & Excel/Word/PDF exports)
 * Accepts Date objects, YYYY-MM-DD, ISO timestamps, dd-mm-yyyy, or d/m/yyyy.
 */
export function formatDateVN(value?: string | Date | null): string {
  if (value === undefined || value === null) return '';

  if (value instanceof Date) {
    if (Number.isNaN(value.getTime())) return '';
    const dd = String(value.getDate()).padStart(2, '0');
    const mm = String(value.getMonth() + 1).padStart(2, '0');
    const yyyy = value.getFullYear();
    return `${dd}/${mm}/${yyyy}`;
  }

  const s = String(value).trim();
  if (!s) return '';

  // Already dd/mm/yyyy
  if (/^\d{2}\/\d{2}\/\d{4}$/.test(s)) return s;

  // dd-mm-yyyy -> dd/mm/yyyy
  const dmyDash = s.match(/^(\d{1,2})-(\d{1,2})-(\d{4})$/);
  if (dmyDash) {
    return `${dmyDash[1].padStart(2, '0')}/${dmyDash[2].padStart(2, '0')}/${dmyDash[3]}`;
  }

  // d/m/yyyy -> dd/mm/yyyy
  const dmySlash = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (dmySlash) {
    return `${dmySlash[1].padStart(2, '0')}/${dmySlash[2].padStart(2, '0')}/${dmySlash[3]}`;
  }

  // YYYY-MM-DD or ISO-8601 timestamp
  const iso = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T\s].*)?$/);
  if (iso) {
    return `${iso[3].padStart(2, '0')}/${iso[2].padStart(2, '0')}/${iso[1]}`;
  }

  return s;
}

/**
 * Normalizes any value that looks like an ISO date or Date object into dd/mm/yyyy; leaves other text untouched.
 */
export function normalizeDateIfISO(value: unknown): string {
  if (value === undefined || value === null) return '';
  if (value instanceof Date) return formatDateVN(value);
  const s = String(value);
  if (/^\d{4}-\d{2}-\d{2}(?:[T\s].*)?$/.test(s.trim()) || /^\d{1,2}-\d{1,2}-\d{4}$/.test(s.trim())) {
    return formatDateVN(s);
  }
  return s;
}

export function formatDateTimeVN(value?: string | Date | null): string {
  if (!value) return '';
  const d = value instanceof Date ? value : new Date(value);
  if (Number.isNaN(d.getTime())) return formatDateVN(value);
  const dd = String(d.getDate()).padStart(2, '0');
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const yyyy = d.getFullYear();
  const hh = String(d.getHours()).padStart(2, '0');
  const mi = String(d.getMinutes()).padStart(2, '0');
  return `${dd}/${mm}/${yyyy} ${hh}:${mi}`;
}

/**
 * Safe date string for downloaded filenames (Windows does not allow '/' in filenames)
 */
export function formatDateForFilename(value?: string | Date | null): string {
  return formatDateVN(value || new Date().toISOString().slice(0, 10)).replace(/\//g, '-');
}

/**
 * Parses dd/mm/yyyy or dd-mm-yyyy or YYYY-MM-DD into YYYY-MM-DD (ISO) for storage
 */
export function parseDateVNToISO(value: string): string {
  const s = value.trim();
  if (!s) return '';
  const iso = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (iso) return `${iso[1]}-${iso[2].padStart(2, '0')}-${iso[3].padStart(2, '0')}`;
  const dmy = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
  if (dmy) {
    const dd = Number(dmy[1]);
    const mm = Number(dmy[2]);
    const yyyy = Number(dmy[3]);
    if (dd >= 1 && dd <= 31 && mm >= 1 && mm <= 12 && yyyy >= 1900 && yyyy <= 2100) {
      return `${yyyy}-${String(mm).padStart(2, '0')}-${String(dd).padStart(2, '0')}`;
    }
  }
  return '';
}

export function todayVN(): string {
  return formatDateVN(new Date().toISOString().slice(0, 10));
}

/**
 * Placeholder code detector: strings like "Chưa có mã", "Chưa cấp", "Đang chờ", "Không", "N/A", "-", "."
 * MUST be treated as EMPTY (not a real facility/CITES code) across grouping, display, and reports.
 */
const PLACEHOLDER_CODE_SET = new Set([
  'chua co',
  'chua co ma',
  'chua cap',
  'chua cap ma',
  'chua duoc cap',
  'chua duoc cap ma',
  'dang cap',
  'dang cho',
  'dang cho cap',
  'cho cap',
  'cho cap ma',
  'khong',
  'khong co',
  'khong co ma',
  'khong ap dung',
  'n/a',
  'na',
  'none',
  'null',
  'nil',
  '-',
  '--',
  '—',
  '.',
  '..',
  '...'
]);

export function isPlaceholderCode(value?: string | null): boolean {
  const raw = String(value ?? '')
    .normalize('NFC')
    .replace(/[\u00A0\u200B\u200C\u200D\uFEFF]/g, ' ')
    .replace(/[\r\n\t]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!raw) return true;
  if (/^[\s.,;:\-–—_/\\|()[\]]+$/.test(raw)) return true;
  const ascii = raw
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[đĐ]/g, 'd')
    .toLowerCase()
    .replace(/^[.,;:\-–—_/\\|()[\]]+|[.,;:\-–—_/\\|()[\]]+$/g, '')
    .trim();
  return !ascii || PLACEHOLDER_CODE_SET.has(ascii);
}

export function sanitizeFacilityCode(value?: string | null): string {
  const s = String(value ?? '')
    .normalize('NFC')
    .replace(/[\u00A0\u200B\u200C\u200D\uFEFF]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  return isPlaceholderCode(s) ? '' : s;
}

/**
 * Normalize Vietnamese province/city name prefixes ("TP. Hải Phòng", "Thành phố Hải Phòng", "Tỉnh ...")
 * so Excel imports match the location tree without dropping values.
 */
export function normalizeProvinceName(raw?: string | null, knownProvinces?: string[]): string {
  const cleaned = String(raw ?? '')
    .normalize('NFC')
    .replace(/[\u00A0\u200B\u200C\u200D\uFEFF]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!cleaned) return '';

  const stripPrefix = (s: string) =>
    s
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/[đĐ]/g, 'd')
      .toLowerCase()
      .replace(/^(thanh\s*pho|tp\.?|tinh)\s+/i, '')
      .replace(/\s+/g, ' ')
      .trim();

  const targetCore = stripPrefix(cleaned);
  if (knownProvinces && knownProvinces.length > 0) {
    const exact = knownProvinces.find(
      (p) => p.normalize('NFC').trim().toLowerCase() === cleaned.toLowerCase()
    );
    if (exact) return exact;
    const byCore = knownProvinces.find((p) => stripPrefix(p) === targetCore);
    if (byCore) return byCore;
  }
  return cleaned;
}

/**
 * Universal revoked-code rule (applies app-wide):
 * Facilities whose breeding code or CITES code was revoked (and not yet re-issued a new code)
 * are NOT counted as having an active breeding code or CITES code.
 * They are only matched when filtering for "Đã từng được cấp mã" or "Đã thu hồi mã".
 */
export function isCodeRevokedStatus(status?: string | null): boolean {
  const s = String(status || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[đĐ]/g, 'd')
    .toLowerCase()
    .trim();
  return s.includes('thu hoi');
}

export function hasActiveFacilityCode(f: { facility_code?: string | null; code_status?: string | null }): boolean {
  return Boolean(sanitizeFacilityCode(f.facility_code)) && !isCodeRevokedStatus(f.code_status);
}

export function hasActiveCitesCode(f: { cites_code?: string | null; cites_code_status?: string | null }): boolean {
  return Boolean(sanitizeFacilityCode(f.cites_code)) && !isCodeRevokedStatus(f.cites_code_status);
}

export function getEffectiveFacilityCode(f: { facility_code?: string | null; code_status?: string | null }): string {
  return hasActiveFacilityCode(f) ? sanitizeFacilityCode(f.facility_code) : '';
}

export function getEffectiveCitesCode(f: { cites_code?: string | null; cites_code_status?: string | null }): string {
  return hasActiveCitesCode(f) ? sanitizeFacilityCode(f.cites_code) : '';
}

/**
 * Returns true if a species belongs to a regulated VN legal group (non-empty, not "Thông thường",
 * not "Chưa xác định...") OR belongs to any CITES Appendix (I, II, III, I/II...).
 */
export function isProtectedVnOrCitesSpecies(sp?: {
  vn_classification?: string | null;
  cites_appendix?: string | null;
} | null): boolean {
  if (!sp) return false;
  const vnRaw = String(sp.vn_classification || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[đĐ]/g, 'd')
    .toLowerCase()
    .trim();
  const hasProtectedVn =
    Boolean(vnRaw) &&
    vnRaw !== 'thong thuong' &&
    !vnRaw.includes('chua xac dinh') &&
    !vnRaw.includes('khong thuoc') &&
    vnRaw !== 'khong' &&
    vnRaw !== '-';

  const citesRaw = String(sp.cites_appendix || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[đĐ]/g, 'd')
    .toLowerCase()
    .trim();
  const hasCites =
    Boolean(citesRaw) &&
    citesRaw !== 'khong' &&
    citesRaw !== 'none' &&
    citesRaw !== 'nc' &&
    citesRaw !== '-' &&
    !citesRaw.includes('chua xac dinh');

  return hasProtectedVn || hasCites;
}

/**
 * Rule #5 — Unified "Tình trạng Mã số nuôi, trồng" display rule:
 * - Has valid active code -> existing status (default "Hiện hành").
 * - Revoked -> "Đã thu hồi".
 * - No valid code:
 *     + Has >= 1 protected VN or CITES species -> "Chưa cấp".
 *     + Only "Thông thường" (non-CITES) or unverified/no species -> "" (blank).
 */
export function computeFacilityCodeStatusLabel(
  f: { facility_code?: string | null; code_status?: string | null },
  facilitySpeciesList: Array<{ vn_classification?: string | null; cites_appendix?: string | null }>
): string {
  if (hasActiveFacilityCode(f)) {
    const st = String(f.code_status || '').trim();
    return st && !isPlaceholderCode(st) ? st : 'Hiện hành';
  }
  if (isCodeRevokedStatus(f.code_status)) {
    return 'Đã thu hồi';
  }
  const requiresCode = facilitySpeciesList.some((sp) => isProtectedVnOrCitesSpecies(sp));
  return requiresCode ? 'Chưa cấp' : '';
}
