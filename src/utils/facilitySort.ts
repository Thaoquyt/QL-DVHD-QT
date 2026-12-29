/**
 * Read-only Vietnamese alphabetical sorter for facilities:
 * Sorts by Tên -> Tên đệm -> Họ (using owner_name first, fallback facility_name)
 * WITHOUT mutating any original record or display text.
 */

export interface FacilitySortable {
  facility_name?: string | null;
  owner_name?: string | null;
  owner_type?: string | null;
}

const ORG_PREFIX_RE =
  /^(công\s*ty|cty\.?|trung\s*tâm|hợp\s*tác\s*xã|htx\.?|doanh\s*nghiệp|dntn|tập\s*đoàn|chi\s*nhánh|viện|trường|ban\s*quản\s*lý|vườn\s*quốc\s*gia|khu\s*bảo\s*tồn|câu\s*lạc\s*bộ|clb\.?|tổ\s*chức|ubnd|chi\s*cục|hạt\s*kiểm\s*lâm|sở\s+)/i;

const ORG_SUFFIX_RE = /\b(tnhh|cp|mtv|jsc|ltd|llc|corp)\.?$/i;

const HONORIFIC_PREFIX_RE =
  /^(hộ\s+gia\s+đình|hộ\s+ông|hộ\s+bà|hộ\s+cá\s+thể|hộ|ông|bà|anh|chị)\s+/i;

const VI_COLLATOR_OPTS: Intl.CollatorOptions = {
  sensitivity: 'base',
  numeric: true
};

export interface NameSortKey {
  ten: string;
  tenDem: string;
  ho: string;
  fallbackName: string;
}

export function buildVietnameseNameSortKey(item: FacilitySortable): NameSortKey {
  const rawOwner = String(item.owner_name ?? '')
    .normalize('NFC')
    .replace(/[\u00A0\u200B\u200C\u200D\uFEFF]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  const rawFac = String(item.facility_name ?? '')
    .normalize('NFC')
    .replace(/[\u00A0\u200B\u200C\u200D\uFEFF]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();

  const primary = rawOwner || rawFac;
  if (!primary) {
    return { ten: '', tenDem: '', ho: '', fallbackName: '' };
  }

  // Keep organization/company names intact so suffixes like "TNHH", "CP" are not treated as personal given names
  const isOrg =
    ORG_PREFIX_RE.test(primary) ||
    ORG_SUFFIX_RE.test(primary) ||
    (!rawOwner && (item.owner_type === 'Tổ chức' || item.owner_type === 'Doanh nghiệp'));

  if (isOrg) {
    return {
      ten: primary,
      tenDem: '',
      ho: '',
      fallbackName: rawFac || rawOwner
    };
  }

  // Strip leading honorific / household prefixes (e.g. "Hộ ông ", "Hộ bà ", "Ông ", "Bà ", "Hộ ")
  let cleaned = primary;
  for (let i = 0; i < 2; i++) {
    const next = cleaned.replace(HONORIFIC_PREFIX_RE, '').trim();
    if (next === cleaned || !next) break;
    cleaned = next;
  }

  const parts = cleaned.split(' ').filter(Boolean);
  let ten = '';
  let tenDem = '';
  let ho = '';

  if (parts.length === 1) {
    ten = parts[0];
  } else if (parts.length === 2) {
    ho = parts[0];
    ten = parts[1];
  } else if (parts.length >= 3) {
    ho = parts[0];
    ten = parts[parts.length - 1];
    tenDem = parts.slice(1, -1).join(' ');
  }

  return {
    ten,
    tenDem,
    ho,
    fallbackName: rawFac || rawOwner
  };
}

export function compareVietnameseFacilityNames(a: FacilitySortable, b: FacilitySortable): number {
  const ka = buildVietnameseNameSortKey(a);
  const kb = buildVietnameseNameSortKey(b);

  const c1 = ka.ten.localeCompare(kb.ten, 'vi', VI_COLLATOR_OPTS);
  if (c1 !== 0) return c1;

  const c2 = ka.tenDem.localeCompare(kb.tenDem, 'vi', VI_COLLATOR_OPTS);
  if (c2 !== 0) return c2;

  const c3 = ka.ho.localeCompare(kb.ho, 'vi', VI_COLLATOR_OPTS);
  if (c3 !== 0) return c3;

  return ka.fallbackName.localeCompare(kb.fallbackName, 'vi', VI_COLLATOR_OPTS);
}

/**
 * Pure read-only sort helper — always returns a new sorted array without mutating input items.
 */
export function sortFacilitiesABC<T extends FacilitySortable>(list: readonly T[]): T[] {
  return [...list].sort(compareVietnameseFacilityNames);
}
