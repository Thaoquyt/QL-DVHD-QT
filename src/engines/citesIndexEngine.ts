import {
  db,
  createBaseMeta,
  logAudit,
  type CitesIndexCacheRecord,
  type ClassificationRef,
  type CustomSpeciesOverrideRecord,
  type Species
} from '../db/database';
import { SYNC_TABLES } from './driveSyncEngine';
import {
  computeVnPriorityForDoc,
  DEFAULT_TT66_APPENDIX_URL,
  DEFAULT_TT85_APPENDIX_URL,
  getSavedVnGenusRules
} from './legalUpdateEngine';

export interface VnGenusRuleLike {
  scientific_name: string;
  vietnamese_name?: string;
  vn_group: string;
  vn_priority?: boolean;
  excluded_taxa?: string[];
}
import { formatDateForFilename } from '../utils/formatters';
import { resolvePublicUrl } from '../utils/publicUrl';

export const CITES_INDEX_URL = '/data/cites_index_compact.json';
export const UNVERIFIED_CLASSIFICATION_LABEL = 'Chưa xác định (Cần đối chiếu)';

export interface CitesIndexCompactPayload {
  updated_at: string;
  index: Record<string, string[]>;
}

export interface VnCatalogEntry {
  scientific_name: string;
  vietnamese_name: string;
  other_names?: string[];
  old_scientific_names?: string[];
  vn_group: string;
  vn_priority?: boolean;
  taxon_rank?: 'species' | 'genus';
  excluded_taxa?: string[];
  has_import_exception?: boolean;
  legal_basis?: string;
}

export interface ThreeLayerMatchContext {
  classificationRefs: ClassificationRef[];
  /** Active VN official JSON entries (TT 85/2025 or TT 66/2026) so VN branch never misses any official entry */
  activeVnCatalog?: VnCatalogEntry[];
  /** Saved 28 VN Genus Rules */
  vnGenusRules?: VnGenusRuleLike[];
  activeVnDocCode: string;
  /** Layer 2: approved CITES overrides from applied CITES proposals (normalized sci -> { appendix, docCode }) */
  approvedCitesMap: Map<string, { appendix: string; docCode: string }>;
  /** Layer 3: read-only compact CITES index from IndexedDB cache */
  citesCompactIndex: Record<string, string[]>;
  /** Officer manual overrides synced via DongBo_*.json */
  customOverrides: CustomSpeciesOverrideRecord[];
}

export interface ThreeLayerClassificationResult {
  matched_any: boolean;
  is_unverified: boolean;
  // VN branch (runs independently & in parallel with CITES branch)
  vn_matched: boolean;
  vn_classification: string; // '' if CITES-only, UNVERIFIED_CLASSIFICATION_LABEL if unmatched across BOTH VN & CITES
  vn_priority: boolean;
  vn_match_tier: 'none' | 'override' | 'exact' | 'old_sci' | 'subspecies' | 'vietnamese' | 'genus_rule';
  vn_source_label: string;
  vn_ref?: ClassificationRef;
  // CITES branch (runs independently & in parallel with VN branch: Layer 2 > Layer 3 > Layer 1 ref)
  cites_matched: boolean;
  cites_appendix: string;
  cites_country_code?: string; // e.g. 'PK' for Appendix III
  cites_source_layer: 'none' | 'override' | 'layer2_approved_delta' | 'layer3_compact_index' | 'layer1_ref';
  cites_source_label: string;
  // Suggested standard names if matched
  suggested_vietnamese_name?: string;
  suggested_scientific_name?: string;
  // Quick lookup URL (only opened on explicit user click)
  species_plus_url: string;
}

export interface CitesIndexAuditProposal {
  species: Species;
  current_vn: string;
  current_cites: string;
  proposed_cites: string;
  cites_country_code?: string;
  source_layer: 'layer2_approved_delta' | 'layer3_compact_index';
  source_label: string;
  affected_facilities: string[];
  selected: boolean;
}

/**
 * Unified scientific name normalizer used across ALL lookup tables (VN, CITES, Excel, Search):
 * - Replaces NBSP (`\u00A0`) and collapses whitespace
 * - Strips parenthetical annotations/authors/years (e.g. "(Linnaeus, 1758)", "(trừ ...)")
 * - Strips trailing author & year (e.g. "Pavo muticus Linnaeus, 1766" -> "pavo muticus")
 * - Lowercases and trims cleanly
 */
export function normalizeSciKey(raw?: string): string {
  let s = String(raw || '')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!s) return '';

  // Remove any parenthetical segments like (Linnaeus, 1758) or (Subgenus) or (trừ ...)
  s = s.replace(/\([^)]*\)/g, ' ').replace(/\s+/g, ' ').trim();
  // Remove trailing comma + year or trailing year
  s = s.replace(/,\s*\d{4}\b.*$/g, '').replace(/\s+\d{4}\b.*$/g, '').trim();

  // Strip trailing taxonomic authority words (Capitalized word after genus + epithet, e.g. "Pavo muticus Linnaeus")
  const tokens = s.split(' ').filter(Boolean);
  if (tokens.length >= 3) {
    const kept: string[] = [tokens[0]];
    for (let i = 1; i < tokens.length; i++) {
      const tok = tokens[i];
      // Stop when encountering an author token (starts with uppercase, or '&', or 'et', or ends with ',')
      if (i >= 2 && (/^[A-ZÀ-Ỹ]/.test(tok) || tok === '&' || tok === 'et' || /,$/.test(tok))) {
        break;
      }
      kept.push(tok);
    }
    s = kept.join(' ');
  }

  return s
    .replace(/[,;]+$/g, '')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

/** Extracts 2-word binomial from a 3+ word subspecies name (e.g. "pavo muticus imperator" -> "pavo muticus"). */
export function extractBinomialSciKey(normSci: string): string {
  const parts = normSci.split(' ').filter(Boolean);
  if (parts.length >= 3 && !/^spp?\.?$/i.test(parts[1])) {
    return `${parts[0]} ${parts[1]}`;
  }
  return '';
}

/** Extracts genus token from normalized scientific name (e.g. "pavo muticus" -> "pavo"). */
export function extractGenusSciKey(normSci: string): string {
  const parts = normSci.split(' ').filter(Boolean);
  return parts[0] || '';
}

/**
 * Accent-insensitive Vietnamese text normalizer for unified search & matching.
 */
export function normalizeVnKey(raw?: string): string {
  return String(raw || '')
    .replace(/\u00A0/g, ' ')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/\s+/g, ' ')
    .trim();
}

/**
 * Builds the official Species+ web lookup URL (ONLY opened in a new tab when the user explicitly clicks).
 */
export function buildSpeciesPlusLookupUrl(scientificName?: string): string {
  const q = String(scientificName || '').trim();
  return `https://www.speciesplus.net/species#/taxon_concepts?taxonomy=cites_eu&taxon_concept_query=${encodeURIComponent(q)}`;
}

// In-memory cache of official VN circular JSON (TT 85/2025 & TT 66/2026) loaded once per session
const vnCatalogMemCache = new Map<string, VnCatalogEntry[]>();

export async function loadActiveVnCatalogJson(activeVnDocCode: string): Promise<VnCatalogEntry[]> {
  const isTT66 = String(activeVnDocCode || '').includes('66/2026');
  const url = isTT66 ? DEFAULT_TT66_APPENDIX_URL : DEFAULT_TT85_APPENDIX_URL;
  if (vnCatalogMemCache.has(url)) return vnCatalogMemCache.get(url)!;
  if (typeof fetch === 'undefined') return [];
  try {
    const res = await fetch(resolvePublicUrl(url));
    if (!res.ok) return [];
    const j = await res.json();
    const arr = Array.isArray(j) ? j : Array.isArray(j?.entries) ? j.entries : Array.isArray(j?.animals) ? j.animals : [];
    vnCatalogMemCache.set(url, arr);
    return arr;
  } catch {
    return [];
  }
}

/**
 * Loads `public/data/cites_index_compact.json` once and caches it in local-only IndexedDB table `cites_index_cache`.
 * Re-writes cache ONLY when `updated_at` changes. Safe & silent when offline or when file does not exist yet.
 */
export async function ensureCitesIndexCached(): Promise<CitesIndexCacheRecord | null> {
  const existing = await db.cites_index_cache.get('default');
  if (typeof fetch === 'undefined') return existing || null;
  if (typeof navigator !== 'undefined' && !navigator.onLine && existing) {
    return existing;
  }

  try {
    const res = await fetch(resolvePublicUrl(CITES_INDEX_URL), { cache: 'no-cache' });
    if (!res.ok) return existing || null;
    const contentType = res.headers.get('content-type') || '';
    if (!contentType.includes('json') && !contentType.includes('text/plain')) {
      return existing || null;
    }
    const payload = (await res.json()) as CitesIndexCompactPayload;
    if (!payload || typeof payload !== 'object' || !payload.index || typeof payload.index !== 'object') {
      return existing || null;
    }

    const updatedAt = String(payload.updated_at || '').trim();
    const keys = Object.keys(payload.index);
    if (existing && existing.updated_at === updatedAt && existing.entry_count === keys.length) {
      return existing;
    }

    const normalizedIndex: Record<string, string[]> = {};
    for (const k of keys) {
      const nk = normalizeSciKey(k);
      const val = payload.index[k];
      if (nk && Array.isArray(val) && val.length > 0) {
        normalizedIndex[nk] = val.map((x) => String(x || '').trim()).filter(Boolean);
      }
    }

    const rec: CitesIndexCacheRecord = {
      id: 'default',
      updated_at: updatedAt || new Date().toISOString().slice(0, 10),
      fetched_at: new Date().toISOString(),
      entry_count: Object.keys(normalizedIndex).length,
      index: normalizedIndex
    };
    await db.cites_index_cache.put(rec);
    return rec;
  } catch {
    return existing || null;
  }
}

export async function getCitesIndexFromCache(): Promise<CitesIndexCacheRecord | null> {
  return (await db.cites_index_cache.get('default')) || null;
}

/**
 * Loads all 3 layers + active VN JSON + 28 genus rules + officer overrides (100% offline-first).
 */
export async function loadThreeLayerContext(): Promise<ThreeLayerMatchContext> {
  const [classificationRefs, activeVnDocs, appliedCitesProposals, citesCache, customOverrides, savedGenus] =
    await Promise.all([
      db.classification_refs.filter((r) => !r.is_deleted).toArray(),
      db.legal_documents
        .filter((d) => !d.is_deleted && d.domain === 'VN_APPENDIX' && d.status === 'ACTIVE')
        .toArray(),
      db.legal_update_proposals
        .filter((p) => !p.is_deleted && p.domain === 'CITES_APPENDIX' && p.status === 'APPLIED')
        .toArray(),
      db.cites_index_cache.get('default'),
      db.custom_species_overrides.filter((o) => !o.is_deleted).toArray(),
      getSavedVnGenusRules()
    ]);

  const activeVnDocCode =
    [...activeVnDocs].sort((a, b) => (b.effective_date || '').localeCompare(a.effective_date || ''))[0]?.code ||
    '85/2025/TT-BNNMT';

  const activeVnCatalog = await loadActiveVnCatalogJson(activeVnDocCode);

  // Layer 2: build map of approved CITES deltas sorted chronologically so newest approved doc wins
  const approvedCitesMap = new Map<string, { appendix: string; docCode: string }>();
  const sortedApplied = [...appliedCitesProposals].sort((a, b) =>
    (a.effective_date || a.updated_at || '').localeCompare(b.effective_date || b.updated_at || '')
  );
  for (const prop of sortedApplied) {
    try {
      const entries = JSON.parse(prop.changes_json || '[]');
      if (!Array.isArray(entries)) continue;
      for (const e of entries) {
        if (e?.selected === false) continue;
        const sci = normalizeSciKey(e?.scientific_name_new || e?.scientific_name);
        const newCites = String(e?.new_cites || '').trim();
        if (sci && newCites) {
          approvedCitesMap.set(sci, { appendix: newCites, docCode: prop.doc_code });
        }
      }
    } catch {
      // ignore malformed json
    }
  }

  return {
    classificationRefs,
    activeVnCatalog,
    vnGenusRules: savedGenus?.rules || [],
    activeVnDocCode,
    approvedCitesMap,
    citesCompactIndex: citesCache?.index || {},
    customOverrides
  };
}

function isExcludedByRule(sciKey: string, binomialKey: string, excludedTaxa?: string[]): boolean {
  if (!excludedTaxa?.length || !sciKey) return false;
  return excludedTaxa.some((exRaw) => {
    const ex = normalizeSciKey(exRaw);
    if (!ex) return false;
    return ex === sciKey || (binomialKey && ex === binomialKey) || sciKey.startsWith(ex + ' ');
  });
}

function isValidVnGroup(g?: string | null): boolean {
  const s = String(g || '').trim();
  if (!s) return false;
  const low = s.toLowerCase();
  return low !== 'không' && low !== 'none' && low !== '-' && low !== 'chưa rõ';
}

/**
 * Unified 2-Branch Parallel Species Classifier (VN branch & CITES branch run INDEPENDENTLY for EVERY species):
 *
 * - **Nhánh VN:** Đối chiếu toàn bộ danh mục VN hiện hành (`activeVnCatalog` + `classificationRefs` + 28 quy tắc Giống):
 *   1. Tên khoa học đích danh (exact)
 *   2. Tên khoa học cũ / đồng nghĩa (`old_scientific_names`)
 *   3. Tên phân loài 3 từ → tự tra lùi về tên loài gốc 2 từ (`binomial`), tôn trọng `excluded_taxa`
 *   4. Tên tiếng Việt / tên khác (có dấu & bỏ dấu)
 *   5. Quy tắc cấp Giống (`spp.`), tôn trọng `excluded_taxa`
 *
 * - **Nhánh CITES:** Đối chiếu độc lập song song:
 *   1. Ngoại lệ cán bộ lưu tay (`custom_species_overrides`)
 *   2. Lớp 2 — Biến động CITES đã duyệt (`approvedCitesMap`, ưu tiên ghi đè Lớp 3)
 *   3. Lớp 3 — Chỉ mục nền CITES (`cites_index_compact.json`, hỗ trợ lùi 3 từ → 2 từ & tên khoa học cũ)
 *   4. Tham chiếu CITES trong `classificationRefs` nếu không có ở Lớp 2/3
 *
 * - Chỉ gắn `Chưa xác định (Cần đối chiếu)` khi KHÔNG khớp ở cả nhánh VN lẫn nhánh CITES.
 */
export function classifySpeciesThreeLayers(
  input: { scientific_name?: string; vietnamese_name?: string },
  ctx: ThreeLayerMatchContext
): ThreeLayerClassificationResult {
  const sciKey = normalizeSciKey(input.scientific_name);
  const binomialKey = extractBinomialSciKey(sciKey);
  const genusKey = extractGenusSciKey(sciKey);
  const vnKey = normalizeVnKey(input.vietnamese_name);
  const speciesPlusUrl = buildSpeciesPlusLookupUrl(input.scientific_name || input.vietnamese_name);

  // 0. Officer Custom Override (exact or binomial)
  const override = sciKey
    ? ctx.customOverrides.find(
        (o) => normalizeSciKey(o.scientific_name) === sciKey || (binomialKey && normalizeSciKey(o.scientific_name) === binomialKey)
      )
    : undefined;

  // ========================================================================
  // NHÁNH 1: VIỆT NAM (độc lập — gộp activeVnCatalog + classificationRefs + 28 genus rules)
  // ========================================================================
  type UnifiedVnCandidate = {
    scientific_name: string;
    vietnamese_name: string;
    other_names: string[];
    old_scientific_names: string[];
    vn_group: string;
    vn_priority: boolean;
    taxon_rank: 'species' | 'genus';
    excluded_taxa: string[];
    doc_ref: string;
    orig_ref?: ClassificationRef;
  };

  const vnPool: UnifiedVnCandidate[] = [];
  // Prefer official active VN catalog entries first, then classification_refs with valid VN group
  for (const item of ctx.activeVnCatalog || []) {
    if (!isValidVnGroup(item.vn_group)) continue;
    const isGenus = item.taxon_rank === 'genus' || /\bspp?\.?$/i.test(item.scientific_name || '');
    vnPool.push({
      scientific_name: item.scientific_name || '',
      vietnamese_name: item.vietnamese_name || '',
      other_names: item.other_names || [],
      old_scientific_names: item.old_scientific_names || [],
      vn_group: item.vn_group,
      vn_priority: Boolean(item.vn_priority),
      taxon_rank: isGenus ? 'genus' : 'species',
      excluded_taxa: item.excluded_taxa || [],
      doc_ref: item.legal_basis || ctx.activeVnDocCode
    });
  }
  for (const r of ctx.classificationRefs) {
    if (!isValidVnGroup(r.vn_group)) continue;
    const isGenus = r.taxon_rank === 'genus' || /\bspp?\.?$/i.test(r.scientific_name || '');
    vnPool.push({
      scientific_name: r.scientific_name || '',
      vietnamese_name: r.vietnamese_name || '',
      other_names: r.other_names || [],
      old_scientific_names: r.old_scientific_names || [],
      vn_group: r.vn_group,
      vn_priority: Boolean(r.vn_priority),
      taxon_rank: isGenus ? 'genus' : 'species',
      excluded_taxa: r.excluded_taxa || [],
      doc_ref: r.vn_document_ref || ctx.activeVnDocCode,
      orig_ref: r
    });
  }
  for (const gr of ctx.vnGenusRules || []) {
    if (!isValidVnGroup(gr.vn_group)) continue;
    vnPool.push({
      scientific_name: gr.scientific_name || '',
      vietnamese_name: gr.vietnamese_name || '',
      other_names: [],
      old_scientific_names: [],
      vn_group: gr.vn_group,
      vn_priority: Boolean(gr.vn_priority),
      taxon_rank: 'genus',
      excluded_taxa: gr.excluded_taxa || [],
      doc_ref: ctx.activeVnDocCode
    });
  }

  const vnSpeciesPool = vnPool.filter((x) => x.taxon_rank !== 'genus');
  const vnGenusPool = vnPool.filter((x) => x.taxon_rank === 'genus');

  let vnHit: UnifiedVnCandidate | undefined;
  let vnMatchTier: ThreeLayerClassificationResult['vn_match_tier'] = 'none';
  let vnMatchNote = '';

  if (sciKey) {
    // 1a. Exact species scientific name
    vnHit = vnSpeciesPool.find(
      (x) => normalizeSciKey(x.scientific_name) === sciKey && !isExcludedByRule(sciKey, binomialKey, x.excluded_taxa)
    );
    if (vnHit) {
      vnMatchTier = 'exact';
      vnMatchNote = 'Tên khoa học đích danh';
    }
    // 1b. Old scientific name / synonym
    if (!vnHit) {
      vnHit = vnSpeciesPool.find(
        (x) =>
          x.old_scientific_names.some((old) => normalizeSciKey(old) === sciKey) &&
          !isExcludedByRule(sciKey, binomialKey, x.excluded_taxa)
      );
      if (vnHit) {
        vnMatchTier = 'old_sci';
        vnMatchNote = 'Tên khoa học cũ / đồng nghĩa';
      }
    }
    // 1c. Subspecies (3-word) -> base species (2-word binomial) fallback
    if (!vnHit && binomialKey) {
      vnHit = vnSpeciesPool.find(
        (x) =>
          (normalizeSciKey(x.scientific_name) === binomialKey ||
            x.old_scientific_names.some((old) => normalizeSciKey(old) === binomialKey)) &&
          !isExcludedByRule(sciKey, binomialKey, x.excluded_taxa)
      );
      if (vnHit) {
        vnMatchTier = 'subspecies';
        vnMatchNote = 'Tra lùi phân loài → loài gốc';
      }
    }
  }
  // 1d. Vietnamese name / other names (accent-insensitive)
  if (!vnHit && vnKey) {
    vnHit = vnSpeciesPool.find(
      (x) =>
        (normalizeVnKey(x.vietnamese_name) === vnKey || x.other_names.some((o) => normalizeVnKey(o) === vnKey)) &&
        !isExcludedByRule(sciKey, binomialKey, x.excluded_taxa)
    );
    if (vnHit) {
      vnMatchTier = 'vietnamese';
      vnMatchNote = 'Tên tiếng Việt / Tên khác';
    }
  }
  // 1e. Genus-level rules (`spp.`), strictly respecting `excluded_taxa`
  if (!vnHit && genusKey && genusKey.length >= 3) {
    vnHit = vnGenusPool.find((g) => {
      const gSci = normalizeSciKey(g.scientific_name).replace(/\s+spp?\.?$/i, '').trim();
      if (gSci !== genusKey) return false;
      if (isExcludedByRule(sciKey, binomialKey, g.excluded_taxa)) return false;
      return true;
    });
    if (vnHit) {
      vnMatchTier = 'genus_rule';
      vnMatchNote = `Quy tắc cấp Giống (${vnHit.scientific_name})`;
    }
  }

  let vnMatched = Boolean(vnHit);
  let vnClassification = vnHit ? vnHit.vn_group : '';
  let vnPriority = vnHit
    ? computeVnPriorityForDoc(vnHit.vn_group, ctx.activeVnDocCode, vnHit.vn_priority)
    : false;
  let vnSourceLabel = vnHit ? `${vnHit.doc_ref} (${vnMatchNote})` : '';

  if (override?.vn_classification) {
    vnMatched = true;
    vnClassification = override.vn_classification;
    vnPriority = computeVnPriorityForDoc(
      override.vn_classification,
      ctx.activeVnDocCode,
      override.vn_priority
    );
    vnMatchTier = 'override';
    vnSourceLabel = 'Ngoại lệ cán bộ lưu tay (custom_species_overrides)';
  }

  // ========================================================================
  // NHÁNH 2: CITES (chạy ĐỘC LẬP & SONG SONG — Lớp 2 > Lớp 3 > Ref CITES)
  // ========================================================================
  let citesMatched = false;
  let citesAppendix = '';
  let citesCountryCode: string | undefined;
  let citesSourceLayer: ThreeLayerClassificationResult['cites_source_layer'] = 'none';
  let citesSourceLabel = '';

  // Candidate normalized scientific keys to look up in CITES layers (exact -> binomial -> matched VN sci -> old_sci)
  const citesLookupKeys: string[] = [];
  const pushKey = (k?: string) => {
    const nk = normalizeSciKey(k);
    if (nk && !citesLookupKeys.includes(nk)) citesLookupKeys.push(nk);
  };
  pushKey(sciKey);
  if (binomialKey) pushKey(binomialKey);
  if (vnHit?.scientific_name) {
    const vnSci = normalizeSciKey(vnHit.scientific_name);
    pushKey(vnSci);
    const vnBin = extractBinomialSciKey(vnSci);
    if (vnBin) pushKey(vnBin);
  }
  for (const old of vnHit?.old_scientific_names || []) pushKey(old);

  // Also locate matching classification_ref for fallback CITES info
  const matchingRefForCites = ctx.classificationRefs.find((r) => {
    const rs = normalizeSciKey(r.scientific_name);
    return citesLookupKeys.includes(rs) || (vnKey && normalizeVnKey(r.vietnamese_name) === vnKey);
  });

  if (override?.cites_appendix) {
    citesMatched = true;
    citesAppendix = override.cites_appendix;
    citesCountryCode = override.cites_country_code;
    citesSourceLayer = 'override';
    citesSourceLabel = 'Ngoại lệ cán bộ lưu tay (custom_species_overrides)';
  } else {
    // Layer 2: Approved CITES deltas in legal_registry / applied proposals (overrides Layer 3)
    for (const k of citesLookupKeys) {
      if (ctx.approvedCitesMap.has(k)) {
        const hit2 = ctx.approvedCitesMap.get(k)!;
        citesMatched = true;
        citesAppendix = hit2.appendix;
        citesSourceLayer = 'layer2_approved_delta';
        citesSourceLabel = `Biến động CITES đã duyệt (${hit2.docCode})`;
        break;
      }
    }
    // Layer 3: Baseline CITES compact index (`cites_index_compact.json`)
    if (!citesMatched) {
      for (const k of citesLookupKeys) {
        const entry = ctx.citesCompactIndex[k];
        if (entry?.length) {
          citesMatched = true;
          citesAppendix = entry[0];
          citesCountryCode = entry[1];
          citesSourceLayer = 'layer3_compact_index';
          citesSourceLabel = entry[1]
            ? `Chỉ mục nền CITES (Phụ lục ${entry[0]} — ${entry[1]})`
            : `Chỉ mục nền CITES (Phụ lục ${entry[0]})`;
          break;
        }
      }
    }
    // Fallback to classification_refs CITES column if not found in Layer 2/3
    if (!citesMatched && matchingRefForCites?.cites_appendix && matchingRefForCites.cites_appendix !== 'Không') {
      citesMatched = true;
      citesAppendix = matchingRefForCites.cites_appendix;
      citesSourceLayer = 'layer1_ref';
      citesSourceLabel = matchingRefForCites.cites_document_ref || 'Danh mục chuẩn CITES';
    }
  }

  const matchedAny = vnMatched || citesMatched;
  const isUnverified = !matchedAny;

  // NEVER fallback falsely to "Thông thường" when unmatched in BOTH VN & CITES!
  if (isUnverified) {
    vnClassification = UNVERIFIED_CLASSIFICATION_LABEL;
  }

  return {
    matched_any: matchedAny,
    is_unverified: isUnverified,
    vn_matched: vnMatched,
    vn_classification: vnClassification,
    vn_priority: vnPriority,
    vn_match_tier: vnMatchTier,
    vn_source_label: vnSourceLabel,
    vn_ref: vnHit?.orig_ref || matchingRefForCites,
    cites_matched: citesMatched,
    cites_appendix: citesAppendix,
    cites_country_code: citesCountryCode,
    cites_source_layer: citesSourceLayer,
    cites_source_label: citesSourceLabel,
    suggested_vietnamese_name: override?.vietnamese_name || vnHit?.vietnamese_name || matchingRefForCites?.vietnamese_name,
    suggested_scientific_name: override?.display_scientific_name || vnHit?.scientific_name || matchingRefForCites?.scientific_name,
    species_plus_url: speciesPlusUrl
  };
}

/**
 * Saves an officer's manual classification override to `custom_species_overrides` (synced via DongBo_*.json).
 */
export async function saveCustomSpeciesOverride(params: {
  scientific_name: string;
  vietnamese_name?: string;
  vn_classification?: string;
  vn_priority?: boolean;
  cites_appendix?: string;
  cites_country_code?: string;
  note?: string;
}): Promise<CustomSpeciesOverrideRecord> {
  const normSci = normalizeSciKey(params.scientific_name);
  if (!normSci) throw new Error('Thiếu tên khoa học để lưu ngoại lệ phân loại.');
  const now = new Date().toISOString();
  const existing = await db.custom_species_overrides
    .filter((o) => !o.is_deleted && normalizeSciKey(o.scientific_name) === normSci)
    .first();

  const record: CustomSpeciesOverrideRecord = {
    ...createBaseMeta({
      id: existing?.id || `cso-${normSci.replace(/[^a-z0-9]+/g, '-').slice(0, 48)}`,
      created_at: existing?.created_at || now,
      updated_at: now,
      version: (existing?.version || 0) + 1,
      sync_status: 'pending'
    }),
    scientific_name: normSci,
    display_scientific_name: params.scientific_name.trim(),
    vietnamese_name: params.vietnamese_name?.trim() || existing?.vietnamese_name || '',
    vn_classification: params.vn_classification ?? existing?.vn_classification,
    vn_priority: params.vn_priority ?? existing?.vn_priority,
    cites_appendix: params.cites_appendix ?? existing?.cites_appendix,
    cites_country_code: params.cites_country_code ?? existing?.cites_country_code,
    note: params.note?.trim() || existing?.note || ''
  };
  await db.custom_species_overrides.put(record);
  await logAudit(
    'SAVE_SPECIES_OVERRIDE',
    'custom_species_overrides',
    record.id,
    `Lưu phân loại ngoại lệ cho ${record.display_scientific_name}: VN=${record.vn_classification || '—'}, CITES=${record.cites_appendix || '—'}`
  );
  return record;
}

/**
 * Human-in-the-loop Audit: scans existing `species` records (read-only!) against Layer 2 + Layer 3 (`cites_index_compact.json`)
 * to surface species previously pushed to "Thông thường" / "CITES: Không" that actually belong to CITES Appendices.
 */
export async function scanExistingSpeciesAgainstCitesIndex(): Promise<{
  proposals: CitesIndexAuditProposal[];
  indexUpdatedAt: string | null;
  indexCount: number;
}> {
  const [ctx, speciesList, inventories, facilities, citesCache] = await Promise.all([
    loadThreeLayerContext(),
    db.species.filter((s) => !s.is_deleted).toArray(),
    db.inventory.filter((i) => !i.is_deleted).toArray(),
    db.facilities.filter((f) => !f.is_deleted).toArray(),
    db.cites_index_cache.get('default')
  ]);

  const facMap = new Map(facilities.map((f) => [f.id, f.facility_name]));
  const proposals: CitesIndexAuditProposal[] = [];

  for (const sp of speciesList) {
    const sciKey = normalizeSciKey(sp.scientific_name);
    if (!sciKey) continue;

    const hit = classifySpeciesThreeLayers(
      { scientific_name: sp.scientific_name, vietnamese_name: sp.vietnamese_name },
      ctx
    );

    if (
      !hit.cites_matched ||
      (hit.cites_source_layer !== 'layer2_approved_delta' && hit.cites_source_layer !== 'layer3_compact_index')
    ) {
      continue;
    }

    const proposedCites = hit.cites_appendix;
    if (!proposedCites || proposedCites === 'NC') continue;

    const currentCites = String(sp.cites_appendix || '').trim();
    const curNorm = currentCites.toLowerCase();
    const isMissingOrDifferent =
      !curNorm || curNorm === 'không' || curNorm === '-' || curNorm !== proposedCites.toLowerCase();

    if (!isMissingOrDifferent) continue;

    const usedFacNames = [
      ...new Set(
        inventories
          .filter((i) => i.species_id === sp.id && (i.total || 0) > 0)
          .map((i) => facMap.get(i.facility_id) || '')
          .filter(Boolean)
      )
    ];

    proposals.push({
      species: sp,
      current_vn: sp.vn_classification || '',
      current_cites: currentCites || 'Không',
      proposed_cites: proposedCites,
      cites_country_code: hit.cites_country_code,
      source_layer: hit.cites_source_layer,
      source_label: hit.cites_source_label,
      affected_facilities: usedFacNames,
      selected: true
    });
  }

  return {
    proposals,
    indexUpdatedAt: citesCache?.updated_at || null,
    indexCount: citesCache?.entry_count || 0
  };
}

/**
 * Downloads a full JSON backup of all synced tables before applying Human-in-the-loop CITES adjustments.
 */
export async function downloadPreCitesAuditBackupJson(): Promise<string> {
  const dump: Record<string, any[]> = {};
  for (const tableName of SYNC_TABLES) {
    const tbl = (db as any)[tableName];
    if (tbl) dump[tableName] = await tbl.toArray();
  }
  const fileName = `Backup_Truoc_RaSoat_CITES_${formatDateForFilename()}.json`;
  const blob = new Blob([JSON.stringify({ exported_at: new Date().toISOString(), tables: dump }, null, 2)], {
    type: 'application/json'
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1500);
  return fileName;
}
