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
import { computeVnPriorityForDoc } from './legalUpdateEngine';
import { formatDateForFilename } from '../utils/formatters';

export const CITES_INDEX_URL = '/data/cites_index_compact.json';
export const UNVERIFIED_CLASSIFICATION_LABEL = 'Chưa xác định (Cần đối chiếu)';

export interface CitesIndexCompactPayload {
  updated_at: string;
  index: Record<string, string[]>;
}

export interface ThreeLayerMatchContext {
  classificationRefs: ClassificationRef[];
  activeVnDocCode: string;
  /** Layer 2: approved CITES overrides from applied CITES proposals (lowercase sci -> { appendix, docCode }) */
  approvedCitesMap: Map<string, { appendix: string; docCode: string }>;
  /** Layer 3: read-only compact CITES index from IndexedDB cache */
  citesCompactIndex: Record<string, string[]>;
  /** Officer manual overrides synced via DongBo_*.json */
  customOverrides: CustomSpeciesOverrideRecord[];
}

export interface ThreeLayerClassificationResult {
  matched_any: boolean;
  is_unverified: boolean;
  // VN branch (Layer 1 or Custom Override)
  vn_matched: boolean;
  vn_classification: string; // '' if CITES-only, UNVERIFIED_CLASSIFICATION_LABEL if unmatched across all 3 layers
  vn_priority: boolean;
  vn_source_label: string;
  vn_ref?: ClassificationRef;
  // CITES branch (Layer 2 > Layer 3 > Custom Override)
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

export function normalizeSciKey(raw?: string): string {
  return String(raw || '')
    .trim()
    .toLowerCase()
    .replace(/\s+/g, ' ');
}

function normalizeVnKey(raw?: string): string {
  return String(raw || '')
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
    const res = await fetch(CITES_INDEX_URL, { cache: 'no-cache' });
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
 * Loads all 3 layers + officer overrides from IndexedDB (100% offline-first).
 */
export async function loadThreeLayerContext(): Promise<ThreeLayerMatchContext> {
  const [classificationRefs, activeVnDocs, appliedCitesProposals, citesCache, customOverrides] =
    await Promise.all([
      db.classification_refs.filter((r) => !r.is_deleted).toArray(),
      db.legal_documents
        .filter((d) => !d.is_deleted && d.domain === 'VN_APPENDIX' && d.status === 'ACTIVE')
        .toArray(),
      db.legal_update_proposals
        .filter((p) => !p.is_deleted && p.domain === 'CITES_APPENDIX' && p.status === 'APPLIED')
        .toArray(),
      db.cites_index_cache.get('default'),
      db.custom_species_overrides.filter((o) => !o.is_deleted).toArray()
    ]);

  const activeVnDocCode =
    [...activeVnDocs].sort((a, b) => (b.effective_date || '').localeCompare(a.effective_date || ''))[0]?.code ||
    '85/2025/TT-BNNMT';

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
    activeVnDocCode,
    approvedCitesMap,
    citesCompactIndex: citesCache?.index || {},
    customOverrides
  };
}

/**
 * 3-Layer Species Classification Lookup (strictly separates VN branch and CITES branch):
 * - Layer 1: Active VN catalog (`classification_refs`: exact species, old_scientific_names, other_names, 28 genus rules + exclusions, vn_priority)
 * - Layer 2: Approved CITES deltas in `legal_update_proposals` (overrides Layer 3 on same scientific name)
 * - Layer 3: Baseline CITES compact index (`cites_index_compact.json` cached in IndexedDB)
 * - Plus Officer `custom_species_overrides` (synced via DongBo_*.json)
 * - NEVER falls back to "Thông thường" when unmatched across all layers -> returns `Chưa xác định (Cần đối chiếu)`.
 */
export function classifySpeciesThreeLayers(
  input: { scientific_name?: string; vietnamese_name?: string },
  ctx: ThreeLayerMatchContext
): ThreeLayerClassificationResult {
  const sciKey = normalizeSciKey(input.scientific_name);
  const vnKey = normalizeVnKey(input.vietnamese_name);
  const speciesPlusUrl = buildSpeciesPlusLookupUrl(input.scientific_name || input.vietnamese_name);

  // 0. Check Officer Custom Override first
  const override = sciKey
    ? ctx.customOverrides.find((o) => normalizeSciKey(o.scientific_name) === sciKey)
    : undefined;

  // --- LAYER 1: VN CATALOG (exact species -> old_scientific_names -> vietnamese/other_names -> 28 genus rules with exclusions) ---
  let vnRef: ClassificationRef | undefined;
  let vnMatchKind = '';

  const speciesRefs = ctx.classificationRefs.filter((r) => r.taxon_rank !== 'genus');
  const genusRefs = ctx.classificationRefs.filter((r) => r.taxon_rank === 'genus');

  if (sciKey) {
    vnRef = speciesRefs.find((r) => normalizeSciKey(r.scientific_name) === sciKey);
    if (vnRef) vnMatchKind = 'Tên khoa học đích danh';
    if (!vnRef) {
      vnRef = speciesRefs.find((r) =>
        (r.old_scientific_names || []).some((old) => normalizeSciKey(old) === sciKey)
      );
      if (vnRef) vnMatchKind = 'Tên khoa học cũ';
    }
  }
  if (!vnRef && vnKey) {
    vnRef = speciesRefs.find(
      (r) =>
        normalizeVnKey(r.vietnamese_name) === vnKey ||
        (r.other_names || []).some((o) => normalizeVnKey(o) === vnKey)
    );
    if (vnRef) vnMatchKind = 'Tên tiếng Việt / Tên khác';
  }
  if (!vnRef && sciKey) {
    const genusToken = sciKey.split(' ')[0];
    if (genusToken && genusToken.length >= 3) {
      vnRef = genusRefs.find((g) => {
        const gSci = normalizeSciKey(g.scientific_name).replace(/\s+spp\.?$/i, '').trim();
        if (gSci !== genusToken) return false;
        const excluded = (g.excluded_taxa || []).map((x) => normalizeSciKey(x));
        if (excluded.some((ex) => ex === sciKey || sciKey.startsWith(ex + ' '))) return false;
        return true;
      });
      if (vnRef) vnMatchKind = 'Quy tắc cấp Giống';
    }
  }

  let vnMatched = Boolean(vnRef && vnRef.vn_group && vnRef.vn_group !== 'Không');
  let vnClassification = vnMatched ? vnRef!.vn_group : '';
  let vnPriority = vnMatched
    ? computeVnPriorityForDoc(vnRef!.vn_group, ctx.activeVnDocCode, vnRef!.vn_priority)
    : false;
  let vnSourceLabel = vnMatched
    ? `${vnRef!.vn_document_ref || ctx.activeVnDocCode} (${vnMatchKind})`
    : '';

  if (override?.vn_classification) {
    vnMatched = true;
    vnClassification = override.vn_classification;
    vnPriority = computeVnPriorityForDoc(
      override.vn_classification,
      ctx.activeVnDocCode,
      override.vn_priority
    );
    vnSourceLabel = 'Ngoại lệ cán bộ lưu tay (custom_species_overrides)';
  }

  // --- LAYER 2 & LAYER 3: CITES BRANCH (Layer 2 approved deltas > Layer 3 compact index > Layer 1 ref CITES) ---
  let citesMatched = false;
  let citesAppendix = '';
  let citesCountryCode: string | undefined;
  let citesSourceLayer: ThreeLayerClassificationResult['cites_source_layer'] = 'none';
  let citesSourceLabel = '';

  const lookupSciForCites = sciKey || normalizeSciKey(vnRef?.scientific_name);

  if (override?.cites_appendix) {
    citesMatched = true;
    citesAppendix = override.cites_appendix;
    citesCountryCode = override.cites_country_code;
    citesSourceLayer = 'override';
    citesSourceLabel = 'Ngoại lệ cán bộ lưu tay (custom_species_overrides)';
  } else if (lookupSciForCites && ctx.approvedCitesMap.has(lookupSciForCites)) {
    const hit2 = ctx.approvedCitesMap.get(lookupSciForCites)!;
    citesMatched = true;
    citesAppendix = hit2.appendix;
    citesSourceLayer = 'layer2_approved_delta';
    citesSourceLabel = `Biến động CITES đã duyệt (${hit2.docCode})`;
  } else if (lookupSciForCites && ctx.citesCompactIndex[lookupSciForCites]?.length) {
    const entry = ctx.citesCompactIndex[lookupSciForCites];
    citesMatched = true;
    citesAppendix = entry[0];
    citesCountryCode = entry[1];
    citesSourceLayer = 'layer3_compact_index';
    citesSourceLabel = entry[1]
      ? `Chỉ mục nền CITES (Phụ lục ${entry[0]} — ${entry[1]})`
      : `Chỉ mục nền CITES (Phụ lục ${entry[0]})`;
  } else if (vnRef?.cites_appendix && vnRef.cites_appendix !== 'Không') {
    citesMatched = true;
    citesAppendix = vnRef.cites_appendix;
    citesSourceLayer = 'layer1_ref';
    citesSourceLabel = vnRef.cites_document_ref || 'Danh mục chuẩn CITES';
  }

  const matchedAny = vnMatched || citesMatched;
  const isUnverified = !matchedAny;

  // NEVER fallback falsely to "Thông thường" when unmatched across all 3 layers!
  if (isUnverified) {
    vnClassification = UNVERIFIED_CLASSIFICATION_LABEL;
  }

  return {
    matched_any: matchedAny,
    is_unverified: isUnverified,
    vn_matched: vnMatched,
    vn_classification: vnClassification,
    vn_priority: vnPriority,
    vn_source_label: vnSourceLabel,
    vn_ref: vnRef,
    cites_matched: citesMatched,
    cites_appendix: citesAppendix,
    cites_country_code: citesCountryCode,
    cites_source_layer: citesSourceLayer,
    cites_source_label: citesSourceLabel,
    suggested_vietnamese_name: override?.vietnamese_name || vnRef?.vietnamese_name,
    suggested_scientific_name: override?.display_scientific_name || vnRef?.scientific_name,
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

    // Check Layer 2 (approved CITES delta) > Layer 3 (compact CITES index)
    let proposedCites = '';
    let countryCode: string | undefined;
    let sourceLayer: 'layer2_approved_delta' | 'layer3_compact_index' | null = null;
    let sourceLabel = '';

    if (ctx.approvedCitesMap.has(sciKey)) {
      const h = ctx.approvedCitesMap.get(sciKey)!;
      proposedCites = h.appendix;
      sourceLayer = 'layer2_approved_delta';
      sourceLabel = `Biến động CITES đã duyệt (${h.docCode})`;
    } else if (ctx.citesCompactIndex[sciKey]?.length) {
      const entry = ctx.citesCompactIndex[sciKey];
      proposedCites = entry[0];
      countryCode = entry[1];
      sourceLayer = 'layer3_compact_index';
      sourceLabel = entry[1]
        ? `Chỉ mục nền CITES (${citesCache?.updated_at || 'compact'} · ${entry[1]})`
        : `Chỉ mục nền CITES (${citesCache?.updated_at || 'compact'})`;
    }

    if (!sourceLayer || !proposedCites || proposedCites === 'NC') continue;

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
      cites_country_code: countryCode,
      source_layer: sourceLayer,
      source_label: sourceLabel,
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
