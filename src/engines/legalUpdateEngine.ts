import * as XLSX from 'xlsx';
import {
  db,
  createBaseMeta,
  logAudit,
  type LegalDocumentRecord,
  type LegalDomain,
  type LegalRelationType,
  type LegalUpdateProposalRecord,
  type Species
} from '../db/database';
import {
  SYNC_TABLES,
  buildFacilityFolderName,
  ensureQlDvhdTree,
  moveOrRenameFacilityFolderOnDrive
} from './driveSyncEngine';
import { runFullSyncCycle } from './localMirrorEngine';
import { syncVnOptionsFromData } from '../db/seed';
// excelStyleHelper is loaded via dynamic import() on export click (P2-1)
import { formatDateVN, formatDateForFilename } from '../utils/formatters';
import { getSessionDriveToken, getStoredDriveFolderId } from '../utils/offlineGuard';
import { resolvePublicUrl } from '../utils/publicUrl';

export type LegalChangeKind =
  | 'UPGRADED'            // Nâng bậc bảo vệ
  | 'DOWNGRADED'          // Hạ bậc bảo vệ
  | 'REMOVED'             // Rút khỏi danh mục
  | 'ADDED'               // Bổ sung mới
  | 'TYPO_FIX'            // Đính chính lỗi in tên KH (Arctogalidia collaris -> Arctonyx collaris)
  | 'SCI_RENAMED'         // Đổi tên khoa học cũ -> mới
  | 'PRIORITY_REMOVED'    // Bỏ cờ Ưu tiên bảo vệ (Có -> Không, giữ IB)
  | 'NORMALIZED_PRIORITY' // Chuẩn hóa X+IB -> Ưu tiên bảo vệ (giữ vn_priority = Có)
  | 'GENUS_UNCHANGED'     // Khớp theo Giống — Giữ nguyên nhóm VN (ẩn mặc định)
  | 'GENUS_SUGGESTED'     // Khớp theo Giống — Đề xuất mới (loài Thông thường / ngoài danh mục VN, bỏ tick mặc định)
  | 'OLD_SCI_DUPLICATE'   // Trùng tên khoa học cũ với bản ghi đích danh đã có (VD: Amyda cartilaginea vs Amyda ornata)
  | 'PRIORITY_UPDATED'    // Chuẩn hóa cờ Ưu tiên bảo vệ / Tên KH cũ / Tên khác (TT 85)
  | 'IMPORT_EXCEPTION_NOTE' // Lưu ý ngoại lệ NK CITES II (không đổi nhóm/tên)
  | 'TAXONOMIC_SPLIT_WARNING' // Cần kiểm tra tách loài (VD: Species+ Python molurus vs Trăn đất Python bivittatus)
  | 'RENAMED';            // Đổi tên tiếng Việt / Đồng nghĩa

export type VnMatchTier = 'species_exact' | 'species_old_name' | 'genus_rule' | 'delisted' | 'added_ref';

export const IMPORT_EXCEPTION_LABEL =
  'Lưu ý: Trừ mẫu vật có nguồn gốc nhập khẩu thuộc Phụ lục II CITES';
export const DEFAULT_TT85_APPENDIX_URL = '/data/tt85_2025_animals.json';
export const DEFAULT_TT66_APPENDIX_URL = '/data/tt66_2026_animals.json';
export const CURRENT_LEGAL_MATCHER_VERSION = 5;

/**
 * Trả về ngày hiện tại theo múi giờ nội địa của thiết bị (`YYYY-MM-DD`, VD UTC+7 tại Việt Nam)
 * thay cho `new Date().toISOString().slice(0, 10)` (UTC) để so sánh mốc hiệu lực
 * 15/01/2027 (TT 66/2026) và 05/06/2027 (CoP20) chính xác ngay từ 00:00 giờ địa phương.
 */
export function getTodayLocalISO(now: Date = new Date()): string {
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

/**
 * Xác định văn bản pháp lý nhánh Việt Nam hiện hành có dùng cột cờ `Ưu tiên bảo vệ`
 * tách riêng song song với Nhóm VN (IB/IIB) hay không:
 * - `85/2025/TT-BNNMT`: trả về `true` (mô hình 2 cột song song `X` và `IB`).
 * - `66/2026/TT-BNNMT` (và các văn bản thay thế từ 2026 trở đi): trả về `false`
 *   (mô hình 3 nhóm tách biệt `Ưu tiên bảo vệ` / `IB` / `IIB`).
 */
export function usesSeparatePriorityField(activeVnDocCode?: string): boolean {
  const code = String(activeVnDocCode || '').trim().toUpperCase();
  if (!code) return true; // Mặc định theo nền 85/2025/TT-BNNMT
  if (code.includes('85/2025')) return true;
  if (code.includes('66/2026')) return false;
  const yearMatch = code.match(/\/(\d{4})/);
  if (yearMatch && Number(yearMatch[1]) >= 2026) return false;
  return true;
}

/**
 * Lấy mã văn bản pháp lý nhánh Việt Nam đang có hiệu lực (`ACTIVE`) từ IndexedDB.
 * Luôn mặc định về `85/2025/TT-BNNMT` nếu chưa có bản ghi nào khác đang áp dụng.
 */
export async function getActiveVnDocCodeFromDb(): Promise<string> {
  const activeVnDocs = await db.legal_documents
    .filter((d) => !d.is_deleted && d.domain === 'VN_APPENDIX' && d.status === 'ACTIVE')
    .toArray();
  const latest = [...activeVnDocs].sort((a, b) =>
    (b.effective_date || '').localeCompare(a.effective_date || '')
  )[0];
  return latest?.code || '85/2025/TT-BNNMT';
}

/**
 * Tính giá trị `vn_priority` nhất quán theo văn bản nhánh VN hiện hành:
 * - Khi `usesSeparatePriorityField(activeVnDocCode)` là `false` (TT 66/2026):
 *   tự động suy ra `vn_group === 'Ưu tiên bảo vệ'` (`IB`, `IIB`, `Thông thường`, trống → `false`).
 * - Khi `true` (TT 85/2025): giữ nguyên cờ `fallbackPriority` (hoặc `true` nếu nhóm là `Ưu tiên bảo vệ`).
 */
export function computeVnPriorityForDoc(
  vnGroup: string | undefined,
  activeVnDocCode?: string,
  fallbackPriority?: boolean
): boolean {
  const isPriorityGroup = String(vnGroup || '').trim() === 'Ưu tiên bảo vệ';
  if (!usesSeparatePriorityField(activeVnDocCode)) {
    return isPriorityGroup;
  }
  if (isPriorityGroup) return true;
  return Boolean(fallbackPriority);
}

/**
 * Kiểm tra một loài có thuộc diện "Ưu tiên bảo vệ" theo văn bản nhánh VN hiện hành hay không.
 * - Ở chế độ 66/2026: khớp đồng nhất với `vn_group === 'Ưu tiên bảo vệ'`.
 * - Ở chế độ 85/2025: khớp nếu `vn_priority === true` hoặc `vn_group === 'Ưu tiên bảo vệ'`.
 */
export function isSpeciesPriorityForDoc(
  sp: { vn_classification?: string; vn_group?: string; vn_priority?: boolean } | undefined | null,
  activeVnDocCode?: string
): boolean {
  if (!sp) return false;
  const grp = String(sp.vn_classification ?? sp.vn_group ?? '').trim();
  if (!usesSeparatePriorityField(activeVnDocCode)) {
    return grp === 'Ưu tiên bảo vệ';
  }
  return grp === 'Ưu tiên bảo vệ' || Boolean(sp.vn_priority);
}

/**
 * Kiểm tra loài thuộc mức bảo vệ cao nhất nhánh VN (áp dụng đồng nhất cho cả `Ưu tiên bảo vệ` và `IB`).
 */
export function isHighestVnProtectionSpecies(
  sp: { vn_classification?: string; vn_group?: string; vn_priority?: boolean } | undefined | null,
  activeVnDocCode?: string
): boolean {
  if (!sp) return false;
  const grp = String(sp.vn_classification ?? sp.vn_group ?? '').trim();
  if (grp === 'Ưu tiên bảo vệ' || grp === 'IB') return true;
  return usesSeparatePriorityField(activeVnDocCode) && Boolean(sp.vn_priority);
}

export interface VnAppendixRuleEntry {
  stt?: number;
  scientific_name: string;
  vietnamese_name: string;
  taxon_rank: 'species' | 'genus';
  vn_group: string;
  vn_priority?: boolean;
  old_scientific_names: string[];
  other_names: string[];
  excluded_taxa: string[];
  has_import_exception: boolean;
  legal_note: string;
  class_vn?: string;
  order_vn?: string;
  family_vn?: string;
  legal_basis?: string;
}

export interface LegalSpeciesInputItem {
  scientific_name: string;
  vietnamese_name?: string;
  vn_group?: string;
  cites_appendix?: string;
  note?: string;
}

export interface AffectedFacilityImpact {
  facility_id: string;
  facility_name: string;
  facility_code: string;
  management_unit: string;
  total_individuals: number;
  recommendation: string;
}

export interface LegalDiffEntry {
  id: string;
  species_id?: string;
  ref_id?: string;
  in_local_catalog?: boolean; // true if matched in local db.species OR local db.classification_refs
  taxon_rank?: 'species' | 'genus';
  scientific_name: string;
  scientific_name_old?: string; // populated when matched via old_scientific_names
  normalized_scientific_name: string;
  vietnamese_name_old: string;
  vietnamese_name_new: string;
  other_names_new?: string[];
  old_scientific_names_new?: string[];
  excluded_taxa?: string[];
  vn_group_old: string;
  vn_group_new: string;
  vn_priority_old?: boolean;
  vn_priority_new?: boolean;
  cites_old: string;
  cites_new: string;
  change_kind: LegalChangeKind;
  match_tier?: VnMatchTier;
  match_badge_label?: string;
  genus_rule_source?: string;
  genus_rule_label?: string;
  has_import_exception?: boolean;
  import_exception_note?: string;
  default_unchecked?: boolean; // Unchecked by default (e.g. exotic species matching genus rule, or old-name duplicate)
  note: string;
  affected_facilities_count: number;
  total_individuals: number;
  affected_facilities: AffectedFacilityImpact[];
}

export interface LegalRegistryDocumentPayload {
  code: string;
  domain: LegalDomain;
  title: string;
  issued_date: string;
  effective_date: string;
  relation_type: LegalRelationType;
  target_doc_code?: string;
  policy_changes?: string;
  appendix_url?: string;
  source_url?: string;
  species_changes: LegalSpeciesInputItem[];
}

export interface DetectedLegalAlert {
  id: string;
  title: string;
  doc_code?: string;
  domain?: LegalDomain;
  source_name?: string;
  source_url?: string;
  published_date?: string;
  detected_at?: string;
  summary?: string;
  dismissed?: boolean;
}

export interface LegalRegistryFilePayload {
  schema_version?: number;
  updated_at?: string;
  documents: LegalRegistryDocumentPayload[];
  detected_alerts?: DetectedLegalAlert[];
}

const REGISTRY_URL_KEY = 'wf_legal_registry_url';
const AUTO_CHECK_KEY = 'wf_legal_auto_check';
const LAST_CHECK_KEY = 'wf_legal_last_check_at';
const DETECTED_ALERTS_KEY = 'wf_legal_detected_alerts';
export const LEGAL_ALERTS_EVENT = 'wf:legal-alerts-changed';
export const DEFAULT_LEGAL_REGISTRY_URL = '/data/legal_registry.json';

function emitLegalAlertsChanged(): void {
  try {
    window.dispatchEvent(new CustomEvent(LEGAL_ALERTS_EVENT));
  } catch {
    // ignore
  }
}

export function getStoredDetectedLegalAlerts(includeDismissed = false): DetectedLegalAlert[] {
  try {
    const raw = localStorage.getItem(DETECTED_ALERTS_KEY);
    const arr: DetectedLegalAlert[] = raw ? JSON.parse(raw) : [];
    if (!Array.isArray(arr)) return [];
    return includeDismissed ? arr : arr.filter((a) => !a.dismissed);
  } catch {
    return [];
  }
}

export function mergeDetectedLegalAlerts(incoming: DetectedLegalAlert[]): number {
  if (!Array.isArray(incoming) || incoming.length === 0) return 0;
  const existing = getStoredDetectedLegalAlerts(true);
  const byId = new Map<string, DetectedLegalAlert>(existing.map((a) => [a.id, a]));
  let addedCount = 0;

  for (const rawItem of incoming) {
    const id = String(rawItem?.id || rawItem?.source_url || rawItem?.title || '').trim();
    if (!id) continue;
    const prev = byId.get(id);
    if (prev) {
      byId.set(id, {
        ...prev,
        ...rawItem,
        id,
        dismissed: prev.dismissed // preserve user's dismissed decision
      });
    } else {
      byId.set(id, {
        ...rawItem,
        id,
        title: String(rawItem.title || rawItem.doc_code || 'Văn bản pháp lý mới phát hiện'),
        detected_at: rawItem.detected_at || new Date().toISOString(),
        dismissed: false
      });
      addedCount++;
    }
  }

  localStorage.setItem(DETECTED_ALERTS_KEY, JSON.stringify([...byId.values()]));
  emitLegalAlertsChanged();
  return addedCount;
}

export function dismissDetectedLegalAlert(alertId: string): void {
  const existing = getStoredDetectedLegalAlerts(true);
  const next = existing.map((a) => (a.id === alertId ? { ...a, dismissed: true } : a));
  localStorage.setItem(DETECTED_ALERTS_KEY, JSON.stringify(next));
  emitLegalAlertsChanged();
}

export function getLegalRegistryUrl(): string {
  return (localStorage.getItem(REGISTRY_URL_KEY) || '').trim() || DEFAULT_LEGAL_REGISTRY_URL;
}

export function setLegalRegistryUrl(url: string): void {
  const clean = url.trim();
  if (clean) localStorage.setItem(REGISTRY_URL_KEY, clean);
  else localStorage.removeItem(REGISTRY_URL_KEY);
}

export function getAutoCheckLegalEnabled(): boolean {
  const v = localStorage.getItem(AUTO_CHECK_KEY);
  return v === null ? true : v === 'true';
}

export function setAutoCheckLegalEnabled(enabled: boolean): void {
  localStorage.setItem(AUTO_CHECK_KEY, String(enabled));
}

export function getLastLegalCheckAt(): string {
  return localStorage.getItem(LAST_CHECK_KEY) || '';
}

export function shouldRunScheduledLegalCheck(): boolean {
  if (!getAutoCheckLegalEnabled() || !navigator.onLine) return false;
  const last = getLastLegalCheckAt();
  if (!last) return true;
  const elapsedMs = Date.now() - Date.parse(last);
  return !Number.isFinite(elapsedMs) || elapsedMs >= 24 * 60 * 60 * 1000;
}

/**
 * Normalizes a scientific name for reliable matching:
 * - Strips extra spaces, lowercases
 * - Extracts synonym(s) inside parentheses e.g. "Python bivittatus (Python molurus bivittatus)"
 */
export function normalizeScientificName(raw: string): { primary: string; synonyms: string[] } {
  const text = String(raw || '').trim();
  const synonyms: string[] = [];
  const parenMatches = [...text.matchAll(/\(([^)]+)\)/g)];
  for (const m of parenMatches) {
    const inner = m[1].replace(/\s+/g, ' ').trim().toLowerCase();
    if (inner) synonyms.push(inner);
  }
  const primary = text
    .replace(/\([^)]*\)/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
  return { primary, synonyms };
}

function getVnRank(val?: string): number {
  const low = (val || '').trim().toLowerCase();
  if (low.includes('ưu tiên') || low.includes('uu tien')) return 3;
  if (low === 'ib' || low.includes('nhóm ib')) return 2;
  if (low === 'iib' || low.includes('nhóm iib')) return 1;
  return 0; // Thông thường / Không
}

function getCitesRank(val?: string): number {
  const low = (val || '').trim().toLowerCase();
  if (!low || low === '-' || low === '—' || low === 'không' || low === 'khong' || low === 'nc') return 0;
  if (low === 'i' || low === 'phụ lục i') return 3;
  if (low === 'ii' || low === 'phụ lục ii' || low === 'i/ii') return 2;
  if (low === 'iii' || low === 'phụ lục iii') return 1;
  return 0;
}

function buildRecommendation(kind: LegalChangeKind, domain: LegalDomain, newLabel: string): string {
  if (kind === 'UPGRADED') {
    return `Nâng bậc bảo vệ (${domain === 'VN_APPENDIX' ? `Nhóm ${newLabel}` : `Phụ lục CITES ${newLabel}`}) — Cần rà soát chuyển đổi thủ tục mã số/giấy phép theo nhóm mới`;
  }
  if (kind === 'DOWNGRADED') {
    return `Hạ bậc bảo vệ (${newLabel}) — Cập nhật hồ sơ quản lý cơ sở theo quy định mới`;
  }
  if (kind === 'REMOVED') {
    return 'Đưa ra khỏi phụ lục — Rà soát điều chỉnh diện quản lý và giấy phép liên quan';
  }
  if (kind === 'RENAMED') {
    return 'Cập nhật tên tiếng Việt / tên đồng nghĩa chuẩn trong sổ theo dõi & giấy phép';
  }
  return 'Loài mới bổ sung vào danh mục pháp lý';
}

/**
 * Computes detailed Diff (UPGRADED / DOWNGRADED / ADDED / RENAMED / REMOVED)
 * and scans live operational impact across `inventory` (total > 0) and `facilities`.
 */
function hasSpeciesPlusTaxonomicSplitNote(note?: string): boolean {
  const s = String(note || '').trim();
  if (!s) return false;
  return (
    /originally\s+listed\s+as/i.test(s) ||
    /\belevated\s+to\b/i.test(s) ||
    /\bsplit\s+(from|in|into)\b/i.test(s) ||
    /following\s+taxonomic\s+changes/i.test(s) ||
    /\b(subspecies|ssp\.)\b/i.test(s)
  );
}

export async function computeLegalProposalDiff(
  domain: LegalDomain,
  incomingItems: LegalSpeciesInputItem[]
): Promise<{
  entries: LegalDiffEntry[];
  affectedFacilitiesCount: number;
  diffSummary: string;
}> {
  const [speciesList, refsList, inventories, facilities] = await Promise.all([
    db.species.filter((s) => !s.is_deleted).toArray(),
    db.classification_refs.filter((r) => !r.is_deleted).toArray(),
    db.inventory.filter((i) => !i.is_deleted && (i.total || 0) > 0).toArray(),
    db.facilities.filter((f) => !f.is_deleted).toArray()
  ]);

  const facMap = new Map(facilities.map((f) => [f.id, f]));
  const spByPrimary = new Map<string, Species>();
  const spByOldSci = new Map<string, Species>();
  for (const sp of speciesList) {
    const norm = normalizeScientificName(sp.scientific_name);
    if (norm.primary) spByPrimary.set(norm.primary, sp);
    for (const syn of norm.synonyms) spByOldSci.set(syn, sp);
    for (const oldSci of sp.old_scientific_names || []) {
      const oldNorm = normalizeScientificName(oldSci).primary;
      if (oldNorm && !spByPrimary.has(oldNorm)) spByOldSci.set(oldNorm, sp);
    }
  }
  const refByPrimary = new Map<string, (typeof refsList)[number]>();
  const refByOldSci = new Map<string, (typeof refsList)[number]>();
  for (const r of refsList) {
    const norm = normalizeScientificName(r.scientific_name);
    if (norm.primary) refByPrimary.set(norm.primary, r);
    for (const syn of norm.synonyms) refByOldSci.set(syn, r);
    for (const oldSci of r.old_scientific_names || []) {
      const oldNorm = normalizeScientificName(oldSci).primary;
      if (oldNorm && !refByPrimary.has(oldNorm)) refByOldSci.set(oldNorm, r);
    }
  }

  const incomingPrimarySet = new Set<string>();
  for (const item of incomingItems) {
    const p = normalizeScientificName(item.scientific_name).primary;
    if (p) incomingPrimarySet.add(p);
  }

  const entries: LegalDiffEntry[] = [];
  const globalAffectedFacIds = new Set<string>();
  const counts: Record<string, number> = {
    UPGRADED: 0,
    DOWNGRADED: 0,
    ADDED: 0,
    RENAMED: 0,
    REMOVED: 0,
    TYPO_FIX: 0,
    SCI_RENAMED: 0,
    PRIORITY_REMOVED: 0,
    NORMALIZED_PRIORITY: 0,
    GENUS_UNCHANGED: 0,
    PRIORITY_UPDATED: 0,
    TAXONOMIC_SPLIT_WARNING: 0
  };

  for (const item of incomingItems) {
    const norm = normalizeScientificName(item.scientific_name);
    if (!norm.primary) continue;

    let matchedSp = spByPrimary.get(norm.primary);
    let spMatchedViaOldSci = false;
    if (!matchedSp) {
      for (const syn of norm.synonyms) {
        if (spByPrimary.has(syn)) {
          matchedSp = spByPrimary.get(syn);
          break;
        }
      }
    }
    if (!matchedSp) {
      matchedSp = spByOldSci.get(norm.primary);
      if (matchedSp) spMatchedViaOldSci = true;
    }

    let matchedRef = refByPrimary.get(norm.primary);
    let refMatchedViaOldSci = false;
    if (!matchedRef) {
      for (const syn of norm.synonyms) {
        if (refByPrimary.has(syn)) {
          matchedRef = refByPrimary.get(syn);
          break;
        }
      }
    }
    if (!matchedRef) {
      matchedRef = refByOldSci.get(norm.primary);
      if (matchedRef) refMatchedViaOldSci = true;
    }

    const inLocalCatalog = Boolean(matchedSp || matchedRef);
    const matchedViaOldSci =
      inLocalCatalog &&
      (!matchedSp || spMatchedViaOldSci) &&
      (!matchedRef || refMatchedViaOldSci);
    const localPrimaryNorm = normalizeScientificName(
      matchedSp?.scientific_name || matchedRef?.scientific_name || ''
    ).primary;
    const oldVn = matchedSp
      ? matchedSp.vn_classification || (matchedSp.vn_priority ? 'Ưu tiên bảo vệ' : '')
      : matchedRef
        ? matchedRef.vn_group || (matchedRef.vn_priority ? 'Ưu tiên bảo vệ' : '')
        : '';
    const newVn =
      domain === 'VN_APPENDIX'
        ? (item.vn_group || '').trim() || oldVn
        : (item.vn_group || '').trim() || (inLocalCatalog ? oldVn : '');
    const oldCites = (matchedSp?.cites_appendix || matchedRef?.cites_appendix || 'Không').trim();
    const rawNewCites = (item.cites_appendix || '').trim() || oldCites;
    let newCites = rawNewCites;
    const oldName = (matchedSp?.vietnamese_name || matchedRef?.vietnamese_name || '').trim();
    // NEVER copy scientific_name into vietnamese_name when Vietnamese name is missing!
    const incomingVnName = (item.vietnamese_name || '').trim();
    const newName = incomingVnName || oldName || '';
    const vnNameActuallyChanged =
      Boolean(oldName) && Boolean(incomingVnName) && incomingVnName.toLowerCase() !== oldName.toLowerCase();

    const hasSplitNote = hasSpeciesPlusTaxonomicSplitNote(item.note);
    const isBurmesePythonMolurusConflict =
      domain === 'CITES_APPENDIX' &&
      norm.primary === 'python molurus' &&
      (/burmese\s+python/i.test(item.note || '') ||
        localPrimaryNorm === 'python bivittatus' ||
        oldName.toLowerCase() === 'trăn đất');
    const incomingHasCurrentPrimary = Boolean(
      localPrimaryNorm && localPrimaryNorm !== norm.primary && incomingPrimarySet.has(localPrimaryNorm)
    );

    let changeKind: LegalChangeKind | null = null;
    let defaultUnchecked = false;
    let matchTier: VnMatchTier | undefined = matchedViaOldSci ? 'species_old_name' : undefined;
    let matchBadgeLabel: string | undefined;
    let entryNote = item.note || '';

    if (!inLocalCatalog) {
      if (isBurmesePythonMolurusConflict) {
        changeKind = 'TAXONOMIC_SPLIT_WARNING';
        defaultUnchecked = true;
        matchBadgeLabel = 'Cần kiểm tra tách loài';
        entryNote = `⚠️ Cần kiểm tra tách loài: Species+ ghi nhận "${item.scientific_name}" (CITES ${rawNewCites}) có tên tiếng Anh "Burmese Python" dễ nhầm với Trăn đất (Python bivittatus — CITES II). Không tự động áp dụng. ${entryNote}`.trim();
      } else {
        changeKind = 'ADDED';
      }
    } else if (domain === 'VN_APPENDIX') {
      const rOld = getVnRank(oldVn);
      const rNew = getVnRank(newVn);
      if (rNew > rOld) changeKind = 'UPGRADED';
      else if (rNew < rOld) changeKind = rNew === 0 ? 'REMOVED' : 'DOWNGRADED';
      else if (vnNameActuallyChanged) changeKind = 'RENAMED';
    } else {
      const rOld = getCitesRank(oldCites);
      const rNew = getCitesRank(rawNewCites);
      if (isBurmesePythonMolurusConflict) {
        // Explicit guard: Burmese Python (Trăn đất = Python bivittatus, CITES II) vs Python molurus (CITES I)
        changeKind = 'TAXONOMIC_SPLIT_WARNING';
        defaultUnchecked = true;
        matchTier = 'species_old_name';
        matchBadgeLabel = 'Cần kiểm tra tách loài';
        newCites = oldCites; // Do NOT auto-propose upgrading Trăn đất from II -> I
        entryNote = `⚠️ Cần kiểm tra tách loài: Species+ ghi nhận "${item.scientific_name}" (CITES ${rawNewCites}) xung đột tên tiếng Anh "Burmese Python" với Trăn đất Việt Nam (Python bivittatus — CITES ${oldCites}). Không tự động nâng bậc. ${entryNote}`.trim();
      } else if (matchedViaOldSci && rNew > rOld && (hasSplitNote || incomingHasCurrentPrimary)) {
        // NEVER auto-propose a CITES upgrade based on old_scientific_names when Species+ notes a taxonomic split
        changeKind = 'TAXONOMIC_SPLIT_WARNING';
        defaultUnchecked = true;
        matchTier = 'species_old_name';
        matchBadgeLabel = 'Cần kiểm tra tách loài';
        newCites = oldCites; // Keep current CITES until officer explicitly reviews
        entryNote = `⚠️ Cần kiểm tra tách loài: "${item.scientific_name}" (CITES ${rawNewCites}) chỉ khớp qua tên khoa học cũ và có ghi chú tách loài trên Species+ — không tự động đề xuất nâng bậc CITES. ${entryNote}`.trim();
      } else if (rNew > rOld) {
        changeKind = 'UPGRADED';
      } else if (rNew < rOld) {
        changeKind = rNew === 0 ? 'REMOVED' : 'DOWNGRADED';
      } else if (rNew > 0 && !oldName && incomingVnName) {
        // Curated CITES package entry (e.g. Holothuria lessoni / Hải sâm vàng in CITES-CoP20-2027)
        // whose ref row was pre-populated without Vietnamese name: preserve as CITES upgrade (NEVER drop, NEVER RENAMED!)
        changeKind = 'UPGRADED';
      } else if (vnNameActuallyChanged) {
        changeKind = 'RENAMED';
      }
    }

    if (!changeKind) continue;
    counts[changeKind]++;

    // Operational impact scan (facilities with active inventory > 0)
    // Skip inflating urgent facility impact for TAXONOMIC_SPLIT_WARNING informational warnings
    const affectedList: AffectedFacilityImpact[] = [];
    let totalInd = 0;
    if (matchedSp && changeKind !== 'TAXONOMIC_SPLIT_WARNING') {
      const spInvs = inventories.filter((i) => i.species_id === matchedSp!.id && (i.total || 0) > 0);
      const byFac = new Map<string, number>();
      for (const inv of spInvs) {
        byFac.set(inv.facility_id, (byFac.get(inv.facility_id) || 0) + (inv.total || 0));
      }
      const newLabel = domain === 'VN_APPENDIX' ? newVn : newCites;
      const recText = buildRecommendation(changeKind, domain, newLabel);
      for (const [facId, qty] of byFac.entries()) {
        const fac = facMap.get(facId);
        if (!fac) continue;
        globalAffectedFacIds.add(fac.id);
        totalInd += qty;
        affectedList.push({
          facility_id: fac.id,
          facility_name: fac.facility_name || fac.owner_name || fac.id,
          facility_code: fac.facility_code || 'Chưa cấp mã',
          management_unit: fac.management_unit || 'Chưa phân đơn vị',
          total_individuals: qty,
          recommendation: recText
        });
      }
    }

    entries.push({
      id: `${norm.primary}::${domain}`,
      species_id: matchedSp?.id,
      ref_id: matchedRef?.id,
      in_local_catalog: inLocalCatalog,
      scientific_name: item.scientific_name.trim(),
      scientific_name_old: matchedViaOldSci ? item.scientific_name.trim() : undefined,
      normalized_scientific_name: norm.primary,
      vietnamese_name_old: oldName || '—',
      vietnamese_name_new: newName,
      vn_group_old: inLocalCatalog ? oldVn || 'Không thuộc nhóm VN' : '—',
      vn_group_new: newVn,
      cites_old: inLocalCatalog ? oldCites || 'Không' : '—',
      cites_new: newCites,
      change_kind: changeKind,
      match_tier: matchTier,
      match_badge_label: matchBadgeLabel,
      default_unchecked: defaultUnchecked || undefined,
      note: entryNote,
      affected_facilities_count: affectedList.length,
      total_individuals: totalInd,
      affected_facilities: affectedList
    });
  }

  const parts: string[] = [];
  if (counts.UPGRADED) parts.push(`${counts.UPGRADED} nâng bậc`);
  if (counts.DOWNGRADED) parts.push(`${counts.DOWNGRADED} hạ bậc`);
  if (counts.ADDED) parts.push(`${counts.ADDED} loài mới`);
  if (counts.RENAMED) parts.push(`${counts.RENAMED} đổi tên`);
  if (counts.REMOVED) parts.push(`${counts.REMOVED} đưa ra khỏi phụ lục`);
  if (counts.TAXONOMIC_SPLIT_WARNING) parts.push(`${counts.TAXONOMIC_SPLIT_WARNING} cần kiểm tra tách loài`);

  return {
    entries,
    affectedFacilitiesCount: globalAffectedFacIds.size,
    diffSummary: parts.length > 0 ? parts.join(' · ') : 'Không có thay đổi so với Danh mục loài hiện hành'
  };
}

async function resolveActiveDocCodeForDomain(domain: LegalDomain): Promise<string | undefined> {
  const activeDocs = await db.legal_documents
    .filter((d) => !d.is_deleted && d.domain === domain && d.status === 'ACTIVE')
    .toArray();
  if (activeDocs.length === 0) return undefined;
  activeDocs.sort((a, b) => (b.effective_date || '').localeCompare(a.effective_date || ''));
  return activeDocs[0].code;
}

async function upsertDocAndProposal(
  docPayload: LegalRegistryDocumentPayload
): Promise<{ proposal: LegalUpdateProposalRecord | null; isNewProposal: boolean }> {
  const now = new Date().toISOString();
  const todayISO = getTodayLocalISO();
  const relationType: LegalRelationType = docPayload.relation_type || 'AMENDS';
  // Automatic chaining: link to current ACTIVE document in the same domain if target_doc_code is omitted
  const targetDocCode =
    docPayload.target_doc_code?.trim() ||
    (relationType !== 'BASE' ? await resolveActiveDocCodeForDomain(docPayload.domain) : undefined);

  const computedDocStatus =
    docPayload.effective_date && docPayload.effective_date <= todayISO ? 'READY_TO_APPLY' : 'PENDING_EFFECTIVE';

  // Upsert legal_documents record
  const existingDoc = await db.legal_documents
    .filter((d) => !d.is_deleted && d.code.toLowerCase() === docPayload.code.trim().toLowerCase())
    .first();

  if (!existingDoc) {
    await db.legal_documents.put({
      ...createBaseMeta({ id: `ldoc-${docPayload.code.replace(/[^a-zA-Z0-9]+/g, '-').toLowerCase()}` }),
      code: docPayload.code.trim(),
      domain: docPayload.domain,
      title: docPayload.title.trim() || docPayload.code.trim(),
      issued_date: docPayload.issued_date || todayISO,
      effective_date: docPayload.effective_date || todayISO,
      relation_type: relationType,
      target_doc_code: targetDocCode,
      policy_changes: docPayload.policy_changes,
      status: computedDocStatus,
      source_url: docPayload.source_url
    });
  } else if (existingDoc.status === 'PENDING_EFFECTIVE' || existingDoc.status === 'READY_TO_APPLY') {
    await db.legal_documents.update(existingDoc.id, {
      title: docPayload.title.trim() || existingDoc.title,
      policy_changes: docPayload.policy_changes || existingDoc.policy_changes,
      status: computedDocStatus,
      target_doc_code: targetDocCode || existingDoc.target_doc_code,
      updated_at: now,
      version: (existingDoc.version || 1) + 1,
      sync_status: 'pending'
    });
  }

  // Skip generating a new proposal if document was already APPLIED, ACTIVE or DISMISSED
  if (existingDoc?.status === 'APPLIED' || existingDoc?.status === 'ACTIVE' || existingDoc?.status === 'DISMISSED') {
    return { proposal: null, isNewProposal: false };
  }
  const existingDismissedProp = await db.legal_update_proposals
    .filter(
      (p) =>
        !p.is_deleted &&
        p.doc_code.trim().toLowerCase() === docPayload.code.trim().toLowerCase() &&
        (p.status === 'DISMISSED' || p.status === 'APPLIED')
    )
    .first();
  if (existingDismissedProp) {
    return { proposal: null, isNewProposal: false };
  }

  // If VN document references a structured Appendix I JSON (e.g. /data/tt66_2026_animals.json), run 3-tier matcher!
  if (docPayload.domain === 'VN_APPENDIX' && docPayload.appendix_url) {
    try {
      const appRes = await fetch(resolvePublicUrl(docPayload.appendix_url), { cache: 'no-store' });
      if (appRes.ok) {
        const appJson = await appRes.json();
        const rules = parseVnAppendixRulesFromJson(appJson);
        if (rules.length > 0) {
          const prop = await upsertVn3TierProposal(
            {
              code: docPayload.code.trim(),
              title: docPayload.title.trim(),
              issued_date: docPayload.issued_date || todayISO,
              effective_date: docPayload.effective_date || todayISO,
              relation_type: relationType,
              target_doc_code: targetDocCode,
              policy_changes: docPayload.policy_changes
            },
            rules
          );
          return { proposal: prop, isNewProposal: Boolean(prop) };
        }
      }
    } catch {
      // fall through to standard summary proposal if offline
    }
  }

  const diffRes = await computeLegalProposalDiff(docPayload.domain, docPayload.species_changes || []);
  const hasPolicySummary = Boolean(docPayload.policy_changes?.trim());
  if (diffRes.entries.length === 0 && !hasPolicySummary) {
    return { proposal: null, isNewProposal: false };
  }

  const existingProp = await db.legal_update_proposals
    .filter((p) => !p.is_deleted && p.doc_code.toLowerCase() === docPayload.code.trim().toLowerCase())
    .first();

  if (existingProp && existingProp.status === 'APPLIED') {
    return { proposal: existingProp, isNewProposal: false };
  }

  // If user already imported species into this proposal locally, don't overwrite with empty species_changes from JSON
  let finalEntries = diffRes.entries;
  let finalAffectedCount = diffRes.affectedFacilitiesCount;
  let finalDiffSummary =
    diffRes.entries.length > 0
      ? diffRes.diffSummary
      : 'Chờ nạp Phụ lục I chính thức (.xlsx/.json) để tự động đối chiếu từng loài';

  if (existingProp && finalEntries.length === 0) {
    try {
      const prevEntries: LegalDiffEntry[] = JSON.parse(existingProp.changes_json || '[]');
      if (prevEntries.length > 0) {
        finalEntries = prevEntries;
        finalAffectedCount = existingProp.affected_facilities_count;
        finalDiffSummary = existingProp.diff_summary;
      }
    } catch {
      // ignore
    }
  }

  const proposal: LegalUpdateProposalRecord = {
    ...createBaseMeta({
      id: existingProp?.id || `lprop-${docPayload.code.replace(/[^a-zA-Z0-9]+/g, '-').toLowerCase()}`,
      created_at: existingProp?.created_at || now,
      updated_at: now,
      version: (existingProp?.version || 0) + 1,
      sync_status: 'pending'
    }),
    doc_code: docPayload.code.trim(),
    domain: docPayload.domain,
    title: docPayload.title.trim(),
    issued_date: docPayload.issued_date || todayISO,
    effective_date: docPayload.effective_date || todayISO,
    relation_type: relationType,
    target_doc_code: targetDocCode,
    policy_changes: docPayload.policy_changes || existingProp?.policy_changes,
    matcher_version: CURRENT_LEGAL_MATCHER_VERSION,
    diff_summary: finalDiffSummary,
    changes_json: JSON.stringify(finalEntries),
    affected_facilities_count: finalAffectedCount,
    status: 'PENDING_REVIEW'
  };

  await db.legal_update_proposals.put(proposal);
  return { proposal, isNewProposal: !existingProp };
}

/**
 * Saves inline draft edits (edited/added/deleted rows) directly to legal_update_proposals
 * WITHOUT touching core db.species, and recalculates affected facilities count.
 */
export async function saveProposalDraftEntries(
  proposalId: string,
  nextEntries: LegalDiffEntry[]
): Promise<void> {
  const prop = await db.legal_update_proposals.get(proposalId);
  if (!prop) return;

  const affectedFacIds = new Set<string>();
  const counts: Record<string, number> = {
    UPGRADED: 0,
    DOWNGRADED: 0,
    ADDED: 0,
    RENAMED: 0,
    REMOVED: 0,
    TYPO_FIX: 0,
    SCI_RENAMED: 0,
    PRIORITY_REMOVED: 0,
    NORMALIZED_PRIORITY: 0,
    GENUS_UNCHANGED: 0,
    GENUS_SUGGESTED: 0,
    OLD_SCI_DUPLICATE: 0,
    PRIORITY_UPDATED: 0,
    IMPORT_EXCEPTION_NOTE: 0
  };
  for (const e of nextEntries) {
    counts[e.change_kind] = (counts[e.change_kind] || 0) + 1;
    for (const af of e.affected_facilities || []) {
      affectedFacIds.add(af.facility_id);
    }
  }
  const parts: string[] = [];
  if (counts.UPGRADED) parts.push(`${counts.UPGRADED} nâng bậc`);
  if (counts.DOWNGRADED) parts.push(`${counts.DOWNGRADED} hạ bậc`);
  if (counts.REMOVED) parts.push(`${counts.REMOVED} rút khỏi danh mục`);
  if (counts.ADDED) parts.push(`${counts.ADDED} bổ sung mới`);
  if (counts.TYPO_FIX) parts.push(`${counts.TYPO_FIX} đính chính tên KH`);
  if (counts.SCI_RENAMED) parts.push(`${counts.SCI_RENAMED} đổi tên KH`);
  if (counts.PRIORITY_REMOVED) parts.push(`${counts.PRIORITY_REMOVED} bỏ cờ Ưu tiên`);
  if (counts.NORMALIZED_PRIORITY) parts.push(`${counts.NORMALIZED_PRIORITY} chuẩn hóa X+IB`);
  if (counts.GENUS_SUGGESTED) parts.push(`${counts.GENUS_SUGGESTED} đề xuất mới theo Giống`);
  if (counts.OLD_SCI_DUPLICATE) parts.push(`${counts.OLD_SCI_DUPLICATE} trùng tên KH cũ`);
  if (counts.PRIORITY_UPDATED) parts.push(`${counts.PRIORITY_UPDATED} chuẩn hóa nền TT 85`);
  if (counts.IMPORT_EXCEPTION_NOTE) parts.push(`${counts.IMPORT_EXCEPTION_NOTE} lưu ý ngoại lệ NK CITES II`);
  if (counts.RENAMED) parts.push(`${counts.RENAMED} đổi tên tiếng Việt`);
  if (counts.GENUS_UNCHANGED) parts.push(`${counts.GENUS_UNCHANGED} khớp giống giữ nguyên`);

  const now = new Date().toISOString();
  await db.legal_update_proposals.update(proposalId, {
    changes_json: JSON.stringify(nextEntries),
    affected_facilities_count: affectedFacIds.size,
    diff_summary:
      parts.length > 0
        ? parts.join(' · ')
        : 'Chờ nạp Phụ lục chính thức (.xlsx/.json) hoặc thêm dòng thay đổi',
    updated_at: now,
    version: (prop.version || 1) + 1,
    sync_status: 'pending'
  });
  emitLegalAlertsChanged();
}

/**
 * Soft-deletes a pending/future legal document and its non-applied proposal (with audit log & sync).
 */
export async function deletePendingLegalDocument(docId: string): Promise<void> {
  const doc = await db.legal_documents.get(docId);
  if (!doc) return;
  const now = new Date().toISOString();
  await db.legal_documents.update(doc.id, {
    is_deleted: true,
    updated_at: now,
    version: (doc.version || 1) + 1,
    sync_status: 'pending'
  });

  const matchingProps = await db.legal_update_proposals
    .filter((p) => !p.is_deleted && p.status !== 'APPLIED' && p.doc_code.toLowerCase() === doc.code.toLowerCase())
    .toArray();
  for (const p of matchingProps) {
    await db.legal_update_proposals.update(p.id, {
      is_deleted: true,
      updated_at: now,
      version: (p.version || 1) + 1,
      sync_status: 'pending'
    });
  }

  await logAudit(
    'DELETE_LEGAL_DOCUMENT',
    'legal_documents',
    doc.id,
    `Xóa văn bản chờ hiệu lực "${doc.code}"`
  );
  emitLegalAlertsChanged();
}

/**
 * Fetches static JSON legal_registry.json (0 VND) and creates/updates proposals.
 */
export async function checkLegalRegistryUpdates(customUrl?: string): Promise<{
  checkedDocs: number;
  newProposalsCount: number;
  newDetectedAlertsCount: number;
  totalPendingProposals: number;
}> {
  const url = (customUrl || getLegalRegistryUrl()).trim();
  const res = await fetch(resolvePublicUrl(url), { cache: 'no-store' });
  if (!res.ok) {
    throw new Error(`Không thể tải nguồn pháp lý (${res.status}): ${url}`);
  }
  const json: LegalRegistryFilePayload = await res.json();
  const docs = Array.isArray(json?.documents) ? json.documents : [];
  const detectedAlerts = Array.isArray(json?.detected_alerts) ? json.detected_alerts : [];

  const newDetectedAlertsCount = mergeDetectedLegalAlerts(detectedAlerts);

  let newProposalsCount = 0;
  for (const d of docs) {
    if (!d?.code) continue;
    const out = await upsertDocAndProposal(d);
    if (out.isNewProposal) newProposalsCount++;
  }

  localStorage.setItem(LAST_CHECK_KEY, new Date().toISOString());
  const totalPendingProposals = await db.legal_update_proposals
    .filter((p) => !p.is_deleted && p.status === 'PENDING_REVIEW')
    .count();

  emitLegalAlertsChanged();

  return {
    checkedDocs: docs.length,
    newProposalsCount,
    newDetectedAlertsCount,
    totalPendingProposals
  };
}

/**
 * Downloads standard Excel template for manual legal appendix import.
 */
export async function downloadLegalImportTemplateExcel(): Promise<void> {
  const headers = [
    'Tên khoa học',
    'Tên tiếng Việt',
    'Nhóm VN (IB/IIB/Ưu tiên/Thông thường)',
    'Phụ lục CITES (I/II/III/Không)',
    'Ghi chú sửa đổi'
  ];
  const sampleRows = [
    ['Python bivittatus', 'Trăn đất', 'IB', 'II', 'Nâng bậc bảo vệ từ IIB lên IB'],
    ['Paradoxurus hermaphroditus', 'Cầy vòi hương', 'Thông thường', 'III', 'Điều chỉnh nhóm quản lý'],
    ['Cuora galbinifrons', 'Rùa hộp trán vàng miền Bắc', 'IB', 'I', 'Cập nhật tên tiếng Việt chuẩn']
  ];
  const aoa = [headers, ...sampleRows];
  const { buildStyledWorksheet, writeStyledWorkbook } = await import('../utils/excelStyleHelper');
  const ws = buildStyledWorksheet({
    aoa,
    headerStartRow: 0,
    headerRowCount: 1,
    dataStartRow: 1,
    dataEndRow: aoa.length - 1,
    colCount: headers.length,
    italicColIndices: [0],
    centerColIndices: [2, 3]
  });
  await writeStyledWorkbook(
    [{ name: 'MauPhuLucMoi', ws }],
    `mau_nhap_phu_luc_phap_ly_${formatDateForFilename()}.xlsx`
  );
}

/**
 * Imports a manual Excel (.xlsx) or JSON (.json) legal update package offline.
 */
export async function importManualLegalProposal(
  file: File,
  meta: {
    code: string;
    domain: LegalDomain;
    title: string;
    issued_date: string;
    effective_date: string;
    relation_type: LegalRelationType;
    target_doc_code?: string;
  }
): Promise<LegalUpdateProposalRecord | null> {
  let items: LegalSpeciesInputItem[] = [];

  if (/\.json$/i.test(file.name)) {
    const parsed = JSON.parse(await file.text());
    // Detect structured VN Appendix I JSON (e.g. tt66_2026_animals.json with `entries[]`)
    if (meta.domain === 'VN_APPENDIX' && Array.isArray(parsed?.entries) && parsed.entries.length > 0) {
      const rules = parseVnAppendixRulesFromJson(parsed);
      return upsertVn3TierProposal(
        {
          code: meta.code.trim() || parsed.document_code || 'TT-VN-MOI',
          title: meta.title.trim() || parsed.scope || meta.code.trim(),
          issued_date: meta.issued_date,
          effective_date: meta.effective_date,
          relation_type: meta.relation_type,
          target_doc_code: meta.target_doc_code || parsed.replaces
        },
        rules
      );
    }
    if (Array.isArray(parsed)) {
      items = parsed;
    } else if (Array.isArray(parsed?.documents) && parsed.documents[0]?.species_changes) {
      const firstDoc: LegalRegistryDocumentPayload = parsed.documents[0];
      const out = await upsertDocAndProposal({
        ...firstDoc,
        code: meta.code.trim() || firstDoc.code,
        domain: meta.domain || firstDoc.domain,
        title: meta.title.trim() || firstDoc.title,
        issued_date: meta.issued_date || firstDoc.issued_date,
        effective_date: meta.effective_date || firstDoc.effective_date,
        relation_type: meta.relation_type || firstDoc.relation_type,
        target_doc_code: meta.target_doc_code || firstDoc.target_doc_code
      });
      return out.proposal;
    } else if (Array.isArray(parsed?.species_changes)) {
      items = parsed.species_changes;
    }
  } else {
    const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const rawRows: any[] = XLSX.utils.sheet_to_json(ws);
    // Detect full VN Appendix I Excel format (with Cấp phân loại / Loài loại trừ / Ngoại lệ NK CITES II / Tên khoa học cũ)
    const sampleKeys = rawRows.length > 0 ? Object.keys(rawRows[0]).join(' ').toLowerCase() : '';
    const isFullVnAppendixExcel =
      meta.domain === 'VN_APPENDIX' &&
      (sampleKeys.includes('cấp phân loại') ||
        sampleKeys.includes('loài loại trừ') ||
        sampleKeys.includes('ngoại lệ') ||
        sampleKeys.includes('tên khoa học cũ') ||
        sampleKeys.includes('taxon_rank'));

    if (isFullVnAppendixExcel) {
      const rules = parseVnAppendixRulesFromExcelRows(rawRows, meta.code.trim());
      return upsertVn3TierProposal(
        {
          code: meta.code.trim(),
          title: meta.title.trim() || meta.code.trim(),
          issued_date: meta.issued_date,
          effective_date: meta.effective_date,
          relation_type: meta.relation_type,
          target_doc_code: meta.target_doc_code
        },
        rules
      );
    }

    items = rawRows.map((r) => ({
      scientific_name: String(
        r['Tên khoa học'] || r['scientific_name'] || r['Ten khoa hoc'] || ''
      ).trim(),
      vietnamese_name: String(
        r['Tên tiếng Việt'] || r['Tên Việt Nam'] || r['vietnamese_name'] || ''
      ).trim(),
      vn_group: String(
        r['Nhóm VN (IB/IIB/Ưu tiên/Thông thường)'] ||
          r['Nhóm VN'] ||
          r['Phân loại Việt Nam'] ||
          r['vn_group'] ||
          ''
      ).trim(),
      cites_appendix: String(
        r['Phụ lục CITES (I/II/III/Không)'] ||
          r['Phụ lục CITES'] ||
          r['CITES'] ||
          r['cites_appendix'] ||
          ''
      ).trim(),
      note: String(r['Ghi chú sửa đổi'] || r['Ghi chú'] || r['note'] || '').trim()
    }));
  }

  const out = await upsertDocAndProposal({
    code: meta.code.trim(),
    domain: meta.domain,
    title: meta.title.trim() || meta.code.trim(),
    issued_date: meta.issued_date,
    effective_date: meta.effective_date,
    relation_type: meta.relation_type,
    target_doc_code: meta.target_doc_code?.trim() || undefined,
    species_changes: items
  });

  if (out.proposal) {
    await logAudit(
      'IMPORT_LEGAL_PROPOSAL',
      'legal_update_proposals',
      out.proposal.id,
      `Nhập gói cập nhật pháp lý ${out.proposal.doc_code} (${out.proposal.diff_summary})`
    );
  }
  return out.proposal;
}

/**
 * Exports all affected facilities for a proposal to an A4-formatted Excel (.xlsx) file.
 */
export async function exportAffectedFacilitiesExcel(
  proposal: LegalUpdateProposalRecord,
  entries: LegalDiffEntry[]
): Promise<number> {
  const headers = [
    'STT',
    'Tên cơ sở nuôi',
    'Mã cơ sở',
    'Đơn vị quản lý',
    'Tên loài (Tiếng Việt)',
    'Tên khoa học',
    'Phân loại cũ',
    'Phân loại mới',
    'Biến động',
    'Tổng cá thể tồn kho',
    'Khuyến nghị hành động'
  ];

  const kindLabel: Record<LegalChangeKind, string> = {
    UPGRADED: 'Nâng bậc bảo vệ',
    DOWNGRADED: 'Hạ bậc bảo vệ',
    ADDED: 'Bổ sung mới',
    REMOVED: 'Rút khỏi danh mục',
    TYPO_FIX: 'Đính chính lỗi in tên KH',
    SCI_RENAMED: 'Đổi tên khoa học cũ → mới',
    PRIORITY_REMOVED: 'Bỏ cờ Ưu tiên bảo vệ (Có → Không)',
    NORMALIZED_PRIORITY: 'Chuẩn hóa X+IB → Ưu tiên bảo vệ',
    GENUS_UNCHANGED: 'Khớp theo Giống — Giữ nguyên nhóm VN',
    GENUS_SUGGESTED: 'Khớp theo Giống — Đề xuất mới (cần rà soát)',
    OLD_SCI_DUPLICATE: 'Trùng tên khoa học cũ với bản ghi đã có',
    PRIORITY_UPDATED: 'Chuẩn hóa cờ Ưu tiên / Tên KH cũ',
    IMPORT_EXCEPTION_NOTE: 'Lưu ý ngoại lệ NK CITES II',
    TAXONOMIC_SPLIT_WARNING: 'Cần kiểm tra tách loài',
    RENAMED: 'Đổi tên tiếng Việt / Đồng nghĩa'
  };

  const rows: any[][] = [];
  let stt = 1;
  for (const e of entries) {
    for (const af of e.affected_facilities || []) {
      rows.push([
        stt++,
        af.facility_name,
        af.facility_code,
        af.management_unit,
        e.vietnamese_name_new,
        e.scientific_name,
        proposal.domain === 'VN_APPENDIX' ? e.vn_group_old : e.cites_old,
        proposal.domain === 'VN_APPENDIX' ? e.vn_group_new : e.cites_new,
        kindLabel[e.change_kind],
        af.total_individuals,
        af.recommendation
      ]);
    }
  }

  const title = `DANH SÁCH CƠ SỞ NUÔI BỊ ẢNH HƯỞNG THEO VĂN BẢN ${proposal.doc_code}`;
  const sub = `Hiệu lực từ: ${formatDateVN(proposal.effective_date)} · Tổng hợp: ${proposal.diff_summary}`;
  const aoa = [[title], [sub], [], headers, ...rows];
  const merges = [
    { s: { r: 0, c: 0 }, e: { r: 0, c: headers.length - 1 } },
    { s: { r: 1, c: 0 }, e: { r: 1, c: headers.length - 1 } }
  ];

  const { buildStyledWorksheet, writeStyledWorkbook } = await import('../utils/excelStyleHelper');
  const ws = buildStyledWorksheet({
    aoa,
    merges,
    headerStartRow: 3,
    headerRowCount: 1,
    dataStartRow: 4,
    dataEndRow: aoa.length - 1,
    colCount: headers.length,
    centerColIndices: [0, 2, 6, 7, 8, 9],
    italicColIndices: [5],
    titleRows: [0],
    noteRows: [1]
  });

  const safeCode = proposal.doc_code.replace(/[^a-zA-Z0-9]+/g, '_');
  await writeStyledWorkbook(
    [{ name: 'CoSoBiAnhHuong', ws }],
    `co_so_bi_anh_huong_${safeCode}_${formatDateForFilename()}.xlsx`
  );
  return rows.length;
}

/**
 * Triggers mandatory full JSON backup download BEFORE applying any legal update to `species`.
 */
async function triggerMandatoryPreApplyBackup(docCode: string): Promise<string> {
  const payload: Record<string, any> = {
    exported_at: new Date().toISOString(),
    app: 'Quản lý cơ sở nuôi ĐVHD - Backup tự động trước khi áp dụng văn bản pháp lý',
    doc_code: docCode
  };
  for (const t of SYNC_TABLES) {
    payload[t] = await (db as any)[t].toArray();
  }
  payload.field_registry = await db.field_registry.toArray();
  payload.classification_refs = await db.classification_refs.toArray();
  payload.breeding_purposes = await db.breeding_purposes.toArray();

  const safeDoc = docCode.replace(/[^a-zA-Z0-9]+/g, '_');
  const ddmmyyyy = formatDateForFilename().replace(/-/g, '');
  const fileName = `backup_truoc_cap_nhat_${safeDoc}_${ddmmyyyy}.json`;

  const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1500);
  return fileName;
}

/**
 * Applies selected diff entries safely:
 * 1. Mandatory automatic full JSON backup download BEFORE any DB write
 * 2. Updates `species` (with `last_legal_doc_code`) & `classification_refs`
 * 3. Updates `legal_documents` chain (old -> SUPERSEDED if REPLACES, new -> ACTIVE/APPLIED)
 * 4. Marks proposal APPLIED, logs to `audit_logs`, triggers Drive sync if connected
 */
export async function applyLegalProposal(
  proposal: LegalUpdateProposalRecord,
  selectedEntries: LegalDiffEntry[],
  allowZeroConfirm = false
): Promise<{ appliedCount: number; backupFileName: string; syncedDrive: boolean }> {
  if (selectedEntries.length === 0 && !allowZeroConfirm) {
    throw new Error('Vui lòng tích chọn ít nhất 1 loài để áp dụng cập nhật!');
  }

  // Step 1: Mandatory automatic JSON backup BEFORE writing species mutations (skipped only for 0-entry confirmation)
  const backupFileName =
    selectedEntries.length > 0 ? await triggerMandatoryPreApplyBackup(proposal.doc_code) : '';
  const now = new Date().toISOString();
  let appliedCount = 0;
  const newVnOptions: string[] = [];
  const renamedSpeciesIds = new Set<string>();

  // Step 2: Apply updates to species & classification_refs (STRICT VN vs CITES separation!)
  for (const entry of selectedEntries) {
    if (entry.vn_group_new && entry.vn_group_new !== '—') {
      newVnOptions.push(entry.vn_group_new);
    }

    const resolvedVnPriority =
      entry.vn_priority_new !== undefined
        ? entry.vn_priority_new
        : (entry.vn_group_new || '').toLowerCase().includes('ưu tiên');

    if (entry.species_id) {
      const sp = await db.species.get(entry.species_id);
      if (sp) {
        const nextOtherNames = new Set(sp.other_names || []);
        for (const on of entry.other_names_new || []) {
          if (on.trim()) nextOtherNames.add(on.trim());
        }
        const vnNameChanged =
          Boolean(entry.vietnamese_name_new?.trim()) &&
          entry.vietnamese_name_new.trim() !== '—' &&
          entry.vietnamese_name_new.trim() !== (sp.vietnamese_name || '').trim();
        if (vnNameChanged && sp.vietnamese_name?.trim()) {
          nextOtherNames.add(sp.vietnamese_name.trim());
        }
        // Remove the new primary Vietnamese name from other_names so it's not duplicated
        if (entry.vietnamese_name_new?.trim()) {
          nextOtherNames.delete(entry.vietnamese_name_new.trim());
        }

        const nextOldSci = new Set(sp.old_scientific_names || []);
        for (const os of entry.old_scientific_names_new || []) {
          if (os.trim()) nextOldSci.add(os.trim());
        }
        const sciChanged =
          Boolean(entry.scientific_name?.trim()) &&
          entry.scientific_name.trim() !== (sp.scientific_name || '').trim();
        if (sciChanged && sp.scientific_name?.trim()) {
          nextOldSci.add(sp.scientific_name.trim());
        }
        if (entry.scientific_name?.trim()) {
          nextOldSci.delete(entry.scientific_name.trim());
        }

        const patch: Partial<Species> = {
          ...(proposal.domain === 'VN_APPENDIX'
            ? { legal_source: proposal.doc_code }
            : { cites_document_ref: proposal.doc_code }),
          last_legal_doc_code: proposal.doc_code,
          effective_date: proposal.effective_date,
          other_names: [...nextOtherNames],
          old_scientific_names: [...nextOldSci],
          updated_at: now,
          version: (sp.version || 1) + 1,
          sync_status: 'pending'
        };
        // Strict VN vs CITES isolation: VN_APPENDIX NEVER touches cites_appendix!
        if (proposal.domain === 'VN_APPENDIX') {
          if (entry.vn_group_new !== undefined && entry.vn_group_new !== '—') {
            patch.vn_classification = entry.vn_group_new;
          }
          patch.vn_priority = resolvedVnPriority;
          if (entry.genus_rule_label) {
            patch.genus_rule_label = entry.genus_rule_label;
          }
          if (entry.has_import_exception) {
            patch.has_import_exception = true;
            patch.import_exception_note = entry.import_exception_note || IMPORT_EXCEPTION_LABEL;
          }
        } else {
          if (entry.cites_new && entry.cites_new !== '—') {
            patch.cites_appendix = entry.cites_new;
          }
        }
        if (vnNameChanged) {
          patch.vietnamese_name = entry.vietnamese_name_new.trim();
          renamedSpeciesIds.add(sp.id);
        }
        if (sciChanged) {
          patch.scientific_name = entry.scientific_name.trim();
        }
        if (entry.note !== undefined && entry.note.trim() !== '') {
          patch.notes = entry.note;
        }
        await db.species.update(sp.id, patch);
        appliedCount++;
      }
    } else if (entry.change_kind === 'ADDED' && proposal.domain === 'CITES_APPENDIX') {
      // Only add directly to bred `species` table if explicitly selected from a CITES proposal
      const cleanVnName = (entry.vietnamese_name_new || '').trim();
      const cleanVnGroup =
        entry.vn_group_new && entry.vn_group_new !== '—'
          ? entry.vn_group_new.trim()
          : '';
      const newSp: Species = {
        ...createBaseMeta(),
        species_code: `SP-${Date.now().toString().slice(-5)}-${appliedCount + 1}`,
        vietnamese_name: cleanVnName === '—' ? '' : cleanVnName,
        scientific_name: entry.scientific_name,
        other_names: entry.other_names_new || [],
        old_scientific_names: entry.old_scientific_names_new || [],
        vn_classification: cleanVnGroup,
        vn_priority: resolvedVnPriority,
        cites_appendix: entry.cites_new && entry.cites_new !== '—' ? entry.cites_new : 'Không',
        legal_source: '',
        cites_document_ref: proposal.doc_code,
        last_legal_doc_code: proposal.doc_code,
        effective_date: proposal.effective_date,
        status: 'Đang áp dụng',
        notes: entry.note || ''
      };
      await db.species.put(newSp);
      appliedCount++;
    }

    // Mirror into classification_refs with strict separation of VN vs CITES legal basis
    const existingRef = entry.ref_id
      ? await db.classification_refs.get(entry.ref_id)
      : await db.classification_refs
          .filter(
            (r) =>
              !r.is_deleted &&
              (normScientificCore(r.scientific_name) === normScientificCore(entry.scientific_name) ||
                (entry.scientific_name_old
                  ? normScientificCore(r.scientific_name) === normScientificCore(entry.scientific_name_old)
                  : false))
          )
          .first();

    if (existingRef) {
      const refOtherNames = new Set(existingRef.other_names || []);
      for (const on of entry.other_names_new || []) {
        if (on.trim()) refOtherNames.add(on.trim());
      }
      const refVnNameChanged =
        Boolean(entry.vietnamese_name_new?.trim()) &&
        entry.vietnamese_name_new.trim() !== '—' &&
        entry.vietnamese_name_new.trim() !== (existingRef.vietnamese_name || '').trim();
      if (refVnNameChanged && existingRef.vietnamese_name?.trim()) {
        refOtherNames.add(existingRef.vietnamese_name.trim());
      }
      if (entry.vietnamese_name_new?.trim()) {
        refOtherNames.delete(entry.vietnamese_name_new.trim());
      }

      const refOldSci = new Set(existingRef.old_scientific_names || []);
      for (const os of entry.old_scientific_names_new || []) {
        if (os.trim()) refOldSci.add(os.trim());
      }
      const refSciChanged =
        Boolean(entry.scientific_name?.trim()) &&
        entry.scientific_name.trim() !== (existingRef.scientific_name || '').trim();
      if (refSciChanged && existingRef.scientific_name?.trim()) {
        refOldSci.add(existingRef.scientific_name.trim());
      }
      if (entry.scientific_name?.trim()) {
        refOldSci.delete(entry.scientific_name.trim());
      }

      await db.classification_refs.update(existingRef.id, {
        ...(proposal.domain === 'VN_APPENDIX'
          ? {
              ...(entry.vn_group_new !== undefined && entry.vn_group_new !== '—'
                ? { vn_group: entry.vn_group_new }
                : {}),
              vn_priority: resolvedVnPriority,
              vn_document_ref: proposal.doc_code,
              ...(entry.genus_rule_label ? { genus_rule_label: entry.genus_rule_label } : {}),
              ...(entry.taxon_rank ? { taxon_rank: entry.taxon_rank } : {}),
              ...(entry.excluded_taxa?.length ? { excluded_taxa: entry.excluded_taxa } : {}),
              ...(entry.has_import_exception
                ? {
                    has_import_exception: true,
                    import_exception_note: entry.import_exception_note || IMPORT_EXCEPTION_LABEL
                  }
                : {})
            }
          : {
              cites_appendix: entry.cites_new,
              cites_document_ref: proposal.doc_code
            }),
        ...(refVnNameChanged ? { vietnamese_name: entry.vietnamese_name_new.trim() } : {}),
        ...(refSciChanged ? { scientific_name: entry.scientific_name.trim() } : {}),
        other_names: [...refOtherNames],
        old_scientific_names: [...refOldSci],
        updated_at: now,
        version: (existingRef.version || 1) + 1,
        sync_status: 'pending'
      });
      if (!entry.species_id) appliedCount++;
    } else {
      const cleanVnName = (entry.vietnamese_name_new || '').trim();
      const cleanVnGroup =
        entry.vn_group_new && entry.vn_group_new !== '—'
          ? entry.vn_group_new.trim()
          : '';
      await db.classification_refs.put({
        ...createBaseMeta(),
        vietnamese_name: cleanVnName === '—' ? '' : cleanVnName,
        scientific_name: entry.scientific_name,
        taxon_rank: entry.taxon_rank || 'species',
        other_names: entry.other_names_new || [],
        old_scientific_names: entry.old_scientific_names_new || [],
        excluded_taxa: entry.excluded_taxa || [],
        vn_group: proposal.domain === 'VN_APPENDIX' ? cleanVnGroup || 'Thông thường' : cleanVnGroup,
        vn_priority: resolvedVnPriority,
        cites_appendix: entry.cites_new && entry.cites_new !== '—' ? entry.cites_new : 'Không',
        vn_document_ref: proposal.domain === 'VN_APPENDIX' ? proposal.doc_code : '',
        cites_document_ref: proposal.domain === 'CITES_APPENDIX' ? proposal.doc_code : undefined,
        has_import_exception: entry.has_import_exception || false,
        import_exception_note: entry.has_import_exception ? entry.import_exception_note || IMPORT_EXCEPTION_LABEL : undefined
      });
      if (!entry.species_id) appliedCount++;
    }
  }

  // Step 2b: Safe Google Drive folder migration if any bred species' Vietnamese name changed (e.g. Công lục -> Công)
  // Prevents creating duplicate folders (<CoSo>_Cong vs <CoSo>_Cong_luc)!
  const token = getSessionDriveToken();
  if (renamedSpeciesIds.size > 0 && token && navigator.onLine) {
    try {
      const roots = await ensureQlDvhdTree(token, getStoredDriveFolderId() || undefined);
      const [allFacs, allInvs, allSp] = await Promise.all([
        db.facilities.filter((f) => !f.is_deleted && Boolean(f.drive_folder_id)).toArray(),
        db.inventory.filter((i) => !i.is_deleted).toArray(),
        db.species.filter((s) => !s.is_deleted).toArray()
      ]);
      const spNameById = new Map(allSp.map((s) => [s.id, s.vietnamese_name || s.scientific_name]));
      for (const fac of allFacs) {
        const facInvs = allInvs.filter((i) => i.facility_id === fac.id);
        const breedsRenamed = facInvs.some((i) => renamedSpeciesIds.has(i.species_id));
        if (!breedsRenamed || !fac.drive_folder_id) continue;
        const speciesNames = facInvs
          .map((i) => spNameById.get(i.species_id) || '')
          .filter(Boolean);
        const newFolderName = buildFacilityFolderName(fac.facility_name, fac.owner_name, speciesNames);
        const moved = await moveOrRenameFacilityFolderOnDrive(
          token,
          roots.hoSoFolderId,
          fac.drive_folder_id,
          fac.management_unit || 'Chưa phân đơn vị',
          newFolderName
        );
        await db.facilities.update(fac.id, {
          drive_folder_id: moved.id,
          drive_folder_url: moved.url,
          drive_unit_folder_id: moved.unitFolderId,
          updated_at: now,
          version: (fac.version || 1) + 1,
          sync_status: 'pending'
        });
      }
    } catch {
      // Non-fatal: localMirrorEngine & next Drive sync will handle safely
    }
  }

  if (newVnOptions.length > 0) {
    await syncVnOptionsFromData(newVnOptions);
  }

  // Step 3: Update legal_documents status chain (keep 85/2025 ACTIVE if this is baseline normalization!)
  if (proposal.relation_type === 'REPLACES' && proposal.target_doc_code) {
    const oldDocs = await db.legal_documents
      .filter((d) => !d.is_deleted && d.code.toLowerCase() === proposal.target_doc_code!.toLowerCase())
      .toArray();
    for (const od of oldDocs) {
      await db.legal_documents.update(od.id, {
        status: 'SUPERSEDED',
        updated_at: now,
        version: (od.version || 1) + 1,
        sync_status: 'pending'
      });
    }
  }

  const targetNewDoc = await db.legal_documents
    .filter((d) => !d.is_deleted && d.code.toLowerCase() === proposal.doc_code.toLowerCase())
    .first();
  if (targetNewDoc) {
    await db.legal_documents.update(targetNewDoc.id, {
      status: 'ACTIVE',
      applied_at: now,
      updated_at: now,
      version: (targetNewDoc.version || 1) + 1,
      sync_status: 'pending'
    });
  } else {
    await db.legal_documents.put({
      ...createBaseMeta(),
      code: proposal.doc_code,
      domain: proposal.domain,
      title: proposal.title || proposal.doc_code,
      issued_date: proposal.issued_date || now.slice(0, 10),
      effective_date: proposal.effective_date,
      relation_type: proposal.relation_type || 'AMENDS',
      target_doc_code: proposal.target_doc_code,
      status: 'ACTIVE',
      applied_at: now
    });
  }

  // Step 3b: Persist VN genus rules (all 28 genus rules of TT 66/2026) into BOTH:
  // (a) db.app_settings ('vn-genus-rules') for instant Modal lookup, AND
  // (b) db.classification_refs (with taxon_rank = 'genus', updating 4 existing spp. + adding 24 missing = 28!)
  if (proposal.domain === 'VN_APPENDIX' && proposal.genus_rules_json) {
    try {
      const parsedRules: VnAppendixRuleEntry[] = JSON.parse(proposal.genus_rules_json);
      if (Array.isArray(parsedRules) && parsedRules.length > 0) {
        const existingSetting = await db.app_settings.get('vn-genus-rules');
        await db.app_settings.put({
          ...createBaseMeta({
            id: 'vn-genus-rules',
            created_at: existingSetting?.created_at || now,
            updated_at: now,
            version: (existingSetting?.version || 0) + 1,
            sync_status: 'pending'
          }),
          key: 'vn_genus_rules',
          app_name: proposal.doc_code,
          app_subtitle: proposal.effective_date,
          extra_json: JSON.stringify({
            doc_code: proposal.doc_code,
            effective_date: proposal.effective_date,
            rules: parsedRules
          })
        });

        // Upsert all 28 genus rules into db.classification_refs when applying TT 66/2026 (not baseline TT 85)
        if (proposal.relation_type !== 'BASE') {
          const allActiveRefs = await db.classification_refs.filter((r) => !r.is_deleted).toArray();
          for (const gr of parsedRules) {
            const genCore = normScientificCore(gr.scientific_name);
            const existingGenRef = allActiveRefs.find(
              (r) =>
                (r.taxon_rank === 'genus' || /\bspp?\.?$/i.test(r.scientific_name || '')) &&
                (normScientificCore(r.scientific_name) === genCore ||
                  (gr.old_scientific_names || []).some((og) => normScientificCore(og) === normScientificCore(r.scientific_name)))
            );
            const displaySci = /\bspp\.?$/i.test(gr.scientific_name)
              ? gr.scientific_name
              : `${gr.scientific_name} spp.`;
            if (existingGenRef) {
              await db.classification_refs.update(existingGenRef.id, {
                vietnamese_name: gr.vietnamese_name || existingGenRef.vietnamese_name,
                scientific_name: displaySci,
                taxon_rank: 'genus',
                vn_group: gr.vn_group,
                vn_priority: Boolean(gr.vn_priority || gr.vn_group.toLowerCase().includes('ưu tiên')),
                old_scientific_names: [...new Set([...(existingGenRef.old_scientific_names || []), ...(gr.old_scientific_names || [])])],
                excluded_taxa: gr.excluded_taxa || [],
                vn_document_ref: proposal.doc_code,
                updated_at: now,
                version: (existingGenRef.version || 1) + 1,
                sync_status: 'pending'
              });
            } else {
              await db.classification_refs.put({
                ...createBaseMeta(),
                vietnamese_name: gr.vietnamese_name,
                scientific_name: displaySci,
                taxon_rank: 'genus',
                other_names: gr.other_names || [],
                old_scientific_names: gr.old_scientific_names || [],
                excluded_taxa: gr.excluded_taxa || [],
                vn_group: gr.vn_group,
                vn_priority: Boolean(gr.vn_priority || gr.vn_group.toLowerCase().includes('ưu tiên')),
                cites_appendix: 'Không',
                vn_document_ref: proposal.doc_code
              });
            }
          }
        }
      }
    } catch {
      // ignore malformed genus_rules_json
    }
  }

  // Step 4: Mark proposal APPLIED & log audit
  await db.legal_update_proposals.update(proposal.id, {
    status: 'APPLIED',
    updated_at: now,
    version: (proposal.version || 1) + 1,
    sync_status: 'pending'
  });

  await logAudit(
    'APPLY_LEGAL_UPDATE',
    'legal_update_proposals',
    proposal.id,
    backupFileName
      ? `Áp dụng văn bản ${proposal.doc_code} (${appliedCount} loài, đã tự sao lưu ${backupFileName})`
      : `Xác nhận đã rà soát & chốt trạng thái văn bản ${proposal.doc_code} (0 biến động loài)`
  );
  emitLegalAlertsChanged();

  // Step 5: Trigger Google Drive sync if connected & online
  let syncedDrive = false;
  if (token && navigator.onLine) {
    try {
      await runFullSyncCycle({
        accessToken: token,
        configuredFolderId: getStoredDriveFolderId() || undefined
      });
      syncedDrive = true;
    } catch {
      // non-fatal; will sync on next auto-sync cycle
    }
  }

  return { appliedCount, backupFileName, syncedDrive };
}

export interface LegalBannerAlert {
  id: string;
  docCode: string;
  proposalId?: string;
  docId?: string;
  message: string;
  isUrgent: boolean; // true = READY_TO_APPLY / today >= effective_date VÀ affectedFacilitiesCount > 0; false = info (nhẹ, có thể bỏ qua/đánh dấu đã xem)
  level: 'info' | 'urgent';
  daysLeft?: number;
  affectedFacilitiesCount?: number;
}

/**
 * Đánh dấu đã xem / bỏ qua một gói đề xuất pháp lý (VD: gói CITES-SPECIESPLUS-* có 0 cơ sở ảnh hưởng).
 * Cập nhật status = 'DISMISSED', tăng version và đặt sync_status = 'pending' trên cả `legal_update_proposals`
 * lẫn `legal_documents` để tự động đồng bộ qua Google Drive sang mọi thiết bị khác.
 */
export async function dismissLegalProposalAndDoc(params: {
  proposalId?: string;
  docId?: string;
  docCode: string;
}): Promise<void> {
  const now = new Date().toISOString();
  const codeLower = String(params.docCode || '').trim().toLowerCase();

  const [props, docs] = await Promise.all([
    db.legal_update_proposals
      .filter(
        (p) =>
          !p.is_deleted &&
          (p.id === params.proposalId || (codeLower !== '' && p.doc_code.trim().toLowerCase() === codeLower))
      )
      .toArray(),
    db.legal_documents
      .filter(
        (d) =>
          !d.is_deleted &&
          (d.id === params.docId || (codeLower !== '' && d.code.trim().toLowerCase() === codeLower))
      )
      .toArray()
  ]);

  await db.transaction('rw', [db.legal_update_proposals, db.legal_documents], async () => {
    for (const p of props) {
      if (p.status === 'APPLIED') continue;
      await db.legal_update_proposals.update(p.id, {
        status: 'DISMISSED',
        updated_at: now,
        version: (p.version || 1) + 1,
        sync_status: 'pending'
      });
    }
    for (const d of docs) {
      if (d.status === 'ACTIVE' || d.status === 'APPLIED') continue;
      await db.legal_documents.update(d.id, {
        status: 'DISMISSED',
        updated_at: now,
        version: (d.version || 1) + 1,
        sync_status: 'pending'
      });
    }
  });

  await logAudit(
    'DISMISS_LEGAL_PROPOSAL',
    'legal_documents',
    params.docId || params.proposalId || params.docCode,
    `Đánh dấu đã xem / bỏ qua gói pháp lý "${params.docCode}"`
  );
  emitLegalAlertsChanged();
}

/**
 * Persists legal document & proposal state transitions safely OUTSIDE `useLiveQuery`
 * (Dexie `liveQuery` runs in a ReadOnly transaction context and forbids writes):
 * - Auto-closes any PENDING_REVIEW proposal whose doc_code is already ACTIVE with 0 remaining diff entries.
 * - Auto-transitions any PENDING_EFFECTIVE document whose effective_date <= today to READY_TO_APPLY.
 */
export async function reconcileLegalStatesInDb(): Promise<void> {
  const [docs, proposals] = await Promise.all([
    db.legal_documents.filter((d) => !d.is_deleted).toArray(),
    db.legal_update_proposals.filter((p) => !p.is_deleted && p.status === 'PENDING_REVIEW').toArray()
  ]);

  const now = new Date().toISOString();
  const todayISO = getTodayLocalISO();
  const activeDocCodes = new Set(
    docs.filter((d) => d.status === 'ACTIVE').map((d) => d.code.trim().toLowerCase())
  );
  let changed = false;

  for (const p of proposals) {
    let entryLen = 0;
    try {
      const parsed = JSON.parse(p.changes_json || '[]');
      entryLen = Array.isArray(parsed) ? parsed.length : 0;
    } catch {
      entryLen = 0;
    }
    if (activeDocCodes.has(p.doc_code.trim().toLowerCase()) && entryLen === 0) {
      await db.legal_update_proposals.update(p.id, {
        status: 'APPLIED',
        updated_at: now,
        version: (p.version || 1) + 1,
        sync_status: 'pending'
      });
      changed = true;
    }
  }

  for (const d of docs) {
    if (d.status === 'PENDING_EFFECTIVE' && d.effective_date && d.effective_date <= todayISO) {
      await db.legal_documents.update(d.id, {
        status: 'READY_TO_APPLY',
        updated_at: now,
        version: (d.version || 1) + 1,
        sync_status: 'pending'
      });
      changed = true;
    }
  }

  if (changed) {
    emitLegalAlertsChanged();
  }

  // Auto-refresh stale PENDING_REVIEW proposals whose matcher_version < CURRENT_LEGAL_MATCHER_VERSION
  // (e.g. old 26-upgrade TT 66/2026 cache or old CITES-CoP20-2027 RENAMED cache in IndexedDB)
  const staleProps = proposals.filter(
    (p) =>
      p.status === 'PENDING_REVIEW' &&
      (p.matcher_version || 0) < CURRENT_LEGAL_MATCHER_VERSION &&
      !activeDocCodes.has(p.doc_code.trim().toLowerCase())
  );
  for (const sp of staleProps) {
    try {
      if (sp.doc_code === '66/2026/TT-BNNMT') {
        await loadTT66OfficialAppendixProposal();
      } else if (
        sp.doc_code === 'CITES-CoP20-2027' ||
        sp.doc_code.toUpperCase().startsWith('CITES-SPECIESPLUS-')
      ) {
        const res = await fetch(resolvePublicUrl('/data/legal_registry.json'), { cache: 'no-store' });
        if (res.ok) {
          const reg = await res.json();
          const matchDoc = (reg?.documents || []).find(
            (d: any) => String(d?.code || '').trim().toLowerCase() === sp.doc_code.trim().toLowerCase()
          );
          if (matchDoc) {
            await upsertDocAndProposal(matchDoc);
          }
        }
      }
    } catch {
      // non-fatal if offline or file unavailable
    }
  }

  // Auto-backfill ANY missing legal proposal from legal_registry.json (e.g. 66/2026/TT-BNNMT on a fresh
  // GitHub Pages browser where CITES proposals already existed or initial fetch occurred before BASE_URL fix)
  try {
    const [latestDocs, latestProps] = await Promise.all([
      db.legal_documents.filter((d) => !d.is_deleted).toArray(),
      db.legal_update_proposals.filter((p) => !p.is_deleted).toArray()
    ]);
    const doneOrActiveCodes = new Set(
      latestDocs
        .filter((d) => d.status === 'ACTIVE' || d.status === 'APPLIED' || d.status === 'DISMISSED')
        .map((d) => d.code.trim().toLowerCase())
    );
    const existingPropCodes = new Set(
      latestProps.map((p) => p.doc_code.trim().toLowerCase())
    );

    let backfilledAny = false;
    try {
      const regRes = await fetch(resolvePublicUrl('/data/legal_registry.json'), { cache: 'no-store' });
      if (regRes.ok) {
        const regJson = await regRes.json();
        const regDocs: LegalRegistryDocumentPayload[] = Array.isArray(regJson?.documents)
          ? regJson.documents
          : [];
        for (const rd of regDocs) {
          const codeKey = String(rd?.code || '').trim().toLowerCase();
          if (!codeKey || doneOrActiveCodes.has(codeKey) || existingPropCodes.has(codeKey)) continue;
          await upsertDocAndProposal(rd);
          existingPropCodes.add(codeKey);
          backfilledAny = true;
        }
      }
    } catch {
      // fall through to direct TT 66 offline-capable backfill below
    }

    // Guaranteed fallback for TT 66/2026/TT-BNNMT even if legal_registry.json fetch failed
    const tt66Key = '66/2026/tt-bnnmt';
    if (!doneOrActiveCodes.has(tt66Key) && !existingPropCodes.has(tt66Key)) {
      await loadTT66OfficialAppendixProposal();
      backfilledAny = true;
    }

    if (backfilledAny) {
      emitLegalAlertsChanged();
    }
  } catch {
    // non-fatal
  }
}

/**
 * PURE READ-ONLY evaluator for top-bar legal alerts (safe inside Dexie `useLiveQuery`!).
 * - Skips any PENDING_REVIEW proposal belonging to an already-ACTIVE doc with 0 diff entries.
 * - Level 'info' (today < effective_date): shows days left & affected facilities count, dismissible temporarily.
 * - Level 'urgent' (today >= effective_date): READY_TO_APPLY high-priority banner.
 */
export async function getLegalBannerAlerts(): Promise<LegalBannerAlert[]> {
  const [docs, proposals, facilities, species, facilitySpecies, inventories] = await Promise.all([
    db.legal_documents.filter((d) => !d.is_deleted).toArray(),
    db.legal_update_proposals.filter((p) => !p.is_deleted && p.status === 'PENDING_REVIEW').toArray(),
    db.facilities.filter((f) => !f.is_deleted).toArray(),
    db.species.filter((s) => !s.is_deleted).toArray(),
    db.facility_species.filter((fs) => !fs.is_deleted).toArray(),
    db.inventory.filter((inv) => !inv.is_deleted).toArray()
  ]);

  const todayISO = getTodayLocalISO();
  const todayMs = Date.parse(todayISO);
  const liveCtx = { facilities, species, facilitySpecies, inventories };

  const activeDocCodes = new Set(
    docs.filter((d) => d.status === 'ACTIVE').map((d) => d.code.trim().toLowerCase())
  );
  const docByCode = new Map(docs.map((d) => [d.code.trim().toLowerCase(), d]));
  const effectivePendingProposals: Array<{ prop: LegalUpdateProposalRecord; liveAffectedCount: number }> = [];
  for (const p of proposals) {
    let entries: LegalDiffEntry[] = [];
    try {
      const parsed = JSON.parse(p.changes_json || '[]');
      entries = Array.isArray(parsed) ? parsed : [];
    } catch {
      entries = [];
    }
    if (activeDocCodes.has(p.doc_code.trim().toLowerCase()) && entries.length === 0) {
      continue;
    }
    const domain: LegalDomain =
      p.domain || docByCode.get(p.doc_code.trim().toLowerCase())?.domain || 'VN_APPENDIX';
    const liveAffectedCount =
      entries.length > 0
        ? recomputeLiveImpactForEntries(entries, domain, liveCtx).affectedFacilitiesCount
        : p.affected_facilities_count || 0;
    effectivePendingProposals.push({ prop: p, liveAffectedCount });
  }

  const alerts: LegalBannerAlert[] = [];
  const seenCodes = new Set<string>();

  // 0. GitHub Actions auto-detected alerts (not yet dismissed)
  const detectedAlerts = getStoredDetectedLegalAlerts(false);
  for (const da of detectedAlerts) {
    alerts.push({
      id: `detected-${da.id}`,
      docCode: da.doc_code || da.source_name || 'Mới phát hiện',
      message: `Phát hiện văn bản mới: ${da.title}${da.published_date ? ` (${formatDateVN(da.published_date)})` : ''} — Bấm để xem & tạo gói cập nhật`,
      isUrgent: false,
      level: 'info'
    });
  }

  const propByCode = new Map(
    effectivePendingProposals.map((item) => [item.prop.doc_code.toLowerCase(), item])
  );

  for (const { prop: p, liveAffectedCount } of effectivePendingProposals) {
    seenCodes.add(p.doc_code.toLowerCase());
    const matchedDoc = docByCode.get(p.doc_code.trim().toLowerCase());
    if (matchedDoc?.status === 'DISMISSED') continue;
    const effMs = Date.parse(p.effective_date);
    const daysLeft = Number.isFinite(effMs) ? Math.ceil((effMs - todayMs) / 86400_000) : 0;
    const isDue = p.effective_date <= todayISO;
    // Chỉ hiện thanh đỏ khẩn cấp khi đã đến ngày hiệu lực VÀ có ít nhất 1 cơ sở nuôi bị ảnh hưởng
    const isUrgent = isDue && liveAffectedCount > 0;
    alerts.push({
      id: `prop-${p.id}`,
      docCode: p.doc_code,
      proposalId: p.id,
      docId: matchedDoc?.id,
      message: isUrgent
        ? `Văn bản ${p.doc_code} ĐÃ ĐẾN NGÀY HIỆU LỰC (${formatDateVN(p.effective_date)}) · Ảnh hưởng ${liveAffectedCount} cơ sở — Bấm để duyệt áp dụng ngay`
        : isDue
          ? `Gói cập nhật ${p.doc_code} (hiệu lực ${formatDateVN(p.effective_date)}) · Không ảnh hưởng cơ sở nuôi nào (0 cơ sở) — Có thể đánh dấu đã xem / bỏ qua`
          : `Văn bản mới ban hành: ${p.doc_code} (còn ${daysLeft} ngày đến hiệu lực ${formatDateVN(p.effective_date)}) · Ảnh hưởng ${liveAffectedCount} cơ sở — Xem tác động ngay`,
      isUrgent,
      level: isUrgent ? 'urgent' : 'info',
      daysLeft,
      affectedFacilitiesCount: liveAffectedCount
    });
  }

  for (const d of docs) {
    if (d.status !== 'PENDING_EFFECTIVE' && d.status !== 'READY_TO_APPLY') continue;
    if (seenCodes.has(d.code.toLowerCase())) continue;
    const effMs = Date.parse(d.effective_date);
    const daysLeft = Number.isFinite(effMs) ? Math.ceil((effMs - todayMs) / 86400_000) : 0;
    const isDue = d.status === 'READY_TO_APPLY' || (Boolean(d.effective_date) && d.effective_date <= todayISO);
    const matchedProp = propByCode.get(d.code.toLowerCase());
    const affCount = matchedProp?.liveAffectedCount || 0;
    const isUrgent = isDue && affCount > 0;
    alerts.push({
      id: `doc-${d.id}`,
      docCode: d.code,
      proposalId: matchedProp?.prop.id,
      docId: d.id,
      message: isUrgent
        ? `Văn bản ${d.code} ĐÃ ĐẾN NGÀY HIỆU LỰC (${formatDateVN(d.effective_date)}) · Ảnh hưởng ${affCount} cơ sở — Bấm để rà soát & áp dụng`
        : isDue
          ? `Gói cập nhật ${d.code} (hiệu lực ${formatDateVN(d.effective_date)}) · Không ảnh hưởng cơ sở nuôi nào (0 cơ sở) — Có thể đánh dấu đã xem / bỏ qua`
          : `Văn bản mới ban hành: ${d.code} (còn ${daysLeft} ngày đến hiệu lực ${formatDateVN(d.effective_date)}) · Ảnh hưởng ${affCount} cơ sở — Xem tác động ngay`,
      isUrgent,
      level: isUrgent ? 'urgent' : 'info',
      daysLeft,
      affectedFacilitiesCount: affCount
    });
  }

  // Sort urgent alerts first
  alerts.sort((a, b) => Number(b.isUrgent) - Number(a.isUrgent));
  return alerts;
}

/**
 * Safely cleans up mistakenly imported global Species+ records (`CITES-SPECIESPLUS-*`)
 * from `species` and `classification_refs` ONLY when NO `inventory`, `facility_species`,
 * `transactions`, or `documents` reference that species.
 */
export async function cleanupSpeciesPlusImportedRecords(): Promise<{
  deletedSpeciesCount: number;
  keptReferencedCount: number;
  cleanedRefsCount: number;
}> {
  const [speciesList, inventories, facilitySpecies, transactions, documents, refs] = await Promise.all([
    db.species.filter((s) => !s.is_deleted).toArray(),
    db.inventory.filter((i) => !i.is_deleted).toArray(),
    db.facility_species.filter((fs) => !fs.is_deleted).toArray(),
    db.transactions.filter((t) => !t.is_deleted).toArray(),
    db.documents.filter((d) => !d.is_deleted).toArray(),
    db.classification_refs.filter((r) => !r.is_deleted).toArray()
  ]);

  const referencedSpeciesIds = new Set<string>();
  for (const inv of inventories) if (inv.species_id) referencedSpeciesIds.add(inv.species_id);
  for (const fs of facilitySpecies) if (fs.species_id) referencedSpeciesIds.add(fs.species_id);
  for (const tx of transactions) if (tx.species_id) referencedSpeciesIds.add(tx.species_id);
  for (const doc of documents) {
    for (const spId of doc.species_ids || []) referencedSpeciesIds.add(spId);
  }

  const isSpPlusCode = (val?: string) =>
    String(val || '').trim().toUpperCase().startsWith('CITES-SPECIESPLUS-');

  const now = new Date().toISOString();
  let deletedSpeciesCount = 0;
  let keptReferencedCount = 0;

  for (const sp of speciesList) {
    if (!isSpPlusCode(sp.legal_source) && !isSpPlusCode(sp.last_legal_doc_code) && !isSpPlusCode(sp.cites_document_ref)) {
      continue;
    }
    if (referencedSpeciesIds.has(sp.id)) {
      // Keep species because a facility/inventory/transaction references it — only sanitize its VN legal_source if polluted
      if (isSpPlusCode(sp.legal_source)) {
        await db.species.update(sp.id, {
          legal_source: '',
          cites_document_ref: sp.cites_document_ref || sp.legal_source,
          updated_at: now,
          version: (sp.version || 1) + 1,
          sync_status: 'pending'
        });
      }
      keptReferencedCount++;
      continue;
    }

    await db.species.update(sp.id, {
      is_deleted: true,
      updated_at: now,
      version: (sp.version || 1) + 1,
      sync_status: 'pending'
    });
    deletedSpeciesCount++;
  }

  let cleanedRefsCount = 0;
  for (const r of refs) {
    const vnIsSpPlus = isSpPlusCode(r.vn_document_ref);
    const citesIsSpPlus = isSpPlusCode(r.cites_document_ref);
    if (!vnIsSpPlus && !citesIsSpPlus) continue;
    // Any classification_refs entry created/polluted by CITES-SPECIESPLUS-* is removed to restore 85/2025/TT-BNNMT catalog
    if (vnIsSpPlus || !r.vn_document_ref?.trim()) {
      await db.classification_refs.update(r.id, {
        is_deleted: true,
        updated_at: now,
        version: (r.version || 1) + 1,
        sync_status: 'pending'
      });
    } else {
      await db.classification_refs.update(r.id, {
        cites_document_ref: undefined,
        updated_at: now,
        version: (r.version || 1) + 1,
        sync_status: 'pending'
      });
    }
    cleanedRefsCount++;
  }

  if (deletedSpeciesCount > 0 || cleanedRefsCount > 0) {
    await logAudit(
      'CLEANUP_SPECIESPLUS_IMPORT',
      'species',
      'batch',
      `Dọn sạch ${deletedSpeciesCount} loài ngoại lai từ CITES-SPECIESPLUS-* (giữ lại ${keptReferencedCount} loài đang được cơ sở nuôi sử dụng, làm sạch ${cleanedRefsCount} bản ghi phân loại)`
    );
  }

  return { deletedSpeciesCount, keptReferencedCount, cleanedRefsCount };
}

// ============================================================================
// VN APPENDIX I (TT 85/2025 BASELINE + TT 66/2026 & FUTURE VN CIRCULARS)
// 3-TIER MATCHER + 10-CATEGORY CLASSIFICATION + 28 GENUS RULES
// ============================================================================

function splitSemicolonList(raw: unknown): string[] {
  if (Array.isArray(raw)) {
    return raw.map((x) => String(x || '').trim()).filter(Boolean);
  }
  return String(raw || '')
    .split(/[;,]/)
    .map((s) => s.trim())
    .filter(Boolean);
}

function normToken(s: string): string {
  return String(s || '')
    .trim()
    .replace(/\s+/g, ' ')
    .toLowerCase();
}

/**
 * Strips case, extra whitespace, parenthetical notes "(...)", and trailing "spp." / "sp."
 */
export function normScientificCore(raw: string): string {
  return String(raw || '')
    .replace(/\([^)]*\)/g, ' ')
    .replace(/\bspp?\.?\b/gi, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function extractGenusToken(sciName: string): string {
  const clean = normScientificCore(sciName);
  if (!clean) return '';
  return clean.split(/\s+/)[0] || '';
}

function normalizeVnGroupValue(raw: string): string {
  const s = String(raw || '').trim();
  const low = s.toLowerCase();
  if (!s) return '';
  if (low.includes('ưu tiên') || low.includes('uu tien')) return 'Ưu tiên bảo vệ';
  if (low === 'ib' || low === 'ia' || low === 'ia-ib' || low.includes('nhóm ib')) return 'IB';
  if (low === 'iib' || low === 'iia' || low === 'iia-iib' || low.includes('nhóm iib')) return 'IIB';
  if (low.includes('thông thường') || low.includes('thong thuong')) return 'Thông thường';
  return s;
}

function parseBoolVN(raw: unknown): boolean {
  if (typeof raw === 'boolean') return raw;
  const s = String(raw || '').trim().toLowerCase();
  return s === 'có' || s === 'co' || s === 'true' || s === '1' || s === 'x';
}

export function parseVnAppendixRulesFromJson(json: any): VnAppendixRuleEntry[] {
  const arr = Array.isArray(json?.entries) ? json.entries : Array.isArray(json) ? json : [];
  const out: VnAppendixRuleEntry[] = [];
  for (const item of arr) {
    const sci = String(item?.scientific_name || '').trim();
    if (!sci) continue;
    const rankRaw = String(item?.taxon_rank || 'species').trim().toLowerCase();
    const taxon_rank: 'species' | 'genus' =
      rankRaw === 'genus' || rankRaw.includes('giống') || rankRaw.includes('giong') ? 'genus' : 'species';
    const vn_group = normalizeVnGroupValue(String(item?.vn_group || ''));
    const vn_priority =
      vn_group === 'Ưu tiên bảo vệ'
        ? true
        : item?.vn_priority !== undefined
          ? Boolean(item.vn_priority)
          : false;
    out.push({
      stt: Number(item?.stt) || undefined,
      scientific_name: sci,
      vietnamese_name: String(item?.vietnamese_name || '').trim(),
      taxon_rank,
      vn_group,
      vn_priority,
      old_scientific_names: splitSemicolonList(item?.old_scientific_names),
      other_names: splitSemicolonList(item?.other_names),
      excluded_taxa: splitSemicolonList(item?.excluded_taxa),
      has_import_exception: Boolean(item?.has_import_exception),
      legal_note: String(item?.legal_note || '').trim(),
      class_vn: String(item?.class_vn || '').trim() || undefined,
      order_vn: String(item?.order_vn || '').trim() || undefined,
      family_vn: String(item?.family_vn || '').trim() || undefined,
      legal_basis: String(item?.legal_basis || '').trim() || undefined
    });
  }
  return out;
}

export function parseVnAppendixRulesFromExcelRows(rawRows: any[], defaultDocCode: string): VnAppendixRuleEntry[] {
  const out: VnAppendixRuleEntry[] = [];
  for (const r of rawRows) {
    const sci = String(r['Tên khoa học'] || r['scientific_name'] || r['Ten khoa hoc'] || '').trim();
    if (!sci) continue;
    const rankRaw = String(r['Cấp phân loại'] || r['taxon_rank'] || 'Loài').trim().toLowerCase();
    const taxon_rank: 'species' | 'genus' =
      rankRaw === 'genus' || rankRaw.includes('giống') || rankRaw.includes('giong') ? 'genus' : 'species';
    const vn_group = normalizeVnGroupValue(
      String(r['Nhóm VN'] || r['Phân loại Việt Nam'] || r['Nhóm VN (IB/IIB/Ưu tiên/Thông thường)'] || r['vn_group'] || '')
    );
    const rawPri = r['Ưu tiên bảo vệ'] ?? r['Loài ưu tiên bảo vệ'] ?? r['vn_priority'];
    const vn_priority =
      vn_group === 'Ưu tiên bảo vệ'
        ? true
        : rawPri !== undefined && String(rawPri).trim() !== ''
          ? parseBoolVN(rawPri)
          : false;

    out.push({
      stt: Number(r['STT'] || r['STT gốc'] || r['stt']) || undefined,
      scientific_name: sci,
      vietnamese_name: String(r['Tên tiếng Việt'] || r['Tên Việt Nam'] || r['vietnamese_name'] || '').trim(),
      taxon_rank,
      vn_group,
      vn_priority,
      old_scientific_names: splitSemicolonList(r['Tên khoa học cũ'] || r['old_scientific_names']),
      other_names: splitSemicolonList(r['Tên khác'] || r['Tên gọi khác'] || r['other_names']),
      excluded_taxa: splitSemicolonList(r['Loài loại trừ'] || r['excluded_taxa']),
      has_import_exception: parseBoolVN(r['Ngoại lệ NK CITES II'] || r['has_import_exception']),
      legal_note: String(r['Ghi chú pháp lý'] || r['Ghi chú'] || r['legal_note'] || '').trim(),
      class_vn: String(r['Lớp'] || r['class_vn'] || '').trim() || undefined,
      order_vn: String(r['Bộ'] || r['order_vn'] || '').trim() || undefined,
      family_vn: String(r['Họ'] || r['family_vn'] || '').trim() || undefined,
      legal_basis: String(r['Văn bản căn cứ'] || r['legal_basis'] || defaultDocCode || '').trim() || undefined
    });
  }
  return out;
}

/**
 * Helper to unify active `db.classification_refs` + `db.species` into a single deduplicated local VN catalog
 * for accurate baseline (TT 85) and upgrade (TT 66) comparison.
 */
interface LocalCatalogTarget {
  key: string;
  species_id?: string;
  ref_id?: string;
  scientific_name: string;
  vietnamese_name: string;
  other_names: string[];
  old_scientific_names: string[];
  vn_group: string;
  vn_priority: boolean;
  species_vn_priority?: boolean;
  ref_vn_priority?: boolean;
  cites_appendix: string;
  vn_document_ref: string;
  taxon_rank: 'species' | 'genus';
  has_import_exception: boolean;
}

async function buildUnifiedLocalCatalog(): Promise<{
  targets: LocalCatalogTarget[];
  inventories: Array<{ facility_id: string; species_id: string; total: number }>;
  facMap: Map<string, { id: string; facility_name: string; facility_code: string; management_unit: string }>;
}> {
  const [speciesList, refsList, inventories, facilities] = await Promise.all([
    db.species.filter((s) => !s.is_deleted).toArray(),
    db.classification_refs.filter((r) => !r.is_deleted).toArray(),
    db.inventory.filter((i) => !i.is_deleted && (i.total || 0) > 0).toArray(),
    db.facilities.filter((f) => !f.is_deleted).toArray()
  ]);

  const facMap = new Map(facilities.map((f) => [f.id, f]));
  const byCore = new Map<string, LocalCatalogTarget>();

  // 1. Seed from classification_refs (only VN-relevant or all local catalog entries)
  for (const r of refsList) {
    const core = normScientificCore(r.scientific_name);
    if (!core) continue;
    const isGenus = r.taxon_rank === 'genus' || /\bspp?\.?$/i.test(r.scientific_name || '');
    byCore.set(core, {
      key: core,
      ref_id: r.id,
      scientific_name: r.scientific_name,
      vietnamese_name: r.vietnamese_name || '',
      other_names: [...(r.other_names || [])],
      old_scientific_names: [...(r.old_scientific_names || [])],
      vn_group: r.vn_group || '',
      vn_priority: Boolean(r.vn_priority || (r.vn_group || '').toLowerCase().includes('ưu tiên')),
      ref_vn_priority: Boolean(r.vn_priority || (r.vn_group || '').toLowerCase().includes('ưu tiên')),
      cites_appendix: r.cites_appendix || 'Không',
      vn_document_ref: r.vn_document_ref || '',
      taxon_rank: isGenus ? 'genus' : 'species',
      has_import_exception: Boolean(r.has_import_exception)
    });
  }

  // 2. Merge bred species (linking species_id onto matching ref or adding standalone)
  for (const sp of speciesList) {
    const core = normScientificCore(sp.scientific_name);
    if (!core) continue;
    let existing = byCore.get(core);
    if (!existing) {
      for (const oldS of sp.old_scientific_names || []) {
        const oc = normScientificCore(oldS);
        if (oc && byCore.has(oc)) {
          existing = byCore.get(oc);
          break;
        }
      }
    }
    if (existing) {
      const spPri = Boolean(sp.vn_priority || (sp.vn_classification || '').toLowerCase().includes('ưu tiên'));
      existing.species_id = sp.id;
      existing.species_vn_priority = spPri;
      if (sp.vietnamese_name?.trim()) existing.vietnamese_name = sp.vietnamese_name.trim();
      if (sp.vn_classification?.trim()) existing.vn_group = sp.vn_classification.trim();
      // Authoritative species priority takes precedence if present (so species missing vn_priority is detected!)
      existing.vn_priority = spPri;
      existing.other_names = [...new Set([...existing.other_names, ...(sp.other_names || [])])];
      existing.old_scientific_names = [...new Set([...existing.old_scientific_names, ...(sp.old_scientific_names || [])])];
      if (sp.has_import_exception) existing.has_import_exception = true;
    } else {
      const spPri = Boolean(sp.vn_priority || (sp.vn_classification || '').toLowerCase().includes('ưu tiên'));
      byCore.set(core, {
        key: core,
        species_id: sp.id,
        scientific_name: sp.scientific_name,
        vietnamese_name: sp.vietnamese_name || '',
        other_names: [...(sp.other_names || [])],
        old_scientific_names: [...(sp.old_scientific_names || [])],
        vn_group: sp.vn_classification || '',
        vn_priority: spPri,
        species_vn_priority: spPri,
        cites_appendix: sp.cites_appendix || 'Không',
        vn_document_ref: sp.legal_source || '',
        taxon_rank: sp.taxon_rank || 'species',
        has_import_exception: Boolean(sp.has_import_exception)
      });
    }
  }

  return { targets: [...byCore.values()], inventories, facMap };
}

/**
 * Step 1 (Baseline TT 85/2025): Compares local catalog against the 304 official TT 85/2025 entries
 * to detect missing `vn_priority` flags (97 priority species), sync `old_scientific_names` (8 entries),
 * normalize Pavo muticus ("Công lục" -> "Công", moving "Công lục" to other_names), and preserve Arctogalidia collaris note.
 */
export async function computeVnBaseline85Diff(
  docCode: string,
  rules: VnAppendixRuleEntry[]
): Promise<{
  entries: LegalDiffEntry[];
  genusRules: VnAppendixRuleEntry[];
  affectedFacilitiesCount: number;
  exactUnchangedCount: number;
  totalScannedCount: number;
  diffSummary: string;
}> {
  const { targets, inventories, facMap } = await buildUnifiedLocalCatalog();
  const targetByCore = new Map<string, LocalCatalogTarget>();
  for (const t of targets) {
    targetByCore.set(t.key, t);
    for (const os of t.old_scientific_names) {
      const oc = normScientificCore(os);
      if (oc && !targetByCore.has(oc)) targetByCore.set(oc, t);
    }
  }

  const entries: LegalDiffEntry[] = [];
  const globalAffectedFacIds = new Set<string>();
  let exactUnchangedCount = 0;
  let priorityFixCount = 0;
  let renamedCount = 0;
  let addedCount = 0;

  const scanFacilities = (spId?: string, kind: LegalChangeKind = 'PRIORITY_UPDATED', newLabel = '') => {
    if (!spId) return { affected: [] as AffectedFacilityImpact[], totalInd: 0 };
    const spInvs = inventories.filter((i) => i.species_id === spId && (i.total || 0) > 0);
    const byFac = new Map<string, number>();
    for (const inv of spInvs) byFac.set(inv.facility_id, (byFac.get(inv.facility_id) || 0) + (inv.total || 0));
    const affected: AffectedFacilityImpact[] = [];
    let totalInd = 0;
    const recText = buildRecommendation(kind, 'VN_APPENDIX', newLabel || 'IB');
    for (const [facId, qty] of byFac.entries()) {
      const fac = facMap.get(facId);
      if (!fac) continue;
      globalAffectedFacIds.add(fac.id);
      totalInd += qty;
      affected.push({
        facility_id: fac.id,
        facility_name: fac.facility_name,
        facility_code: fac.facility_code || 'Chưa có mã',
        management_unit: fac.management_unit || 'Chưa phân đơn vị',
        total_individuals: qty,
        recommendation: recText
      });
    }
    return { affected, totalInd };
  };

  for (const rule of rules) {
    const ruleCore = normScientificCore(rule.scientific_name);
    let local = targetByCore.get(ruleCore);
    if (!local) {
      for (const os of rule.old_scientific_names || []) {
        const oc = normScientificCore(os);
        if (oc && targetByCore.has(oc)) {
          local = targetByCore.get(oc);
          break;
        }
      }
    }

    const rulePri = Boolean(rule.vn_priority);

    if (!local) {
      addedCount++;
      entries.push({
        id: `b85-add-${ruleCore}`,
        in_local_catalog: false,
        taxon_rank: rule.taxon_rank,
        scientific_name: rule.scientific_name,
        normalized_scientific_name: ruleCore,
        vietnamese_name_old: '—',
        vietnamese_name_new: rule.vietnamese_name,
        other_names_new: rule.other_names,
        old_scientific_names_new: rule.old_scientific_names,
        excluded_taxa: rule.excluded_taxa,
        vn_group_old: '—',
        vn_group_new: rule.vn_group,
        vn_priority_old: false,
        vn_priority_new: rulePri,
        cites_old: '—',
        cites_new: '—',
        change_kind: 'ADDED',
        match_tier: 'added_ref',
        note: rule.legal_note || `Bổ sung thiếu từ nền ${docCode}`,
        affected_facilities_count: 0,
        total_individuals: 0,
        affected_facilities: []
      });
      continue;
    }

    const groupDiff = normalizeVnGroupValue(local.vn_group) !== rule.vn_group;
    const spPriMismatch = local.species_id !== undefined && Boolean(local.species_vn_priority) !== rulePri;
    const refPriMismatch = local.ref_id !== undefined && Boolean(local.ref_vn_priority) !== rulePri;
    const priDiff = spPriMismatch || refPriMismatch || Boolean(local.vn_priority) !== rulePri;
    const effectiveOldPri =
      local.species_id !== undefined && local.ref_id !== undefined
        ? Boolean(local.species_vn_priority && local.ref_vn_priority)
        : Boolean(local.vn_priority);
    const missingOldSci = (rule.old_scientific_names || []).filter(
      (os) => !local!.old_scientific_names.some((cur) => normScientificCore(cur) === normScientificCore(os))
    );
    // Special rule: Pavo muticus ("Công lục" -> "Công", moving "Công lục" to other_names)
    const isPavoRename =
      ruleCore === 'pavo muticus' &&
      local.vietnamese_name.trim().toLowerCase() === 'công lục' &&
      rule.vietnamese_name.trim().toLowerCase() === 'công';
    const vnNameBlank = !local.vietnamese_name.trim() && Boolean(rule.vietnamese_name.trim());
    const missingOtherNames = (rule.other_names || []).filter(
      (on) => !local!.other_names.some((cur) => normToken(cur) === normToken(on))
    );

    if (!groupDiff && !priDiff && missingOldSci.length === 0 && !isPavoRename && !vnNameBlank && missingOtherNames.length === 0) {
      exactUnchangedCount++;
      continue;
    }

    let changeKind: LegalChangeKind = 'PRIORITY_UPDATED';
    let badgeLabel = '';
    if (isPavoRename) {
      changeKind = 'RENAMED';
      badgeLabel = 'Chuẩn hóa tên tiếng Việt: Công lục → Công (giữ Công lục trong Tên khác)';
      renamedCount++;
    } else if (priDiff && !local.vn_priority && rulePri) {
      changeKind = 'PRIORITY_UPDATED';
      badgeLabel = 'Bổ sung cờ Ưu tiên bảo vệ: Không → Có';
      priorityFixCount++;
    } else if (groupDiff) {
      changeKind = getVnRank(rule.vn_group) > getVnRank(local.vn_group) ? 'UPGRADED' : 'DOWNGRADED';
      priorityFixCount++;
    } else {
      changeKind = 'PRIORITY_UPDATED';
      badgeLabel = missingOldSci.length > 0 ? `Đồng bộ Tên khoa học cũ: ${missingOldSci.join('; ')}` : 'Chuẩn hóa dữ liệu nền TT 85';
      priorityFixCount++;
    }

    const { affected, totalInd } = scanFacilities(local.species_id, changeKind, rule.vn_group);
    entries.push({
      id: `b85-${local.species_id || local.ref_id || ruleCore}`,
      species_id: local.species_id,
      ref_id: local.ref_id,
      in_local_catalog: true,
      taxon_rank: rule.taxon_rank,
      scientific_name: local.scientific_name,
      normalized_scientific_name: ruleCore,
      vietnamese_name_old: local.vietnamese_name,
      vietnamese_name_new: isPavoRename || vnNameBlank ? rule.vietnamese_name : local.vietnamese_name,
      other_names_new: [...new Set([...(rule.other_names || []), ...(isPavoRename ? ['Công lục'] : [])])],
      old_scientific_names_new: rule.old_scientific_names,
      vn_group_old: local.vn_group || 'Không thuộc nhóm VN',
      vn_group_new: rule.vn_group,
      vn_priority_old: effectiveOldPri,
      vn_priority_new: rulePri,
      cites_old: local.cites_appendix,
      cites_new: '—',
      change_kind: changeKind,
      match_tier: 'species_exact',
      match_badge_label: badgeLabel || undefined,
      note: rule.legal_note || '',
      affected_facilities_count: affected.length,
      total_individuals: totalInd,
      affected_facilities: affected
    });
  }

  const parts: string[] = [];
  if (priorityFixCount) parts.push(`${priorityFixCount} chuẩn hóa cờ Ưu tiên / Tên KH cũ`);
  if (renamedCount) parts.push(`${renamedCount} chuẩn hóa tên tiếng Việt`);
  if (addedCount) parts.push(`${addedCount} bổ sung thiếu từ TT 85`);
  if (exactUnchangedCount) parts.push(`${exactUnchangedCount} khớp giữ nguyên`);

  return {
    entries,
    genusRules: rules.filter((r) => r.taxon_rank === 'genus'),
    affectedFacilitiesCount: globalAffectedFacIds.size,
    exactUnchangedCount,
    totalScannedCount: targets.length,
    diffSummary: parts.join(' · ') || 'Nền TT 85/2025 đã chuẩn hoàn toàn'
  };
}

/**
 * Loads official TT 85/2025/TT-BNNMT (304 entries) baseline normalization proposal from public/data/tt85_2025_animals.json
 * WITHOUT changing active VN circular away from 85/2025/TT-BNNMT and WITHOUT mutating core DB until approved.
 */
export async function loadTT85BaselineProposal(): Promise<LegalUpdateProposalRecord> {
  const res = await fetch(resolvePublicUrl(DEFAULT_TT85_APPENDIX_URL), { cache: 'no-store' });
  if (!res.ok) {
    throw new Error(`Không thể tải dữ liệu nền TT 85/2025 (${res.status}): ${DEFAULT_TT85_APPENDIX_URL}`);
  }
  const json = await res.json();
  const rules = parseVnAppendixRulesFromJson(json);
  const diffRes = await computeVnBaseline85Diff('85/2025/TT-BNNMT', rules);
  const now = new Date().toISOString();

  const existingProp = await db.legal_update_proposals
    .filter((p) => !p.is_deleted && p.id === 'lprop-85-2025-baseline')
    .first();

  const proposal: LegalUpdateProposalRecord = {
    ...createBaseMeta({
      id: 'lprop-85-2025-baseline',
      created_at: existingProp?.created_at || now,
      updated_at: now,
      version: (existingProp?.version || 0) + 1,
      sync_status: 'pending'
    }),
    doc_code: '85/2025/TT-BNNMT',
    domain: 'VN_APPENDIX',
    title: 'Chuẩn hóa nền Thông tư 85/2025/TT-BNNMT (304 mục động vật: 97 loài Ưu tiên bảo vệ, 8 tên KH cũ, Công lục → Công)',
    issued_date: '2025-12-31',
    effective_date: '2026-01-01',
    relation_type: 'BASE',
    policy_changes:
      'Chuẩn hóa dữ liệu nền Thông tư 85/2025/TT-BNNMT (304 mục: 90 X+IB, 19 IB, 7 biển X, 188 IIB gồm 4 spp.) — cập nhật đúng cờ Ưu tiên bảo vệ (Có/Không), 8 tên khoa học cũ và chuẩn hóa Pavo muticus (Công lục → Công, giữ Công lục trong Tên khác).',
    genus_rules_json: JSON.stringify(diffRes.genusRules),
    exact_unchanged_count: diffRes.exactUnchangedCount,
    total_scanned_count: diffRes.totalScannedCount,
    matcher_version: CURRENT_LEGAL_MATCHER_VERSION,
    diff_summary: diffRes.diffSummary,
    changes_json: JSON.stringify(diffRes.entries),
    affected_facilities_count: diffRes.affectedFacilitiesCount,
    status: 'PENDING_REVIEW'
  };

  await db.legal_update_proposals.put(proposal);
  emitLegalAlertsChanged();
  return proposal;
}

/**
 * 3-Tier Vietnamese Appendix I Matcher (TT 66/2026 & future VN Circulars — STRICTLY VN branch!):
 * Produces all 10 exact verification categories:
 * 1. UPGRADED (Nâng bậc bảo vệ)
 * 2. DOWNGRADED (Hạ bậc bảo vệ)
 * 3. REMOVED (Rút khỏi danh mục)
 * 4. ADDED (Bổ sung mới)
 * 5. TYPO_FIX (Đính chính lỗi in tên KH — Arctogalidia collaris -> Arctonyx collaris)
 * 6. SCI_RENAMED (Đổi tên khoa học cũ -> mới)
 * 7. PRIORITY_REMOVED (Bỏ cờ Ưu tiên bảo vệ Có -> Không, giữ IB)
 * 8. NORMALIZED_PRIORITY (Chuẩn hóa X+IB -> Ưu tiên bảo vệ)
 * 9. GENUS_UNCHANGED (Khớp theo Giống — Giữ nguyên nhóm VN, ẩn mặc định)
 * 10. exactUnchangedCount (Khớp đích danh giữ nguyên — bộ đếm kiểm chứng)
 */
export async function computeVn3TierProposalDiff(
  docCode: string,
  rules: VnAppendixRuleEntry[]
): Promise<{
  entries: LegalDiffEntry[];
  genusRules: VnAppendixRuleEntry[];
  affectedFacilitiesCount: number;
  exactUnchangedCount: number;
  totalScannedCount: number;
  diffSummary: string;
}> {
  const { targets, inventories, facMap } = await buildUnifiedLocalCatalog();
  const speciesRules = rules.filter((r) => r.taxon_rank === 'species');
  const genusRules = rules.filter((r) => r.taxon_rank === 'genus');

  // Index Tier 1 rules: exact species AND exact genus (for existing spp. rows)
  const spRuleByCurrent = new Map<string, VnAppendixRuleEntry>();
  const spRuleByOld = new Map<string, VnAppendixRuleEntry>();
  for (const r of speciesRules) {
    const k = normScientificCore(r.scientific_name);
    if (k) spRuleByCurrent.set(k, r);
    for (const oldN of r.old_scientific_names || []) {
      const ok = normScientificCore(oldN);
      if (ok && !spRuleByOld.has(ok)) spRuleByOld.set(ok, r);
    }
  }

  // Index Tier 2 genus rules by normalized genus token (current & old genus names)
  const genusRuleByToken = new Map<string, { rule: VnAppendixRuleEntry; excludedSet: Set<string> }>();
  for (const r of genusRules) {
    const excludedSet = new Set((r.excluded_taxa || []).map((t) => normScientificCore(t)).filter(Boolean));
    const mainGen = extractGenusToken(r.scientific_name);
    if (mainGen) genusRuleByToken.set(mainGen, { rule: r, excludedSet });
    for (const oldG of r.old_scientific_names || []) {
      const og = extractGenusToken(oldG);
      if (og && !genusRuleByToken.has(og)) genusRuleByToken.set(og, { rule: r, excludedSet });
    }
  }

  const matchedRuleCores = new Set<string>();
  const entries: LegalDiffEntry[] = [];
  const globalAffectedFacIds = new Set<string>();
  let exactUnchangedCount = 0;

  const counts: Record<string, number> = {
    UPGRADED: 0,
    DOWNGRADED: 0,
    REMOVED: 0,
    ADDED: 0,
    TYPO_FIX: 0,
    SCI_RENAMED: 0,
    PRIORITY_REMOVED: 0,
    NORMALIZED_PRIORITY: 0,
    GENUS_UNCHANGED: 0
  };

  const scanFacilitiesForSpecies = (spId: string | undefined, kind: LegalChangeKind, newVnLabel: string) => {
    if (!spId) return { affected: [] as AffectedFacilityImpact[], totalInd: 0 };
    const spInvs = inventories.filter((i) => i.species_id === spId && (i.total || 0) > 0);
    const byFac = new Map<string, number>();
    for (const inv of spInvs) {
      byFac.set(inv.facility_id, (byFac.get(inv.facility_id) || 0) + (inv.total || 0));
    }
    const affected: AffectedFacilityImpact[] = [];
    let totalInd = 0;
    const recText = buildRecommendation(kind, 'VN_APPENDIX', newVnLabel || 'Thông thường');
    for (const [facId, qty] of byFac.entries()) {
      const fac = facMap.get(facId);
      if (!fac) continue;
      globalAffectedFacIds.add(fac.id);
      totalInd += qty;
      affected.push({
        facility_id: fac.id,
        facility_name: fac.facility_name,
        facility_code: fac.facility_code || 'Chưa có mã',
        management_unit: fac.management_unit || 'Chưa phân đơn vị',
        total_individuals: qty,
        recommendation: recText
      });
    }
    return { affected, totalInd };
  };

  // Effective protection tier helper (treats X+IB as priority tier = 3, IB = 2, IIB = 1, Thông thường = 0)
  const effectiveProtectionTier = (group: string, priority: boolean): number => {
    const g = normalizeVnGroupValue(group);
    if (g === 'Ưu tiên bảo vệ') return 3;
    if (g === 'IB') return priority ? 3 : 2;
    if (g === 'IIB') return 1;
    return 0;
  };

  const classifyVnTransition = (
    oldVn: string,
    oldPri: boolean,
    newVn: string,
    newPri: boolean
  ): { kind: LegalChangeKind | null; label?: string } => {
    const oldG = normalizeVnGroupValue(oldVn);
    const newG = normalizeVnGroupValue(newVn);

    // X+IB (IB + vn_priority=true) -> Ưu tiên bảo vệ (vn_priority=true)
    if (oldG === 'IB' && oldPri && newG === 'Ưu tiên bảo vệ' && newPri) {
      return { kind: 'NORMALIZED_PRIORITY', label: 'Chuẩn hóa X+IB → Ưu tiên bảo vệ (giữ cờ Ưu tiên)' };
    }
    // X+IB (IB + vn_priority=true) -> IB (vn_priority=false): drops priority flag while keeping IB!
    if (oldG === 'IB' && oldPri && newG === 'IB' && !newPri) {
      return { kind: 'PRIORITY_REMOVED', label: 'Bỏ cờ Ưu tiên bảo vệ (Có → Không · giữ Nhóm IB)' };
    }

    const oldTier = effectiveProtectionTier(oldG, oldPri);
    const newTier = effectiveProtectionTier(newG, newPri);
    if (newTier > oldTier) {
      return { kind: 'UPGRADED', label: `Nâng bậc bảo vệ: ${oldG || 'Thông thường'} → ${newG}` };
    }
    if (newTier < oldTier) {
      return { kind: 'DOWNGRADED', label: `Hạ bậc bảo vệ: ${oldG} → ${newG}` };
    }
    return { kind: null };
  };

  // Step A: Build existingPrimarySciSet of ALL normalized primary scientific_names in local catalog
  // (e.g. Amyda ornata already exists in classification_refs -> prevents Amyda cartilaginea from upgrading/duplicating!)
  const existingPrimarySciSet = new Set<string>();
  for (const t of targets) {
    if (t.taxon_rank !== 'genus' && t.key) {
      existingPrimarySciSet.add(t.key);
    }
  }

  for (const t of targets) {
    const tCore = t.key;
    const tOldCores = t.old_scientific_names.map((x) => normScientificCore(x)).filter(Boolean);
    const allTCores = [tCore, ...tOldCores].filter(Boolean);
    const oldVn = t.vn_group || '';
    const oldPri = Boolean(t.vn_priority);
    const oldCites = t.cites_appendix || 'Không';

    // --- TIER 1: Exact species match OR exact genus match for existing spp. row ---
    let tier1Rule: VnAppendixRuleEntry | undefined;
    let matchedViaOldName = false;

    if (t.taxon_rank === 'genus') {
      const genHit = genusRuleByToken.get(extractGenusToken(t.scientific_name));
      if (genHit) {
        tier1Rule = genHit.rule;
        matchedRuleCores.add(normScientificCore(genHit.rule.scientific_name));
      }
    } else if (spRuleByCurrent.has(tCore)) {
      tier1Rule = spRuleByCurrent.get(tCore);
    } else if (spRuleByOld.has(tCore)) {
      tier1Rule = spRuleByOld.get(tCore);
      matchedViaOldName = true;
    } else {
      for (const oldK of tOldCores) {
        if (spRuleByCurrent.has(oldK)) {
          tier1Rule = spRuleByCurrent.get(oldK);
          matchedViaOldName = normScientificCore(tier1Rule!.scientific_name) !== tCore;
          break;
        }
        if (spRuleByOld.has(oldK)) {
          tier1Rule = spRuleByOld.get(oldK);
          matchedViaOldName = normScientificCore(tier1Rule!.scientific_name) !== tCore;
          break;
        }
      }
    }

    if (tier1Rule) {
      const ruleCore = normScientificCore(tier1Rule.scientific_name);
      matchedRuleCores.add(ruleCore);
      const newVn = tier1Rule.vn_group;
      const newPri = Boolean(tier1Rule.vn_priority);
      const sciChanged = t.taxon_rank !== 'genus' && ruleCore !== tCore;
      const isArctogalidiaTypo =
        tCore === 'arctogalidia collaris' && ruleCore === 'arctonyx collaris';

      // Step A — Anti-duplicate guard: if existingPrimarySciSet ALREADY contains `tier1Rule.scientific_name`
      // (e.g. Amyda ornata already exists while `t` is Amyda cartilaginea), NEVER upgrade or overwrite-rename!
      if (!isArctogalidiaTypo && (matchedViaOldName || sciChanged) && existingPrimarySciSet.has(ruleCore)) {
        counts.OLD_SCI_DUPLICATE = (counts.OLD_SCI_DUPLICATE || 0) + 1;
        const { affected, totalInd } = scanFacilitiesForSpecies(t.species_id, 'OLD_SCI_DUPLICATE', oldVn || newVn);
        entries.push({
          id: `t1-dup-${t.species_id || t.ref_id || tCore}`,
          species_id: t.species_id,
          ref_id: t.ref_id,
          in_local_catalog: true,
          taxon_rank: t.taxon_rank,
          scientific_name: t.scientific_name,
          normalized_scientific_name: tCore,
          vietnamese_name_old: t.vietnamese_name,
          vietnamese_name_new: t.vietnamese_name,
          vn_group_old: oldVn || 'Không thuộc nhóm VN',
          vn_group_new: oldVn || '',
          vn_priority_old: oldPri,
          vn_priority_new: oldPri,
          cites_old: oldCites,
          cites_new: '—',
          change_kind: 'OLD_SCI_DUPLICATE',
          match_tier: 'species_old_name',
          match_badge_label: `Trùng tên KH cũ với bản ghi đích danh đã có (${tier1Rule.scientific_name})`,
          default_unchecked: true,
          note: `Danh mục đã có bản ghi ${tier1Rule.vietnamese_name || tier1Rule.scientific_name} (${tier1Rule.scientific_name}) — bỏ tick mặc định để tránh nhân đôi bản ghi.`,
          affected_facilities_count: affected.length,
          total_individuals: totalInd,
          affected_facilities: affected
        });
        continue;
      }

      const trans = classifyVnTransition(oldVn, oldPri, newVn, newPri);
      let changeKind: LegalChangeKind | null = trans.kind;
      let matchBadge = trans.label;

      if (t.taxon_rank === 'genus' && !changeKind) {
        // Existing 4 spp. rows -> GENUS_UNCHANGED
        changeKind = 'GENUS_UNCHANGED';
        matchBadge = 'Khớp theo Giống — Giữ nguyên nhóm VN';
      } else if (isArctogalidiaTypo) {
        changeKind = 'TYPO_FIX';
        matchBadge = 'Đính chính lỗi in tên KH (Arctogalidia collaris → Arctonyx collaris)';
      } else if (!changeKind && (sciChanged || matchedViaOldName)) {
        changeKind = 'SCI_RENAMED';
        matchBadge = 'Đổi tên khoa học cũ → mới';
      }

      if (!changeKind) {
        if (tier1Rule.has_import_exception) {
          // Unchanged group, priority, and names, but has CITES II import exception -> dedicated note (NEVER RENAMED!)
          changeKind = 'IMPORT_EXCEPTION_NOTE';
          matchBadge = 'Lưu ý ngoại lệ nhập khẩu CITES II (giữ nguyên nhóm VN)';
        } else {
          // Exact match with no classification / priority / scientific-name change!
          exactUnchangedCount++;
          continue;
        }
      }

      counts[changeKind] = (counts[changeKind] || 0) + 1;
      const { affected, totalInd } = scanFacilitiesForSpecies(t.species_id, changeKind, newVn);

      // Vietnamese name rule: keep existing app name unless blank (or Pavo muticus with other_names ["Công lục"])
      const isPavoNormalize =
        normScientificCore(tier1Rule.scientific_name) === 'pavo muticus' &&
        t.vietnamese_name.trim().toLowerCase() === 'công lục' &&
        tier1Rule.vietnamese_name.trim().toLowerCase() === 'công';
      const nextVnName = isPavoNormalize
        ? tier1Rule.vietnamese_name
        : t.vietnamese_name.trim() || tier1Rule.vietnamese_name || '';

      entries.push({
        id: `t1-${t.species_id || t.ref_id || tCore}`,
        species_id: t.species_id,
        ref_id: t.ref_id,
        in_local_catalog: true,
        taxon_rank: t.taxon_rank,
        scientific_name: sciChanged ? tier1Rule.scientific_name : t.scientific_name,
        scientific_name_old: sciChanged ? t.scientific_name : undefined,
        normalized_scientific_name: normScientificCore(tier1Rule.scientific_name),
        vietnamese_name_old: t.vietnamese_name,
        vietnamese_name_new: nextVnName,
        other_names_new: [...new Set([...(tier1Rule.other_names || []), ...(isPavoNormalize ? ['Công lục'] : [])])],
        old_scientific_names_new: [
          ...new Set([...(tier1Rule.old_scientific_names || []), ...(sciChanged ? [t.scientific_name] : [])])
        ],
        vn_group_old: oldVn || 'Không thuộc nhóm VN',
        vn_group_new: newVn,
        vn_priority_old: oldPri,
        vn_priority_new: newPri,
        cites_old: oldCites,
        cites_new: '—', // STRICTLY do not touch CITES column!
        change_kind: changeKind,
        match_tier: isArctogalidiaTypo || sciChanged || matchedViaOldName ? 'species_old_name' : 'species_exact',
        match_badge_label: matchBadge,
        genus_rule_label: t.taxon_rank === 'genus' ? `Quy tắc giống ${tier1Rule.scientific_name}` : undefined,
        has_import_exception: tier1Rule.has_import_exception,
        import_exception_note: tier1Rule.has_import_exception ? IMPORT_EXCEPTION_LABEL : undefined,
        note: tier1Rule.legal_note || '',
        affected_facilities_count: affected.length,
        total_individuals: totalInd,
        affected_facilities: affected
      });
      continue;
    }

    // --- TIER 2: Genus-level rule match (28 genus rules, honoring excluded_taxa) ---
    let tier2Match: VnAppendixRuleEntry | undefined;
    for (const candidateCore of allTCores) {
      const gen = extractGenusToken(candidateCore);
      if (!gen) continue;
      const found = genusRuleByToken.get(gen);
      if (!found) continue;
      // Exact exclusion check (Aquila heliaca, Falco peregrinus, Garrulax annamensis, Trochalopteron yersini)
      const isExcluded = allTCores.some((n) => found.excludedSet.has(n));
      if (isExcluded) continue;
      tier2Match = found.rule;
      break;
    }

    if (tier2Match) {
      const newVn = tier2Match.vn_group;
      const newPri = Boolean(tier2Match.vn_priority);
      const oldNormG = normalizeVnGroupValue(oldVn);
      const isCurrentlyUnlistedOrCommon =
        !oldNormG || oldNormG === 'Thông thường' || oldNormG === 'Không thuộc nhóm VN';
      const trans = classifyVnTransition(oldVn, oldPri, newVn, newPri);

      // Species currently at Thông thường or Không thuộc nhóm VN (especially exotic CITES-only species)
      // matching ONLY via genus rule MUST NOT enter UPGRADED — separate into GENUS_SUGGESTED & uncheck by default!
      const isGenusNewSuggestion = isCurrentlyUnlistedOrCommon && !oldPri;
      const changeKind: LegalChangeKind = isGenusNewSuggestion
        ? 'GENUS_SUGGESTED'
        : trans.kind || 'GENUS_UNCHANGED';
      const isExoticOrUnlisted =
        !oldNormG ||
        oldNormG === 'Không thuộc nhóm VN' ||
        ((!t.vn_document_ref?.trim() || t.vn_document_ref.trim().toUpperCase().startsWith('CITES')) &&
          oldCites !== '' &&
          oldCites !== 'Không');
      const shouldDefaultUncheck = isGenusNewSuggestion && (isExoticOrUnlisted || isCurrentlyUnlistedOrCommon);

      counts[changeKind] = (counts[changeKind] || 0) + 1;
      const { affected, totalInd } = scanFacilitiesForSpecies(t.species_id, changeKind, newVn);

      entries.push({
        id: `t2-${t.species_id || t.ref_id || tCore}`,
        species_id: t.species_id,
        ref_id: t.ref_id,
        in_local_catalog: true,
        taxon_rank: 'species',
        scientific_name: t.scientific_name,
        normalized_scientific_name: tCore,
        vietnamese_name_old: t.vietnamese_name,
        vietnamese_name_new: t.vietnamese_name,
        vn_group_old: oldVn || 'Không thuộc nhóm VN',
        vn_group_new: newVn,
        vn_priority_old: oldPri,
        vn_priority_new: newPri,
        cites_old: oldCites,
        cites_new: '—', // STRICTLY do not touch CITES column!
        change_kind: changeKind,
        match_tier: 'genus_rule',
        match_badge_label:
          changeKind === 'GENUS_UNCHANGED'
            ? `Khớp theo Giống (${tier2Match.scientific_name}) — Giữ nguyên nhóm VN`
            : changeKind === 'GENUS_SUGGESTED'
              ? `Khớp theo Giống (${tier2Match.scientific_name}) — Cần rà soát phân bố VN`
              : `${trans.label || 'Khớp theo Giống'} · Theo quy tắc giống ${tier2Match.scientific_name}`,
        genus_rule_source: `${tier2Match.vietnamese_name} (${tier2Match.scientific_name} spp.)`,
        genus_rule_label: `Theo quy tắc giống ${tier2Match.scientific_name}`,
        has_import_exception: tier2Match.has_import_exception,
        import_exception_note: tier2Match.has_import_exception ? IMPORT_EXCEPTION_LABEL : undefined,
        default_unchecked: shouldDefaultUncheck,
        note:
          changeKind === 'GENUS_SUGGESTED'
            ? `Khớp theo quy tắc giống ${tier2Match.scientific_name} (${tier2Match.vietnamese_name}) — bỏ tick mặc định; chỉ tick nếu xác nhận loài phân bố tại Việt Nam.`
            : tier2Match.legal_note || `Áp dụng theo quy tắc giống ${tier2Match.scientific_name} (${tier2Match.vietnamese_name})`,
        affected_facilities_count: affected.length,
        total_individuals: totalInd,
        affected_facilities: affected
      });
      continue;
    }

    // --- TIER 3A: Delisted from VN Endangered/Precious/Rare (currently Ưu tiên / IB / IIB) ---
    if (getVnRank(oldVn) > 0 || oldPri) {
      const isExoticCitesOnly =
        (!t.vn_document_ref?.trim() || t.vn_document_ref.trim().toUpperCase().startsWith('CITES')) &&
        oldCites !== '' &&
        oldCites !== 'Không';
      const proposedVn = isExoticCitesOnly ? '' : 'Thông thường';
      counts.REMOVED++;
      const { affected, totalInd } = scanFacilitiesForSpecies(t.species_id, 'REMOVED', proposedVn || 'Không thuộc nhóm VN');
      entries.push({
        id: `t3-del-${t.species_id || t.ref_id || tCore}`,
        species_id: t.species_id,
        ref_id: t.ref_id,
        in_local_catalog: true,
        taxon_rank: t.taxon_rank,
        scientific_name: t.scientific_name,
        normalized_scientific_name: tCore,
        vietnamese_name_old: t.vietnamese_name,
        vietnamese_name_new: t.vietnamese_name,
        vn_group_old: oldVn || 'Ưu tiên bảo vệ',
        vn_group_new: proposedVn,
        vn_priority_old: oldPri,
        vn_priority_new: false,
        cites_old: oldCites,
        cites_new: '—', // STRICTLY do not touch CITES column!
        change_kind: 'REMOVED',
        match_tier: 'delisted',
        match_badge_label: isExoticCitesOnly
          ? 'Không nằm trong Phụ lục I VN (loài ngoại lai CITES → Không thuộc nhóm VN)'
          : 'Rút khỏi Danh mục nguy cấp, quý, hiếm → Thông thường',
        note: `Không còn trong Phụ lục I của ${docCode}`,
        affected_facilities_count: affected.length,
        total_individuals: totalInd,
        affected_facilities: affected
      });
    }
  }

  // --- TIER 3B: New species in TT 66 with NO matching record in local system (e.g. Mauremys sinensis, Anastomus oscitans) ---
  for (const r of speciesRules) {
    const rCore = normScientificCore(r.scientific_name);
    if (matchedRuleCores.has(rCore)) continue;
    counts.ADDED++;
    entries.push({
      id: `t3-add-${rCore}`,
      in_local_catalog: false,
      taxon_rank: 'species',
      scientific_name: r.scientific_name,
      normalized_scientific_name: rCore,
      vietnamese_name_old: '—',
      vietnamese_name_new: r.vietnamese_name,
      other_names_new: r.other_names,
      old_scientific_names_new: r.old_scientific_names,
      vn_group_old: '—',
      vn_group_new: r.vn_group,
      vn_priority_old: false,
      vn_priority_new: Boolean(r.vn_priority),
      cites_old: '—',
      cites_new: '—',
      change_kind: 'ADDED',
      match_tier: 'added_ref',
      match_badge_label: 'Loài bổ sung mới trong Phụ lục I',
      has_import_exception: r.has_import_exception,
      import_exception_note: r.has_import_exception ? IMPORT_EXCEPTION_LABEL : undefined,
      note: r.legal_note || `Loài mới bổ sung tại ${docCode}`,
      affected_facilities_count: 0,
      total_individuals: 0,
      affected_facilities: []
    });
  }

  const parts: string[] = [];
  if (counts.UPGRADED) parts.push(`${counts.UPGRADED} nâng bậc`);
  if (counts.DOWNGRADED) parts.push(`${counts.DOWNGRADED} hạ bậc`);
  if (counts.REMOVED) parts.push(`${counts.REMOVED} rút khỏi danh mục`);
  if (counts.ADDED) parts.push(`${counts.ADDED} bổ sung mới`);
  if (counts.TYPO_FIX) parts.push(`${counts.TYPO_FIX} đính chính tên KH`);
  if (counts.SCI_RENAMED) parts.push(`${counts.SCI_RENAMED} đổi tên KH`);
  if (counts.PRIORITY_REMOVED) parts.push(`${counts.PRIORITY_REMOVED} bỏ cờ Ưu tiên`);
  if (counts.NORMALIZED_PRIORITY) parts.push(`${counts.NORMALIZED_PRIORITY} chuẩn hóa X+IB`);
  if (counts.GENUS_SUGGESTED) parts.push(`${counts.GENUS_SUGGESTED} đề xuất mới theo Giống`);
  if (counts.OLD_SCI_DUPLICATE) parts.push(`${counts.OLD_SCI_DUPLICATE} trùng tên KH cũ`);
  if (counts.IMPORT_EXCEPTION_NOTE) parts.push(`${counts.IMPORT_EXCEPTION_NOTE} lưu ý ngoại lệ NK CITES II`);
  if (counts.GENUS_UNCHANGED) parts.push(`${counts.GENUS_UNCHANGED} khớp giống giữ nguyên`);

  return {
    entries,
    genusRules,
    affectedFacilitiesCount: globalAffectedFacIds.size,
    exactUnchangedCount,
    totalScannedCount: targets.length,
    diffSummary: parts.join(' · ') || 'Không có thay đổi'
  };
}

async function upsertVn3TierProposal(
  meta: {
    code: string;
    title: string;
    issued_date: string;
    effective_date: string;
    relation_type: LegalRelationType;
    target_doc_code?: string;
    policy_changes?: string;
  },
  rules: VnAppendixRuleEntry[]
): Promise<LegalUpdateProposalRecord> {
  const now = new Date().toISOString();
  const todayISO = getTodayLocalISO();
  const targetDocCode =
    meta.target_doc_code?.trim() ||
    (meta.relation_type !== 'BASE' ? await resolveActiveDocCodeForDomain('VN_APPENDIX') : undefined);

  const existingDoc = await db.legal_documents
    .filter((d) => !d.is_deleted && d.code.toLowerCase() === meta.code.toLowerCase())
    .first();

  if (!existingDoc) {
    await db.legal_documents.put({
      ...createBaseMeta({ id: `ldoc-${meta.code.replace(/[^a-zA-Z0-9]+/g, '-').toLowerCase()}` }),
      code: meta.code,
      domain: 'VN_APPENDIX',
      title: meta.title || meta.code,
      issued_date: meta.issued_date || todayISO,
      effective_date: meta.effective_date || todayISO,
      relation_type: meta.relation_type || 'REPLACES',
      target_doc_code: targetDocCode,
      policy_changes: meta.policy_changes,
      status: meta.effective_date <= todayISO ? 'READY_TO_APPLY' : 'PENDING_EFFECTIVE'
    });
  }

  const diffRes = await computeVn3TierProposalDiff(meta.code, rules);
  const matchingProps = await db.legal_update_proposals
    .filter((p) => !p.is_deleted && p.doc_code.toLowerCase() === meta.code.toLowerCase() && p.id !== 'lprop-85-2025-baseline')
    .toArray();
  const existingProp = matchingProps[0];

  // Clean up any stale duplicate proposals for the same doc_code so UI never renders an old 5-row cache
  for (const dup of matchingProps.slice(1)) {
    await db.legal_update_proposals.update(dup.id, {
      is_deleted: true,
      updated_at: now,
      version: (dup.version || 0) + 1,
      sync_status: 'pending'
    });
  }

  const proposal: LegalUpdateProposalRecord = {
    ...createBaseMeta({
      id: existingProp?.id || `lprop-${meta.code.replace(/[^a-zA-Z0-9]+/g, '-').toLowerCase()}`,
      created_at: existingProp?.created_at || now,
      updated_at: now,
      version: (existingProp?.version || 0) + 1,
      sync_status: 'pending'
    }),
    doc_code: meta.code,
    domain: 'VN_APPENDIX',
    title: meta.title || existingProp?.title || meta.code,
    issued_date: meta.issued_date || existingProp?.issued_date || todayISO,
    effective_date: meta.effective_date || existingProp?.effective_date || todayISO,
    relation_type: meta.relation_type || existingProp?.relation_type || 'REPLACES',
    target_doc_code: targetDocCode,
    policy_changes: meta.policy_changes || existingProp?.policy_changes,
    genus_rules_json: JSON.stringify(diffRes.genusRules),
    exact_unchanged_count: diffRes.exactUnchangedCount,
    total_scanned_count: diffRes.totalScannedCount,
    matcher_version: CURRENT_LEGAL_MATCHER_VERSION,
    diff_summary: diffRes.diffSummary,
    changes_json: JSON.stringify(diffRes.entries),
    affected_facilities_count: diffRes.affectedFacilitiesCount,
    status: existingProp?.status === 'APPLIED' ? 'APPLIED' : 'PENDING_REVIEW'
  };

  await db.legal_update_proposals.put(proposal);
  emitLegalAlertsChanged();
  return proposal;
}

/**
 * Loads official TT 66/2026/TT-BNNMT Appendix I (241 entries) directly from public/data/tt66_2026_animals.json
 * and runs the 3-tier VN matcher without mutating core species.
 */
export async function loadTT66OfficialAppendixProposal(): Promise<LegalUpdateProposalRecord> {
  const res = await fetch(resolvePublicUrl(DEFAULT_TT66_APPENDIX_URL), { cache: 'no-store' });
  if (!res.ok) {
    throw new Error(`Không thể tải dữ liệu Phụ lục I (${res.status}): ${DEFAULT_TT66_APPENDIX_URL}`);
  }
  const json = await res.json();
  const rules = parseVnAppendixRulesFromJson(json);
  return upsertVn3TierProposal(
    {
      code: json.document_code || '66/2026/TT-BNNMT',
      title: 'Thông tư quy định về Danh mục, chế độ quản lý loài nguy cấp, quý, hiếm và thực thi Công ước CITES',
      issued_date: '2026-11-28',
      effective_date: '2027-01-15',
      relation_type: 'REPLACES',
      target_doc_code: json.replaces || '85/2025/TT-BNNMT',
      policy_changes:
        'Thay thế toàn bộ Thông tư 85/2025/TT-BNNMT; gồm 5 chương, 39 điều; Phụ lục I Phần B - Động vật gồm 241 mục (79 Ưu tiên bảo vệ, 39 IB, 123 IIB; 213 loài đích danh & 28 quy tắc cấp Giống).'
    },
    rules
  );
}

/**
 * Reads saved VN genus-level rules from BOTH db.app_settings ('vn-genus-rules') and db.classification_refs (taxon_rank === 'genus').
 */
export async function getSavedVnGenusRules(): Promise<{ doc_code: string; rules: VnAppendixRuleEntry[] }> {
  const [rec, genusRefs] = await Promise.all([
    db.app_settings.get('vn-genus-rules'),
    db.classification_refs
      .filter((r) => !r.is_deleted && (r.taxon_rank === 'genus' || /\bspp?\.?$/i.test(r.scientific_name || '')))
      .toArray()
  ]);

  let rules: VnAppendixRuleEntry[] = [];
  let doc_code = '';
  if (rec?.extra_json) {
    try {
      const parsed = JSON.parse(rec.extra_json);
      doc_code = parsed?.doc_code || rec.app_name || '';
      if (Array.isArray(parsed?.rules)) rules = parsed.rules;
    } catch {
      // ignore
    }
  }

  // Merge any genus rules directly from classification_refs (Tab 4) so both sources stay unified
  const seenGen = new Set(rules.map((r) => extractGenusToken(r.scientific_name)));
  for (const gr of genusRefs) {
    const gTok = extractGenusToken(gr.scientific_name);
    if (!gTok || seenGen.has(gTok)) continue;
    seenGen.add(gTok);
    rules.push({
      scientific_name: gr.scientific_name,
      vietnamese_name: gr.vietnamese_name,
      taxon_rank: 'genus',
      vn_group: gr.vn_group,
      vn_priority: Boolean(gr.vn_priority || (gr.vn_group || '').toLowerCase().includes('ưu tiên')),
      old_scientific_names: gr.old_scientific_names || [],
      other_names: gr.other_names || [],
      excluded_taxa: gr.excluded_taxa || [],
      has_import_exception: Boolean(gr.has_import_exception),
      legal_note: '',
      legal_basis: gr.vn_document_ref
    });
    if (!doc_code && gr.vn_document_ref) doc_code = gr.vn_document_ref;
  }

  return { doc_code, rules };
}

/**
 * Matches a typed scientific name against saved VN genus-level rules (honoring old_scientific_names & excluded_taxa).
 */
export function matchVnGenusRule(
  scientificName: string,
  rules: VnAppendixRuleEntry[]
): VnAppendixRuleEntry | null {
  const fullCore = normScientificCore(scientificName);
  const gen = extractGenusToken(scientificName);
  if (!gen || rules.length === 0) return null;

  for (const r of rules) {
    if (r.taxon_rank !== 'genus') continue;
    const targetGenera = [
      extractGenusToken(r.scientific_name),
      ...(r.old_scientific_names || []).map(extractGenusToken)
    ].filter(Boolean);
    if (!targetGenera.includes(gen)) continue;
    const excluded = new Set((r.excluded_taxa || []).map((x) => normScientificCore(x)).filter(Boolean));
    if (excluded.has(fullCore)) continue;
    return r;
  }
  return null;
}

/**
 * Lightweight helper to flag the 2 known CITES II import-exception species (Ophiophagus hannah & Pavo muticus).
 */
export function isImportExceptionSpecies(scientificName?: string, explicitFlag?: boolean): boolean {
  if (explicitFlag) return true;
  const n = normScientificCore(scientificName || '');
  return n === 'ophiophagus hannah' || n === 'pavo muticus';
}

/**
 * Rule #4 (Live Operational Impact Scanner):
 * Recomputes real-time affected active facilities for every LegalDiffEntry against live IndexedDB tables
 * (`facilities`, `species`, `facility_species`, `inventory`) — NEVER frozen at stale 0 from when proposal was created!
 * Supports:
 *  - Normalized scientific name (NFC, strip hidden spaces/author/year, 3-word subspecies -> 2-word species fallback)
 *  - Synonyms / old_scientific_names on both proposal entries and facility species
 *  - Genus / Family `spp.` rules (e.g. "Mustelus spp.", "Centrophoridae spp.", 28 VN genus rules) honoring exclusions
 *  - Scientific-name-first matching (works even when vietnamese_name is blank in CITES-SPECIESPLUS-*)
 *  - Both `facility_species` AND `inventory` (active non-deleted facilities only, excludes Trash)
 */
export function recomputeLiveImpactForEntries(
  entries: LegalDiffEntry[],
  domain: LegalDomain,
  liveCtx: {
    facilities: Array<{
      id: string;
      facility_name?: string;
      owner_name?: string;
      facility_code?: string;
      management_unit?: string;
      is_deleted?: boolean;
    }>;
    species: Array<{
      id: string;
      vietnamese_name?: string;
      scientific_name?: string;
      old_scientific_names?: string[];
      is_deleted?: boolean;
    }>;
    facilitySpecies: Array<{
      id: string;
      facility_id: string;
      species_id: string;
      is_deleted?: boolean;
    }>;
    inventories: Array<{
      id: string;
      facility_id: string;
      species_id: string;
      total?: number;
      is_deleted?: boolean;
    }>;
  }
): {
  entries: LegalDiffEntry[];
  affectedFacilitiesCount: number;
  affectedFacilitiesByEntry: Map<string, AffectedFacilityImpact[]>;
} {
  const activeFacMap = new Map(
    liveCtx.facilities.filter((f) => !f.is_deleted).map((f) => [f.id, f])
  );
  const activeSpecies = liveCtx.species.filter((s) => !s.is_deleted);

  const normSci = (s?: string): string => {
    const cleaned = String(s || '')
      .normalize('NFC')
      .replace(/[\u00A0\u200B\u200C\u200D\uFEFF]/g, ' ')
      .replace(/\([^)]*\)/g, ' ')
      .replace(/\b(1[789]\d{2}|20\d{2})\b/g, ' ')
      .replace(/[.,;]+$/g, '')
      .replace(/\s+/g, ' ')
      .trim()
      .toLowerCase();
    return cleaned;
  };
  const binomialOf = (sciNorm: string): string => {
    const parts = sciNorm.split(' ').filter(Boolean);
    if (parts.length >= 2 && parts[1] !== 'spp.' && parts[1] !== 'spp' && parts[1] !== 'sp.' && parts[1] !== 'sp') {
      return `${parts[0]} ${parts[1]}`;
    }
    return sciNorm;
  };
  const normVn = (s?: string): string =>
    String(s || '')
      .normalize('NFC')
      .replace(/[\u00A0\u200B]/g, ' ')
      .replace(/\s+/g, ' ')
      .trim()
      .toLowerCase();

  // Build species -> active facilities & individual totals map (from BOTH facility_species AND inventory!)
  const facQtyBySpeciesId = new Map<string, Map<string, number>>();
  const ensureFacEntry = (spId: string, facId: string, qty: number) => {
    if (!activeFacMap.has(facId)) return;
    let m = facQtyBySpeciesId.get(spId);
    if (!m) {
      m = new Map<string, number>();
      facQtyBySpeciesId.set(spId, m);
    }
    m.set(facId, (m.get(facId) || 0) + qty);
  };
  for (const fs of liveCtx.facilitySpecies) {
    if (fs.is_deleted) continue;
    ensureFacEntry(fs.species_id, fs.facility_id, 0);
  }
  for (const inv of liveCtx.inventories) {
    if (inv.is_deleted) continue;
    ensureFacEntry(inv.species_id, inv.facility_id, Number(inv.total) || 0);
  }

  // Pre-index active species that are actually raised by >= 1 active facility
  const raisedSpecies = activeSpecies
    .filter((sp) => facQtyBySpeciesId.has(sp.id))
    .map((sp) => {
      const primary = normSci(sp.scientific_name);
      const binom = binomialOf(primary);
      const allKeys = new Set<string>([primary, binom].filter(Boolean));
      const genera = new Set<string>();
      if (primary) genera.add(primary.split(' ')[0]);
      for (const old of sp.old_scientific_names || []) {
        const o = normSci(old);
        if (o) {
          allKeys.add(o);
          allKeys.add(binomialOf(o));
          genera.add(o.split(' ')[0]);
        }
      }
      return {
        sp,
        primary,
        allKeys,
        genera,
        vnKey: normVn(sp.vietnamese_name)
      };
    });

  const globalFacIds = new Set<string>();
  const affectedFacilitiesByEntry = new Map<string, AffectedFacilityImpact[]>();

  const nextEntries = entries.map((entry) => {
    const rawSci = normSci(entry.scientific_name || entry.normalized_scientific_name);
    const isGenusRule = /\bspp?\.?$/i.test(rawSci) || entry.taxon_rank === 'genus';
    const genusToken = isGenusRule ? rawSci.replace(/\s+spp?\.?$/i, '').trim().split(' ')[0] : '';

    const entryKeys = new Set<string>();
    const entryGenera = new Set<string>();
    if (genusToken) entryGenera.add(genusToken);
    if (rawSci && !isGenusRule) {
      entryKeys.add(rawSci);
      entryKeys.add(binomialOf(rawSci));
    }
    for (const old of [...(entry.old_scientific_names_new || []), ...((entry as any).old_scientific_names || [])]) {
      const o = normSci(old);
      if (!o) continue;
      if (/\bspp?\.?$/i.test(o)) {
        entryGenera.add(o.replace(/\s+spp?\.?$/i, '').trim().split(' ')[0]);
      } else {
        entryKeys.add(o);
        entryKeys.add(binomialOf(o));
      }
    }
    const excludedKeys = new Set((entry.excluded_taxa || []).map((x) => normSci(x)).filter(Boolean));
    const entryVn = normVn(entry.vietnamese_name_new || entry.vietnamese_name_old);

    const matchedFacQty = new Map<string, number>();

    for (const rs of raisedSpecies) {
      let isMatch = false;
      // 1. Direct species_id match
      if (entry.species_id && rs.sp.id === entry.species_id) {
        isMatch = true;
      }
      // 2. Scientific name / binomial / synonym match (primary!)
      if (!isMatch && entryKeys.size > 0) {
        for (const k of entryKeys) {
          if (rs.allKeys.has(k)) {
            isMatch = true;
            break;
          }
        }
      }
      // 3. Genus / spp. match (honoring excluded_taxa!)
      if (!isMatch && entryGenera.size > 0) {
        const isExcluded = [...rs.allKeys].some((k) => excludedKeys.has(k));
        if (!isExcluded) {
          for (const g of entryGenera) {
            if (rs.genera.has(g)) {
              isMatch = true;
              break;
            }
          }
        }
      }
      // 4. Vietnamese name fallback ONLY when entry has no scientific name
      if (!isMatch && entryKeys.size === 0 && entryGenera.size === 0 && entryVn && entryVn !== '—') {
        if (rs.vnKey && rs.vnKey === entryVn) isMatch = true;
      }

      if (isMatch) {
        const fMap = facQtyBySpeciesId.get(rs.sp.id);
        if (fMap) {
          for (const [facId, qty] of fMap.entries()) {
            matchedFacQty.set(facId, (matchedFacQty.get(facId) || 0) + qty);
          }
        }
      }
    }

    const newLabel = domain === 'VN_APPENDIX' ? entry.vn_group_new : entry.cites_new;
    const recText = buildRecommendation(entry.change_kind, domain, newLabel);
    const affectedList: AffectedFacilityImpact[] = [];
    let totalInd = 0;

    for (const [facId, qty] of matchedFacQty.entries()) {
      const fac = activeFacMap.get(facId);
      if (!fac) continue;
      globalFacIds.add(fac.id);
      totalInd += qty;
      affectedList.push({
        facility_id: fac.id,
        facility_name: fac.facility_name || fac.owner_name || fac.id,
        facility_code: fac.facility_code || 'Chưa cấp',
        management_unit: fac.management_unit || 'Chưa phân đơn vị',
        total_individuals: qty,
        recommendation: recText
      });
    }

    affectedFacilitiesByEntry.set(entry.id, affectedList);
    return {
      ...entry,
      affected_facilities_count: affectedList.length,
      total_individuals: totalInd,
      affected_facilities: affectedList
    };
  });

  return {
    entries: nextEntries,
    affectedFacilitiesCount: globalFacIds.size,
    affectedFacilitiesByEntry
  };
}
