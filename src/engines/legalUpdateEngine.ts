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
import { SYNC_TABLES } from './driveSyncEngine';
import { runFullSyncCycle } from './localMirrorEngine';
import { syncVnOptionsFromData } from '../db/seed';
import { buildStyledWorksheet, writeStyledWorkbook } from '../utils/excelStyleHelper';
import { formatDateVN, formatDateForFilename } from '../utils/formatters';
import { getSessionDriveToken, getStoredDriveFolderId } from '../utils/offlineGuard';

export type LegalChangeKind = 'UPGRADED' | 'DOWNGRADED' | 'ADDED' | 'RENAMED' | 'REMOVED';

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
  scientific_name: string;
  normalized_scientific_name: string;
  vietnamese_name_old: string;
  vietnamese_name_new: string;
  vn_group_old: string;
  vn_group_new: string;
  cites_old: string;
  cites_new: string;
  change_kind: LegalChangeKind;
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
  if (low === 'i' || low === 'phụ lục i') return 3;
  if (low === 'ii' || low === 'phụ lục ii') return 2;
  if (low === 'iii' || low === 'phụ lục iii') return 1;
  return 0; // Không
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
export async function computeLegalProposalDiff(
  domain: LegalDomain,
  incomingItems: LegalSpeciesInputItem[]
): Promise<{
  entries: LegalDiffEntry[];
  affectedFacilitiesCount: number;
  diffSummary: string;
}> {
  const [speciesList, inventories, facilities] = await Promise.all([
    db.species.filter((s) => !s.is_deleted).toArray(),
    db.inventory.filter((i) => !i.is_deleted && (i.total || 0) > 0).toArray(),
    db.facilities.filter((f) => !f.is_deleted).toArray()
  ]);

  const facMap = new Map(facilities.map((f) => [f.id, f]));
  const spByNorm = new Map<string, Species>();
  for (const sp of speciesList) {
    const norm = normalizeScientificName(sp.scientific_name);
    if (norm.primary) spByNorm.set(norm.primary, sp);
    for (const syn of norm.synonyms) spByNorm.set(syn, sp);
    for (const oldSci of sp.old_scientific_names || []) {
      const oldNorm = normalizeScientificName(oldSci).primary;
      if (oldNorm) spByNorm.set(oldNorm, sp);
    }
  }

  const entries: LegalDiffEntry[] = [];
  const globalAffectedFacIds = new Set<string>();
  const counts: Record<LegalChangeKind, number> = {
    UPGRADED: 0,
    DOWNGRADED: 0,
    ADDED: 0,
    RENAMED: 0,
    REMOVED: 0
  };

  for (const item of incomingItems) {
    const norm = normalizeScientificName(item.scientific_name);
    if (!norm.primary) continue;

    let matchedSp = spByNorm.get(norm.primary);
    if (!matchedSp) {
      for (const syn of norm.synonyms) {
        if (spByNorm.has(syn)) {
          matchedSp = spByNorm.get(syn);
          break;
        }
      }
    }

    const oldVn = matchedSp?.vn_classification || (matchedSp?.vn_priority ? 'Ưu tiên bảo vệ' : 'Thông thường');
    const newVn = (item.vn_group || '').trim() || oldVn;
    const oldCites = matchedSp?.cites_appendix || 'Không';
    const newCites = (item.cites_appendix || '').trim() || oldCites;
    const oldName = matchedSp?.vietnamese_name || '';
    const newName = (item.vietnamese_name || '').trim() || oldName || item.scientific_name.trim();

    let changeKind: LegalChangeKind | null = null;
    if (!matchedSp) {
      changeKind = 'ADDED';
    } else if (domain === 'VN_APPENDIX') {
      const rOld = getVnRank(oldVn);
      const rNew = getVnRank(newVn);
      if (rNew > rOld) changeKind = 'UPGRADED';
      else if (rNew < rOld) changeKind = rNew === 0 ? 'REMOVED' : 'DOWNGRADED';
      else if (newName.toLowerCase() !== oldName.toLowerCase()) changeKind = 'RENAMED';
    } else {
      const rOld = getCitesRank(oldCites);
      const rNew = getCitesRank(newCites);
      if (rNew > rOld) changeKind = 'UPGRADED';
      else if (rNew < rOld) changeKind = rNew === 0 ? 'REMOVED' : 'DOWNGRADED';
      else if (newName.toLowerCase() !== oldName.toLowerCase()) changeKind = 'RENAMED';
    }

    if (!changeKind) continue;
    counts[changeKind]++;

    // Operational impact scan (facilities with active inventory > 0)
    const affectedList: AffectedFacilityImpact[] = [];
    let totalInd = 0;
    if (matchedSp) {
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
      scientific_name: item.scientific_name.trim(),
      normalized_scientific_name: norm.primary,
      vietnamese_name_old: oldName || '—',
      vietnamese_name_new: newName,
      vn_group_old: matchedSp ? oldVn : '—',
      vn_group_new: newVn,
      cites_old: matchedSp ? oldCites : '—',
      cites_new: newCites,
      change_kind: changeKind,
      note: item.note || '',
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
  const todayISO = now.slice(0, 10);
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

  // Skip generating a new proposal if document was already APPLIED or ACTIVE
  if (existingDoc?.status === 'APPLIED' || existingDoc?.status === 'ACTIVE') {
    return { proposal: null, isNewProposal: false };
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
  const counts: Record<LegalChangeKind, number> = { UPGRADED: 0, DOWNGRADED: 0, ADDED: 0, RENAMED: 0, REMOVED: 0 };
  for (const e of nextEntries) {
    counts[e.change_kind] = (counts[e.change_kind] || 0) + 1;
    for (const af of e.affected_facilities || []) {
      affectedFacIds.add(af.facility_id);
    }
  }
  const parts: string[] = [];
  if (counts.UPGRADED) parts.push(`${counts.UPGRADED} nâng bậc`);
  if (counts.DOWNGRADED) parts.push(`${counts.DOWNGRADED} hạ bậc`);
  if (counts.ADDED) parts.push(`${counts.ADDED} loài mới`);
  if (counts.RENAMED) parts.push(`${counts.RENAMED} đổi tên`);
  if (counts.REMOVED) parts.push(`${counts.REMOVED} đưa ra khỏi phụ lục`);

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
  const res = await fetch(url, { cache: 'no-store' });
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
    ADDED: 'Loài mới bổ sung',
    RENAMED: 'Đổi tên / Đồng nghĩa',
    REMOVED: 'Đưa ra khỏi phụ lục'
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
  selectedEntries: LegalDiffEntry[]
): Promise<{ appliedCount: number; backupFileName: string; syncedDrive: boolean }> {
  if (selectedEntries.length === 0) {
    throw new Error('Vui lòng tích chọn ít nhất 1 loài để áp dụng cập nhật!');
  }

  // Step 1: Mandatory automatic JSON backup BEFORE writing anything
  const backupFileName = await triggerMandatoryPreApplyBackup(proposal.doc_code);
  const now = new Date().toISOString();
  let appliedCount = 0;
  const newVnOptions: string[] = [];

  // Step 2: Apply updates to species & classification_refs
  for (const entry of selectedEntries) {
    if (entry.vn_group_new && entry.vn_group_new !== '—') {
      newVnOptions.push(entry.vn_group_new);
    }

    if (entry.species_id) {
      const sp = await db.species.get(entry.species_id);
      if (sp) {
        const nextOtherNames = new Set(sp.other_names || []);
        if (
          entry.vietnamese_name_new &&
          entry.vietnamese_name_new !== sp.vietnamese_name &&
          sp.vietnamese_name
        ) {
          nextOtherNames.add(sp.vietnamese_name);
        }
        const patch: Partial<Species> = {
          legal_source: proposal.doc_code,
          last_legal_doc_code: proposal.doc_code,
          effective_date: proposal.effective_date,
          updated_at: now,
          version: (sp.version || 1) + 1,
          sync_status: 'pending'
        };
        if (entry.vn_group_new && entry.vn_group_new !== '—' && (proposal.domain === 'VN_APPENDIX' || entry.vn_group_new !== entry.vn_group_old)) {
          patch.vn_classification = entry.vn_group_new;
          patch.vn_priority = entry.vn_group_new.toLowerCase().includes('ưu tiên');
        }
        if (entry.cites_new && entry.cites_new !== '—' && (proposal.domain === 'CITES_APPENDIX' || entry.cites_new !== entry.cites_old)) {
          patch.cites_appendix = entry.cites_new;
        }
        if (entry.vietnamese_name_new && entry.vietnamese_name_new !== '—' && entry.vietnamese_name_new !== sp.vietnamese_name) {
          patch.vietnamese_name = entry.vietnamese_name_new;
          patch.other_names = [...nextOtherNames];
        }
        if (entry.scientific_name && entry.scientific_name.trim() && entry.scientific_name.trim() !== sp.scientific_name) {
          const oldSciSet = new Set(sp.old_scientific_names || []);
          if (sp.scientific_name) oldSciSet.add(sp.scientific_name);
          patch.scientific_name = entry.scientific_name.trim();
          patch.old_scientific_names = [...oldSciSet];
        }
        if (entry.note !== undefined) {
          patch.notes = entry.note;
        }
        await db.species.update(sp.id, patch);
        appliedCount++;
      }
    } else if (entry.change_kind === 'ADDED') {
      const newSp: Species = {
        ...createBaseMeta(),
        species_code: `SP-${Date.now().toString().slice(-5)}-${appliedCount + 1}`,
        vietnamese_name: entry.vietnamese_name_new || entry.scientific_name,
        scientific_name: entry.scientific_name,
        other_names: [],
        old_scientific_names: [],
        vn_classification: entry.vn_group_new && entry.vn_group_new !== '—' ? entry.vn_group_new : 'Thông thường',
        vn_priority: (entry.vn_group_new || '').toLowerCase().includes('ưu tiên'),
        cites_appendix: entry.cites_new && entry.cites_new !== '—' ? entry.cites_new : 'Không',
        legal_source: proposal.doc_code,
        last_legal_doc_code: proposal.doc_code,
        effective_date: proposal.effective_date,
        status: 'Đang áp dụng',
        notes: entry.note || ''
      };
      await db.species.put(newSp);
      appliedCount++;
    }

    // Mirror into classification_refs too so reference lookups stay 100% unified
    const existingRef = await db.classification_refs
      .filter((r) => !r.is_deleted && normalizeScientificName(r.scientific_name).primary === entry.normalized_scientific_name)
      .first();
    if (existingRef) {
      await db.classification_refs.update(existingRef.id, {
        ...(proposal.domain === 'VN_APPENDIX'
          ? {
              vn_group: entry.vn_group_new,
              vn_priority: entry.vn_group_new.toLowerCase().includes('ưu tiên'),
              vn_document_ref: proposal.doc_code
            }
          : { cites_appendix: entry.cites_new }),
        ...(entry.change_kind === 'RENAMED' && entry.vietnamese_name_new
          ? { vietnamese_name: entry.vietnamese_name_new }
          : {}),
        updated_at: now,
        version: (existingRef.version || 1) + 1
      });
    } else {
      await db.classification_refs.put({
        ...createBaseMeta(),
        vietnamese_name: entry.vietnamese_name_new || entry.scientific_name,
        scientific_name: entry.scientific_name,
        other_names: [],
        old_scientific_names: [],
        vn_group: entry.vn_group_new && entry.vn_group_new !== '—' ? entry.vn_group_new : 'Thông thường',
        vn_priority: (entry.vn_group_new || '').toLowerCase().includes('ưu tiên'),
        cites_appendix: entry.cites_new && entry.cites_new !== '—' ? entry.cites_new : 'Không',
        vn_document_ref: proposal.doc_code
      });
    }
  }

  if (newVnOptions.length > 0) {
    await syncVnOptionsFromData(newVnOptions);
  }

  // Step 3: Update legal_documents status chain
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
    `Áp dụng văn bản ${proposal.doc_code} (${appliedCount} loài, đã tự sao lưu ${backupFileName})`
  );

  // Step 5: Trigger Google Drive sync if connected & online
  let syncedDrive = false;
  const token = getSessionDriveToken();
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
  message: string;
  isUrgent: boolean; // true = READY_TO_APPLY / today >= effective_date (cam/đỏ, tự bật lại kể cả đã ẩn); false = info (xanh/vàng nhạt, có thể ẩn tạm)
  level: 'info' | 'urgent';
  daysLeft?: number;
  affectedFacilitiesCount?: number;
}

/**
 * Evaluates proactive 2-level top-bar legal alerts IMMEDIATELY upon publication (NO 30-day limit!):
 * - Auto-transitions any PENDING_EFFECTIVE document with effective_date <= today to READY_TO_APPLY.
 * - Level 'info' (today < effective_date): shows days left & affected facilities count, dismissible temporarily.
 * - Level 'urgent' (today >= effective_date): READY_TO_APPLY high-priority banner (re-opens even if info was dismissed).
 */
export async function getLegalBannerAlerts(): Promise<LegalBannerAlert[]> {
  const [docs, proposals] = await Promise.all([
    db.legal_documents.filter((d) => !d.is_deleted).toArray(),
    db.legal_update_proposals.filter((p) => !p.is_deleted && p.status === 'PENDING_REVIEW').toArray()
  ]);

  const now = new Date().toISOString();
  const todayISO = now.slice(0, 10);
  const todayMs = Date.parse(todayISO);

  // Auto-transition any PENDING_EFFECTIVE document whose effective_date has arrived -> READY_TO_APPLY
  for (const d of docs) {
    if (d.status === 'PENDING_EFFECTIVE' && d.effective_date && d.effective_date <= todayISO) {
      d.status = 'READY_TO_APPLY';
      await db.legal_documents.update(d.id, {
        status: 'READY_TO_APPLY',
        updated_at: now,
        version: (d.version || 1) + 1,
        sync_status: 'pending'
      });
    }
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

  const propByCode = new Map(proposals.map((p) => [p.doc_code.toLowerCase(), p]));

  for (const p of proposals) {
    seenCodes.add(p.doc_code.toLowerCase());
    const effMs = Date.parse(p.effective_date);
    const daysLeft = Number.isFinite(effMs) ? Math.ceil((effMs - todayMs) / 86400_000) : 0;
    const isDue = p.effective_date <= todayISO;
    alerts.push({
      id: `prop-${p.id}`,
      docCode: p.doc_code,
      message: isDue
        ? `Văn bản ${p.doc_code} ĐÃ ĐẾN NGÀY HIỆU LỰC (${formatDateVN(p.effective_date)}) · Ảnh hưởng ${p.affected_facilities_count} cơ sở — Bấm để duyệt áp dụng ngay`
        : `Văn bản mới ban hành: ${p.doc_code} (còn ${daysLeft} ngày đến hiệu lực ${formatDateVN(p.effective_date)}) · Ảnh hưởng ${p.affected_facilities_count} cơ sở — Xem tác động ngay`,
      isUrgent: isDue,
      level: isDue ? 'urgent' : 'info',
      daysLeft,
      affectedFacilitiesCount: p.affected_facilities_count
    });
  }

  for (const d of docs) {
    if (d.status !== 'PENDING_EFFECTIVE' && d.status !== 'READY_TO_APPLY') continue;
    if (seenCodes.has(d.code.toLowerCase())) continue;
    const effMs = Date.parse(d.effective_date);
    const daysLeft = Number.isFinite(effMs) ? Math.ceil((effMs - todayMs) / 86400_000) : 0;
    const isDue = d.status === 'READY_TO_APPLY' || (Boolean(d.effective_date) && d.effective_date <= todayISO);
    const matchedProp = propByCode.get(d.code.toLowerCase());
    const affCount = matchedProp?.affected_facilities_count || 0;
    alerts.push({
      id: `doc-${d.id}`,
      docCode: d.code,
      message: isDue
        ? `Văn bản ${d.code} ĐÃ ĐẾN NGÀY HIỆU LỰC (${formatDateVN(d.effective_date)}) · Ảnh hưởng ${affCount} cơ sở — Bấm để rà soát & áp dụng`
        : `Văn bản mới ban hành: ${d.code} (còn ${daysLeft} ngày đến hiệu lực ${formatDateVN(d.effective_date)}) · Ảnh hưởng ${affCount} cơ sở — Xem tác động ngay`,
      isUrgent: isDue,
      level: isDue ? 'urgent' : 'info',
      daysLeft,
      affectedFacilitiesCount: affCount
    });
  }

  // Sort urgent alerts first
  alerts.sort((a, b) => Number(b.isUrgent) - Number(a.isUrgent));
  return alerts;
}
