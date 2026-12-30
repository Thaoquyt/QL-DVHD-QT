import React, { useMemo, useState } from 'react';
import { useConfirm } from '../components/ConfirmProvider';
import { useLiveQuery } from 'dexie-react-hooks';
import {
  Scale,
  RefreshCw,
  Upload,
  Download,
  CheckCircle2,
  AlertTriangle,
  ExternalLink,
  ArrowRight,
  FileSpreadsheet,
  Plus,
  Trash2,
  XCircle,
  Settings,
  ChevronDown,
  ChevronRight
} from 'lucide-react';
import {
  db,
  type LegalDocumentRecord,
  type LegalDomain,
  type LegalRelationType,
  type LegalUpdateProposalRecord
} from '../db/database';
import { ConfirmSkipModal, type ConfirmSkipState } from '../components/ConfirmSkipModal';
import { ConfirmActionModal, type ConfirmActionState } from '../components/ConfirmActionModal';
import {
  applyLegalProposal,
  checkLegalRegistryUpdates,
  deletePendingLegalDocument,
  dismissDetectedLegalAlert,
  dismissLegalProposalAndDoc,
  downloadLegalImportTemplateExcel,
  exportAffectedFacilitiesExcel,
  getAutoCheckLegalEnabled,
  getLastLegalCheckAt,
  getLegalRegistryUrl,
  getStoredDetectedLegalAlerts,
  IMPORT_EXCEPTION_LABEL,
  importManualLegalProposal,
  isImportExceptionSpecies,
  LEGAL_ALERTS_EVENT,
  loadTT66OfficialAppendixProposal,
  reconcileLegalStatesInDb,
  recomputeLiveImpactForEntries,
  saveProposalDraftEntries,
  setAutoCheckLegalEnabled,
  setLegalRegistryUrl,
  type DetectedLegalAlert,
  type LegalChangeKind,
  type LegalDiffEntry
} from '../engines/legalUpdateEngine';
import { DateInputVN } from '../components/DateInputVN';
import { formatDateVN, formatDateTimeVN } from '../utils/formatters';

interface Props {
  onOpenFacility: (facilityId: string) => void;
  showToast: (msg: string) => void;
}

const CHANGE_BADGE: Record<LegalChangeKind, { label: string; cls: string }> = {
  UPGRADED: { label: 'Nâng bậc bảo vệ', cls: 'bg-red-100 text-red-800 border-red-300' },
  DOWNGRADED: { label: 'Hạ bậc bảo vệ', cls: 'bg-blue-100 text-blue-800 border-blue-300' },
  REMOVED: { label: 'Rút khỏi danh mục', cls: 'bg-slate-200 text-slate-700 border-slate-300' },
  ADDED: { label: 'Bổ sung mới', cls: 'bg-emerald-100 text-emerald-800 border-emerald-300' },
  TYPO_FIX: { label: 'Đính chính lỗi in tên KH', cls: 'bg-purple-100 text-purple-800 border-purple-300' },
  SCI_RENAMED: { label: 'Đổi tên khoa học cũ → mới', cls: 'bg-indigo-100 text-indigo-800 border-indigo-300' },
  PRIORITY_REMOVED: { label: 'Bỏ cờ Ưu tiên bảo vệ (Có → Không)', cls: 'bg-orange-100 text-orange-900 border-orange-300' },
  NORMALIZED_PRIORITY: { label: 'Chuẩn hóa X+IB → Ưu tiên bảo vệ', cls: 'bg-teal-100 text-teal-900 border-teal-300' },
  GENUS_UNCHANGED: { label: 'Khớp theo Giống — Giữ nguyên nhóm VN', cls: 'bg-amber-50 text-amber-900 border-amber-300' },
  GENUS_SUGGESTED: { label: 'Khớp theo Giống — Đề xuất mới (cần rà soát)', cls: 'bg-sky-50 text-sky-900 border-sky-300' },
  OLD_SCI_DUPLICATE: { label: 'Trùng tên khoa học cũ với bản ghi đã có', cls: 'bg-rose-50 text-rose-900 border-rose-300' },
  PRIORITY_UPDATED: { label: 'Chuẩn hóa cờ Ưu tiên / Tên KH cũ', cls: 'bg-cyan-100 text-cyan-900 border-cyan-300' },
  IMPORT_EXCEPTION_NOTE: { label: 'Lưu ý ngoại lệ NK CITES II', cls: 'bg-yellow-100 text-yellow-900 border-yellow-400' },
  TAXONOMIC_SPLIT_WARNING: { label: 'Cần kiểm tra tách loài', cls: 'bg-amber-100 text-amber-950 border-amber-400' },
  RENAMED: { label: 'Đổi tên tiếng Việt / Đồng nghĩa', cls: 'bg-amber-100 text-amber-900 border-amber-300' }
};

const STAT_CHIP_ORDER: Array<{ kind: LegalChangeKind; shortLabel: string }> = [
  { kind: 'UPGRADED', shortLabel: 'Nâng bậc bảo vệ' },
  { kind: 'DOWNGRADED', shortLabel: 'Hạ bậc bảo vệ' },
  { kind: 'REMOVED', shortLabel: 'Rút khỏi danh mục' },
  { kind: 'ADDED', shortLabel: 'Bổ sung mới' },
  { kind: 'TYPO_FIX', shortLabel: 'Đính chính lỗi in tên KH' },
  { kind: 'SCI_RENAMED', shortLabel: 'Đổi tên KH cũ → mới' },
  { kind: 'PRIORITY_REMOVED', shortLabel: 'Bỏ cờ Ưu tiên bảo vệ' },
  { kind: 'NORMALIZED_PRIORITY', shortLabel: 'Chuẩn hóa X+IB → Ưu tiên bảo vệ' },
  { kind: 'GENUS_SUGGESTED', shortLabel: 'Khớp theo Giống — Đề xuất mới (cần rà soát)' },
  { kind: 'OLD_SCI_DUPLICATE', shortLabel: 'Trùng tên khoa học cũ với bản ghi đã có' },
  { kind: 'PRIORITY_UPDATED', shortLabel: 'Chuẩn hóa nền TT 85' },
  { kind: 'IMPORT_EXCEPTION_NOTE', shortLabel: 'Lưu ý ngoại lệ NK CITES II' },
  { kind: 'TAXONOMIC_SPLIT_WARNING', shortLabel: 'Cần kiểm tra tách loài' },
  { kind: 'RENAMED', shortLabel: 'Đổi tên tiếng Việt' },
  { kind: 'GENUS_UNCHANGED', shortLabel: 'Khớp theo Giống (giữ nguyên nhóm)' }
];

const OFFICIAL_REGISTRY_DOC_CODES = new Set([
  '85/2025/TT-BNNMT',
  '66/2026/TT-BNNMT',
  'CITES-COP20',
  'CITES-COP20-2027'
]);

const isPeriodicSpeciesPlusCode = (code?: string) =>
  String(code || '').trim().toUpperCase().startsWith('CITES-SPECIESPLUS-');

const isOfficialRegistryDoc = (doc: LegalDocumentRecord) => {
  const codeUp = String(doc.code || '').trim().toUpperCase();
  if (OFFICIAL_REGISTRY_DOC_CODES.has(codeUp)) return true;
  if (Boolean(doc.source_url?.trim())) return true;
  return (
    doc.id === 'ldoc-85-2025' ||
    doc.id === 'ldoc-66-2026' ||
    doc.id === 'ldoc-cites-cop20' ||
    doc.id === 'ldoc-cites-cop20-2027'
  );
};

function pickChainMilestones(docs: LegalDocumentRecord[]): LegalDocumentRecord[] {
  const officialDocs = docs.filter((d) => !isPeriodicSpeciesPlusCode(d.code));
  const activeDoc = [...officialDocs]
    .filter((d) => d.status === 'ACTIVE')
    .sort((a, b) => (b.effective_date || '').localeCompare(a.effective_date || ''))[0];
  const upcomingDoc = [...officialDocs]
    .filter((d) => d.status === 'PENDING_EFFECTIVE' || d.status === 'READY_TO_APPLY')
    .sort((a, b) => (a.effective_date || '').localeCompare(b.effective_date || ''))[0];
  const out: LegalDocumentRecord[] = [];
  if (activeDoc) out.push(activeDoc);
  if (upcomingDoc && upcomingDoc.id !== activeDoc?.id) out.push(upcomingDoc);
  return out;
}

const DOC_STATUS_BADGE: Record<string, { label: string; cls: string }> = {
  ACTIVE: { label: 'Đang áp dụng', cls: 'bg-emerald-100 text-emerald-800 border-emerald-300' },
  APPLIED: { label: 'Đã áp dụng', cls: 'bg-emerald-100 text-emerald-800 border-emerald-300' },
  PENDING_EFFECTIVE: { label: 'Chờ hiệu lực', cls: 'bg-amber-100 text-amber-900 border-amber-300' },
  READY_TO_APPLY: { label: 'Sẵn sàng áp dụng', cls: 'bg-red-100 text-red-800 border-red-300' },
  SUPERSEDED: { label: 'Hết hiệu lực (Bị thay thế)', cls: 'bg-slate-200 text-slate-600 border-slate-300' }
};

export const LegalUpdateSubTab: React.FC<Props> = ({ onOpenFacility, showToast }) => {
  const confirm = useConfirm();
  const [confirmSkipState, setConfirmSkipState] = useState<ConfirmSkipState | null>(null);
  const [confirmAction, setConfirmAction] = useState<ConfirmActionState | null>(null);
  const [registryUrl, setRegistryUrl] = useState<string>(getLegalRegistryUrl);
  const [autoCheck, setAutoCheck] = useState<boolean>(getAutoCheckLegalEnabled);
  const [checking, setChecking] = useState(false);
  const [applying, setApplying] = useState(false);

  // Manual import state (clean empty defaults — no fictional future doc)
  const [manualOpen, setManualOpen] = useState(false);
  const [mCode, setMCode] = useState('');
  const [mDomain, setMDomain] = useState<LegalDomain>('VN_APPENDIX');
  const [mTitle, setMTitle] = useState('');
  const [mIssued, setMIssued] = useState(() => new Date().toISOString().slice(0, 10));
  const [mEffective, setMEffective] = useState(() => new Date().toISOString().slice(0, 10));
  const [mRelation, setMRelation] = useState<LegalRelationType>('REPLACES');
  const [mTargetCode, setMTargetCode] = useState('85/2025/TT-BNNMT');

  // Proposal diff review state
  const [selectedProposalId, setSelectedProposalId] = useState<string>('');
  const [kindFilter, setKindFilter] = useState<string>('');
  const [onlyAffected, setOnlyAffected] = useState(false);
  const [checkedIds, setCheckedIds] = useState<Record<string, boolean>>({});
  const [expandedImpactId, setExpandedImpactId] = useState<string | null>(null);
  const [showGlobalSpeciesPlus, setShowGlobalSpeciesPlus] = useState(false);
  const [showSourceConfig, setShowSourceConfig] = useState(false);
  const [detectedAlerts, setDetectedAlerts] = useState<DetectedLegalAlert[]>(() =>
    getStoredDetectedLegalAlerts(false)
  );

  React.useEffect(() => {
    // Reconcile any stuck already-ACTIVE 0-diff proposal (e.g. 85/2025/TT-BNNMT) immediately outside liveQuery
    void reconcileLegalStatesInDb();
    const syncAlerts = () => setDetectedAlerts(getStoredDetectedLegalAlerts(false));
    window.addEventListener(LEGAL_ALERTS_EVENT, syncAlerts);
    return () => window.removeEventListener(LEGAL_ALERTS_EVENT, syncAlerts);
  }, []);

  const data = useLiveQuery(async () => {
    const [docs, proposals, facilities, species, facilitySpecies, inventories] = await Promise.all([
      db.legal_documents.filter((d) => !d.is_deleted).toArray(),
      db.legal_update_proposals.filter((p) => !p.is_deleted).toArray(),
      db.facilities.filter((f) => !f.is_deleted).toArray(),
      db.species.filter((s) => !s.is_deleted).toArray(),
      db.facility_species.filter((fs) => !fs.is_deleted).toArray(),
      db.inventory.filter((i) => !i.is_deleted).toArray()
    ]);
    const activeDocCodes = new Set(
      docs.filter((d) => d.status === 'ACTIVE').map((d) => d.code.trim().toLowerCase())
    );
    const liveCtx = { facilities, species, facilitySpecies, inventories };
    const liveImpactByProposalId = new Map<
      string,
      { entries: LegalDiffEntry[]; affectedFacilitiesCount: number }
    >();

    const visibleProposals = proposals
      .filter((p) => {
        // Periodic CITES-SPECIESPLUS-* packages ONLY show while PENDING_REVIEW; once APPLIED/DISMISSED they hide from tab bar
        if (isPeriodicSpeciesPlusCode(p.doc_code) && p.status !== 'PENDING_REVIEW') return false;
        // Hide already-closed baseline 85/2025 package (or 0-diff already-ACTIVE doc package)
        if (p.id === 'lprop-85-2025-baseline' && p.status !== 'PENDING_REVIEW') return false;
        if (activeDocCodes.has(p.doc_code.trim().toLowerCase()) && p.status === 'PENDING_REVIEW') {
          try {
            const arr = JSON.parse(p.changes_json || '[]');
            if (!Array.isArray(arr) || arr.length === 0) return false;
          } catch {
            return false;
          }
        }
        return true;
      })
      .sort((a, b) => (b.updated_at || '').localeCompare(a.updated_at || ''))
      .map((p) => {
        try {
          const rawEntries: LegalDiffEntry[] = JSON.parse(p.changes_json || '[]');
          if (Array.isArray(rawEntries) && rawEntries.length > 0) {
            const live = recomputeLiveImpactForEntries(rawEntries, p.domain, liveCtx);
            liveImpactByProposalId.set(p.id, {
              entries: live.entries,
              affectedFacilitiesCount: live.affectedFacilitiesCount
            });
            return { ...p, affected_facilities_count: live.affectedFacilitiesCount };
          }
        } catch {
          // ignore
        }
        return p;
      });
    return {
      docs: [...docs].sort((a, b) => (a.effective_date || '').localeCompare(b.effective_date || '')),
      proposals: visibleProposals,
      liveImpactByProposalId
    };
  }, []);

  const activeProposal: LegalUpdateProposalRecord | undefined = useMemo(() => {
    if (!data?.proposals.length) return undefined;
    return (
      data.proposals.find((p) => p.id === selectedProposalId) ||
      data.proposals.find((p) => p.status === 'PENDING_REVIEW') ||
      data.proposals[0]
    );
  }, [data, selectedProposalId]);

  const isSpeciesPlusProposal = useMemo(
    () => Boolean(activeProposal?.doc_code?.toUpperCase().startsWith('CITES-SPECIESPLUS-')),
    [activeProposal?.doc_code]
  );

  const parsedEntries: LegalDiffEntry[] = useMemo(() => {
    if (!activeProposal) return [];
    const liveHit = data?.liveImpactByProposalId?.get(activeProposal.id);
    if (liveHit) return liveHit.entries;
    if (!activeProposal.changes_json) return [];
    try {
      const arr = JSON.parse(activeProposal.changes_json);
      return Array.isArray(arr) ? arr : [];
    } catch {
      return [];
    }
  }, [activeProposal, data?.liveImpactByProposalId]);

  const kindCounts = useMemo(() => {
    const map: Record<string, number> = {};
    for (const e of parsedEntries) {
      map[e.change_kind] = (map[e.change_kind] || 0) + 1;
    }
    return map;
  }, [parsedEntries]);

  const filteredEntries = useMemo(() => {
    return parsedEntries.filter((e) => {
      // Hide GENUS_UNCHANGED by default so the primary diff table stays crisp & focused; show when user selects it!
      if (!kindFilter && e.change_kind === 'GENUS_UNCHANGED') return false;
      if (kindFilter && e.change_kind !== kindFilter) return false;
      if (onlyAffected && e.affected_facilities_count === 0) return false;
      return true;
    });
  }, [parsedEntries, kindFilter, onlyAffected]);

  // For CITES-SPECIESPLUS-* proposals: main table shows ONLY species ALREADY in local db.species OR local classification_refs;
  // global species not in local catalog go to a collapsed section and are UNCHECKED by default!
  const isLocalEntry = (e: LegalDiffEntry) => Boolean(e.species_id || e.in_local_catalog);

  const mainTableEntries = useMemo(
    () => (isSpeciesPlusProposal ? filteredEntries.filter(isLocalEntry) : filteredEntries),
    [filteredEntries, isSpeciesPlusProposal]
  );

  const globalSpeciesPlusEntries = useMemo(
    () => (isSpeciesPlusProposal ? filteredEntries.filter((e) => !isLocalEntry(e)) : []),
    [filteredEntries, isSpeciesPlusProposal]
  );

  const isRowChecked = (entry: LegalDiffEntry) => {
    if (entry.id in checkedIds) return checkedIds[entry.id];
    if (entry.default_unchecked) return false;
    if (
      entry.change_kind === 'GENUS_SUGGESTED' ||
      entry.change_kind === 'OLD_SCI_DUPLICATE' ||
      entry.change_kind === 'TAXONOMIC_SPLIT_WARNING'
    ) {
      return false;
    }
    if (isSpeciesPlusProposal && !isLocalEntry(entry)) return false;
    return true;
  };

  const selectedEntries = useMemo(
    () => parsedEntries.filter((e) => isRowChecked(e)),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [parsedEntries, checkedIds, isSpeciesPlusProposal]
  );

  const handleCheckNow = async () => {
    setLegalRegistryUrl(registryUrl);
    setChecking(true);
    try {
      const res = await checkLegalRegistryUpdates(registryUrl);
      setDetectedAlerts(getStoredDetectedLegalAlerts(false));
      showToast(
        res.totalPendingProposals > 0 || res.newDetectedAlertsCount > 0
          ? `Đã quét ${res.checkedDocs} văn bản — ${res.totalPendingProposals} đề xuất chờ rà soát${res.newDetectedAlertsCount > 0 ? ` · ${res.newDetectedAlertsCount} cảnh báo mới từ GitHub Actions` : ''}!`
          : `Đã quét ${res.checkedDocs} văn bản pháp lý — Danh mục loài hiện tại đã khớp hoàn toàn!`
      );
    } catch (err: any) {
      showToast(err?.message || 'Không thể kiểm tra nguồn pháp lý');
    } finally {
      setChecking(false);
    }
  };

  const handleManualFileImport = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    if (!mCode.trim()) {
      showToast('Vui lòng nhập Số hiệu văn bản trước khi nạp file!');
      e.target.value = '';
      return;
    }
    try {
      const prop = await importManualLegalProposal(file, {
        code: mCode,
        domain: mDomain,
        title: mTitle || `Văn bản ${mCode}`,
        issued_date: mIssued,
        effective_date: mEffective,
        relation_type: mRelation,
        target_doc_code: mTargetCode
      });
      if (!prop) {
        showToast('File không có thay đổi nào so với Danh mục loài hiện tại.');
      } else {
        setSelectedProposalId(prop.id);
        setCheckedIds({});
        setManualOpen(false);
        showToast(`Đã tạo đề xuất cập nhật ${prop.doc_code}: ${prop.diff_summary}!`);
      }
    } catch (err: any) {
      showToast(`Lỗi đọc file Phụ lục: ${err?.message || 'Kiểm tra định dạng Excel/JSON'}`);
    } finally {
      e.target.value = '';
    }
  };

  const handleApplyProposal = () => {
    if (!activeProposal) return;
    const isZeroDiffPackage = parsedEntries.length === 0;
    if (!isZeroDiffPackage && selectedEntries.length === 0) {
      showToast('Vui lòng tích chọn ít nhất 1 loài để áp dụng!');
      return;
    }
    const todayISO = new Date().toISOString().slice(0, 10);
    const title = isZeroDiffPackage
      ? `Xác nhận chốt rà soát "${activeProposal.doc_code}"`
      : `Xác nhận áp dụng "${activeProposal.doc_code}" (${selectedEntries.length} loài)`;
    const message = isZeroDiffPackage
      ? `Xác nhận đã rà soát & chốt trạng thái áp dụng cho gói "${activeProposal.doc_code}" (0 biến động loài)?`
      : activeProposal.effective_date > todayISO
        ? `Văn bản ${activeProposal.doc_code} có hiệu lực từ ${formatDateVN(activeProposal.effective_date)}. Bạn có chắc muốn áp dụng trước thời hạn cho ${selectedEntries.length} loài đã chọn không?`
        : `Áp dụng ${selectedEntries.length} thay đổi loài từ văn bản ${activeProposal.doc_code} vào Danh mục loài gốc?`;
    const detail = isZeroDiffPackage
      ? 'Trạng thái gói sẽ chuyển sang Đã áp dụng.'
      : `Hệ thống sẽ TỰ ĐỘNG tải xuống 1 file sao lưu JSON đầy đủ trước khi ghi dữ liệu (ảnh hưởng trực tiếp ${activeProposal.affected_facilities_count} cơ sở đang nuôi).`;

    setConfirmAction({
      title,
      message,
      detail,
      confirmLabel: 'Xác nhận áp dụng',
      cancelLabel: 'Hủy',
      tone: 'primary',
      onConfirm: async () => {
        setApplying(true);
        try {
          const res = await applyLegalProposal(
            activeProposal,
            isZeroDiffPackage ? [] : selectedEntries,
            isZeroDiffPackage
          );
          showToast(
            res.backupFileName
              ? `Đã sao lưu (${res.backupFileName}) và áp dụng ${res.appliedCount} loài từ ${activeProposal.doc_code}${
                  res.syncedDrive ? ' · Đã đồng bộ Google Drive!' : '!'
                }`
              : `Đã chốt xác nhận rà soát văn bản ${activeProposal.doc_code}!`
          );
        } catch (err: any) {
          showToast(err?.message || 'Lỗi áp dụng cập nhật pháp lý');
        } finally {
          setApplying(false);
        }
      }
    });
  };

  const vnDocs = useMemo(
    () => pickChainMilestones((data?.docs || []).filter((d) => d.domain === 'VN_APPENDIX')),
    [data?.docs]
  );
  const citesDocs = useMemo(
    () => pickChainMilestones((data?.docs || []).filter((d) => d.domain === 'CITES_APPENDIX')),
    [data?.docs]
  );

  return (
    <div className="space-y-4">
      {/* 1. Online Auto-Check Config & Manual Import Toolbar */}
      <div className="bg-white rounded-xl border border-forest-200 p-4 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="font-semibold text-forest-900 text-sm flex items-center gap-1.5">
            <Scale className="w-4 h-4 text-forest-600" />
            Tự động rà soát &amp; Cập nhật Phụ lục Việt Nam / Phụ lục CITES
          </div>
          <div className="flex flex-wrap items-center gap-2 text-xs">
            <button
              type="button"
              onClick={downloadLegalImportTemplateExcel}
              className="h-8 px-3 rounded-lg border border-forest-300 bg-white hover:bg-forest-50 text-forest-800 font-medium inline-flex items-center gap-1.5"
            >
              <Download className="w-3.5 h-3.5" /> Tải file mẫu nhập Phụ lục mới
            </button>
            <button
              type="button"
              onClick={() => setManualOpen(!manualOpen)}
              className="h-8 px-3 rounded-lg border border-blue-300 bg-blue-50 hover:bg-blue-100 text-blue-900 font-medium inline-flex items-center gap-1.5"
            >
              <Upload className="w-3.5 h-3.5" /> Nhập Phụ lục mới (Excel / JSON)
            </button>
          </div>
        </div>

        <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
          <div className="flex flex-wrap items-center gap-3">
            <button
              type="button"
              disabled={checking}
              onClick={handleCheckNow}
              className="h-9 px-3.5 rounded-lg bg-forest-600 hover:bg-forest-700 disabled:bg-slate-400 text-white font-semibold inline-flex items-center gap-1.5"
            >
              <RefreshCw className={`w-4 h-4 ${checking ? 'animate-spin' : ''}`} />
              {checking ? 'Đang quét...' : 'Kiểm tra cập nhật ngay'}
            </button>
            <label className="inline-flex items-center gap-2 cursor-pointer text-slate-700">
              <input
                type="checkbox"
                checked={autoCheck}
                onChange={(e) => {
                  setAutoCheck(e.target.checked);
                  setAutoCheckLegalEnabled(e.target.checked);
                }}
                className="accent-[#2f7a47] w-4 h-4"
              />
              <span>Tự động kiểm tra 1 lần / 24 giờ</span>
            </label>
          </div>
          <div className="flex flex-wrap items-center gap-3 text-slate-600">
            <span>
              Kiểm tra gần nhất:{' '}
              <b>{getLastLegalCheckAt() ? formatDateTimeVN(getLastLegalCheckAt()) : 'Chưa kiểm tra'}</b>
            </span>
            <button
              type="button"
              onClick={() => setShowSourceConfig((prev) => !prev)}
              className="h-8 px-2.5 rounded-lg border border-slate-300 bg-slate-50 hover:bg-slate-100 text-slate-700 font-medium inline-flex items-center gap-1"
            >
              <Settings className="w-3.5 h-3.5" />
              Cấu hình nguồn dữ liệu
              {showSourceConfig ? <ChevronDown className="w-3.5 h-3.5" /> : <ChevronRight className="w-3.5 h-3.5" />}
            </button>
          </div>
        </div>

        {showSourceConfig && (
          <div className="p-2.5 rounded-lg bg-slate-50 border border-slate-200 flex flex-wrap items-center gap-2 text-xs">
            <input
              value={registryUrl}
              onChange={(e) => {
                const v = e.target.value;
                setRegistryUrl(v);
                if (v.trim()) setLegalRegistryUrl(v);
              }}
              onBlur={() => {
                const trimmed = registryUrl.trim();
                if (trimmed) {
                  setLegalRegistryUrl(trimmed);
                  setRegistryUrl(trimmed);
                }
              }}
              placeholder="URL nguồn kiểm tra pháp lý (VD: /data/legal_registry.json hoặc URL GitHub Raw/Pages)..."
              className="flex-1 min-w-[240px] h-8 rounded-lg border border-slate-300 bg-white px-2.5"
            />
            <button
              type="button"
              onClick={() => {
                const trimmed = registryUrl.trim();
                if (!trimmed) {
                  showToast('Vui lòng nhập URL nguồn pháp lý hợp lệ!');
                  return;
                }
                setLegalRegistryUrl(trimmed);
                setRegistryUrl(trimmed);
                showToast(`Đã lưu cố định URL nguồn pháp lý: ${trimmed}`);
              }}
              className="h-8 px-3 rounded-lg border border-forest-300 bg-white hover:bg-forest-50 text-forest-800 font-medium"
            >
              Lưu URL
            </button>
          </div>
        )}

        {/* Manual Offline Import Panel */}
        {manualOpen && (
          <div className="mt-2 p-3.5 rounded-xl bg-blue-50/60 border border-blue-200 space-y-3 text-xs">
            <div className="font-semibold text-blue-950">
              Nhập gói cập nhật Phụ lục thủ công (Excel `.xlsx` hoặc `.json` — dùng được hoàn toàn Offline)
            </div>
            <div className="grid sm:grid-cols-3 gap-2.5">
              <div>
                <label className="block text-slate-600 mb-1 font-medium">Số hiệu văn bản *</label>
                <input
                  value={mCode}
                  onChange={(e) => setMCode(e.target.value)}
                  placeholder="VD: 66/2026/TT-BNNMT"
                  className="w-full h-9 rounded-lg border border-slate-300 bg-white px-2.5"
                />
              </div>
              <div>
                <label className="block text-slate-600 mb-1 font-medium">Lĩnh vực phụ lục</label>
                <select
                  value={mDomain}
                  onChange={(e) => setMDomain(e.target.value as LegalDomain)}
                  className="w-full h-9 rounded-lg border border-slate-300 bg-white px-2"
                >
                  <option value="VN_APPENDIX">Phụ lục Việt Nam (IB / IIB / Ưu tiên)</option>
                  <option value="CITES_APPENDIX">Phụ lục CITES (I / II / III)</option>
                </select>
              </div>
              <div>
                <label className="block text-slate-600 mb-1 font-medium">Quan hệ văn bản</label>
                <select
                  value={mRelation}
                  onChange={(e) => setMRelation(e.target.value as LegalRelationType)}
                  className="w-full h-9 rounded-lg border border-slate-300 bg-white px-2"
                >
                  <option value="REPLACES">Thay thế văn bản cũ</option>
                  <option value="AMENDS">Sửa đổi, bổ sung</option>
                  <option value="BASE">Văn bản gốc</option>
                </select>
              </div>
              <div>
                <label className="block text-slate-600 mb-1 font-medium">Ngày ban hành</label>
                <DateInputVN value={mIssued} onChange={setMIssued} />
              </div>
              <div>
                <label className="block text-slate-600 mb-1 font-medium">Ngày hiệu lực</label>
                <DateInputVN value={mEffective} onChange={setMEffective} />
              </div>
              <div>
                <label className="block text-slate-600 mb-1 font-medium">Văn bản bị thay thế / sửa đổi</label>
                <input
                  value={mTargetCode}
                  onChange={(e) => setMTargetCode(e.target.value)}
                  placeholder="VD: 85/2025/TT-BNNMT"
                  className="w-full h-9 rounded-lg border border-slate-300 bg-white px-2.5"
                />
              </div>
              <div className="sm:col-span-2">
                <label className="block text-slate-600 mb-1 font-medium">Trích yếu / Tên văn bản</label>
                <input
                  value={mTitle}
                  onChange={(e) => setMTitle(e.target.value)}
                  placeholder="Tên đầy đủ của Thông tư / Phụ lục..."
                  className="w-full h-9 rounded-lg border border-slate-300 bg-white px-2.5"
                />
              </div>
              <div className="flex items-end">
                <label className="w-full h-9 px-3 rounded-lg bg-blue-600 hover:bg-blue-700 text-white font-semibold inline-flex items-center justify-center gap-1.5 cursor-pointer">
                  <Upload className="w-4 h-4" /> Chọn file Excel / JSON
                  <input type="file" accept=".xlsx,.xls,.json" onChange={handleManualFileImport} className="hidden" />
                </label>
              </div>
            </div>
          </div>
        )}
      </div>

      {/* 1.5. GitHub Actions Auto-Detected Alerts Card */}
      {detectedAlerts.length > 0 && (
        <div className="bg-amber-50 rounded-xl border border-amber-300 p-4 space-y-2.5 text-xs">
          <div className="font-semibold text-amber-950 flex items-center gap-1.5 text-sm">
            <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0" />
            Cảnh báo văn bản mới phát hiện tự động từ GitHub Actions ({detectedAlerts.length})
          </div>
          <div className="space-y-2">
            {detectedAlerts.map((alert) => (
              <div
                key={alert.id}
                className="p-3 rounded-lg bg-white border border-amber-200 flex flex-wrap items-start justify-between gap-3"
              >
                <div className="space-y-0.5 flex-1 min-w-[220px]">
                  <div className="font-semibold text-slate-900">
                    {alert.doc_code && (
                      <span className="font-mono text-amber-900 bg-amber-100 px-1.5 py-0.5 rounded mr-1.5">
                        {alert.doc_code}
                      </span>
                    )}
                    {alert.title}
                  </div>
                  <div className="text-[11px] text-slate-500">
                    {alert.source_name && <span>Nguồn: <b>{alert.source_name}</b> · </span>}
                    {alert.published_date && <span>Ngày công bố: <b>{formatDateVN(alert.published_date)}</b> · </span>}
                    {alert.detected_at && <span>Phát hiện lúc: {formatDateTimeVN(alert.detected_at)}</span>}
                  </div>
                  {alert.summary && <p className="text-slate-600 mt-1">{alert.summary}</p>}
                </div>
                <div className="flex flex-wrap items-center gap-1.5 shrink-0">
                  {alert.source_url && (
                    <a
                      href={alert.source_url}
                      target="_blank"
                      rel="noopener noreferrer"
                      className="h-8 px-2.5 rounded-lg border border-forest-300 bg-white hover:bg-forest-50 text-forest-800 font-medium inline-flex items-center gap-1"
                    >
                      <ExternalLink className="w-3.5 h-3.5" /> Mở văn bản gốc
                    </a>
                  )}
                  <button
                    type="button"
                    onClick={() => {
                      if (alert.doc_code) setMCode(alert.doc_code);
                      setMTitle(alert.title);
                      if (alert.domain) setMDomain(alert.domain);
                      setManualOpen(true);
                      showToast('Đã điền sẵn thông tin văn bản vào khung Nhập thủ công phía trên!');
                    }}
                    className="h-8 px-2.5 rounded-lg bg-blue-600 hover:bg-blue-700 text-white font-medium inline-flex items-center gap-1"
                  >
                    <Upload className="w-3.5 h-3.5" /> Tạo gói nhập thủ công
                  </button>
                  <button
                    type="button"
                    onClick={() =>
                      setConfirmSkipState({
                        itemLabel: `Cảnh báo văn bản "${alert.title || alert.id}"`,
                        warningDetail:
                          'Cảnh báo này sẽ được đánh dấu đã xem/bỏ qua và không hiển thị lại trên banner đầu trang.',
                        onConfirm: () => {
                          dismissDetectedLegalAlert(alert.id);
                          setDetectedAlerts(getStoredDetectedLegalAlerts(false));
                          showToast('Đã đánh dấu Đã xem / Bỏ qua cảnh báo.');
                        }
                      })
                    }
                    className="h-8 px-2.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-slate-600 font-medium"
                  >
                    Đã xem / Bỏ qua
                  </button>
                </div>
              </div>
            ))}
          </div>
        </div>
      )}

      {/* 2. Legal Document Chain Diagram (VN & CITES) */}
      <div className="grid lg:grid-cols-2 gap-4">
        {[
          { title: 'Chuỗi văn bản Phụ lục Việt Nam', docs: vnDocs },
          { title: 'Chuỗi văn bản Phụ lục CITES', docs: citesDocs }
        ].map((group) => (
          <div key={group.title} className="bg-white rounded-xl border border-forest-200 p-4 space-y-2.5">
            <div className="font-semibold text-forest-900 text-xs uppercase tracking-wide">{group.title}</div>
            <div className="flex flex-wrap items-center gap-2">
              {group.docs.map((doc, idx) => {
                const st = DOC_STATUS_BADGE[doc.status] || DOC_STATUS_BADGE.ACTIVE;
                return (
                  <React.Fragment key={doc.id}>
                    {idx > 0 && <ArrowRight className="w-4 h-4 text-slate-400 shrink-0" />}
                    <div className="p-2.5 rounded-lg border border-forest-200 bg-forest-50/40 text-xs min-w-[200px] flex-1">
                      <div className="flex items-center justify-between gap-1.5">
                        <span className="font-bold text-forest-950">{doc.code}</span>
                        <div className="flex items-center gap-1">
                          <span className={`text-[10px] font-semibold px-1.5 py-0.5 rounded border ${st.cls}`}>
                            {st.label}
                          </span>
                          {!isOfficialRegistryDoc(doc) &&
                            (doc.status === 'PENDING_EFFECTIVE' || doc.status === 'READY_TO_APPLY') && (
                              <button
                                type="button"
                                onClick={async () => {
                                  if (!(await confirm(`Xóa văn bản chờ hiệu lực "${doc.code}"?`))) return;
                                  await deletePendingLegalDocument(doc.id);
                                  showToast(`Đã xóa văn bản "${doc.code}"!`);
                                }}
                                className="w-6 h-6 grid place-items-center rounded hover:bg-red-50 text-red-600"
                                title={`Xóa văn bản thủ công ${doc.code}`}
                              >
                                <Trash2 className="w-3.5 h-3.5" />
                              </button>
                            )}
                        </div>
                      </div>
                      <div className="text-[11px] text-slate-600 mt-1 line-clamp-2">{doc.title}</div>
                      {doc.policy_changes && (
                        <div className="text-[10px] text-forest-800 bg-white/80 border border-forest-100 rounded px-1.5 py-1 mt-1 leading-snug">
                          {doc.policy_changes}
                        </div>
                      )}
                      <div className="text-[10px] text-slate-500 mt-1">
                        BH: {formatDateVN(doc.issued_date)} · HL: <b>{formatDateVN(doc.effective_date)}</b>
                        {doc.target_doc_code && (
                          <span className="ml-1">
                            ({doc.relation_type === 'REPLACES' ? 'Thay thế' : 'Sửa đổi'} {doc.target_doc_code})
                          </span>
                        )}
                      </div>
                    </div>
                  </React.Fragment>
                );
              })}
            </div>
          </div>
        ))}
      </div>

      {/* 3. Proposals Selector + 2-Column Diff Table + Impact Scan */}
      <div className="bg-white rounded-xl border border-forest-200 overflow-hidden">
        <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex flex-wrap items-center justify-between gap-2">
          <div className="font-semibold text-forest-900 text-sm">
            Gói đề xuất cập nhật &amp; Đối chiếu tác động cơ sở nuôi ({data?.proposals.length || 0})
          </div>
          {data && data.proposals.length > 0 && (
            <div className="flex flex-wrap gap-1.5">
              {data.proposals.map((p) => (
                <button
                  key={p.id}
                  type="button"
                  onClick={() => {
                    setSelectedProposalId(p.id);
                    setCheckedIds({});
                  }}
                  className={`h-8 px-2.5 rounded-lg text-xs font-medium border transition ${
                    activeProposal?.id === p.id
                      ? 'bg-forest-700 text-white border-forest-700'
                      : 'bg-white text-forest-900 border-forest-300 hover:bg-forest-50'
                  }`}
                >
                  {p.doc_code} ({p.status === 'APPLIED' ? 'Đã áp dụng' : p.status === 'DISMISSED' ? 'Đã bỏ qua' : 'Chờ duyệt'})
                </button>
              ))}
            </div>
          )}
        </div>

        {!activeProposal ? (
          <div className="p-8 text-center text-sm text-slate-500 space-y-2">
            <p>Chưa có gói đề xuất cập nhật nào. Bấm <b>"Kiểm tra cập nhật ngay"</b> để quét từ <code>legal_registry.json</code> hoặc nhập file Excel/JSON thủ công.</p>
          </div>
        ) : (
          <div className="p-4 space-y-3">
            {/* Proposal Header & Action Buttons */}
            <div className="p-3 rounded-lg bg-forest-50/70 border border-forest-200 flex flex-wrap items-center justify-between gap-3 text-xs">
              <div className="space-y-0.5">
                <div className="font-bold text-forest-950 text-sm">
                  {activeProposal.doc_code} — {activeProposal.title || activeProposal.domain}
                </div>
                <div className="text-slate-600">
                  Hiệu lực: <b>{formatDateVN(activeProposal.effective_date)}</b> · Tóm tắt:{' '}
                  <b>{activeProposal.diff_summary}</b> · Cơ sở đang nuôi bị ảnh hưởng:{' '}
                  <b className={activeProposal.affected_facilities_count > 0 ? 'text-red-700' : 'text-forest-800'}>
                    {activeProposal.affected_facilities_count} cơ sở
                  </b>
                </div>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={async () => {
                    const cnt = await exportAffectedFacilitiesExcel(activeProposal, parsedEntries);
                    showToast(
                      cnt > 0
                        ? `Đã xuất danh sách ${cnt} lượt cơ sở bị ảnh hưởng ra file Excel (.xlsx)!`
                        : 'Hiện không có cơ sở đang nuôi nào có tồn kho > 0 bị ảnh hưởng bởi gói cập nhật này.'
                    );
                  }}
                  className="h-9 px-3 rounded-lg border border-forest-300 bg-white hover:bg-forest-50 text-forest-800 font-medium inline-flex items-center gap-1.5"
                >
                  <FileSpreadsheet className="w-4 h-4" /> Xuất danh sách cơ sở bị ảnh hưởng (.xlsx)
                </button>
                {activeProposal.status !== 'APPLIED' && (
                  <>
                    <button
                      type="button"
                      disabled={applying}
                      onClick={handleApplyProposal}
                      className="h-9 px-3.5 rounded-lg bg-forest-600 hover:bg-forest-700 disabled:bg-slate-400 text-white font-semibold border-2 border-red-600 ring-1 ring-red-500/40 inline-flex items-center gap-1.5"
                    >
                      <CheckCircle2 className="w-4 h-4" />
                      {applying
                        ? 'Đang sao lưu & áp dụng...'
                        : parsedEntries.length === 0
                          ? 'Xác nhận áp dụng / Đã rà soát'
                          : `Đồng ý áp dụng (${selectedEntries.length})`}
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        setConfirmSkipState({
                          itemLabel: `Gói đề xuất cập nhật pháp lý "${activeProposal.doc_code}"`,
                          warningDetail:
                            'Gói đề xuất này sẽ được đánh dấu Bỏ qua và các thay đổi loài trong gói sẽ KHÔNG được áp dụng vào hệ thống.',
                          onConfirm: async () => {
                            await dismissLegalProposalAndDoc({
                              proposalId: activeProposal.id,
                              docCode: activeProposal.doc_code
                            });
                            showToast(`Đã bỏ qua đề xuất ${activeProposal.doc_code} (sẽ đồng bộ lên Google Drive).`);
                          }
                        })
                      }
                      className="h-9 px-2.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-slate-600 inline-flex items-center gap-1"
                    >
                      <XCircle className="w-4 h-4" /> Bỏ qua
                    </button>
                  </>
                )}
              </div>
            </div>

            {/* Policy-level changes summary & Quick Upload Official Appendix I */}
            {(activeProposal.policy_changes || parsedEntries.length === 0 || activeProposal.doc_code === '66/2026/TT-BNNMT') && (
              <div className="p-3 rounded-lg bg-sky-50/70 border border-sky-200 text-xs flex flex-wrap items-center justify-between gap-3">
                <div className="space-y-1 flex-1 min-w-[240px]">
                  <div className="font-semibold text-sky-950">Tóm tắt thay đổi cấp văn bản ({activeProposal.doc_code}):</div>
                  <p className="text-slate-700 leading-relaxed">
                    {activeProposal.policy_changes || 'Chưa có danh sách loài chi tiết — vui lòng nạp Phụ lục chính thức (.xlsx/.json) để tự động đối chiếu từng loài.'}
                  </p>
                </div>
                {activeProposal.status !== 'APPLIED' && (
                  <div className="flex flex-wrap items-center gap-2 shrink-0">
                    {activeProposal.doc_code === '66/2026/TT-BNNMT' && (
                      <button
                        type="button"
                        onClick={async () => {
                          try {
                            const prop = await loadTT66OfficialAppendixProposal();
                            setSelectedProposalId(prop.id);
                            setCheckedIds({});
                            setKindFilter('');
                            showToast(`Đã quét lại toàn bộ 241 mục TT 66/2026: ${prop.diff_summary}!`);
                          } catch (err: any) {
                            showToast(err?.message || 'Không thể tải file tt66_2026_animals.json');
                          }
                        }}
                        className="h-9 px-3 rounded-lg bg-emerald-700 hover:bg-emerald-800 text-white font-semibold inline-flex items-center gap-1.5"
                      >
                        <RefreshCw className="w-3.5 h-3.5" /> Đối chiếu sẵn 241 mục TT 66/2026
                      </button>
                    )}
                    <label className="h-9 px-3.5 rounded-lg bg-blue-600 hover:bg-blue-700 text-white font-semibold inline-flex items-center gap-1.5 cursor-pointer">
                      <Upload className="w-4 h-4" /> Nạp lại file cho gói này
                      <input
                        type="file"
                        accept=".xlsx,.xls,.json"
                        className="hidden"
                        onChange={async (e) => {
                          const file = e.target.files?.[0];
                          if (!file) return;
                          try {
                            const prop = await importManualLegalProposal(file, {
                              code: activeProposal.doc_code,
                              domain: activeProposal.domain,
                              title: activeProposal.title || activeProposal.doc_code,
                              issued_date: activeProposal.issued_date || new Date().toISOString().slice(0, 10),
                              effective_date: activeProposal.effective_date,
                              relation_type: activeProposal.relation_type || 'REPLACES',
                              target_doc_code: activeProposal.target_doc_code
                            });
                            if (prop) {
                              setSelectedProposalId(prop.id);
                              setCheckedIds({});
                              showToast(`Đã đối chiếu xong Phụ lục ${prop.doc_code}: ${prop.diff_summary}!`);
                            } else {
                              showToast('File không có thay đổi nào so với Danh mục loài hiện hành.');
                            }
                          } catch (err: any) {
                            showToast(`Lỗi đọc file Phụ lục: ${err?.message || 'Kiểm tra lại định dạng'}`);
                          } finally {
                            e.target.value = '';
                          }
                        }}
                      />
                    </label>
                  </div>
                )}
              </div>
            )}

            {/* 10-Category Clickable Summary Stats Bar (synced with dropdown filter) */}
            {parsedEntries.length > 0 && (
              <div className="flex flex-wrap items-center gap-1.5 text-[11px] bg-slate-50 border border-slate-200 rounded-lg p-2">
                <button
                  type="button"
                  onClick={() => setKindFilter('')}
                  className={`px-2 py-1 rounded-md border font-semibold transition ${
                    kindFilter === ''
                      ? 'bg-forest-700 text-white border-forest-700'
                      : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-100'
                  }`}
                >
                  Biến động chính ({parsedEntries.filter((e) => e.change_kind !== 'GENUS_UNCHANGED').length})
                </button>
                {STAT_CHIP_ORDER.filter((c) => (kindCounts[c.kind] || 0) > 0).map((chip) => {
                  const cnt = kindCounts[chip.kind] || 0;
                  const active = kindFilter === chip.kind;
                  const b = CHANGE_BADGE[chip.kind];
                  const chipLabel =
                    activeProposal.domain === 'CITES_APPENDIX' && chip.kind === 'UPGRADED'
                      ? 'Bổ sung / Nâng bậc CITES'
                      : chip.shortLabel;
                  return (
                    <button
                      key={chip.kind}
                      type="button"
                      onClick={() => setKindFilter(active ? '' : chip.kind)}
                      className={`px-2 py-1 rounded-md border font-semibold transition ${
                        active ? 'ring-2 ring-forest-600 ' + b.cls : b.cls + ' opacity-90 hover:opacity-100'
                      }`}
                    >
                      {chipLabel}: <b>{cnt}</b>
                    </button>
                  );
                })}
                {typeof activeProposal.total_scanned_count === 'number' && activeProposal.total_scanned_count > 0 && (
                  <span className="px-2 py-1 rounded-md border border-slate-300 bg-white text-slate-700">
                    Tổng loài đã quét: <b>{activeProposal.total_scanned_count}</b>
                  </span>
                )}
                {typeof activeProposal.exact_unchanged_count === 'number' && activeProposal.exact_unchanged_count > 0 && (
                  <span className="px-2 py-1 rounded-md border border-slate-200 bg-white text-slate-500">
                    Khớp đích danh giữ nguyên: <b>{activeProposal.exact_unchanged_count}</b>
                  </span>
                )}
              </div>
            )}

            {/* Diff Filters + Add Row */}
            <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
              <div className="flex flex-wrap items-center gap-2">
                <select
                  value={kindFilter}
                  onChange={(e) => setKindFilter(e.target.value)}
                  className="h-8 rounded-lg border border-slate-300 px-2.5 bg-white"
                >
                  <option value="">Biến động chính ({parsedEntries.filter((e) => e.change_kind !== 'GENUS_UNCHANGED').length})</option>
                  {STAT_CHIP_ORDER.map((c) => (
                    <option key={c.kind} value={c.kind}>
                      {activeProposal.domain === 'CITES_APPENDIX' && c.kind === 'UPGRADED'
                        ? 'Bổ sung / Nâng bậc CITES'
                        : c.shortLabel}{' '}
                      ({kindCounts[c.kind] || 0})
                    </option>
                  ))}
                </select>
                <label className="inline-flex items-center gap-1.5 cursor-pointer font-medium text-slate-700">
                  <input
                    type="checkbox"
                    checked={onlyAffected}
                    onChange={(e) => setOnlyAffected(e.target.checked)}
                    className="accent-[#2f7a47] w-4 h-4"
                  />
                  Chỉ hiện loài có cơ sở đang nuôi bị ảnh hưởng
                </label>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                {activeProposal.status !== 'APPLIED' && (
                  <button
                    type="button"
                    onClick={async () => {
                      const newEntry: LegalDiffEntry = {
                        id: `manual-${Date.now()}`,
                        scientific_name: '',
                        normalized_scientific_name: `manual-${Date.now()}`,
                        vietnamese_name_old: '—',
                        vietnamese_name_new: '',
                        vn_group_old: '—',
                        vn_group_new: activeProposal.domain === 'VN_APPENDIX' ? 'IIB' : '—',
                        cites_old: '—',
                        cites_new: activeProposal.domain === 'CITES_APPENDIX' ? 'II' : 'Không',
                        change_kind: 'ADDED',
                        note: '',
                        affected_facilities_count: 0,
                        total_individuals: 0,
                        affected_facilities: []
                      };
                      await saveProposalDraftEntries(activeProposal.id, [...parsedEntries, newEntry]);
                      showToast('Đã thêm 1 dòng thay đổi nháp — chỉnh sửa trực tiếp trong bảng bên dưới.');
                    }}
                    className="h-7 px-2.5 rounded-lg bg-forest-600 hover:bg-forest-700 text-white font-medium inline-flex items-center gap-1"
                  >
                    <Plus className="w-3.5 h-3.5" /> Thêm dòng thay đổi
                  </button>
                )}
                <button
                  type="button"
                  onClick={() => {
                    const next: Record<string, boolean> = {};
                    parsedEntries.forEach((e) => {
                      const blocked = e.default_unchecked || e.change_kind === 'TAXONOMIC_SPLIT_WARNING';
                      next[e.id] = blocked ? false : isSpeciesPlusProposal ? isLocalEntry(e) : true;
                    });
                    setCheckedIds(next);
                  }}
                  className="text-forest-700 hover:underline font-medium"
                >
                  {isSpeciesPlusProposal ? 'Chọn tất cả loài địa phương' : 'Chọn tất cả'}
                </button>
                <span className="text-slate-300">|</span>
                <button
                  type="button"
                  onClick={() => {
                    const next: Record<string, boolean> = {};
                    parsedEntries.forEach((e) => (next[e.id] = false));
                    setCheckedIds(next);
                  }}
                  className="text-slate-600 hover:underline"
                >
                  Bỏ chọn tất cả
                </button>
              </div>
            </div>

            {/* 2-Column Interactive Editable Diff Table (Hiện tại vs Đề xuất mới) */}
            <div className="overflow-x-auto scroll-thin border border-forest-200 rounded-lg">
              <table className="min-w-full text-xs">
                <thead>
                  <tr className="bg-forest-50 border-b border-forest-200 text-forest-900">
                    <th className="px-2 py-2 text-center w-10">Chọn</th>
                    <th className="px-2.5 py-2 text-center min-w-[210px]">Loài &amp; Tên khoa học (sửa trực tiếp)</th>
                    <th className="px-2 py-2 text-center w-28">Biến động</th>
                    <th className="px-2.5 py-2 text-center w-28">Hiện tại</th>
                    <th className="px-2.5 py-2 text-center min-w-[200px]">Đề xuất mới ({activeProposal.doc_code})</th>
                    <th className="px-2.5 py-2 text-center w-36">Tác động cơ sở</th>
                    {activeProposal.status !== 'APPLIED' && <th className="px-2 py-2 text-center w-10">Xóa</th>}
                  </tr>
                </thead>
                <tbody>
                  {mainTableEntries.map((entry) => {
                    const badge = CHANGE_BADGE[entry.change_kind] || CHANGE_BADGE.PRIORITY_UPDATED;
                    const isExpanded = expandedImpactId === entry.id;
                    const canEdit = activeProposal.status !== 'APPLIED';
                    const effPriNew =
                      entry.vn_priority_new !== undefined
                        ? Boolean(entry.vn_priority_new)
                        : entry.vn_group_new === 'Ưu tiên bảo vệ';
                    const patchEntry = async (patch: Partial<LegalDiffEntry>) => {
                      const next = parsedEntries.map((x) => (x.id === entry.id ? { ...x, ...patch } : x));
                      await saveProposalDraftEntries(activeProposal.id, next);
                    };

                    return (
                      <React.Fragment key={entry.id}>
                        <tr className="border-b border-forest-100 hover:bg-forest-50/40">
                          <td className="px-2 py-2 text-center">
                            <input
                              type="checkbox"
                              checked={isRowChecked(entry)}
                              onChange={(e) =>
                                setCheckedIds((prev) => ({ ...prev, [entry.id]: e.target.checked }))
                              }
                              className="accent-[#2f7a47] w-4 h-4"
                            />
                          </td>
                          <td className="px-2.5 py-1.5 space-y-1">
                            {canEdit ? (
                              <>
                                <input
                                  value={entry.vietnamese_name_new}
                                  onChange={(e) => void patchEntry({ vietnamese_name_new: e.target.value })}
                                  placeholder="Chưa có tên tiếng Việt..."
                                  className="w-full h-7 px-1.5 rounded border border-slate-200 focus:border-forest-400 font-semibold text-forest-950 outline-none placeholder:italic placeholder:font-normal placeholder:text-slate-400"
                                />
                                <input
                                  value={entry.scientific_name}
                                  onChange={(e) => void patchEntry({ scientific_name: e.target.value })}
                                  placeholder="Tên khoa học..."
                                  className="w-full h-7 px-1.5 rounded border border-slate-200 focus:border-forest-400 italic text-slate-700 outline-none"
                                />
                                {entry.scientific_name_old && (
                                  <div className="text-[10px] text-blue-700 italic">
                                    Tên KH cũ: {entry.scientific_name_old} → <b>{entry.scientific_name}</b>
                                  </div>
                                )}
                                {entry.match_badge_label && (
                                  <div
                                    className={`inline-block text-[10px] font-semibold px-1.5 py-0.5 rounded border ${
                                      entry.match_tier === 'genus_rule'
                                        ? 'bg-amber-50 text-amber-900 border-amber-300'
                                        : entry.match_tier === 'species_old_name'
                                          ? 'bg-blue-50 text-blue-900 border-blue-300'
                                          : 'bg-slate-100 text-slate-700 border-slate-300'
                                    }`}
                                  >
                                    {entry.match_badge_label}
                                  </div>
                                )}
                                {entry.genus_rule_source && (
                                  <div className="text-[10px] text-amber-800">Nhóm loài gốc: {entry.genus_rule_source}</div>
                                )}
                                {isImportExceptionSpecies(entry.scientific_name, entry.has_import_exception) && (
                                  <div className="text-[10px] font-medium text-amber-900 bg-amber-50 border border-amber-200 rounded px-1.5 py-0.5">
                                    ⚠️ {entry.import_exception_note || IMPORT_EXCEPTION_LABEL}
                                  </div>
                                )}
                                <input
                                  value={entry.note}
                                  onChange={(e) => void patchEntry({ note: e.target.value })}
                                  placeholder="Ghi chú thay đổi..."
                                  className="w-full h-7 px-1.5 rounded border border-slate-200 focus:border-forest-400 text-[11px] text-slate-600 outline-none"
                                />
                              </>
                            ) : (
                              <>
                                {entry.vietnamese_name_new?.trim() ? (
                                  <div className="font-semibold text-forest-950">{entry.vietnamese_name_new}</div>
                                ) : (
                                  <div className="italic text-slate-400">Chưa có tên tiếng Việt</div>
                                )}
                                <div className="italic text-slate-500">{entry.scientific_name}</div>
                                {entry.note && <div className="text-[11px] text-slate-600 mt-0.5">{entry.note}</div>}
                              </>
                            )}
                          </td>
                          <td className="px-2 py-2 text-center whitespace-nowrap">
                            <span className={`px-2 py-0.5 rounded border font-semibold text-[11px] ${badge.cls}`}>
                              {activeProposal.domain === 'CITES_APPENDIX' && entry.change_kind === 'UPGRADED'
                                ? 'Bổ sung / Nâng bậc CITES'
                                : badge.label}
                            </span>
                          </td>
                          <td className="px-2.5 py-2 text-center">
                            <div className="text-[11px] text-slate-700">VN: <b>{entry.vn_group_old || 'Không thuộc nhóm VN'}</b></div>
                            <div className="text-[11px] text-slate-600">
                              Ưu tiên: <b className={entry.vn_priority_old ? 'text-amber-700' : 'text-slate-500'}>{entry.vn_priority_old ? 'Có' : 'Không'}</b>
                            </div>
                            <div className="text-[10px] text-slate-500">CITES: {entry.cites_old}</div>
                            {entry.vietnamese_name_old && entry.vietnamese_name_old !== '—' && entry.vietnamese_name_old !== entry.vietnamese_name_new && (
                              <div className="text-[10px] text-slate-400">Tên cũ: {entry.vietnamese_name_old}</div>
                            )}
                          </td>
                          <td className="px-2.5 py-1.5">
                            {canEdit ? (
                              <div className="grid grid-cols-3 gap-1">
                                <div>
                                  <label className="block text-[10px] text-slate-500 mb-0.5">Nhóm VN</label>
                                  <select
                                    value={entry.vn_group_new ?? ''}
                                    onChange={(e) => {
                                      const nextG = e.target.value;
                                      void patchEntry({
                                        vn_group_new: nextG,
                                        vn_priority_new: nextG === 'Ưu tiên bảo vệ'
                                      });
                                    }}
                                    className="w-full h-7 rounded border border-slate-300 bg-white px-1 text-[11px] font-semibold text-forest-900"
                                  >
                                    <option value="">Không thuộc VN</option>
                                    <option value="—">— (Giữ nguyên)</option>
                                    <option value="Ưu tiên bảo vệ">Ưu tiên bảo vệ</option>
                                    <option value="IB">IB</option>
                                    <option value="IIB">IIB</option>
                                    <option value="Thông thường">Thông thường</option>
                                  </select>
                                </div>
                                <div>
                                  <label className="block text-[10px] text-slate-500 mb-0.5">Ưu tiên BV</label>
                                  <select
                                    disabled={activeProposal.domain === 'CITES_APPENDIX'}
                                    value={effPriNew ? 'yes' : 'no'}
                                    onChange={(e) => void patchEntry({ vn_priority_new: e.target.value === 'yes' })}
                                    className="w-full h-7 rounded border border-slate-300 bg-white disabled:bg-slate-100 px-1 text-[11px] font-semibold text-amber-800"
                                  >
                                    <option value="yes">Có</option>
                                    <option value="no">Không</option>
                                  </select>
                                </div>
                                <div>
                                  <label className="block text-[10px] text-slate-500 mb-0.5">CITES</label>
                                  <select
                                    disabled={activeProposal.domain === 'VN_APPENDIX'}
                                    value={activeProposal.domain === 'VN_APPENDIX' ? '—' : entry.cites_new || 'Không'}
                                    onChange={(e) => void patchEntry({ cites_new: e.target.value })}
                                    className="w-full h-7 rounded border border-slate-300 bg-white disabled:bg-slate-100 disabled:text-slate-400 px-1 text-[11px] font-semibold text-forest-900"
                                    title={activeProposal.domain === 'VN_APPENDIX' ? 'Nhánh Việt Nam không tác động cột Phụ lục CITES' : undefined}
                                  >
                                    <option value="—">—</option>
                                    <option value="I">I</option>
                                    <option value="II">II</option>
                                    <option value="III">III</option>
                                    <option value="Không">Không</option>
                                  </select>
                                </div>
                              </div>
                            ) : (
                              <div className="text-center">
                                <div className="font-bold text-forest-900">VN: {entry.vn_group_new || 'Không thuộc nhóm VN'}</div>
                                <div className="text-[11px] font-semibold text-amber-800">Ưu tiên: {effPriNew ? 'Có' : 'Không'}</div>
                                <div className="text-[10px] text-slate-500">CITES: {entry.cites_new}</div>
                              </div>
                            )}
                          </td>
                          <td className="px-2.5 py-2 text-center">
                            {entry.affected_facilities_count > 0 ? (
                              <button
                                type="button"
                                onClick={() => setExpandedImpactId(isExpanded ? null : entry.id)}
                                className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-red-50 hover:bg-red-100 border border-red-200 text-red-800 font-semibold"
                              >
                                <AlertTriangle className="w-3.5 h-3.5" />
                                {entry.affected_facilities_count} cơ sở ({entry.total_individuals})
                              </button>
                            ) : (
                              <span className="text-slate-400">Không có tồn kho</span>
                            )}
                          </td>
                          {canEdit && (
                            <td className="px-2 py-2 text-center">
                              <button
                                type="button"
                                onClick={async () => {
                                  if (!(await confirm(`Xác nhận xóa dòng thay đổi "${entry.vietnamese_name_new || entry.vietnamese_name_old || entry.scientific_name}" khỏi bản nháp?`))) return;
                                  const next = parsedEntries.filter((x) => x.id !== entry.id);
                                  await saveProposalDraftEntries(activeProposal.id, next);
                                }}
                                className="w-7 h-7 inline-grid place-items-center rounded hover:bg-red-50 text-red-600"
                                title="Xóa dòng thay đổi này khỏi bản nháp"
                              >
                                <Trash2 className="w-3.5 h-3.5" />
                              </button>
                            </td>
                          )}
                        </tr>
                        {isExpanded && entry.affected_facilities.length > 0 && (
                          <tr className="bg-amber-50/60 border-b border-forest-100">
                            <td colSpan={canEdit ? 7 : 6} className="px-4 py-2.5">
                              <div className="font-semibold text-amber-950 mb-1.5">
                                Danh sách cơ sở đang nuôi bị ảnh hưởng ({entry.affected_facilities.length}):
                              </div>
                              <div className="space-y-1.5">
                                {entry.affected_facilities.map((af) => (
                                  <div
                                    key={af.facility_id}
                                    className="flex flex-wrap items-center justify-between gap-2 bg-white border border-amber-200 rounded-lg px-3 py-1.5"
                                  >
                                    <div>
                                      <b>{af.facility_name}</b>{' '}
                                      <span className="font-mono text-[11px] text-slate-500">[{af.facility_code}]</span> ·{' '}
                                      <span className="text-slate-600">{af.management_unit}</span> ·{' '}
                                      <b className="text-red-700">{af.total_individuals} cá thể</b>
                                      <div className="text-[11px] text-amber-900 mt-0.5">→ {af.recommendation}</div>
                                    </div>
                                    <button
                                      type="button"
                                      onClick={() => onOpenFacility(af.facility_id)}
                                      className="h-7 px-2.5 rounded bg-forest-600 hover:bg-forest-700 text-white font-medium inline-flex items-center gap-1"
                                    >
                                      <ExternalLink className="w-3 h-3" /> Mở hồ sơ
                                    </button>
                                  </div>
                                ))}
                              </div>
                            </td>
                          </tr>
                        )}
                      </React.Fragment>
                    );
                  })}
                  {mainTableEntries.length === 0 && (
                    <tr>
                      <td colSpan={activeProposal.status !== 'APPLIED' ? 7 : 6} className="p-6 text-center text-slate-500">
                        {isSpeciesPlusProposal && globalSpeciesPlusEntries.length > 0
                          ? `Không có loài nào trong Danh mục loài hiện hành của địa phương bị thay đổi trong đợt quét ${activeProposal.doc_code} (các loài ngoại lai toàn cầu được ẩn gọn bên dưới và mặc định KHÔNG chọn).`
                          : parsedEntries.length === 0
                            ? 'Chưa có danh sách loài chi tiết — hãy bấm "Nạp Phụ lục I chính thức (.xlsx/.json)" hoặc "+ Thêm dòng thay đổi" ở trên.'
                            : 'Không có loài thay đổi nào khớp bộ lọc đang chọn.'}
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>

            {/* Collapsible Global CITES Species+ section (UNCHECKED by default — never auto-imports!) */}
            {isSpeciesPlusProposal && globalSpeciesPlusEntries.length > 0 && (
              <div className="border border-slate-200 rounded-lg bg-slate-50/70 overflow-hidden text-xs">
                <button
                  type="button"
                  onClick={() => setShowGlobalSpeciesPlus((v) => !v)}
                  className="w-full px-3.5 py-2.5 flex items-center justify-between text-left hover:bg-slate-100/80 transition"
                >
                  <span className="font-semibold text-slate-700">
                    Loài CITES toàn cầu chưa có trong danh mục địa phương ({globalSpeciesPlusEntries.length} loài · mặc định bỏ chọn)
                  </span>
                  <span className="text-[11px] text-forest-700 font-medium">
                    {showGlobalSpeciesPlus ? 'Thu gọn ▲' : 'Mở xem ▼'}
                  </span>
                </button>
                {showGlobalSpeciesPlus && (
                  <div className="border-t border-slate-200 max-h-80 overflow-y-auto scroll-thin bg-white">
                    <table className="min-w-full text-xs">
                      <thead className="bg-slate-100 sticky top-0">
                        <tr>
                          <th className="px-2 py-1.5 text-center w-12">Chọn</th>
                          <th className="px-2.5 py-1.5 text-left">Tên khoa học &amp; Ghi chú</th>
                          <th className="px-2.5 py-1.5 text-center w-28">Phụ lục CITES</th>
                        </tr>
                      </thead>
                      <tbody>
                        {globalSpeciesPlusEntries.map((entry) => (
                          <tr key={entry.id} className="border-t border-slate-100 hover:bg-slate-50">
                            <td className="px-2 py-1.5 text-center">
                              <input
                                type="checkbox"
                                checked={isRowChecked(entry)}
                                onChange={(e) =>
                                  setCheckedIds((prev) => ({ ...prev, [entry.id]: e.target.checked }))
                                }
                                className="accent-[#2f7a47] w-4 h-4"
                              />
                            </td>
                            <td className="px-2.5 py-1.5">
                              <div className="italic font-medium text-slate-800">{entry.scientific_name}</div>
                              <div className="text-[11px] text-slate-400">
                                {entry.vietnamese_name_new?.trim() || 'Chưa có tên tiếng Việt'}
                                {entry.note ? ` · ${entry.note}` : ''}
                              </div>
                            </td>
                            <td className="px-2.5 py-1.5 text-center font-semibold text-amber-800">
                              {entry.cites_new}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            )}
          </div>
        )}
      </div>
      <ConfirmSkipModal state={confirmSkipState} onCancel={() => setConfirmSkipState(null)} />
      <ConfirmActionModal state={confirmAction} onCancel={() => setConfirmAction(null)} />
    </div>
  );
};
