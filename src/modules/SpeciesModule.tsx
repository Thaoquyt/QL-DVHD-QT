import React, { useEffect, useMemo, useState } from 'react';
import { useConfirm } from '../components/ConfirmProvider';
import { useLiveQuery } from 'dexie-react-hooks';
import {
  Search,
  Plus,
  BookOpenCheck,
  Trash2,
  AlertCircle,
  Pencil,
  ShieldCheck,
  CheckCircle2,
  XCircle,
  Lock,
  ExternalLink,
  BookmarkPlus,
  Globe,
  X
} from 'lucide-react';
import {
  db,
  createBaseMeta,
  logAudit,
  type Species,
  type ClassificationRef
} from '../db/database';
import { runDataAudit } from '../db/seed';
import { formatDateVN } from '../utils/formatters';
import { DateInputVN } from '../components/DateInputVN';
import { ConfirmSkipModal, type ConfirmSkipState } from '../components/ConfirmSkipModal';
import { useCoreData } from '../hooks/useCoreData';
import {
  computeVnPriorityForDoc,
  getSavedVnGenusRules,
  IMPORT_EXCEPTION_LABEL,
  isImportExceptionSpecies,
  isSpeciesPriorityForDoc,
  matchVnGenusRule,
  usesSeparatePriorityField
} from '../engines/legalUpdateEngine';
import {
  buildSpeciesPlusLookupUrl,
  classifySpeciesThreeLayers,
  downloadPreCitesAuditBackupJson,
  ensureCitesIndexCached,
  loadActiveVnCatalogJson,
  normalizeSciKey,
  normalizeVnKey,
  saveCustomSpeciesOverride,
  scanExistingSpeciesAgainstCitesIndex,
  UNVERIFIED_CLASSIFICATION_LABEL,
  type CitesIndexAuditProposal,
  type ThreeLayerMatchContext,
  type VnCatalogEntry
} from '../engines/citesIndexEngine';
import { StatusBadge } from '../types/navigation';

interface SpeciesAuditIssue {
  species: Species;
  issueType: 'not_in_list' | 'name_mismatch' | 'classification_diff' | 'unused';
  reason: string;
  isUnused: boolean;
  refMatch?: ClassificationRef;
  applyStandardName: boolean;
  usedFacilities: string[];
  usedTransactions: string[];
  usedDocuments: string[];
}

interface Props {
  onOpenLegalUpdates?: () => void;
  showToast: (msg: string) => void;
}

export const SpeciesModule: React.FC<Props> = ({ onOpenLegalUpdates, showToast }) => {
  const confirm = useConfirm();
  const [confirmSkipState, setConfirmSkipState] = useState<ConfirmSkipState | null>(null);
  const core = useCoreData();
  const [search, setSearch] = useState('');
  const [groupFilter, setGroupFilter] = useState('');
  const [citesFilter, setCitesFilter] = useState('');
  const [showGenusRules, setShowGenusRules] = useState(true);

  // Add / Edit Species Modal (with multi-tag inputs for Tên khác & Tên khoa học cũ)
  const [modalOpen, setModalOpen] = useState(false);
  const [editingId, setEditingId] = useState<string | null>(null);
  const [refQuery, setRefQuery] = useState('');
  const [otherNameDraft, setOtherNameDraft] = useState('');
  const [oldSciDraft, setOldSciDraft] = useState('');
  const [form, setForm] = useState<{
    species_code: string;
    vietnamese_name: string;
    scientific_name: string;
    other_names: string[];
    old_scientific_names: string[];
    vn_classification: string;
    cites_appendix: string;
    legal_source: string;
    effective_date: string;
    status: string;
  }>({
    species_code: '',
    vietnamese_name: '',
    scientific_name: '',
    other_names: [],
    old_scientific_names: [],
    vn_classification: 'IIB',
    cites_appendix: 'II',
    legal_source: '85/2025/TT-BNNMT',
    effective_date: '2026-01-01',
    status: 'Đang áp dụng'
  });

  // Delete Lock Detail Modal
  const [deleteBlockInfo, setDeleteBlockInfo] = useState<{
    speciesName: string;
    facilities: string[];
    transactions: string[];
    documents: string[];
  } | null>(null);

  // Species Audit Modal ("Rà soát loài nuôi")
  const [auditOpen, setAuditOpen] = useState(false);
  const [auditIssues, setAuditIssues] = useState<SpeciesAuditIssue[]>([]);
  // Human-in-the-loop CITES Compact Index Audit Modal
  const [citesAuditModal, setCitesAuditModal] = useState<{
    indexUpdatedAt: string | null;
    indexCount: number;
    proposals: CitesIndexAuditProposal[];
  } | null>(null);
  const [citesAuditApplying, setCitesAuditApplying] = useState(false);
  const [activeVnCatalog, setActiveVnCatalog] = useState<VnCatalogEntry[]>([]);

  const data = useLiveQuery(async () => {
    const [
      species,
      refs,
      facilities,
      facilitySpecies,
      inventories,
      transactions,
      documents,
      legalBatches,
      activeVnDocs,
      vnGenusRules,
      appliedCitesProposals,
      citesCache,
      customOverrides
    ] = await Promise.all([
      db.species.filter((s) => !s.is_deleted).toArray(),
      db.classification_refs.filter((r) => !r.is_deleted).toArray(),
      db.facilities.filter((f) => !f.is_deleted).toArray(),
      db.facility_species.filter((fs) => !fs.is_deleted).toArray(),
      db.inventory.filter((i) => !i.is_deleted).toArray(),
      db.transactions.filter((t) => !t.is_deleted).toArray(),
      db.documents.filter((d) => !d.is_deleted).toArray(),
      db.legal_update_batches.filter((b) => !b.is_deleted).toArray(),
      db.legal_documents.filter((d) => !d.is_deleted && d.domain === 'VN_APPENDIX' && d.status === 'ACTIVE').toArray(),
      getSavedVnGenusRules(),
      db.legal_update_proposals.filter((p) => !p.is_deleted && p.domain === 'CITES_APPENDIX' && p.status === 'APPLIED').toArray(),
      db.cites_index_cache.get('default'),
      db.custom_species_overrides.filter((o) => !o.is_deleted).toArray()
    ]);
    return {
      species,
      refs,
      facilities,
      facilitySpecies,
      inventories,
      transactions,
      documents,
      legalBatches,
      activeVnDocs,
      vnGenusRules,
      appliedCitesProposals,
      citesCache,
      customOverrides
    };
  }, []);

  const threeLayerCtx = useMemo<ThreeLayerMatchContext | null>(() => {
    if (!data) return null;
    const activeVnCode =
      [...data.activeVnDocs].sort((a, b) => (b.effective_date || '').localeCompare(a.effective_date || ''))[0]?.code ||
      '85/2025/TT-BNNMT';
    const approvedCitesMap = new Map<string, { appendix: string; docCode: string }>();
    const sorted = [...data.appliedCitesProposals].sort((a, b) =>
      (a.effective_date || a.updated_at || '').localeCompare(b.effective_date || b.updated_at || '')
    );
    for (const prop of sorted) {
      try {
        const entries = JSON.parse(prop.changes_json || '[]');
        if (!Array.isArray(entries)) continue;
        for (const e of entries) {
          if (e?.selected === false) continue;
          const sci = normalizeSciKey(e?.scientific_name_new || e?.scientific_name);
          const newCites = String(e?.new_cites || '').trim();
          if (sci && newCites) approvedCitesMap.set(sci, { appendix: newCites, docCode: prop.doc_code });
        }
      } catch {
        // ignore
      }
    }
    return {
      classificationRefs: data.refs,
      activeVnCatalog,
      vnGenusRules: data.vnGenusRules?.rules || [],
      activeVnDocCode: activeVnCode,
      approvedCitesMap,
      citesCompactIndex: data.citesCache?.index || {},
      customOverrides: data.customOverrides
    };
  }, [data, activeVnCatalog]);

  useEffect(() => {
    const activeVnCode =
      [...(data?.activeVnDocs || [])].sort((a, b) => (b.effective_date || '').localeCompare(a.effective_date || ''))[0]?.code ||
      '85/2025/TT-BNNMT';
    void loadActiveVnCatalogJson(activeVnCode).then(setActiveVnCatalog);
  }, [data?.activeVnDocs]);

  const liveThreeLayerHit = useMemo(() => {
    if (!threeLayerCtx) return null;
    if (!form.scientific_name.trim() && !form.vietnamese_name.trim()) return null;
    return classifySpeciesThreeLayers(
      { scientific_name: form.scientific_name, vietnamese_name: form.vietnamese_name },
      threeLayerCtx
    );
  }, [threeLayerCtx, form.scientific_name, form.vietnamese_name]);

  const handleOpenCitesIndexAudit = async () => {
    await ensureCitesIndexCached();
    const res = await scanExistingSpeciesAgainstCitesIndex();
    setCitesAuditModal(res);
  };

  const handleApplyCitesIndexProposals = async () => {
    if (!citesAuditModal) return;
    const picked = citesAuditModal.proposals.filter((p) => p.selected);
    if (!picked.length) {
      showToast('Chưa chọn loài nào để áp dụng!');
      return;
    }
    if (
      !(await confirm({
        title: 'Cập nhật Phụ lục CITES từ chỉ mục nền',
        message: `Xác nhận tải bản sao lưu JSON dự phòng và cập nhật Phụ lục CITES cho ${picked.length} loài đã chọn?`,
        detail: 'Tuyệt đối không làm thay đổi cột Phân loại Việt Nam hay tên văn bản VN.',
        tone: 'primary',
        confirmLabel: 'Xác nhận áp dụng'
      }))
    ) {
      return;
    }
    setCitesAuditApplying(true);
    try {
      const backupName = await downloadPreCitesAuditBackupJson();
      const now = new Date().toISOString();
      await db.transaction('rw', [db.species], async () => {
        for (const item of picked) {
          await db.species.update(item.species.id, {
            cites_appendix: item.proposed_cites,
            cites_document_ref: item.source_label,
            updated_at: now,
            version: (item.species.version || 1) + 1,
            sync_status: 'pending'
          });
        }
      });
      await logAudit(
        'APPLY_CITES_INDEX_AUDIT',
        'species',
        'bulk',
        `Cập nhật Phụ lục CITES cho ${picked.length} loài từ Chỉ mục nền CITES (đã sao lưu ${backupName})`
      );
      setCitesAuditModal(null);
      showToast(`Đã sao lưu (${backupName}) và cập nhật Phụ lục CITES cho ${picked.length} loài!`);
    } finally {
      setCitesAuditApplying(false);
    }
  };

  // Automatically determine active VN Circular reference (STRICTLY VN branch — NEVER CITES* codes!)
  const { activeCircularLabel, activeCircularEffectiveDate } = useMemo(() => {
    if (!data) return { activeCircularLabel: '85/2025/TT-BNNMT', activeCircularEffectiveDate: '2026-01-01' };
    const latestVnDoc = [...(data.activeVnDocs || [])].sort((a, b) =>
      (b.effective_date || '').localeCompare(a.effective_date || '')
    )[0];
    if (latestVnDoc?.code) {
      return {
        activeCircularLabel: latestVnDoc.code,
        activeCircularEffectiveDate: latestVnDoc.effective_date || '2026-01-01'
      };
    }

    const today = new Date().toISOString().slice(0, 10);
    const activeBatch = [...data.legalBatches]
      .filter(
        (b) =>
          b.scope === 'VN' &&
          b.status === 'completed' &&
          b.effective_date <= today &&
          !String(b.document_name || '').toUpperCase().startsWith('CITES')
      )
      .sort((a, b) => b.effective_date.localeCompare(a.effective_date))[0];
    if (activeBatch?.document_name) {
      return {
        activeCircularLabel: activeBatch.document_name,
        activeCircularEffectiveDate: activeBatch.effective_date || '2026-01-01'
      };
    }

    const latestVnRef = data.refs.find(
      (r) => r.vn_document_ref && !String(r.vn_document_ref).toUpperCase().startsWith('CITES')
    )?.vn_document_ref;
    return {
      activeCircularLabel: latestVnRef || '85/2025/TT-BNNMT',
      activeCircularEffectiveDate: '2026-01-01'
    };
  }, [data]);

  const usesSeparatePriority = usesSeparatePriorityField(activeCircularLabel);

  const enrichedSpecies = useMemo(() => {
    if (!data) return [];
    return data.species
      .map((sp) => {
        const facIds = [...new Set(data.facilitySpecies.filter((fs) => fs.species_id === sp.id).map((fs) => fs.facility_id))];
        const totalIndividuals = data.inventories
          .filter((i) => i.species_id === sp.id)
          .reduce((a, b) => a + (b.total || 0), 0);
        const txList = data.transactions.filter((t) => t.species_id === sp.id);
        const docList = data.documents.filter((d) => d.species_id === sp.id);
        return { ...sp, facIds, facCount: facIds.length, totalIndividuals, txList, docList };
      })
      .filter((sp) => {
        if (groupFilter) {
          if (groupFilter === 'Ưu tiên bảo vệ') {
            if (!isSpeciesPriorityForDoc(sp, activeCircularLabel)) return false;
          } else if (sp.vn_classification !== groupFilter) {
            return false;
          }
        }
        if (citesFilter) {
          const spCites = sp.cites_appendix || 'Không';
          if (spCites !== citesFilter) return false;
        }
        if (search.trim()) {
          const q = search.toLowerCase();
          return (
            sp.vietnamese_name.toLowerCase().includes(q) ||
            sp.scientific_name.toLowerCase().includes(q) ||
            (sp.other_names || []).join(' ').toLowerCase().includes(q) ||
            (sp.old_scientific_names || []).join(' ').toLowerCase().includes(q)
          );
        }
        return true;
      });
  }, [data, search, groupFilter, citesFilter]);

  const { singleSpeciesRefsCount, genusRulesRefsCount } = useMemo(() => {
    const refs = data?.refs || [];
    let single = 0;
    let genus = 0;
    for (const r of refs) {
      if (r.taxon_rank === 'genus' || /\bspp?\.?$/i.test(r.scientific_name || '')) genus++;
      else single++;
    }
    return { singleSpeciesRefsCount: single, genusRulesRefsCount: genus };
  }, [data?.refs]);

  const matchingRefs = useMemo(() => {
    if (!data || !refQuery.trim()) return [];
    const qRaw = refQuery.trim().toLowerCase();
    const qVn = normalizeVnKey(refQuery);
    const qSci = normalizeSciKey(refQuery);
    return data.refs
      .filter((r) => {
        if (!showGenusRules && (r.taxon_rank === 'genus' || /\bspp?\.?$/i.test(r.scientific_name || ''))) {
          return false;
        }
        return (
          r.vietnamese_name.toLowerCase().includes(qRaw) ||
          normalizeVnKey(r.vietnamese_name).includes(qVn) ||
          normalizeSciKey(r.scientific_name).includes(qSci) ||
          (r.other_names || []).some((o) => o.toLowerCase().includes(qRaw) || normalizeVnKey(o).includes(qVn)) ||
          (r.old_scientific_names || []).some((o) => normalizeSciKey(o).includes(qSci))
        );
      })
      .slice(0, 15);
  }, [data, refQuery, showGenusRules]);

  const openAddSpeciesModal = () => {
    setEditingId(null);
    setRefQuery('');
    setOtherNameDraft('');
    setOldSciDraft('');
    setForm({
      species_code: '',
      vietnamese_name: '',
      scientific_name: '',
      other_names: [],
      old_scientific_names: [],
      vn_classification: 'IIB',
      cites_appendix: 'II',
      legal_source: activeCircularLabel,
      effective_date: activeCircularEffectiveDate,
      status: 'Đang áp dụng'
    });
    setModalOpen(true);
  };

  const openEditSpeciesModal = (sp: Species) => {
    setEditingId(sp.id);
    setRefQuery('');
    setOtherNameDraft('');
    setOldSciDraft('');
    setForm({
      species_code: sp.species_code || '',
      vietnamese_name: sp.vietnamese_name || '',
      scientific_name: sp.scientific_name || '',
      other_names: [...(sp.other_names || [])],
      old_scientific_names: [...(sp.old_scientific_names || [])],
      vn_classification: sp.vn_classification || 'Thông thường',
      cites_appendix: sp.cites_appendix || 'Không',
      legal_source: sp.legal_source || activeCircularLabel,
      effective_date: sp.effective_date || '2026-01-01',
      status: sp.status || 'Đang áp dụng'
    });
    setModalOpen(true);
  };

  const pickRef = (ref: ClassificationRef) => {
    // Run the EXACT same unified 2-branch classifier so manual typing & quick-pick ALWAYS produce identical VN + CITES results!
    const unified = threeLayerCtx
      ? classifySpeciesThreeLayers(
          { scientific_name: ref.scientific_name, vietnamese_name: ref.vietnamese_name },
          threeLayerCtx
        )
      : null;

    setForm((prev) => ({
      ...prev,
      vietnamese_name: ref.vietnamese_name || unified?.suggested_vietnamese_name || '',
      scientific_name: ref.scientific_name,
      other_names: [...(ref.other_names || [])],
      old_scientific_names: [...(ref.old_scientific_names || [])],
      vn_classification: unified
        ? unified.vn_matched
          ? unified.vn_classification
          : unified.is_unverified
            ? UNVERIFIED_CLASSIFICATION_LABEL
            : ''
        : ref.vn_group || '',
      cites_appendix: unified
        ? unified.cites_matched
          ? unified.cites_appendix
          : 'Không'
        : ref.cites_appendix || 'Không',
      legal_source:
        ref.vn_document_ref && !String(ref.vn_document_ref).toUpperCase().startsWith('CITES')
          ? ref.vn_document_ref
          : activeCircularLabel
    }));
    setRefQuery('');
  };

  const handleSaveSpecies = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!form.vietnamese_name.trim() || !form.scientific_name.trim()) return;

    const finalOthers = [...form.other_names];
    if (otherNameDraft.trim() && !finalOthers.includes(otherNameDraft.trim())) {
      finalOthers.push(otherNameDraft.trim());
    }
    const finalOldSci = [...form.old_scientific_names];
    if (oldSciDraft.trim() && !finalOldSci.includes(oldSciDraft.trim())) {
      finalOldSci.push(oldSciDraft.trim());
    }

    if (editingId) {
      const existing = await db.species.get(editingId);
      if (existing) {
        await db.species.put({
          ...existing,
          species_code: form.species_code.trim() || existing.species_code,
          vietnamese_name: form.vietnamese_name.trim(),
          scientific_name: form.scientific_name.trim(),
          other_names: finalOthers,
          old_scientific_names: finalOldSci,
          vn_classification: form.vn_classification,
          vn_priority: computeVnPriorityForDoc(form.vn_classification, activeCircularLabel, existing.vn_priority),
          cites_appendix: form.cites_appendix,
          legal_source: form.legal_source.trim() || activeCircularLabel,
          effective_date: form.effective_date,
          status: form.status,
          updated_at: new Date().toISOString(),
          version: (existing.version || 1) + 1,
          sync_status: 'pending'
        });
        await logAudit('UPDATE_SPECIES', 'species', editingId, `Cập nhật loài ${form.vietnamese_name}`);
        await runDataAudit();
        setModalOpen(false);
        setAuditIssues((prev) =>
          prev.map((it) =>
            it.species.id === editingId
              ? {
                  ...it,
                  species: {
                    ...it.species,
                    vietnamese_name: form.vietnamese_name.trim(),
                    scientific_name: form.scientific_name.trim(),
                    vn_classification: form.vn_classification,
                    cites_appendix: form.cites_appendix
                  }
                }
              : it
          )
        );
        showToast(`Đã cập nhật thông tin loài "${form.vietnamese_name}"!`);
      }
      return;
    }

    const dup = data?.species.find(
      (s) => s.scientific_name.toLowerCase() === form.scientific_name.trim().toLowerCase()
    );
    if (dup) {
      if (
        !(await confirm({
          title: 'Tên khoa học đã tồn tại',
          message: `Tên khoa học "${form.scientific_name}" đã tồn tại dưới tên "${dup.vietnamese_name}". Vẫn thêm mới?`,
          tone: 'warning',
          confirmLabel: 'Vẫn thêm mới'
        }))
      ) {
        return;
      }
    }

    const matchedRefForCreate = data?.refs.find(
      (r) => r.scientific_name.trim().toLowerCase() === form.scientific_name.trim().toLowerCase()
    );
    const nextNum = (data?.species.length || 0) + 1;
    const record: Species = {
      ...createBaseMeta(),
      species_code: form.species_code.trim() || `SP-${String(nextNum).padStart(3, '0')}`,
      vietnamese_name: form.vietnamese_name.trim(),
      scientific_name: form.scientific_name.trim(),
      other_names: finalOthers,
      old_scientific_names: finalOldSci,
      vn_classification: form.vn_classification,
      vn_priority: computeVnPriorityForDoc(
        form.vn_classification,
        activeCircularLabel,
        matchedRefForCreate?.vn_priority
      ),
      cites_appendix: form.cites_appendix,
      legal_source: form.legal_source.trim() || activeCircularLabel,
      effective_date: form.effective_date,
      status: form.status
    };

    await db.species.put(record);
    await logAudit('CREATE_SPECIES', 'species', record.id, `Thêm loài ${record.vietnamese_name}`);
    await runDataAudit();
    setModalOpen(false);
    showToast(`Đã thêm loài "${record.vietnamese_name}" vào danh mục đang nuôi!`);
  };

  const handleDeleteSpecies = async (
    sp: Species & { facIds: string[]; txList: any[]; docList: any[] }
  ) => {
    if (!data) return;
    const facMap = new Map(data.facilities.map((f) => [f.id, f.facility_name]));
    const usedFacilities = sp.facIds.map((id) => facMap.get(id) || id);
    const usedTransactions = sp.txList.map((t) => `${t.tx_code} (${formatDateVN(t.tx_date)})`);
    const usedDocs = sp.docList.map((d) => d.doc_number || d.file_name);

    if (usedFacilities.length > 0 || usedTransactions.length > 0 || usedDocs.length > 0) {
      setDeleteBlockInfo({
        speciesName: `${sp.vietnamese_name} (${sp.scientific_name})`,
        facilities: usedFacilities,
        transactions: usedTransactions,
        documents: usedDocs
      });
      return;
    }

    if (!(await confirm(`Xóa mềm loài "${sp.vietnamese_name}" khỏi danh mục đang nuôi?`))) return;
    await db.species.update(sp.id, {
      is_deleted: true,
      updated_at: new Date().toISOString(),
      version: (sp.version || 1) + 1,
      sync_status: 'pending'
    });
    await logAudit('DELETE_SPECIES', 'species', sp.id, `Xóa mềm loài ${sp.vietnamese_name}`);
    await runDataAudit();
    showToast(`Đã xóa mềm loài "${sp.vietnamese_name}"`);
  };

  const handleResetClassificationRefs = async () => {
    if (
      !(await confirm({
        title: 'Xóa bảng Phân loại chuẩn (VN & CITES)',
        message: 'Xóa toàn bộ dữ liệu bảng Phân loại chuẩn (VN & CITES) để cập nhật/nhập lại từ đầu?',
        detail: 'Danh mục loài đang nuôi tại các cơ sở vẫn được giữ nguyên.',
        tone: 'danger',
        confirmLabel: 'Xác nhận xóa'
      }))
    ) {
      return;
    }
    await db.classification_refs.clear();
    await logAudit('RESET_CLASSIFICATION_REFS', 'classification_refs', 'all', 'Xóa toàn bộ dữ liệu phân loại chuẩn VN & CITES để cập nhật lại');
    showToast('Đã xóa sạch dữ liệu phân loại chuẩn! Bạn có thể vào Tab Xuất/Nhập Excel → Phân loại để nhập mới.');
  };

  // "Rà soát loài nuôi" (Phân biệt rõ: Tên khoa học không có trong danh mục vs Tên không trùng khớp)
  const runSpeciesAudit = () => {
    if (!data) return;
    const refBySci = new Map<string, ClassificationRef>();
    const refByVi = new Map<string, ClassificationRef>();
    for (const r of data.refs) {
      refBySci.set(r.scientific_name.trim().toLowerCase(), r);
      (r.old_scientific_names || []).forEach((os) => refBySci.set(os.trim().toLowerCase(), r));
      refByVi.set(r.vietnamese_name.trim().toLowerCase(), r);
    }
    const facMap = new Map(data.facilities.map((f) => [f.id, f.facility_name]));

    const issues: SpeciesAuditIssue[] = [];
    for (const sp of data.species) {
      if (sp.audit_accepted) continue;

      const refSci = refBySci.get(sp.scientific_name.trim().toLowerCase());
      const refVi = refByVi.get(sp.vietnamese_name.trim().toLowerCase());
      const ref = refSci || refVi;

      const facIds = [...new Set(data.facilitySpecies.filter((fs) => fs.species_id === sp.id).map((fs) => fs.facility_id))];
      const usedFacilities = facIds.map((id) => facMap.get(id) || id);
      const usedTransactions = data.transactions.filter((t) => t.species_id === sp.id).map((t) => `${t.tx_code} (${formatDateVN(t.tx_date)})`);
      const usedDocuments = data.documents.filter((d) => d.species_id === sp.id).map((d) => d.doc_number || d.file_name);

      const reasons: string[] = [];
      let issueType: SpeciesAuditIssue['issueType'] = 'unused';
      const isUnused = facIds.length === 0;
      if (isUnused) reasons.push('Không còn cơ sở nào đăng ký nuôi');

      if (!refSci && !refVi) {
        issueType = 'not_in_list';
        reasons.push('Tên khoa học không có trong danh mục (VN & CITES)');
      } else if (!refSci && refVi) {
        issueType = 'name_mismatch';
        reasons.push(
          `Tên không trùng khớp (Tên Việt "${sp.vietnamese_name}" ứng với tên khoa học chuẩn "${refVi.scientific_name}")`
        );
      } else if (refSci) {
        if (refSci.vietnamese_name.trim().toLowerCase() !== sp.vietnamese_name.trim().toLowerCase()) {
          issueType = 'name_mismatch';
          reasons.push(
            `Tên không trùng khớp (Tên khoa học "${sp.scientific_name}" ứng với tên Việt chuẩn "${refSci.vietnamese_name}")`
          );
        }
        if (refSci.vn_group !== sp.vn_classification) {
          if (issueType === 'unused') issueType = 'classification_diff';
          reasons.push(`Lệch Phân loại VN (đang ghi: ${sp.vn_classification} ≠ chuẩn: ${refSci.vn_group})`);
        }
        if (refSci.cites_appendix !== sp.cites_appendix) {
          if (issueType === 'unused') issueType = 'classification_diff';
          reasons.push(`Lệch Phân loại CITES (đang ghi: ${sp.cites_appendix} ≠ chuẩn: ${refSci.cites_appendix})`);
        }
      }

      if (reasons.length > 0) {
        issues.push({
          species: sp,
          issueType,
          reason: reasons.join(' · '),
          isUnused,
          refMatch: ref,
          applyStandardName: Boolean(ref),
          usedFacilities,
          usedTransactions,
          usedDocuments
        });
      }
    }

    setAuditIssues(issues);
    setAuditOpen(true);
  };

  const acceptOneAuditIssue = async (issue: SpeciesAuditIssue) => {
    const ok = await confirm({
      title: 'Xác nhận chấp nhận rà soát loài',
      message: `Chấp nhận và chốt lưu phân loại cho loài "${issue.species.vietnamese_name}" (${issue.species.scientific_name})?`,
      tone: 'primary',
      confirmLabel: 'Xác nhận chấp nhận'
    });
    if (!ok) return;
    const now = new Date().toISOString();
    const patch: Partial<Species> = {
      audit_accepted: true,
      audit_accepted_at: now,
      updated_at: now,
      version: (issue.species.version || 1) + 1,
      sync_status: 'pending'
    };
    if (issue.refMatch) {
      if (issue.applyStandardName) {
        patch.vietnamese_name = issue.refMatch.vietnamese_name;
        patch.scientific_name = issue.refMatch.scientific_name;
      }
      patch.vn_classification = issue.refMatch.vn_group;
      patch.vn_priority = computeVnPriorityForDoc(
        issue.refMatch.vn_group,
        activeCircularLabel,
        issue.refMatch.vn_priority
      );
      patch.cites_appendix = issue.refMatch.cites_appendix;
      patch.legal_source = issue.refMatch.vn_document_ref || activeCircularLabel;
    }
    await db.species.update(issue.species.id, patch);
    await logAudit(
      'SPECIES_AUDIT_ACCEPT',
      'species',
      issue.species.id,
      `Chốt lưu rà soát loài ${patch.vietnamese_name || issue.species.vietnamese_name}`
    );
    setAuditIssues((prev) => prev.filter((x) => x.species.id !== issue.species.id));
    showToast(`Đã chốt lưu loài "${patch.vietnamese_name || issue.species.vietnamese_name}" (sẽ không báo lại lần sau)!`);
  };

  const skipOneAuditIssue = (issue: SpeciesAuditIssue) => {
    setAuditIssues((prev) => prev.filter((x) => x.species.id !== issue.species.id));
    showToast(`Đã bỏ qua "${issue.species.vietnamese_name}" trong phiên này (lần rà soát sau sẽ tiếp tục báo lại).`);
  };

  const deleteOneAuditIssue = async (issue: SpeciesAuditIssue) => {
    if (issue.usedFacilities.length > 0 || issue.usedTransactions.length > 0 || issue.usedDocuments.length > 0) {
      setDeleteBlockInfo({
        speciesName: `${issue.species.vietnamese_name} (${issue.species.scientific_name})`,
        facilities: issue.usedFacilities,
        transactions: issue.usedTransactions,
        documents: issue.usedDocuments
      });
      return;
    }
    if (!(await confirm(`Xác nhận xóa mềm loài "${issue.species.vietnamese_name}" khỏi danh mục?`))) return;
    await db.species.update(issue.species.id, {
      is_deleted: true,
      updated_at: new Date().toISOString(),
      version: (issue.species.version || 1) + 1,
      sync_status: 'pending'
    });
    await logAudit('SPECIES_AUDIT_DELETE', 'species', issue.species.id, `Xóa mềm loài ${issue.species.vietnamese_name} qua rà soát`);
    setAuditIssues((prev) => prev.filter((x) => x.species.id !== issue.species.id));
    showToast(`Đã xóa mềm loài "${issue.species.vietnamese_name}"`);
  };

  const handleBulkAcceptAudit = async () => {
    if (auditIssues.length === 0) return;
    const ok = await confirm({
      title: 'Xác nhận chấp nhận tất cả',
      message: `Chấp nhận và chốt lưu phân loại cho tất cả ${auditIssues.length} loài trong danh sách rà soát?`,
      tone: 'primary',
      confirmLabel: 'Xác nhận chấp nhận tất cả'
    });
    if (!ok) return;
    let count = 0;
    const now = new Date().toISOString();
    for (const issue of auditIssues) {
      const patch: Partial<Species> = {
        audit_accepted: true,
        audit_accepted_at: now,
        updated_at: now,
        version: (issue.species.version || 1) + 1,
        sync_status: 'pending'
      };
      if (issue.refMatch) {
        if (issue.applyStandardName) {
          patch.vietnamese_name = issue.refMatch.vietnamese_name;
          patch.scientific_name = issue.refMatch.scientific_name;
        }
        patch.vn_classification = issue.refMatch.vn_group;
        patch.cites_appendix = issue.refMatch.cites_appendix;
        patch.legal_source = issue.refMatch.vn_document_ref || activeCircularLabel;
      }
      await db.species.update(issue.species.id, patch);
      count++;
    }
    setAuditIssues([]);
    showToast(`Đã chấp nhận chốt lưu cho ${count} loài (không báo lại lần sau)!`);
  };

  const handleBulkDeleteAudit = async () => {
    const deletableCount = auditIssues.filter(
      (issue) => issue.usedFacilities.length === 0 && issue.usedTransactions.length === 0 && issue.usedDocuments.length === 0
    ).length;
    if (deletableCount === 0) {
      showToast('Không có loài chưa sử dụng nào để xóa.');
      return;
    }
    if (!(await confirm(`Xác nhận xóa mềm tất cả ${deletableCount} loài không sử dụng?`))) return;
    let deleted = 0;
    let blocked = 0;
    const remaining: SpeciesAuditIssue[] = [];
    for (const issue of auditIssues) {
      if (issue.usedFacilities.length > 0 || issue.usedTransactions.length > 0 || issue.usedDocuments.length > 0) {
        blocked++;
        remaining.push(issue);
      } else {
        await db.species.update(issue.species.id, {
          is_deleted: true,
          updated_at: new Date().toISOString(),
          version: (issue.species.version || 1) + 1,
          sync_status: 'pending'
        });
        deleted++;
      }
    }
    setAuditIssues(remaining);
    showToast(`Đã xóa mềm ${deleted} loài không sử dụng.${blocked ? ` Giữ lại ${blocked} loài đang có cơ sở/giao dịch/giấy tờ liên kết.` : ''}`);
  };

  if (!data) return <div className="p-6 text-sm text-slate-500">Đang tải danh mục loài...</div>;

  return (
    <div className="space-y-4">
      <div className="bg-white rounded-xl border border-forest-200 p-4 flex flex-col lg:flex-row lg:items-center justify-between gap-3">
        <div>
          <h2 className="font-semibold text-forest-900">Danh mục loài đang nuôi thực tế trong hệ thống</h2>
          <p className="text-xs text-slate-500 mt-0.5 flex items-center gap-1.5">
            <BookOpenCheck className="w-4 h-4 text-forest-600 shrink-0" />
            <span>
              Phân loại <b>{activeCircularLabel} &amp; CITES</b> (đang lưu <b>{singleSpeciesRefsCount}</b> loài chuẩn{genusRulesRefsCount > 0 ? <> + <b>{genusRulesRefsCount}</b> quy tắc cấp Giống</> : null} — cập nhật văn bản mới tại Tab <i>Rà soát &amp; Cấu hình → Cập nhật Pháp lý</i>).
            </span>
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-2">
          <div className="relative">
            <Search className="w-4 h-4 absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" />
            <input
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Tìm tên VN, tên khoa học, tên cũ..."
              className="h-9 pl-9 pr-3 rounded-lg border border-slate-300 text-xs w-56"
            />
          </div>
          <select value={groupFilter} onChange={(e) => setGroupFilter(e.target.value)} className="h-9 rounded-lg border border-slate-300 text-xs px-2 bg-white">
            <option value="">Tất cả nhóm VN</option>
            {(core?.vnGroups || []).map((g) => (
              <option key={g} value={g}>{g}</option>
            ))}
          </select>
          <select value={citesFilter} onChange={(e) => setCitesFilter(e.target.value)} className="h-9 rounded-lg border border-slate-300 text-xs px-2 bg-white">
            <option value="">Tất cả CITES</option>
            {(core?.citesGroups || []).map((c) => (
              <option key={c} value={c}>{c === 'Không' ? 'Không thuộc CITES' : `Phụ lục ${c}`}</option>
            ))}
          </select>
          <button
            onClick={runSpeciesAudit}
            className="h-9 px-3 rounded-lg border border-amber-300 bg-amber-50 hover:bg-amber-100 text-amber-900 text-xs font-semibold flex items-center gap-1.5"
          >
            <ShieldCheck className="w-4 h-4" /> Rà soát loài nuôi
          </button>
          <button
            type="button"
            onClick={() => void handleOpenCitesIndexAudit()}
            className="h-9 px-3 rounded-lg border border-emerald-300 bg-emerald-50 hover:bg-emerald-100 text-emerald-900 text-xs font-semibold flex items-center gap-1.5"
            title="Đối chiếu các loài đang nuôi với Chỉ mục nền CITES (cites_index_compact.json) theo cơ chế duyệt từng dòng"
          >
            <Globe className="w-4 h-4" /> Đối chiếu CITES nền
            {data.citesCache?.entry_count ? ` (${data.citesCache.entry_count.toLocaleString('vi-VN')})` : ''}
          </button>
          {onOpenLegalUpdates && (
            <button
              type="button"
              onClick={onOpenLegalUpdates}
              className="h-9 px-3 rounded-lg border border-blue-300 bg-blue-50 hover:bg-blue-100 text-blue-900 text-xs font-semibold flex items-center gap-1.5"
            >
              <BookOpenCheck className="w-4 h-4" /> Cập nhật Pháp lý (VN &amp; CITES)
            </button>
          )}
          <button
            onClick={handleResetClassificationRefs}
            className="h-9 px-3 rounded-lg border border-red-200 bg-white hover:bg-red-50 text-red-700 text-xs font-medium flex items-center gap-1.5"
            title="Reset toàn bộ bảng Phân loại chuẩn VN & CITES để cập nhật lại"
          >
            <Trash2 className="w-3.5 h-3.5" /> Xóa dữ liệu phân loại
          </button>
          <button
            onClick={openAddSpeciesModal}
            className="h-9 px-3 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-xs font-medium flex items-center gap-1.5"
          >
            <Plus className="w-4 h-4" /> Thêm loài
          </button>
        </div>
      </div>

      {/* Species Table with Separate VN & CITES columns + Old Scientific Name under Scientific Name */}
      <div className="bg-white rounded-xl border border-forest-200 overflow-hidden">
        <div className="overflow-x-auto scroll-thin">
          <table className="min-w-full text-sm">
            <thead>
              <tr className="bg-forest-100 border-b border-forest-200 text-forest-900">
                <th className="px-3 py-2.5 font-semibold">Mã loài</th>
                <th className="px-3 py-2.5 font-semibold">Tên loài chuẩn &amp; Tên khác</th>
                <th className="px-3 py-2.5 font-semibold">Tên khoa học &amp; Tên KH cũ</th>
                <th className="px-3 py-2.5 font-semibold">Phân loại Việt Nam</th>
                <th className="px-3 py-2.5 font-semibold">Phân loại CITES</th>
                <th className="px-3 py-2.5 font-semibold">Căn cứ pháp lý</th>
                <th className="px-3 py-2.5 font-semibold">Nơi sử dụng</th>
                <th className="px-3 py-2.5 font-semibold">Tổng cá thể</th>
                <th className="px-3 py-2.5 font-semibold">Thao tác</th>
              </tr>
            </thead>
            <tbody>
              {enrichedSpecies.map((sp) => (
                <tr key={sp.id} className="border-b border-forest-100 hover:bg-forest-50/50">
                  <td className="px-3 py-2 font-mono text-xs text-center">{sp.species_code}</td>
                  <td className="px-3 py-2">
                    {sp.vietnamese_name?.trim() ? (
                      <div className="font-medium text-forest-900">{sp.vietnamese_name}</div>
                    ) : (
                      <div className="italic text-slate-400 text-xs">Chưa có tên tiếng Việt</div>
                    )}
                    {sp.other_names?.length > 0 && (
                      <div className="text-xs text-slate-500">Tên khác: {sp.other_names.join(', ')}</div>
                    )}
                  </td>
                  <td className="px-3 py-2">
                    <div className="italic text-slate-800">{sp.scientific_name}</div>
                    {sp.old_scientific_names && sp.old_scientific_names.length > 0 && (
                      <div className="text-xs italic text-slate-400">Tên KH cũ: {sp.old_scientific_names.join(', ')}</div>
                    )}
                    {isImportExceptionSpecies(sp.scientific_name, sp.has_import_exception) && (
                      <div className="mt-1 inline-block text-[10px] font-medium text-amber-900 bg-amber-50 border border-amber-200 rounded px-1.5 py-0.5">
                        ⚠️ {sp.import_exception_note || IMPORT_EXCEPTION_LABEL}
                      </div>
                    )}
                  </td>
                  <td className="px-3 py-2 text-center">
                    {sp.vn_classification?.trim() ? (
                      <span className="px-2.5 py-0.5 rounded-full text-xs font-semibold bg-forest-100 text-forest-800">
                        {sp.vn_classification}
                      </span>
                    ) : (
                      <span className="text-xs text-slate-400">Không thuộc nhóm VN</span>
                    )}
                    {usesSeparatePriority && sp.vn_priority && sp.vn_classification !== 'Ưu tiên bảo vệ' && (
                      <div className="mt-1">
                        <span className="px-1.5 py-0.5 rounded text-[10px] font-semibold bg-amber-100 text-amber-900 border border-amber-300">
                          Ưu tiên bảo vệ
                        </span>
                      </div>
                    )}
                    {sp.genus_rule_label && (
                      <div className="mt-0.5 text-[10px] text-slate-500 italic">{sp.genus_rule_label}</div>
                    )}
                  </td>
                  <td className="px-3 py-2 text-center">
                    <span className="px-2.5 py-0.5 rounded-full text-xs font-semibold bg-amber-100 text-amber-800">
                      {sp.cites_appendix || 'Không'}
                    </span>
                  </td>
                  <td className="px-3 py-2 text-xs text-slate-600 text-center">
                    {sp.legal_source && !sp.legal_source.toUpperCase().startsWith('CITES-SPECIESPLUS-') && (
                      <div>VN: {sp.legal_source}</div>
                    )}
                    {sp.cites_document_ref && (
                      <div className="text-amber-800">CITES: {sp.cites_document_ref}</div>
                    )}
                    {!sp.cites_document_ref && sp.legal_source?.toUpperCase().startsWith('CITES-SPECIESPLUS-') && (
                      <div className="text-amber-800">CITES: {sp.legal_source}</div>
                    )}
                    <div className="text-[11px] text-slate-400">HL: {formatDateVN(sp.effective_date)}</div>
                  </td>
                  <td className="px-3 py-2 text-center text-xs">
                    {sp.facCount > 0 || sp.txList.length > 0 || sp.docList.length > 0 ? (
                      <span className="font-medium text-forest-800">
                        {sp.facCount} CS · {sp.txList.length} GD · {sp.docList.length} GT
                      </span>
                    ) : (
                      <span className="inline-flex items-center gap-1 text-amber-700 bg-amber-50 px-2 py-0.5 rounded-full">
                        <AlertCircle className="w-3 h-3" /> Chưa dùng
                      </span>
                    )}
                  </td>
                  <td className="px-3 py-2 text-right font-bold text-forest-900">{sp.totalIndividuals}</td>
                  <td className="px-3 py-2 text-center whitespace-nowrap">
                    <button onClick={() => openEditSpeciesModal(sp)} className="w-8 h-8 inline-grid place-items-center rounded-md hover:bg-forest-100 text-forest-700" title="Chỉnh sửa loài">
                      <Pencil className="w-4 h-4" />
                    </button>
                    <button onClick={() => handleDeleteSpecies(sp)} className="w-8 h-8 inline-grid place-items-center rounded-md hover:bg-red-50 text-red-600" title="Xóa mềm loài">
                      <Trash2 className="w-4 h-4" />
                    </button>
                  </td>
                </tr>
              ))}
              {enrichedSpecies.length === 0 && (
                <tr><td colSpan={9} className="p-8 text-center text-slate-500 text-xs">Chưa có loài phù hợp.</td></tr>
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* Species Audit Modal ("Rà soát loài nuôi") */}
      {auditOpen && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 md:p-6 grid place-items-center overflow-y-auto">
          <div className="w-full max-w-4xl bg-white rounded-xl shadow-2xl border border-forest-200 overflow-hidden">
            <div className="px-4 py-3 bg-amber-50 border-b border-amber-200 flex flex-wrap items-center justify-between gap-2">
              <div>
                <h3 className="font-semibold text-amber-950 text-sm flex items-center gap-1.5">
                  <ShieldCheck className="w-4 h-4" /> Kết quả Rà soát loài nuôi ({auditIssues.length} điểm cần xem xét)
                </h3>
                <p className="text-xs text-amber-900">
                  Đối chiếu danh mục đang nuôi với Phân loại {activeCircularLabel} &amp; CITES và tình trạng thực tế tại cơ sở.
                </p>
              </div>
              <button onClick={() => setAuditOpen(false)}><X className="w-5 h-5 text-amber-800" /></button>
            </div>

            {auditIssues.length > 0 && (
              <div className="px-4 py-2.5 bg-forest-50 border-b border-forest-200 flex flex-wrap items-center gap-2">
                <button onClick={handleBulkAcceptAudit} className="h-8 px-3 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-xs font-medium inline-flex items-center gap-1">
                  <CheckCircle2 className="w-3.5 h-3.5" /> Chấp nhận tất cả
                </button>
                <button onClick={handleBulkDeleteAudit} className="h-8 px-3 rounded-lg bg-red-600 hover:bg-red-700 text-white text-xs font-medium inline-flex items-center gap-1">
                  <Trash2 className="w-3.5 h-3.5" /> Xóa tất cả (loài chưa dùng)
                </button>
                <button
                  onClick={() =>
                    setConfirmSkipState({
                      itemLabel: `Tất cả ${auditIssues.length} cảnh báo rà soát loài trong phiên này`,
                      warningDetail:
                        'Các thay đổi đề xuất sẽ chưa được lưu/cập nhật trong phiên này (lần rà soát sau vẫn sẽ hiển thị lại).',
                      onConfirm: () => {
                        setAuditOpen(false);
                        showToast('Đã bỏ qua tất cả để xử lý sau (lần rà soát tới vẫn sẽ hiển thị lại).');
                      }
                    })
                  }
                  className="h-8 px-3 rounded-lg border border-slate-300 bg-white text-slate-700 text-xs font-medium inline-flex items-center gap-1"
                >
                  <XCircle className="w-3.5 h-3.5" /> Bỏ qua tất cả
                </button>
              </div>
            )}

            <div className="p-4 max-h-[62vh] overflow-y-auto">
              {auditIssues.length === 0 ? (
                <div className="p-8 text-center text-sm text-forest-700 font-medium">
                  Toàn bộ danh mục loài đang nuôi đều khớp chuẩn pháp lý và đang được quản lý tại cơ sở!
                </div>
              ) : (
                <table className="min-w-full text-xs">
                  <thead>
                    <tr className="bg-forest-100 border-b border-forest-200 text-forest-900">
                      <th className="px-3 py-2 font-semibold">Loài đang nuôi</th>
                      <th className="px-3 py-2 font-semibold">Sai lệch / Tình trạng phát hiện</th>
                      <th className="px-3 py-2 font-semibold">Xử lý đề xuất</th>
                    </tr>
                  </thead>
                  <tbody>
                    {auditIssues.map((issue) => (
                      <tr key={issue.species.id} className="border-b border-forest-100">
                        <td className="px-3 py-2">
                          <div className="font-semibold text-forest-900">{issue.species.vietnamese_name}</div>
                          <div className="italic text-slate-500">{issue.species.scientific_name}</div>
                        </td>
                        <td className="px-3 py-2 text-amber-900 space-y-1">
                          <div>{issue.reason}</div>
                          {issue.refMatch && issue.issueType === 'name_mismatch' && (
                            <label className="inline-flex items-center gap-1.5 text-[11px] text-forest-800 font-medium cursor-pointer">
                              <input
                                type="checkbox"
                                checked={issue.applyStandardName}
                                onChange={(e) =>
                                  setAuditIssues((prev) =>
                                    prev.map((x) =>
                                      x.species.id === issue.species.id
                                        ? { ...x, applyStandardName: e.target.checked }
                                        : x
                                    )
                                  )
                                }
                                className="accent-[#2f7a47]"
                              />
                              Đổi tên theo danh sách phụ lục chuẩn ({issue.refMatch.vietnamese_name} / {issue.refMatch.scientific_name})
                            </label>
                          )}
                        </td>
                        <td className="px-3 py-2 text-center whitespace-nowrap space-x-1">
                          <button
                            onClick={() => acceptOneAuditIssue(issue)}
                            className="h-7 px-2 rounded bg-forest-600 hover:bg-forest-700 text-white font-medium"
                            title="Chốt lưu quyết định (không báo lại lần sau)"
                          >
                            Chấp nhận
                          </button>
                          <button
                            onClick={() => openEditSpeciesModal(issue.species)}
                            className="h-7 px-2 rounded border border-forest-300 text-forest-800 font-medium"
                            title="Sửa trực tiếp mà không đóng bảng rà soát"
                          >
                            Chỉnh sửa
                          </button>
                          <button
                            onClick={() =>
                              setConfirmSkipState({
                                itemLabel: `Cảnh báo loài "${issue.species.vietnamese_name}"`,
                                warningDetail:
                                  'Đề xuất chỉnh sửa cho loài này sẽ không được lưu trong phiên này.',
                                onConfirm: () => skipOneAuditIssue(issue)
                              })
                            }
                            className="h-7 px-2 rounded border border-slate-300 text-slate-700 font-medium"
                            title="Bỏ qua trong phiên này (lần sau vẫn báo lại)"
                          >
                            Bỏ qua
                          </button>
                          <button onClick={() => deleteOneAuditIssue(issue)} className="h-7 px-2 rounded border border-red-200 text-red-600 font-medium">
                            Xóa
                          </button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              )}
            </div>
          </div>
        </div>
      )}

      {/* Human-in-the-loop CITES Compact Index Audit Modal */}
      {citesAuditModal && (
        <div className="fixed inset-0 z-[65] bg-black/55 p-3 grid place-items-center overflow-y-auto">
          <div className="w-full max-w-4xl bg-white rounded-xl shadow-2xl border border-emerald-300 overflow-hidden">
            <div className="px-4 py-3 bg-emerald-50 border-b border-emerald-200 flex items-center justify-between gap-2">
              <div>
                <h3 className="font-semibold text-emerald-950 text-sm flex items-center gap-2">
                  <Globe className="w-4 h-4 text-emerald-700" />
                  Đề xuất điều chỉnh Phụ lục CITES từ Chỉ mục nền (Human-in-the-loop)
                </h3>
                <p className="text-[11px] text-slate-600">
                  {citesAuditModal.indexCount > 0
                    ? `Chỉ mục nền CITES hiện lưu ${citesAuditModal.indexCount.toLocaleString('vi-VN')} loài động vật (cập nhật: ${citesAuditModal.indexUpdatedAt || '—'}) · Chế độ chỉ đọc, tự tạo bản sao lưu JSON trước khi áp dụng.`
                    : 'Chưa có file public/data/cites_index_compact.json trên máy chủ — hãy chạy GitHub Actions "Cap nhat chi muc nen CITES" để sinh chỉ mục nền.'}
                </p>
              </div>
              <button type="button" onClick={() => setCitesAuditModal(null)}>
                <X className="w-5 h-5 text-slate-500" />
              </button>
            </div>
            <div className="p-4 max-h-[68vh] overflow-auto">
              {citesAuditModal.proposals.length === 0 ? (
                <div className="py-8 text-center text-sm text-emerald-800">
                  {citesAuditModal.indexCount > 0
                    ? 'Tất cả loài đang nuôi đều đã khớp Phụ lục CITES với chỉ mục nền, không phát hiện loài bị gán thiếu/nhầm!'
                    : 'Chưa có dữ liệu chỉ mục nền CITES trong bộ nhớ đệm để đối chiếu.'}
                </div>
              ) : (
                <table className="min-w-full text-xs border-collapse">
                  <thead>
                    <tr className="bg-forest-50 border-b border-forest-200 text-forest-900">
                      <th className="px-2 py-2 text-center w-10">Chọn</th>
                      <th className="px-2.5 py-2 text-left">Loài đang nuôi</th>
                      <th className="px-2.5 py-2 text-center">Phân loại VN (giữ nguyên)</th>
                      <th className="px-2.5 py-2 text-center">CITES hiện tại</th>
                      <th className="px-2.5 py-2 text-center">Đề xuất CITES mới</th>
                      <th className="px-2.5 py-2 text-left">Nguồn &amp; Cơ sở ảnh hưởng</th>
                      <th className="px-2 py-2 text-center">Kiểm chứng</th>
                    </tr>
                  </thead>
                  <tbody>
                    {citesAuditModal.proposals.map((item, idx) => (
                      <tr key={item.species.id} className="border-b border-forest-100 hover:bg-forest-50/40">
                        <td className="px-2 py-2 text-center">
                          <input
                            type="checkbox"
                            checked={item.selected}
                            onChange={(e) =>
                              setCitesAuditModal((prev) =>
                                prev
                                  ? {
                                      ...prev,
                                      proposals: prev.proposals.map((p, i) =>
                                        i === idx ? { ...p, selected: e.target.checked } : p
                                      )
                                    }
                                  : null
                              )
                            }
                            className="accent-emerald-700 w-4 h-4"
                          />
                        </td>
                        <td className="px-2.5 py-2">
                          <div className="font-semibold text-forest-900">{item.species.vietnamese_name || '(Chưa có tên Việt)'}</div>
                          <div className="italic text-slate-500">{item.species.scientific_name}</div>
                        </td>
                        <td className="px-2.5 py-2 text-center">
                          <StatusBadge value={item.current_vn || '—'} />
                        </td>
                        <td className="px-2.5 py-2 text-center font-semibold text-slate-600">{item.current_cites}</td>
                        <td className="px-2.5 py-2 text-center">
                          <span className="px-2 py-0.5 rounded bg-amber-100 text-amber-900 border border-amber-300 font-bold">
                            Phụ lục {item.proposed_cites}
                            {item.cites_country_code ? ` (${item.cites_country_code})` : ''}
                          </span>
                        </td>
                        <td className="px-2.5 py-2 space-y-0.5">
                          <div className="text-emerald-800 font-medium">{item.source_label}</div>
                          <div className="text-[11px] text-slate-500">
                            {item.affected_facilities.length > 0
                              ? `${item.affected_facilities.length} cơ sở đang nuôi: ${item.affected_facilities.slice(0, 3).join(', ')}${item.affected_facilities.length > 3 ? '...' : ''}`
                              : 'Chưa có tồn kho tại cơ sở'}
                          </div>
                        </td>
                        <td className="px-2 py-2 text-center">
                          <a
                            href={buildSpeciesPlusLookupUrl(item.species.scientific_name)}
                            target="_blank"
                            rel="noopener noreferrer"
                            className="inline-flex items-center gap-1 px-2 py-1 rounded border border-blue-200 bg-blue-50 hover:bg-blue-100 text-blue-800 text-[11px] font-medium"
                          >
                            <ExternalLink className="w-3 h-3" /> Species+
                          </a>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              )}
            </div>
            <div className="px-4 py-3 bg-forest-50 border-t border-forest-200 flex flex-wrap items-center justify-between gap-2">
              <span className="text-xs text-slate-600">
                Đã chọn <b>{citesAuditModal.proposals.filter((p) => p.selected).length}/{citesAuditModal.proposals.length}</b> dòng đề xuất
              </span>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => setCitesAuditModal(null)}
                  className="h-9 px-3 rounded-lg border border-slate-300 bg-white text-xs font-medium"
                >
                  Đóng
                </button>
                {citesAuditModal.proposals.length > 0 && (
                  <button
                    type="button"
                    disabled={citesAuditApplying || citesAuditModal.proposals.every((p) => !p.selected)}
                    onClick={() => void handleApplyCitesIndexProposals()}
                    className="h-9 px-4 rounded-lg bg-emerald-700 hover:bg-emerald-800 disabled:opacity-40 text-white text-xs font-semibold"
                  >
                    {citesAuditApplying ? 'Đang sao lưu & áp dụng...' : 'Sao lưu JSON & Áp dụng các dòng đã chọn'}
                  </button>
                )}
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Delete Lock Detail Modal */}
      {deleteBlockInfo && (
        <div className="fixed inset-0 z-[60] bg-black/50 p-3 grid place-items-center">
          <div className="w-full max-w-lg bg-white rounded-xl shadow-xl border border-red-300 overflow-hidden">
            <div className="px-4 py-3 bg-red-50 border-b border-red-200 flex items-center justify-between">
              <h3 className="font-semibold text-red-900 flex items-center gap-2 text-sm">
                <Lock className="w-4 h-4" /> Khóa xóa loài đang được sử dụng
              </h3>
              <button onClick={() => setDeleteBlockInfo(null)}><X className="w-5 h-5 text-red-700" /></button>
            </div>
            <div className="p-4 space-y-3 text-xs">
              <p className="text-slate-700">
                Không thể xóa loài <b>{deleteBlockInfo.speciesName}</b> vì đang có dữ liệu liên kết tại:
              </p>
              {deleteBlockInfo.facilities.length > 0 && (
                <div className="p-2.5 rounded-lg bg-forest-50 border border-forest-200">
                  <div className="font-semibold text-forest-900 mb-1">Cơ sở nuôi ({deleteBlockInfo.facilities.length}):</div>
                  <ul className="list-disc pl-5">{deleteBlockInfo.facilities.map((x, i) => <li key={i}>{x}</li>)}</ul>
                </div>
              )}
              {deleteBlockInfo.transactions.length > 0 && (
                <div className="p-2.5 rounded-lg bg-amber-50 border border-amber-200">
                  <div className="font-semibold text-amber-900 mb-1">Giao dịch ({deleteBlockInfo.transactions.length}):</div>
                  <div>{deleteBlockInfo.transactions.slice(0, 8).join(', ')}</div>
                </div>
              )}
              {deleteBlockInfo.documents.length > 0 && (
                <div className="p-2.5 rounded-lg bg-blue-50 border border-blue-200">
                  <div className="font-semibold text-blue-900 mb-1">Giấy tờ pháp lý ({deleteBlockInfo.documents.length}):</div>
                  <div>{deleteBlockInfo.documents.join(', ')}</div>
                </div>
              )}
            </div>
            <div className="p-3 bg-slate-50 border-t border-slate-200 flex justify-end">
              <button onClick={() => setDeleteBlockInfo(null)} className="h-9 px-4 rounded-lg bg-forest-600 text-white text-xs font-medium">Đã hiểu</button>
            </div>
          </div>
        </div>
      )}

      {/* Add / Edit Species Modal (with multi-tag inputs for Tên khác & Tên khoa học cũ) */}
      {modalOpen && (
        <div className="fixed inset-0 z-[60] bg-black/50 p-3 grid place-items-center overflow-y-auto">
          <form onSubmit={handleSaveSpecies} className="w-full max-w-xl bg-white rounded-xl shadow-2xl border border-forest-200 overflow-hidden">
            <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
              <h3 className="font-semibold text-forest-900 text-sm">
                {editingId ? 'Chỉnh sửa thông tin loài đang nuôi' : 'Thêm loài nuôi mới (Tra cứu danh mục chuẩn)'}
              </h3>
              <button type="button" onClick={() => setModalOpen(false)}><X className="w-5 h-5 text-slate-500" /></button>
            </div>
            <div className="p-4 space-y-3 text-xs max-h-[75vh] overflow-y-auto">
              {!editingId && (
                <div className="relative">
                  <div className="flex items-center justify-between mb-1">
                    <label className="font-medium text-forest-800">
                      Gợi ý nhanh từ {singleSpeciesRefsCount} loài chuẩn{genusRulesRefsCount > 0 ? ` + ${genusRulesRefsCount} quy tắc Giống` : ''} ({activeCircularLabel} &amp; CITES)
                    </label>
                    {genusRulesRefsCount > 0 && (
                      <label className="inline-flex items-center gap-1 text-[11px] text-amber-800 cursor-pointer">
                        <input
                          type="checkbox"
                          checked={showGenusRules}
                          onChange={(e) => setShowGenusRules(e.target.checked)}
                          className="accent-amber-600"
                        />
                        Hiện quy tắc cấp Giống
                      </label>
                    )}
                  </div>
                  <input value={refQuery} onChange={(e) => setRefQuery(e.target.value)} placeholder="Gõ tên tiếng Việt, tên khác (VD: Công lục), tên khoa học hoặc tên KH cũ..." className="w-full h-9 rounded-lg border border-forest-300 bg-forest-50/50 px-3" />
                  {matchingRefs.length > 0 && (
                    <div className="absolute z-20 mt-1 w-full bg-white rounded-lg border border-forest-200 shadow-lg max-h-48 overflow-auto">
                      {matchingRefs.map((r) => {
                        const isGenus = r.taxon_rank === 'genus' || /\bspp?\.?$/i.test(r.scientific_name || '');
                        return (
                          <button key={r.id} type="button" onClick={() => pickRef(r)} className="w-full text-left px-3 py-2 hover:bg-forest-50 border-b border-forest-50 flex items-center justify-between gap-2">
                            <div>
                              <div className="font-semibold text-forest-900 flex items-center gap-1.5">
                                {r.vietnamese_name}
                                {isGenus && (
                                  <span className="text-[10px] font-semibold px-1.5 py-0.5 rounded bg-amber-100 text-amber-900 border border-amber-300">
                                    Quy tắc cấp Giống
                                  </span>
                                )}
                              </div>
                              <div className="italic text-slate-500">{r.scientific_name}</div>
                              {r.other_names?.length > 0 && (
                                <div className="text-[10px] text-slate-400">Tên khác: {r.other_names.join(', ')}</div>
                              )}
                            </div>
                            <div className="text-right shrink-0">
                              <StatusBadge value={r.vn_group} />
                              {r.vn_priority && <div className="text-[10px] font-semibold text-amber-700 mt-0.5">Ưu tiên BV</div>}
                              <div className="text-[10px] text-slate-500 mt-0.5">CITES: {r.cites_appendix}</div>
                            </div>
                          </button>
                        );
                      })}
                    </div>
                  )}
                </div>
              )}

              <div className="grid sm:grid-cols-2 gap-3">
                <div>
                  <label className="block font-medium text-slate-700 mb-1">Tên loài chuẩn (Tiếng Việt) *</label>
                  <input required value={form.vietnamese_name} onChange={(e) => setForm({ ...form, vietnamese_name: e.target.value })} className="w-full h-9 rounded-lg border border-slate-300 px-2.5" />
                </div>
                <div>
                  <label className="block font-medium text-slate-700 mb-1">Tên khoa học *</label>
                  <input required value={form.scientific_name} onChange={(e) => setForm({ ...form, scientific_name: e.target.value })} className="w-full h-9 rounded-lg border border-slate-300 px-2.5 italic" />
                </div>
              </div>

              {/* Auto-suggestion from saved 28 VN Genus Rules (TT 66/2026+) — only if not exact-matched in Tier 1 */}
              {(() => {
                const exactRefHit = data.refs.some(
                  (r) =>
                    r.taxon_rank !== 'genus' &&
                    !/\bspp?\.?$/i.test(r.scientific_name || '') &&
                    r.scientific_name.trim().toLowerCase() === form.scientific_name.trim().toLowerCase()
                );
                if (exactRefHit) return null;
                const matchedGenus = matchVnGenusRule(form.scientific_name, data.vnGenusRules?.rules || []);
                if (!matchedGenus) return null;
                return (
                  <div className="p-2.5 rounded-lg bg-amber-50 border border-amber-300 text-amber-950 flex flex-wrap items-center justify-between gap-2">
                    <div>
                      <div className="font-semibold">
                        Khớp quy tắc cấp Giống ({matchedGenus.scientific_name} spp. · {data.vnGenusRules?.doc_code || 'TT 66/2026'}):
                      </div>
                      <div className="text-[11px]">
                        {matchedGenus.vietnamese_name} → Gợi ý Nhóm VN: <b>{matchedGenus.vn_group}</b> · Ưu tiên bảo vệ: <b>{matchedGenus.vn_priority ? 'Có' : 'Không'}</b>
                      </div>
                    </div>
                    <button
                      type="button"
                      onClick={() =>
                        setForm((prev) => ({
                          ...prev,
                          vn_classification: matchedGenus.vn_group,
                          legal_source: data.vnGenusRules?.doc_code || prev.legal_source
                        }))
                      }
                      className="h-7 px-2.5 rounded bg-amber-600 hover:bg-amber-700 text-white font-semibold"
                    >
                      Áp dụng nhóm {matchedGenus.vn_group}
                    </button>
                  </div>
                );
              })()}

              {/* Unified 2-Branch Parallel Lookup Card (VN Branch + CITES Branch) + Block False Fallback */}
              {liveThreeLayerHit && form.scientific_name.trim().length >= 3 && (
                liveThreeLayerHit.is_unverified ? (
                  <div className="p-3 rounded-lg bg-amber-50 border border-amber-300 text-amber-950 space-y-2">
                    <div className="font-semibold flex items-center gap-1.5">
                      <AlertCircle className="w-4 h-4 text-amber-700 shrink-0" />
                      {UNVERIFIED_CLASSIFICATION_LABEL}
                    </div>
                    <p className="text-[11px] leading-relaxed">
                      Loài <i>{form.scientific_name}</i> chưa khớp ở cả 2 nhánh (Danh mục VN &amp; Biến động/Chỉ mục nền CITES). Hệ thống <b>không tự gán về Thông thường</b> — vui lòng đối chiếu Species+ hoặc tự chọn phân loại và lưu vào danh sách ngoại lệ riêng.
                    </p>
                    <div className="flex flex-wrap items-center gap-2">
                      <a
                        href={liveThreeLayerHit.species_plus_url}
                        target="_blank"
                        rel="noopener noreferrer"
                        className="h-7 px-2.5 rounded-lg bg-blue-600 hover:bg-blue-700 text-white text-[11px] font-semibold inline-flex items-center gap-1"
                      >
                        <ExternalLink className="w-3.5 h-3.5" /> Tra cứu trên Species+
                      </a>
                      <button
                        type="button"
                        onClick={async () => {
                          await saveCustomSpeciesOverride({
                            scientific_name: form.scientific_name,
                            vietnamese_name: form.vietnamese_name,
                            vn_classification: form.vn_classification,
                            cites_appendix: form.cites_appendix
                          });
                          showToast(`Đã lưu phân loại tay cho "${form.scientific_name}" vào danh sách ngoại lệ (tự đồng bộ Drive)!`);
                        }}
                        className="h-7 px-2.5 rounded-lg bg-emerald-700 hover:bg-emerald-800 text-white text-[11px] font-semibold inline-flex items-center gap-1"
                      >
                        <BookmarkPlus className="w-3.5 h-3.5" /> Lưu vào ngoại lệ (đồng bộ Drive)
                      </button>
                    </div>
                  </div>
                ) : (
                  <div className="p-2.5 rounded-lg bg-sky-50 border border-sky-300 text-sky-950 space-y-2">
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <div className="font-semibold flex items-center gap-1.5 text-sky-950">
                        <Globe className="w-3.5 h-3.5 text-sky-700" />
                        Kết quả đối chiếu song song 2 nhánh (VN &amp; CITES):
                      </div>
                      <div className="flex items-center gap-1.5">
                        <button
                          type="button"
                          onClick={() =>
                            setForm((prev) => ({
                              ...prev,
                              vietnamese_name: prev.vietnamese_name.trim()
                                ? prev.vietnamese_name
                                : liveThreeLayerHit.suggested_vietnamese_name || prev.vietnamese_name,
                              vn_classification: liveThreeLayerHit.vn_matched
                                ? liveThreeLayerHit.vn_classification
                                : '',
                              cites_appendix: liveThreeLayerHit.cites_matched
                                ? liveThreeLayerHit.cites_appendix
                                : 'Không'
                            }))
                          }
                          className="h-7 px-2.5 rounded bg-sky-700 hover:bg-sky-800 text-white font-semibold"
                        >
                          Áp dụng cả 2 nhánh
                        </button>
                        <a
                          href={liveThreeLayerHit.species_plus_url}
                          target="_blank"
                          rel="noopener noreferrer"
                          className="h-7 px-2 rounded border border-sky-300 bg-white text-sky-800 inline-flex items-center gap-1"
                          title="Mở Species+ kiểm chứng"
                        >
                          <ExternalLink className="w-3 h-3" /> Species+
                        </a>
                      </div>
                    </div>
                    <div className="grid sm:grid-cols-2 gap-2 text-[11px]">
                      <div className="bg-white/90 rounded border border-emerald-200 px-2.5 py-1.5">
                        <div className="text-[10px] font-semibold uppercase text-emerald-700">Nhánh Việt Nam</div>
                        {liveThreeLayerHit.vn_matched ? (
                          <div>
                            <b>{liveThreeLayerHit.vn_classification}</b>
                            {liveThreeLayerHit.vn_priority && (
                              <span className="ml-1 px-1.5 py-0.5 rounded bg-amber-100 text-amber-900 font-semibold text-[10px]">
                                Ưu tiên BV
                              </span>
                            )}
                            <div className="text-[10px] text-slate-500 mt-0.5">{liveThreeLayerHit.vn_source_label}</div>
                          </div>
                        ) : (
                          <div className="text-slate-500 italic">Không thuộc Danh mục VN</div>
                        )}
                      </div>
                      <div className="bg-white/90 rounded border border-sky-200 px-2.5 py-1.5">
                        <div className="text-[10px] font-semibold uppercase text-sky-700">Nhánh CITES</div>
                        {liveThreeLayerHit.cites_matched ? (
                          <div>
                            <b>
                              Phụ lục {liveThreeLayerHit.cites_appendix}
                              {liveThreeLayerHit.cites_country_code ? ` (${liveThreeLayerHit.cites_country_code})` : ''}
                            </b>
                            <div className="text-[10px] text-slate-500 mt-0.5">{liveThreeLayerHit.cites_source_label}</div>
                          </div>
                        ) : (
                          <div className="text-slate-500 italic">Không thuộc Phụ lục CITES</div>
                        )}
                      </div>
                    </div>
                  </div>
                )
              )}

              {/* Import exception lightweight note for Ophiophagus hannah / Pavo muticus */}
              {isImportExceptionSpecies(form.scientific_name) && (
                <div className="p-2 rounded-lg bg-amber-50 border border-amber-200 text-amber-900 text-[11px] font-medium">
                  ⚠️ {IMPORT_EXCEPTION_LABEL}
                </div>
              )}

              {/* Multi-tag Tên khác */}
              <div>
                <label className="block font-medium text-slate-700 mb-1">Tên gọi khác (cho phép nhập nhiều tên)</label>
                <div className="flex flex-wrap gap-1.5 mb-1.5">
                  {form.other_names.map((n, idx) => (
                    <span key={idx} className="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full bg-forest-100 text-forest-900">
                      {n}
                      <button type="button" onClick={() => setForm({ ...form, other_names: form.other_names.filter((_, i) => i !== idx) })}><X className="w-3 h-3" /></button>
                    </span>
                  ))}
                </div>
                <div className="flex gap-1.5">
                  <input
                    value={otherNameDraft}
                    onChange={(e) => setOtherNameDraft(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter' && otherNameDraft.trim()) {
                        e.preventDefault();
                        if (!form.other_names.includes(otherNameDraft.trim())) {
                          setForm({ ...form, other_names: [...form.other_names, otherNameDraft.trim()] });
                        }
                        setOtherNameDraft('');
                      }
                    }}
                    placeholder="Nhập tên khác rồi bấm Enter hoặc + Thêm..."
                    className="flex-1 h-8 rounded border border-slate-300 px-2.5"
                  />
                  <button
                    type="button"
                    onClick={() => {
                      if (!otherNameDraft.trim()) return;
                      if (!form.other_names.includes(otherNameDraft.trim())) {
                        setForm({ ...form, other_names: [...form.other_names, otherNameDraft.trim()] });
                      }
                      setOtherNameDraft('');
                    }}
                    className="h-8 px-3 rounded bg-forest-100 text-forest-800 font-medium"
                  >
                    + Thêm
                  </button>
                </div>
              </div>

              {/* Multi-tag Tên khoa học cũ */}
              <div>
                <label className="block font-medium text-slate-700 mb-1">Tên khoa học cũ (cho phép nhập nhiều tên)</label>
                <div className="flex flex-wrap gap-1.5 mb-1.5">
                  {form.old_scientific_names.map((n, idx) => (
                    <span key={idx} className="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full bg-slate-100 text-slate-800 italic">
                      {n}
                      <button type="button" onClick={() => setForm({ ...form, old_scientific_names: form.old_scientific_names.filter((_, i) => i !== idx) })}><X className="w-3 h-3" /></button>
                    </span>
                  ))}
                </div>
                <div className="flex gap-1.5">
                  <input
                    value={oldSciDraft}
                    onChange={(e) => setOldSciDraft(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter' && oldSciDraft.trim()) {
                        e.preventDefault();
                        if (!form.old_scientific_names.includes(oldSciDraft.trim())) {
                          setForm({ ...form, old_scientific_names: [...form.old_scientific_names, oldSciDraft.trim()] });
                        }
                        setOldSciDraft('');
                      }
                    }}
                    placeholder="Nhập tên khoa học cũ rồi bấm Enter hoặc + Thêm..."
                    className="flex-1 h-8 rounded border border-slate-300 px-2.5 italic"
                  />
                  <button
                    type="button"
                    onClick={() => {
                      if (!oldSciDraft.trim()) return;
                      if (!form.old_scientific_names.includes(oldSciDraft.trim())) {
                        setForm({ ...form, old_scientific_names: [...form.old_scientific_names, oldSciDraft.trim()] });
                      }
                      setOldSciDraft('');
                    }}
                    className="h-8 px-3 rounded bg-slate-100 text-slate-700 font-medium"
                  >
                    + Thêm
                  </button>
                </div>
              </div>

              <div className="grid grid-cols-2 sm:grid-cols-4 gap-2">
                <div>
                  <label className="block font-medium text-slate-700 mb-1">Phân loại VN</label>
                  <select value={form.vn_classification} onChange={(e) => setForm({ ...form, vn_classification: e.target.value })} className="w-full h-9 rounded border border-slate-300 px-2 bg-white">
                    {(core?.vnGroups || ['IB', 'IIB', 'Thông thường']).map((g) => (
                      <option key={g} value={g}>{g}</option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="block font-medium text-slate-700 mb-1">Phân loại CITES</label>
                  <select value={form.cites_appendix} onChange={(e) => setForm({ ...form, cites_appendix: e.target.value })} className="w-full h-9 rounded border border-slate-300 px-2 bg-white">
                    {(core?.citesGroups || ['I', 'II', 'III', 'Không']).map((c) => (
                      <option key={c} value={c}>{c}</option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="block font-medium text-slate-700 mb-1">Căn cứ pháp lý</label>
                  <input value={form.legal_source} onChange={(e) => setForm({ ...form, legal_source: e.target.value })} className="w-full h-9 rounded border border-slate-300 px-2" />
                </div>
                <div>
                  <label className="block font-medium text-slate-700 mb-1">Ngày hiệu lực</label>
                  <DateInputVN value={form.effective_date} onChange={(val) => setForm({ ...form, effective_date: val })} />
                </div>
              </div>
            </div>

            <div className="p-3 bg-forest-50 border-t border-forest-200 flex justify-end gap-2">
              <button type="button" onClick={() => setModalOpen(false)} className="h-9 px-4 rounded-lg border border-slate-300 bg-white text-xs">Hủy</button>
              <button type="submit" className="h-9 px-4 rounded-lg bg-forest-600 text-white text-xs font-medium">
                {editingId ? 'Lưu cập nhật loài' : 'Xác nhận lưu loài'}
              </button>
            </div>
          </form>
        </div>
      )}
      <ConfirmSkipModal state={confirmSkipState} onCancel={() => setConfirmSkipState(null)} />
    </div>
  );
};
