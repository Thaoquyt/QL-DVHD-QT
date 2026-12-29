import React, { useMemo, useState } from 'react';
import { useConfirm } from '../components/ConfirmProvider';
import { useLiveQuery } from 'dexie-react-hooks';
import * as XLSX from 'xlsx';
import {
  Download,
  Upload,
  Eye,
  Pencil,
  Clock,
  BellRing,
  CheckCircle2,
  XCircle,
  Search,
  Trash2,
  X
} from 'lucide-react';
import {
  db,
  createBaseMeta,
  logAudit,
  type ClassificationRef,
  type LegalUpdateBatchRecord,
  type LegalUpdateItem
} from '../db/database';
import { formatDateVN } from '../utils/formatters';
import { DateInputVN } from '../components/DateInputVN';
import { ConfirmSkipModal, type ConfirmSkipState } from '../components/ConfirmSkipModal';
import { useCoreData } from '../hooks/useCoreData';
import { syncVnOptionsFromData } from '../db/seed';
import {
  computeVnPriorityForDoc,
  deletePendingLegalDocument,
  getActiveVnDocCodeFromDb
} from '../engines/legalUpdateEngine';

interface Props {
  showToast: (msg: string) => void;
}

export const ClassificationSubTab: React.FC<Props> = ({ showToast }) => {
  const confirm = useConfirm();
  const [confirmSkipState, setConfirmSkipState] = useState<ConfirmSkipState | null>(null);
  const coreData = useCoreData();
  const [scope, setScope] = useState<'VN' | 'CITES'>('VN');
  const [search, setSearch] = useState('');
  const [showList, setShowList] = useState(true);
  const [showGenusRules, setShowGenusRules] = useState(true);
  const [editingRef, setEditingRef] = useState<ClassificationRef | null>(null);

  // Import modal state (no hardcoded fictional future doc)
  const [importModalOpen, setImportModalOpen] = useState(false);
  const [docName, setDocName] = useState('');
  const [effectiveDate, setEffectiveDate] = useState(() => new Date().toISOString().slice(0, 10));
  const [reviewBatch, setReviewBatch] = useState<LegalUpdateBatchRecord | null>(null);

  const handleDeleteBatch = async (batch: LegalUpdateBatchRecord) => {
    if (!(await confirm(`Xóa văn bản chờ áp dụng "${batch.document_name}"?`))) return;
    await db.legal_update_batches.update(batch.id, {
      is_deleted: true,
      updated_at: new Date().toISOString(),
      version: (batch.version || 1) + 1,
      sync_status: 'pending'
    });
    await logAudit(
      'DELETE_LEGAL_BATCH',
      'legal_update_batches',
      batch.id,
      `Xóa văn bản chờ áp dụng "${batch.document_name}"`
    );
    if (reviewBatch?.id === batch.id) setReviewBatch(null);
    showToast(`Đã xóa văn bản chờ áp dụng "${batch.document_name}"!`);
  };

  const data = useLiveQuery(async () => {
    const [refs, species, batches, legalDocs] = await Promise.all([
      db.classification_refs.filter((r) => !r.is_deleted).toArray(),
      db.species.filter((s) => !s.is_deleted).toArray(),
      db.legal_update_batches.filter((b) => !b.is_deleted).toArray(),
      db.legal_documents
        .filter((d) => !d.is_deleted && (d.status === 'PENDING_EFFECTIVE' || d.status === 'READY_TO_APPLY'))
        .toArray()
    ]);
    return { refs, species, batches, legalDocs };
  }, []);

  const todayISO = new Date().toISOString().slice(0, 10);

  const { singleSpeciesCount, genusRulesCount } = useMemo(() => {
    const refs = data?.refs || [];
    let single = 0;
    let genus = 0;
    for (const r of refs) {
      if (r.taxon_rank === 'genus' || /\bspp?\.?$/i.test(r.scientific_name || '')) genus++;
      else single++;
    }
    return { singleSpeciesCount: single, genusRulesCount: genus };
  }, [data?.refs]);

  const filteredRefs = useMemo(() => {
    if (!data) return [];
    const q = search.trim().toLowerCase();
    return data.refs
      .filter((r) => {
        const isGenus = r.taxon_rank === 'genus' || /\bspp?\.?$/i.test(r.scientific_name || '');
        if (!showGenusRules && isGenus) return false;
        if (scope === 'CITES' && (!r.cites_appendix || r.cites_appendix === 'Không') && !q) {
          return true; // show all but user can search
        }
        if (!q) return true;
        return (
          r.vietnamese_name.toLowerCase().includes(q) ||
          r.scientific_name.toLowerCase().includes(q) ||
          (r.other_names || []).join(' ').toLowerCase().includes(q) ||
          (r.old_scientific_names || []).join(' ').toLowerCase().includes(q) ||
          r.vn_group.toLowerCase().includes(q) ||
          r.cites_appendix.toLowerCase().includes(q)
        );
      })
      .slice(0, 150);
  }, [data, search, scope, showGenusRules]);

  const scopeBatches = useMemo(
    () => (data?.batches || []).filter((b) => b.scope === scope && b.status !== 'completed'),
    [data, scope]
  );
  const scopePendingLegalDocs = useMemo(
    () =>
      (data?.legalDocs || []).filter(
        (d) => (scope === 'VN' && d.domain === 'VN_APPENDIX') || (scope === 'CITES' && d.domain === 'CITES_APPENDIX')
      ),
    [data, scope]
  );
  const dueBatches = scopeBatches.filter((b) => b.effective_date <= todayISO);
  const futureBatches = scopeBatches.filter((b) => b.effective_date > todayISO);

  // (1) Xuất biểu mẫu chuẩn (with centered headers)
  const handleExportStandardTemplate = () => {
    if (!data) return;
    const headers =
      scope === 'VN'
        ? ['STT', 'Tên Việt Nam', 'Tên gọi khác', 'Tên khoa học', 'Tên khoa học cũ', 'Nhóm VN', 'Ưu tiên bảo vệ', 'Văn bản căn cứ']
        : ['STT', 'Tên khoa học', 'Tên khoa học cũ', 'Tên Việt Nam', 'Phụ lục CITES', 'Văn bản căn cứ'];

    const body = data.refs.map((r, idx) =>
      scope === 'VN'
        ? [
            idx + 1,
            r.vietnamese_name,
            (r.other_names || []).join('; '),
            r.scientific_name,
            (r.old_scientific_names || []).join('; '),
            r.vn_group,
            r.vn_priority ? 'Có' : 'Không',
            r.vn_document_ref
          ]
        : [
            idx + 1,
            r.scientific_name,
            (r.old_scientific_names || []).join('; '),
            r.vietnamese_name,
            r.cites_appendix,
            r.vn_document_ref
          ]
    );

    const ws = XLSX.utils.aoa_to_sheet([headers, ...body]);
    ws['!cols'] = headers.map((h) => ({ wch: Math.max(14, h.length + 6) }));
    headers.forEach((_, c) => {
      const addr = XLSX.utils.encode_cell({ r: 0, c });
      if (ws[addr]) (ws[addr] as any).s = { alignment: { horizontal: 'center', vertical: 'center', wrapText: true } };
    });
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, scope === 'VN' ? 'PhanLoaiVN' : 'PhanLoaiCITES');
    XLSX.writeFile(
      wb,
      `bieu_mau_phan_loai_${scope}_${formatDateVN(todayISO)}.xlsx`
    );
    showToast(`Đã xuất biểu mẫu chuẩn Phân loại ${scope} (${data.refs.length} loài)!`);
  };

  // (3) Nhập biểu mẫu phân loại (with future effective date queue)
  const processLegalRows = async (
    rows: Array<{ vn: string; sci: string; newVal: string; actionHint?: string }>
  ) => {
    if (!data) return;
    const refBySci = new Map(data.refs.map((r) => [r.scientific_name.toLowerCase(), r]));
    const spBySci = new Map(data.species.map((s) => [s.scientific_name.toLowerCase(), s]));

    const items: LegalUpdateItem[] = [];
    for (const r of rows) {
      const sciKey = r.sci.trim().toLowerCase();
      if (!sciKey) continue;
      const existingRef = refBySci.get(sciKey);
      const existingSp = spBySci.get(sciKey);
      const oldVal =
        scope === 'VN'
          ? existingSp?.vn_classification || existingRef?.vn_group || ''
          : existingSp?.cites_appendix || existingRef?.cites_appendix || '';

      let changeType: LegalUpdateItem['change_type'] = 'changed';
      if (!oldVal) changeType = 'added';
      else if (r.actionHint?.toLowerCase().includes('bỏ') || r.newVal === 'Không') changeType = 'removed';
      else if (oldVal === r.newVal) continue;

      items.push({
        id: crypto.randomUUID(),
        vietnamese_name: r.vn || existingSp?.vietnamese_name || existingRef?.vietnamese_name || r.sci,
        scientific_name: r.sci.trim(),
        change_type: changeType,
        old_value: oldVal || 'Chưa có',
        new_value: r.newVal,
        decision: 'pending'
      });
    }

    if (items.length === 0) {
      showToast('Không có loài nào thay đổi phân loại so với danh mục hiện tại.');
      return;
    }

    const isFuture = effectiveDate > todayISO;
    const batch: LegalUpdateBatchRecord = {
      ...createBaseMeta(),
      document_name: docName.trim() || `Văn bản ${scope} mới`,
      scope,
      effective_date: effectiveDate,
      status: isFuture ? 'pending_effective' : 'ready_for_review',
      items
    };
    await db.legal_update_batches.put(batch);
    await logAudit(
      'IMPORT_LEGAL_CLASSIFICATION',
      'legal_update_batches',
      batch.id,
      `Nhập văn bản ${batch.document_name} (${scope}, hiệu lực ${formatDateVN(batch.effective_date)}, ${items.length} thay đổi)`
    );
    setImportModalOpen(false);
    if (isFuture) {
      showToast(`Đã lưu văn bản "${batch.document_name}" vào hàng đợi CHỜ ÁP DỤNG (hiệu lực ${formatDateVN(effectiveDate)})!`);
    } else {
      setReviewBatch(batch);
      showToast(`Văn bản "${batch.document_name}" đã đến ngày hiệu lực. Mở bảng đối chiếu để duyệt!`);
    }
  };

  const handleUploadExcel = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const rawRows: any[] = XLSX.utils.sheet_to_json(ws);
    const parsed = rawRows.map((r) => ({
      vn: String(r['Tên Việt Nam'] || r['vietnamese_name'] || '').trim(),
      sci: String(r['Tên khoa học'] || r['scientific_name'] || '').trim(),
      newVal: String(
        scope === 'VN'
          ? r['Nhóm VN'] || r['Nhóm mới'] || r['vn_group'] || ''
          : r['Phụ lục CITES'] || r['Phụ lục mới'] || r['cites_appendix'] || ''
      ).trim(),
      actionHint: String(r['Hành động'] || '')
    }));
    await processLegalRows(parsed);
  };

  const handleDecisionItem = async (
    batch: LegalUpdateBatchRecord,
    itemId: string,
    decision: 'approved' | 'skipped'
  ) => {
    const targetItem = batch.items.find((i) => i.id === itemId);
    if (!targetItem) return;

    if (decision === 'approved') {
      const ok = await confirm({
        title: 'Xác nhận chấp thuận thay đổi phân loại',
        message: `Chấp thuận cập nhật loài "${targetItem.vietnamese_name}" (${targetItem.scientific_name}) sang "${targetItem.new_value}" theo "${batch.document_name}"?`,
        tone: 'primary',
        confirmLabel: 'Xác nhận chấp thuận'
      });
      if (!ok) return;
      const activeVnDocCode = await getActiveVnDocCodeFromDb();
      const sciLower = targetItem.scientific_name.toLowerCase();
      const activeSp = await db.species
        .filter((s) => !s.is_deleted && s.scientific_name.toLowerCase() === sciLower)
        .first();
      if (activeSp) {
        const patch =
          batch.scope === 'VN'
            ? {
                vn_classification: targetItem.new_value,
                vn_priority: computeVnPriorityForDoc(targetItem.new_value, activeVnDocCode, activeSp.vn_priority),
                legal_source: batch.document_name,
                effective_date: batch.effective_date
              }
            : { cites_appendix: targetItem.new_value, legal_source: batch.document_name, effective_date: batch.effective_date };
        await db.species.update(activeSp.id, {
          ...patch,
          updated_at: new Date().toISOString(),
          version: (activeSp.version || 1) + 1,
          sync_status: 'pending'
        });
      }

      const existingRef = await db.classification_refs
        .filter((r) => r.scientific_name.toLowerCase() === sciLower)
        .first();
      if (existingRef) {
        await db.classification_refs.update(existingRef.id, {
          ...(batch.scope === 'VN'
            ? {
                vn_group: targetItem.new_value,
                vn_priority: computeVnPriorityForDoc(targetItem.new_value, activeVnDocCode, existingRef.vn_priority),
                vn_document_ref: batch.document_name
              }
            : { cites_appendix: targetItem.new_value }),
          updated_at: new Date().toISOString(),
          version: (existingRef.version || 1) + 1
        });
      } else {
        await db.classification_refs.put({
          ...createBaseMeta(),
          vietnamese_name: targetItem.vietnamese_name,
          scientific_name: targetItem.scientific_name,
          other_names: [],
          old_scientific_names: [],
          vn_group: batch.scope === 'VN' ? targetItem.new_value : 'Thông thường',
          vn_priority:
            batch.scope === 'VN'
              ? computeVnPriorityForDoc(targetItem.new_value, activeVnDocCode, false)
              : false,
          cites_appendix: batch.scope === 'CITES' ? targetItem.new_value : 'Không',
          vn_document_ref: batch.document_name
        });
      }
      if (batch.scope === 'VN' && targetItem.new_value) {
        await syncVnOptionsFromData([targetItem.new_value]);
      }
      await logAudit('APPROVE_LEGAL_CHANGE', 'classification_refs', targetItem.scientific_name, `Áp dụng ${batch.document_name}: ${targetItem.vietnamese_name} -> ${targetItem.new_value}`);
    }

    const nextItems = batch.items.map((it) => (it.id === itemId ? { ...it, decision } : it));
    const allDone = nextItems.every((it) => it.decision !== 'pending');
    const updatedBatch: LegalUpdateBatchRecord = {
      ...batch,
      items: nextItems,
      status: allDone ? 'completed' : batch.status,
      updated_at: new Date().toISOString(),
      version: (batch.version || 1) + 1
    };
    await db.legal_update_batches.put(updatedBatch);
    setReviewBatch(updatedBatch);
    showToast(decision === 'approved' ? `Đã áp dụng phân loại mới cho "${targetItem.vietnamese_name}"` : `Đã bỏ qua "${targetItem.vietnamese_name}"`);
  };

  if (!data) return <div className="p-6 text-sm text-slate-500">Đang tải danh mục phân loại...</div>;

  return (
    <div className="space-y-4">
      {/* Split 2 Sections: Phân loại Việt Nam & Phân loại CITES */}
      <div className="bg-white rounded-xl border border-forest-200 p-3.5 flex flex-wrap items-center justify-between gap-2">
        <div className="inline-flex p-1 rounded-lg bg-forest-100 border border-forest-200">
          <button
            onClick={() => setScope('VN')}
            className={`px-3.5 py-1.5 rounded-md text-xs font-semibold ${
              scope === 'VN' ? 'bg-white text-forest-800 shadow-sm' : 'text-forest-700'
            }`}
          >
            Phân loại Việt Nam
          </button>
          <button
            onClick={() => setScope('CITES')}
            className={`px-3.5 py-1.5 rounded-md text-xs font-semibold ${
              scope === 'CITES' ? 'bg-white text-forest-800 shadow-sm' : 'text-forest-700'
            }`}
          >
            Phân loại CITES
          </button>
        </div>

        {/* 3 Required Functions: (1) Xuất biểu mẫu chuẩn, (2) Xem và chỉnh sửa danh sách, (3) Nhập biểu mẫu */}
        <div className="flex flex-wrap items-center gap-2">
          <button onClick={handleExportStandardTemplate} className="h-9 px-3 rounded-lg border border-forest-300 bg-white hover:bg-forest-50 text-forest-800 text-xs font-medium inline-flex items-center gap-1.5">
            <Download className="w-4 h-4" /> 1. Xuất biểu mẫu chuẩn ({scope})
          </button>
          <button onClick={() => setShowList(!showList)} className="h-9 px-3 rounded-lg border border-forest-300 bg-forest-50 text-forest-800 text-xs font-medium inline-flex items-center gap-1.5">
            <Eye className="w-4 h-4" /> 2. {showList ? 'Đang xem & sửa danh sách' : 'Xem và chỉnh sửa danh sách'}
          </button>
          <button onClick={() => setImportModalOpen(true)} className="h-9 px-3 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-xs font-medium inline-flex items-center gap-1.5">
            <Upload className="w-4 h-4" /> 3. Nhập biểu mẫu ({scope})
          </button>
        </div>
      </div>

      {/* Due / Future Legal Update Banners (ONLY from real manual import or verified legal scanner) */}
      {dueBatches.length > 0 && (
        <div className="bg-amber-50 rounded-xl border border-amber-300 p-3.5 space-y-2">
          {dueBatches.map((b) => (
            <div key={b.id} className="flex flex-wrap items-center justify-between gap-2">
              <div className="flex items-center gap-2 text-xs text-amber-950">
                <BellRing className="w-4 h-4 text-amber-600 shrink-0" />
                <span>
                  Văn bản <b>{b.document_name}</b> đã đến ngày hiệu lực ({formatDateVN(b.effective_date)}) — {b.items.length} thay đổi!
                </span>
              </div>
              <div className="flex items-center gap-2">
                <button onClick={() => setReviewBatch(b)} className="h-8 px-3 rounded-lg bg-amber-600 text-white text-xs font-semibold">
                  Mở bảng đối chiếu duyệt từng loài
                </button>
                <button
                  type="button"
                  onClick={() => void handleDeleteBatch(b)}
                  className="h-8 px-2.5 rounded-lg border border-red-200 bg-white hover:bg-red-50 text-red-600 text-xs font-medium inline-flex items-center gap-1"
                  title="Xóa văn bản chờ áp dụng này"
                >
                  <Trash2 className="w-3.5 h-3.5" /> Xóa
                </button>
              </div>
            </div>
          ))}
        </div>
      )}

      {/* Real Pending Legal Documents from legal_documents (with Delete button & policy summary) */}
      {scopePendingLegalDocs.length > 0 && (
        <div className="bg-sky-50 rounded-xl border border-sky-200 p-3 space-y-2 text-xs">
          <div className="font-semibold text-sky-950 flex items-center gap-1.5">
            <Clock className="w-4 h-4 text-sky-600" /> Văn bản pháp lý {scope} chờ hiệu lực ({scopePendingLegalDocs.length})
          </div>
          {scopePendingLegalDocs.map((d) => (
            <div key={d.id} className="bg-white rounded-lg border border-sky-200 p-2.5 flex flex-wrap items-start justify-between gap-2">
              <div className="space-y-0.5 flex-1 min-w-[220px]">
                <div>
                  <b>{d.code}</b> — {d.title} · Hiệu lực: <b>{formatDateVN(d.effective_date)}</b>
                </div>
                {d.policy_changes && <div className="text-[11px] text-slate-600">{d.policy_changes}</div>}
              </div>
              <button
                type="button"
                onClick={async () => {
                  if (!(await confirm(`Xóa văn bản chờ hiệu lực "${d.code}"?`))) return;
                  await deletePendingLegalDocument(d.id);
                  showToast(`Đã xóa văn bản "${d.code}"!`);
                }}
                className="h-7 px-2 rounded border border-red-200 hover:bg-red-50 text-red-600 inline-flex items-center gap-1 font-medium shrink-0"
              >
                <Trash2 className="w-3 h-3" /> Xóa
              </button>
            </div>
          ))}
        </div>
      )}

      {futureBatches.length > 0 && (
        <div className="bg-blue-50 rounded-xl border border-blue-200 p-3 space-y-2 text-xs">
          <div className="font-semibold text-blue-900 flex items-center gap-1.5">
            <Clock className="w-4 h-4 text-blue-600" /> Văn bản người dùng đã nhập chờ ngày hiệu lực ({futureBatches.length})
          </div>
          {futureBatches.map((b) => (
            <div key={b.id} className="bg-white rounded-lg border border-blue-200 p-2 flex flex-wrap items-center justify-between gap-2">
              <span><b>{b.document_name}</b> · Hiệu lực: <b>{formatDateVN(b.effective_date)}</b> ({b.items.length} thay đổi)</span>
              <div className="flex items-center gap-2">
                <button onClick={() => setReviewBatch(b)} className="text-blue-700 hover:underline font-medium">Xem trước đối chiếu</button>
                <button
                  type="button"
                  onClick={() => void handleDeleteBatch(b)}
                  className="h-7 px-2 rounded border border-red-200 hover:bg-red-50 text-red-600 inline-flex items-center gap-1 font-medium"
                  title="Xóa văn bản chờ áp dụng này"
                >
                  <Trash2 className="w-3 h-3" /> Xóa
                </button>
              </div>
            </div>
          ))}
        </div>
      )}

      {/* (2) Xem và chỉnh sửa danh sách chi tiết */}
      {showList && (
        <div className="bg-white rounded-xl border border-forest-200 overflow-hidden">
          <div className="px-4 py-2.5 bg-forest-100 border-b border-forest-200 flex flex-wrap items-center justify-between gap-2">
            <span className="font-semibold text-forest-900 text-sm">
              Danh sách Phân loại {scope === 'VN' ? 'Việt Nam' : 'CITES'} ({singleSpeciesCount} loài{genusRulesCount > 0 ? ` + ${genusRulesCount} quy tắc cấp Giống` : ''} · đang hiện {filteredRefs.length})
            </span>
            <div className="flex flex-wrap items-center gap-2">
              {genusRulesCount > 0 && (
                <label className="inline-flex items-center gap-1.5 text-xs font-medium text-amber-900 bg-amber-50 border border-amber-200 rounded px-2 py-1 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={showGenusRules}
                    onChange={(e) => setShowGenusRules(e.target.checked)}
                    className="accent-amber-600"
                  />
                  Hiện quy tắc cấp Giống ({genusRulesCount})
                </label>
              )}
              <div className="relative">
                <Search className="w-4 h-4 absolute left-2.5 top-1/2 -translate-y-1/2 text-slate-400" />
                <input value={search} onChange={(e) => setSearch(e.target.value)} placeholder="Tìm tên VN, tên khác, tên KH, nhóm..." className="h-8 pl-8 pr-3 rounded border border-forest-300 bg-white text-xs w-64" />
              </div>
            </div>
          </div>
          <div className="overflow-x-auto max-h-[500px] scroll-thin">
            <table className="min-w-full text-xs">
              <thead>
                <tr className="bg-forest-50 border-b border-forest-200 text-forest-900 sticky top-0">
                  <th className="px-3 py-2 font-semibold">Tên Việt Nam &amp; Tên khác</th>
                  <th className="px-3 py-2 font-semibold">Tên khoa học &amp; Tên KH cũ</th>
                  <th className="px-3 py-2 font-semibold">{scope === 'VN' ? 'Nhóm VN' : 'Phụ lục CITES'}</th>
                  <th className="px-3 py-2 font-semibold">Văn bản căn cứ</th>
                  <th className="px-3 py-2 font-semibold w-16">Sửa</th>
                </tr>
              </thead>
              <tbody>
                {filteredRefs.map((r) => {
                  const isCitesCodeInVn = String(r.vn_document_ref || '').trim().toUpperCase().startsWith('CITES');
                  const vnBasisDisplay = isCitesCodeInVn ? '—' : r.vn_document_ref || '—';
                  const citesBasisDisplay =
                    r.cites_document_ref || (isCitesCodeInVn ? r.vn_document_ref : 'CITES-CoP20');
                  const isGenus = r.taxon_rank === 'genus' || /\bspp?\.?$/i.test(r.scientific_name || '');
                  return (
                    <tr key={r.id} className={`border-b border-forest-100 ${isGenus ? 'bg-amber-50/40 hover:bg-amber-50/70' : 'hover:bg-forest-50/40'}`}>
                      <td className="px-3 py-2">
                        {r.vietnamese_name?.trim() ? (
                          <div className="font-medium text-forest-900 flex flex-wrap items-center gap-1.5">
                            {r.vietnamese_name}
                            {isGenus && (
                              <span className="text-[10px] font-semibold px-1.5 py-0.5 rounded bg-amber-100 text-amber-900 border border-amber-300">
                                Quy tắc cấp Giống
                              </span>
                            )}
                          </div>
                        ) : (
                          <div className="italic text-slate-400">Chưa có tên tiếng Việt</div>
                        )}
                        {r.other_names?.length > 0 && <div className="text-[11px] text-slate-500">Tên khác: {r.other_names.join(', ')}</div>}
                        {r.genus_rule_label && <div className="text-[10px] text-amber-800 italic">{r.genus_rule_label}</div>}
                      </td>
                      <td className="px-3 py-2">
                        <div className="italic">{r.scientific_name}</div>
                        {r.old_scientific_names?.length > 0 && <div className="text-[11px] italic text-slate-400">KH cũ: {r.old_scientific_names.join(', ')}</div>}
                      </td>
                      <td className="px-3 py-2 text-center font-semibold text-forest-800">
                        {scope === 'VN'
                          ? r.vn_group?.trim() || <span className="font-normal text-slate-400">Không thuộc nhóm VN</span>
                          : r.cites_appendix || 'Không'}
                      </td>
                      <td className="px-3 py-2 text-center text-slate-600">
                        {scope === 'VN' ? vnBasisDisplay : citesBasisDisplay}
                      </td>
                      <td className="px-3 py-2 text-center">
                        <button onClick={() => setEditingRef({ ...r })} className="w-7 h-7 inline-grid place-items-center rounded hover:bg-forest-100 text-forest-700"><Pencil className="w-3.5 h-3.5" /></button>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Edit Classification Ref Modal */}
      {editingRef && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center">
          <form
            onSubmit={async (e) => {
              e.preventDefault();
              await db.classification_refs.put({
                ...editingRef,
                vn_priority: computeVnPriorityForDoc(
                  editingRef.vn_group,
                  coreData?.activeVnDocCode,
                  editingRef.vn_priority
                ),
                updated_at: new Date().toISOString(),
                version: (editingRef.version || 1) + 1
              });
              if (editingRef.vn_group?.trim()) {
                await syncVnOptionsFromData([editingRef.vn_group.trim()]);
              }
              setEditingRef(null);
              showToast(`Đã cập nhật thông tin loài chuẩn "${editingRef.vietnamese_name}"!`);
            }}
            className="w-full max-w-lg bg-white rounded-xl shadow-xl border border-forest-200 overflow-hidden"
          >
            <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
              <h3 className="font-semibold text-forest-900 text-sm">Chỉnh sửa danh mục chuẩn ({scope})</h3>
              <button type="button" onClick={() => setEditingRef(null)}><X className="w-5 h-5 text-slate-500" /></button>
            </div>
            <div className="p-4 grid sm:grid-cols-2 gap-3 text-xs">
              <div>
                <label className="block text-slate-600 mb-1">Tên Việt Nam</label>
                <input required value={editingRef.vietnamese_name} onChange={(e) => setEditingRef({ ...editingRef, vietnamese_name: e.target.value })} className="w-full h-9 rounded border border-slate-300 px-2.5" />
              </div>
              <div>
                <label className="block text-slate-600 mb-1">Tên khoa học</label>
                <input required value={editingRef.scientific_name} onChange={(e) => setEditingRef({ ...editingRef, scientific_name: e.target.value })} className="w-full h-9 rounded border border-slate-300 px-2.5 italic" />
              </div>
              <div>
                <label className="block text-slate-600 mb-1">Tên gọi khác (cách nhau dấu phẩy)</label>
                <input value={(editingRef.other_names || []).join(', ')} onChange={(e) => setEditingRef({ ...editingRef, other_names: e.target.value.split(',').map((x) => x.trim()).filter(Boolean) })} className="w-full h-9 rounded border border-slate-300 px-2.5" />
              </div>
              <div>
                <label className="block text-slate-600 mb-1">Tên khoa học cũ (cách nhau dấu phẩy)</label>
                <input value={(editingRef.old_scientific_names || []).join(', ')} onChange={(e) => setEditingRef({ ...editingRef, old_scientific_names: e.target.value.split(',').map((x) => x.trim()).filter(Boolean) })} className="w-full h-9 rounded border border-slate-300 px-2.5 italic" />
              </div>
              <div>
                <label className="block text-slate-600 mb-1">Nhóm Việt Nam</label>
                <select value={editingRef.vn_group} onChange={(e) => setEditingRef({ ...editingRef, vn_group: e.target.value })} className="w-full h-9 rounded border border-slate-300 px-2 bg-white">
                  {[...new Set([...(coreData?.vnGroups || ['IB', 'IIB', 'Thông thường', 'Ưu tiên bảo vệ']), editingRef.vn_group].filter(Boolean))].map((g) => (
                    <option key={g} value={g}>{g}</option>
                  ))}
                </select>
              </div>
              <div>
                <label className="block text-slate-600 mb-1">Phụ lục CITES</label>
                <select value={editingRef.cites_appendix} onChange={(e) => setEditingRef({ ...editingRef, cites_appendix: e.target.value })} className="w-full h-9 rounded border border-slate-300 px-2 bg-white">
                  {[...new Set([...(coreData?.citesGroups || ['I', 'II', 'III', 'Không']), editingRef.cites_appendix].filter(Boolean))].map((g) => (
                    <option key={g} value={g}>{g}</option>
                  ))}
                </select>
              </div>
              <div className="sm:col-span-2">
                <label className="block text-slate-600 mb-1">Văn bản căn cứ</label>
                <input value={editingRef.vn_document_ref} onChange={(e) => setEditingRef({ ...editingRef, vn_document_ref: e.target.value })} className="w-full h-9 rounded border border-slate-300 px-2.5" />
              </div>
            </div>
            <div className="p-3 bg-forest-50 border-t border-forest-200 flex justify-end gap-2">
              <button type="button" onClick={() => setEditingRef(null)} className="h-9 px-3 rounded border border-slate-300 bg-white text-xs">Hủy</button>
              <button type="submit" className="h-9 px-4 rounded bg-forest-600 text-white text-xs font-medium">Lưu thay đổi</button>
            </div>
          </form>
        </div>
      )}

      {/* Import Legal Modal */}
      {importModalOpen && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center">
          <div className="w-full max-w-lg bg-white rounded-xl shadow-xl border border-forest-200 overflow-hidden">
            <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
              <h3 className="font-semibold text-forest-900 text-sm">Nhập biểu mẫu Phân loại {scope === 'VN' ? 'Việt Nam' : 'CITES'}</h3>
              <button onClick={() => setImportModalOpen(false)}><X className="w-5 h-5 text-slate-500" /></button>
            </div>
            <div className="p-4 space-y-3 text-xs">
              <p className="text-slate-600">
                Nếu <b>Ngày hiệu lực &gt; hôm nay ({formatDateVN(todayISO)})</b>, văn bản sẽ tự lưu vào trạng thái <b>Chờ áp dụng</b> và tự thông báo mở bảng đối chiếu khi đến ngày hiệu lực.
              </p>
              <div className="grid grid-cols-2 gap-2">
                <div>
                  <label className="block font-medium text-slate-700 mb-1">Số hiệu văn bản</label>
                  <input value={docName} onChange={(e) => setDocName(e.target.value)} className="w-full h-9 rounded border border-slate-300 px-2.5" />
                </div>
                <div>
                  <label className="block font-medium text-slate-700 mb-1">Ngày hiệu lực</label>
                  <DateInputVN value={effectiveDate} onChange={setEffectiveDate} />
                </div>
              </div>
              <div className="flex flex-wrap gap-2 pt-1">
                <label className="h-9 px-3.5 rounded-lg bg-forest-600 text-white font-medium inline-flex items-center gap-1.5 cursor-pointer">
                  <Upload className="w-4 h-4" /> Chọn file Excel (.xlsx)
                  <input type="file" accept=".xlsx,.xls" onChange={handleUploadExcel} className="hidden" />
                </label>
                <button
                  type="button"
                  onClick={() =>
                    processLegalRows([
                      { vn: 'Trăn đất', sci: 'Python bivittatus', newVal: scope === 'VN' ? 'IB' : 'I', actionHint: 'Đổi nhóm' },
                      { vn: 'Cầy vòi hương', sci: 'Paradoxurus hermaphroditus', newVal: scope === 'VN' ? 'Thông thường' : 'Không', actionHint: 'Bỏ nhóm' }
                    ])
                  }
                  className="h-9 px-3 rounded-lg border border-amber-300 bg-amber-50 text-amber-900 font-medium"
                >
                  Chạy thử mẫu đối chiếu
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Review Batch Modal */}
      {reviewBatch && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center overflow-y-auto">
          <div className="w-full max-w-3xl bg-white rounded-xl shadow-2xl border border-forest-200 overflow-hidden">
            <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
              <div className="font-semibold text-forest-900 text-sm">
                Đối chiếu văn bản {reviewBatch.document_name} ({reviewBatch.scope} · HL {formatDateVN(reviewBatch.effective_date)})
              </div>
              <button onClick={() => setReviewBatch(null)}><X className="w-5 h-5 text-slate-500" /></button>
            </div>
            <div className="overflow-x-auto max-h-[60vh]">
              <table className="min-w-full text-xs">
                <thead>
                  <tr className="bg-forest-50 border-b border-forest-200 text-forest-900">
                    <th className="px-3 py-2 font-semibold">Loài</th>
                    <th className="px-3 py-2 font-semibold">Thay đổi</th>
                    <th className="px-3 py-2 font-semibold">Cũ</th>
                    <th className="px-3 py-2 font-semibold">Mới</th>
                    <th className="px-3 py-2 font-semibold">Duyệt</th>
                  </tr>
                </thead>
                <tbody>
                  {reviewBatch.items.map((it) => (
                    <tr key={it.id} className="border-b border-forest-100">
                      <td className="px-3 py-2"><b>{it.vietnamese_name}</b> <span className="italic text-slate-500">({it.scientific_name})</span></td>
                      <td className="px-3 py-2 text-center">{it.change_type === 'added' ? 'Thêm mới' : it.change_type === 'removed' ? 'Bỏ nhóm' : 'Đổi nhóm'}</td>
                      <td className="px-3 py-2 text-center text-slate-500">{it.old_value}</td>
                      <td className="px-3 py-2 text-center font-bold text-forest-800">{it.new_value}</td>
                      <td className="px-3 py-2 text-center whitespace-nowrap">
                        {it.decision === 'pending' ? (
                          <div className="inline-flex gap-1.5">
                            <button onClick={() => handleDecisionItem(reviewBatch, it.id, 'approved')} className="h-7 px-2 rounded bg-forest-600 text-white inline-flex items-center gap-1"><CheckCircle2 className="w-3.5 h-3.5" /> Chấp thuận</button>
                            <button
                              onClick={() =>
                                setConfirmSkipState({
                                  itemLabel: `Thay đổi phân loại loài "${it.vietnamese_name}" (${it.old_value} → ${it.new_value})`,
                                  warningDetail: 'Mục thay đổi này sẽ bị bỏ qua và không cập nhật vào danh mục phân loại.',
                                  onConfirm: () => handleDecisionItem(reviewBatch, it.id, 'skipped')
                                })
                              }
                              className="h-7 px-2 rounded border border-slate-300 text-slate-600 inline-flex items-center gap-1"
                            >
                              <XCircle className="w-3.5 h-3.5" /> Bỏ qua
                            </button>
                          </div>
                        ) : (
                          <span className="font-semibold text-forest-700">{it.decision === 'approved' ? 'Đã áp dụng' : 'Đã bỏ qua'}</span>
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div className="p-3 bg-forest-50 border-t border-forest-200 flex justify-end">
              <button onClick={() => setReviewBatch(null)} className="h-9 px-4 rounded-lg bg-forest-600 text-white text-xs font-medium">Đóng</button>
            </div>
          </div>
        </div>
      )}
      <ConfirmSkipModal state={confirmSkipState} onCancel={() => setConfirmSkipState(null)} />
    </div>
  );
};
