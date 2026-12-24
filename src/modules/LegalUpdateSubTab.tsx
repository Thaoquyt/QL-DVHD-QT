import React, { useMemo, useState } from 'react';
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
  XCircle
} from 'lucide-react';
import {
  db,
  type LegalDomain,
  type LegalRelationType,
  type LegalUpdateProposalRecord
} from '../db/database';
import {
  applyLegalProposal,
  checkLegalRegistryUpdates,
  deletePendingLegalDocument,
  dismissDetectedLegalAlert,
  downloadLegalImportTemplateExcel,
  exportAffectedFacilitiesExcel,
  getAutoCheckLegalEnabled,
  getLastLegalCheckAt,
  getLegalRegistryUrl,
  getStoredDetectedLegalAlerts,
  importManualLegalProposal,
  LEGAL_ALERTS_EVENT,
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
  ADDED: { label: 'Loài mới bổ sung', cls: 'bg-emerald-100 text-emerald-800 border-emerald-300' },
  RENAMED: { label: 'Đổi tên / Đồng nghĩa', cls: 'bg-amber-100 text-amber-900 border-amber-300' },
  REMOVED: { label: 'Đưa ra khỏi phụ lục', cls: 'bg-slate-200 text-slate-700 border-slate-300' }
};

const DOC_STATUS_BADGE: Record<string, { label: string; cls: string }> = {
  ACTIVE: { label: 'Đang áp dụng', cls: 'bg-emerald-100 text-emerald-800 border-emerald-300' },
  APPLIED: { label: 'Đã áp dụng', cls: 'bg-emerald-100 text-emerald-800 border-emerald-300' },
  PENDING_EFFECTIVE: { label: 'Chờ hiệu lực', cls: 'bg-amber-100 text-amber-900 border-amber-300' },
  READY_TO_APPLY: { label: 'Sẵn sàng áp dụng', cls: 'bg-red-100 text-red-800 border-red-300' },
  SUPERSEDED: { label: 'Hết hiệu lực (Bị thay thế)', cls: 'bg-slate-200 text-slate-600 border-slate-300' }
};

export const LegalUpdateSubTab: React.FC<Props> = ({ onOpenFacility, showToast }) => {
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
  const [detectedAlerts, setDetectedAlerts] = useState<DetectedLegalAlert[]>(() =>
    getStoredDetectedLegalAlerts(false)
  );

  React.useEffect(() => {
    const syncAlerts = () => setDetectedAlerts(getStoredDetectedLegalAlerts(false));
    window.addEventListener(LEGAL_ALERTS_EVENT, syncAlerts);
    return () => window.removeEventListener(LEGAL_ALERTS_EVENT, syncAlerts);
  }, []);

  const data = useLiveQuery(async () => {
    const [docs, proposals] = await Promise.all([
      db.legal_documents.filter((d) => !d.is_deleted).toArray(),
      db.legal_update_proposals.filter((p) => !p.is_deleted).toArray()
    ]);
    return {
      docs: [...docs].sort((a, b) => (a.effective_date || '').localeCompare(b.effective_date || '')),
      proposals: [...proposals].sort((a, b) => (b.updated_at || '').localeCompare(a.updated_at || ''))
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

  const parsedEntries: LegalDiffEntry[] = useMemo(() => {
    if (!activeProposal?.changes_json) return [];
    try {
      const arr = JSON.parse(activeProposal.changes_json);
      return Array.isArray(arr) ? arr : [];
    } catch {
      return [];
    }
  }, [activeProposal]);

  const filteredEntries = useMemo(() => {
    return parsedEntries.filter((e) => {
      if (kindFilter && e.change_kind !== kindFilter) return false;
      if (onlyAffected && e.affected_facilities_count === 0) return false;
      return true;
    });
  }, [parsedEntries, kindFilter, onlyAffected]);

  const isRowChecked = (id: string) => (id in checkedIds ? checkedIds[id] : true);

  const selectedEntries = useMemo(
    () => parsedEntries.filter((e) => isRowChecked(e.id)),
    [parsedEntries, checkedIds]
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

  const handleApplyProposal = async () => {
    if (!activeProposal) return;
    if (selectedEntries.length === 0) {
      showToast('Vui lòng tích chọn ít nhất 1 loài để áp dụng!');
      return;
    }
    const todayISO = new Date().toISOString().slice(0, 10);
    if (activeProposal.effective_date > todayISO) {
      const okEarly = window.confirm(
        `Văn bản ${activeProposal.doc_code} có hiệu lực từ ${formatDateVN(
          activeProposal.effective_date
        )}, bạn có chắc muốn áp dụng trước thời hạn không?\n(Hệ thống sẽ TỰ ĐỘNG tải xuống 1 file sao lưu JSON đầy đủ trước khi cập nhật).`
      );
      if (!okEarly) return;
    } else {
      const ok = window.confirm(
        `Áp dụng ${selectedEntries.length} thay đổi từ văn bản ${activeProposal.doc_code} vào Danh mục loài?\nHệ thống sẽ TỰ ĐỘNG tải xuống 1 bản sao lưu JSON đầy đủ trước khi ghi dữ liệu.`
      );
      if (!ok) return;
    }

    setApplying(true);
    try {
      const res = await applyLegalProposal(activeProposal, selectedEntries);
      showToast(
        `Đã sao lưu (${res.backupFileName}) và áp dụng ${res.appliedCount} loài từ ${activeProposal.doc_code}${
          res.syncedDrive ? ' · Đã đồng bộ Google Drive!' : '!'
        }`
      );
    } catch (err: any) {
      showToast(err?.message || 'Lỗi áp dụng cập nhật pháp lý');
    } finally {
      setApplying(false);
    }
  };

  const vnDocs = (data?.docs || []).filter((d) => d.domain === 'VN_APPENDIX');
  const citesDocs = (data?.docs || []).filter((d) => d.domain === 'CITES_APPENDIX');

  return (
    <div className="space-y-4">
      {/* 1. Online Auto-Check Config & Manual Import Toolbar */}
      <div className="bg-white rounded-xl border border-forest-200 p-4 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="font-semibold text-forest-900 text-sm flex items-center gap-1.5">
            <Scale className="w-4 h-4 text-forest-600" />
            Tự động rà soát &amp; Cập nhật Phụ lục Việt Nam / Phụ lục CITES (0 đồng · Offline-first)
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
              <Upload className="w-3.5 h-3.5" /> Nhập thủ công (Excel / JSON)
            </button>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2 text-xs">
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
            className="flex-1 min-w-[240px] h-9 rounded-lg border border-slate-300 px-3"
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
            className="h-9 px-3 rounded-lg border border-forest-300 bg-white hover:bg-forest-50 text-forest-800 font-medium"
          >
            Lưu URL
          </button>
          <button
            type="button"
            disabled={checking}
            onClick={handleCheckNow}
            className="h-9 px-3.5 rounded-lg bg-forest-600 hover:bg-forest-700 disabled:bg-slate-400 text-white font-semibold inline-flex items-center gap-1.5"
          >
            <RefreshCw className={`w-4 h-4 ${checking ? 'animate-spin' : ''}`} />
            {checking ? 'Đang quét...' : 'Kiểm tra cập nhật ngay'}
          </button>
        </div>

        <div className="flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600">
          <label className="inline-flex items-center gap-2 cursor-pointer">
            <input
              type="checkbox"
              checked={autoCheck}
              onChange={(e) => {
                setAutoCheck(e.target.checked);
                setAutoCheckLegalEnabled(e.target.checked);
              }}
              className="accent-[#2f7a47] w-4 h-4"
            />
            <span>Tự động kiểm tra văn bản mới khi mở app có mạng (giới hạn 1 lần / 24 giờ)</span>
          </label>
          <span>
            Kiểm tra gần nhất:{' '}
            <b>{getLastLegalCheckAt() ? formatDateTimeVN(getLastLegalCheckAt()) : 'Chưa kiểm tra'}</b>
          </span>
        </div>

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
                <label className="block text-slate-600 mb-1 font-medium">Ngày ban hành (dd/mm/yyyy)</label>
                <DateInputVN value={mIssued} onChange={setMIssued} />
              </div>
              <div>
                <label className="block text-slate-600 mb-1 font-medium">Ngày hiệu lực (dd/mm/yyyy)</label>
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
                    onClick={() => {
                      dismissDetectedLegalAlert(alert.id);
                      setDetectedAlerts(getStoredDetectedLegalAlerts(false));
                      showToast('Đã đánh dấu Đã xem / Bỏ qua cảnh báo.');
                    }}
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
                          {(doc.status === 'PENDING_EFFECTIVE' || doc.status === 'READY_TO_APPLY') && (
                            <button
                              type="button"
                              onClick={async () => {
                                if (!window.confirm(`Xóa văn bản chờ hiệu lực "${doc.code}"?`)) return;
                                await deletePendingLegalDocument(doc.id);
                                showToast(`Đã xóa văn bản "${doc.code}"!`);
                              }}
                              className="w-6 h-6 grid place-items-center rounded hover:bg-red-50 text-red-600"
                              title={`Xóa văn bản chờ hiệu lực ${doc.code}`}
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
                      {applying ? 'Đang sao lưu & áp dụng...' : `Áp dụng các nội dung đã chọn (${selectedEntries.length})`}
                    </button>
                    <button
                      type="button"
                      onClick={async () => {
                        await db.legal_update_proposals.update(activeProposal.id, {
                          status: 'DISMISSED',
                          updated_at: new Date().toISOString(),
                          version: (activeProposal.version || 1) + 1
                        });
                        showToast(`Đã bỏ qua đề xuất ${activeProposal.doc_code}.`);
                      }}
                      className="h-9 px-2.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-slate-600 inline-flex items-center gap-1"
                    >
                      <XCircle className="w-4 h-4" /> Bỏ qua
                    </button>
                  </>
                )}
              </div>
            </div>

            {/* Policy-level changes summary & Quick Upload Official Appendix I */}
            {(activeProposal.policy_changes || parsedEntries.length === 0) && (
              <div className="p-3 rounded-lg bg-sky-50/70 border border-sky-200 text-xs flex flex-wrap items-center justify-between gap-3">
                <div className="space-y-1 flex-1 min-w-[240px]">
                  <div className="font-semibold text-sky-950">Tóm tắt thay đổi cấp văn bản ({activeProposal.doc_code}):</div>
                  <p className="text-slate-700 leading-relaxed">
                    {activeProposal.policy_changes || 'Chưa có danh sách loài chi tiết — vui lòng nạp Phụ lục chính thức (.xlsx/.json) để tự động đối chiếu từng loài.'}
                  </p>
                </div>
                {activeProposal.status !== 'APPLIED' && (
                  <label className="h-9 px-3.5 rounded-lg bg-blue-600 hover:bg-blue-700 text-white font-semibold inline-flex items-center gap-1.5 cursor-pointer shrink-0">
                    <Upload className="w-4 h-4" /> Nạp Phụ lục I chính thức (.xlsx/.json) để tự động đối chiếu từng loài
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
                  <option value="">Tất cả loại biến động ({parsedEntries.length})</option>
                  <option value="UPGRADED">Nâng bậc bảo vệ</option>
                  <option value="DOWNGRADED">Hạ bậc bảo vệ</option>
                  <option value="ADDED">Loài mới bổ sung</option>
                  <option value="RENAMED">Đổi tên / Đồng nghĩa</option>
                  <option value="REMOVED">Đưa ra khỏi phụ lục</option>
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
                    parsedEntries.forEach((e) => (next[e.id] = true));
                    setCheckedIds(next);
                  }}
                  className="text-forest-700 hover:underline font-medium"
                >
                  Chọn tất cả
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
                  {filteredEntries.map((entry) => {
                    const badge = CHANGE_BADGE[entry.change_kind];
                    const isExpanded = expandedImpactId === entry.id;
                    const canEdit = activeProposal.status !== 'APPLIED';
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
                              checked={isRowChecked(entry.id)}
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
                                  placeholder="Tên tiếng Việt..."
                                  className="w-full h-7 px-1.5 rounded border border-slate-200 focus:border-forest-400 font-semibold text-forest-950 outline-none"
                                />
                                <input
                                  value={entry.scientific_name}
                                  onChange={(e) => void patchEntry({ scientific_name: e.target.value })}
                                  placeholder="Tên khoa học..."
                                  className="w-full h-7 px-1.5 rounded border border-slate-200 focus:border-forest-400 italic text-slate-700 outline-none"
                                />
                                <input
                                  value={entry.note}
                                  onChange={(e) => void patchEntry({ note: e.target.value })}
                                  placeholder="Ghi chú thay đổi..."
                                  className="w-full h-7 px-1.5 rounded border border-slate-200 focus:border-forest-400 text-[11px] text-slate-600 outline-none"
                                />
                              </>
                            ) : (
                              <>
                                <div className="font-semibold text-forest-950">{entry.vietnamese_name_new}</div>
                                <div className="italic text-slate-500">{entry.scientific_name}</div>
                                {entry.note && <div className="text-[11px] text-slate-600 mt-0.5">{entry.note}</div>}
                              </>
                            )}
                          </td>
                          <td className="px-2 py-2 text-center whitespace-nowrap">
                            <span className={`px-2 py-0.5 rounded border font-semibold text-[11px] ${badge.cls}`}>
                              {badge.label}
                            </span>
                          </td>
                          <td className="px-2.5 py-2 text-center">
                            <div className="text-[11px] text-slate-700">VN: <b>{entry.vn_group_old}</b></div>
                            <div className="text-[11px] text-slate-600">CITES: <b>{entry.cites_old}</b></div>
                            {entry.vietnamese_name_old && entry.vietnamese_name_old !== '—' && entry.vietnamese_name_old !== entry.vietnamese_name_new && (
                              <div className="text-[10px] text-slate-400">{entry.vietnamese_name_old}</div>
                            )}
                          </td>
                          <td className="px-2.5 py-1.5">
                            {canEdit ? (
                              <div className="grid grid-cols-2 gap-1.5">
                                <div>
                                  <label className="block text-[10px] text-slate-500 mb-0.5">Nhóm VN mới</label>
                                  <select
                                    value={entry.vn_group_new || 'Thông thường'}
                                    onChange={(e) => void patchEntry({ vn_group_new: e.target.value })}
                                    className="w-full h-7 rounded border border-slate-300 bg-white px-1 text-[11px] font-semibold text-forest-900"
                                  >
                                    <option value="—">— (Giữ nguyên)</option>
                                    <option value="IB">IB</option>
                                    <option value="IIB">IIB</option>
                                    <option value="Ưu tiên bảo vệ">Ưu tiên bảo vệ</option>
                                    <option value="Thông thường">Thông thường</option>
                                  </select>
                                </div>
                                <div>
                                  <label className="block text-[10px] text-slate-500 mb-0.5">Phụ lục CITES</label>
                                  <select
                                    value={entry.cites_new || 'Không'}
                                    onChange={(e) => void patchEntry({ cites_new: e.target.value })}
                                    className="w-full h-7 rounded border border-slate-300 bg-white px-1 text-[11px] font-semibold text-forest-900"
                                  >
                                    <option value="—">— (Giữ nguyên)</option>
                                    <option value="I">I</option>
                                    <option value="II">II</option>
                                    <option value="III">III</option>
                                    <option value="Không">Không</option>
                                  </select>
                                </div>
                              </div>
                            ) : (
                              <div className="text-center">
                                <div className="font-bold text-forest-900">VN: {entry.vn_group_new}</div>
                                <div className="font-bold text-forest-800">CITES: {entry.cites_new}</div>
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
                  {filteredEntries.length === 0 && (
                    <tr>
                      <td colSpan={activeProposal.status !== 'APPLIED' ? 7 : 6} className="p-6 text-center text-slate-500">
                        {parsedEntries.length === 0
                          ? 'Chưa có danh sách loài chi tiết — hãy bấm "Nạp Phụ lục I chính thức (.xlsx/.json)" hoặc "+ Thêm dòng thay đổi" ở trên.'
                          : 'Không có loài thay đổi nào khớp bộ lọc đang chọn.'}
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          </div>
        )}
      </div>
    </div>
  );
};
