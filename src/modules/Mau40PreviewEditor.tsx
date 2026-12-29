import React, { useEffect, useMemo, useState } from 'react';
import { useConfirm } from '../components/ConfirmProvider';
import { Check, Download, FileText, Plus, RotateCcw, Trash2, ShieldCheck, Undo2 } from 'lucide-react';
import type { ManagementUnitRecord } from '../db/database';
import { logAudit } from '../db/database';
import {
  buildMau40DraftFromDb,
  computeMau40Table12FromDraft,
  computeRowTotal,
  createEmptyMau40Section2Row,
  createEmptyMau40Section3Row,
  formatReportDateLine,
  getDocSuffixForUnit,
  getMau40UnitProfile,
  type Mau40DraftState,
  type Mau40Section2Row,
  type Mau40Section3Row,
  type Mau40Table11Row,
  type SignerRole
} from '../engines/reportDataEngine';
// Export helpers (excelStyleHelper, mau40WordHelper, reportPdfPrintHelper) are loaded via dynamic import() on click for faster startup (P2-1)
import { formatDateForFilename } from '../utils/formatters';
import { DateInputVN } from '../components/DateInputVN';
import { getBuiltinReportDueDates, setBuiltinReportDueDate } from '../utils/offlineGuard';

interface Props {
  units: ManagementUnitRecord[];
  showToast: (msg: string) => void;
}

export const Mau40PreviewEditor: React.FC<Props> = ({ units, showToast }) => {
  const confirm = useConfirm();
  const [unitId, setUnitId] = useState<string>('__ALL__');
  const [reportDate, setReportDate] = useState<string>(() => new Date().toISOString().slice(0, 10));
  const [dueDate, setDueDate] = useState<string>(() => {
    const saved = getBuiltinReportDueDates().mau40 || '';
    const m = saved.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    return m ? `${m[3]}/${m[2]}` : saved;
  });
  const [signerRole, setSignerRole] = useState<SignerRole>('head');
  const [draft, setDraft] = useState<Mau40DraftState | null>(null);
  const selectedUnitObj = useMemo(() => units.find((u) => u.id === unitId), [units, unitId]);
  const unitProfile = useMemo(
    () => getMau40UnitProfile(unitId, selectedUnitObj?.name),
    [unitId, selectedUnitObj?.name]
  );
  const [loading, setLoading] = useState<boolean>(true);
  const [exporting, setExporting] = useState<boolean>(false);
  const [exportingWord, setExportingWord] = useState<boolean>(false);
  const [isDirty, setIsDirty] = useState<boolean>(false);
  const [patchStatus, setPatchStatus] = useState<'pending' | 'approved' | 'reverted'>(() => {
    const saved = localStorage.getItem('mau40_patch_v2_status');
    if (saved === 'approved' || saved === 'reverted') return saved;
    return 'pending';
  });
  // *Test Mẫu 40 Word: cỡ chữ 13 ngoài bảng & Nơi nhận + Biểu 1.2 Ghi chú Tổng 1 dòng (bỏ chữ "có", giảm giãn cách)
  const [testWord13Status, setTestWord13Status] = useState<'pending' | 'accepted' | 'reverted'>(() => {
    const saved = localStorage.getItem('mau40_test_word13_status');
    if (saved === 'accepted' || saved === 'reverted') return saved;
    return 'pending';
  });
  const testWord13Active = testWord13Status !== 'reverted';

  // *Test v3 (Mẫu 40 & Mẫu 41): Bảng 1.1 thu gọn Ghi chú & Mục đích nuôi (Mã CITES 2 dòng, Mã cơ sở 1 dòng), Ngày cấp từ CITES BTĐDSH, Bảng 1.2 cỡ 11 & căn giữa Ghi chú, 1 cơ sở không tách qua 2 trang
  const [testV3Status, setTestV3Status] = useState<'pending' | 'accepted' | 'reverted'>(() => {
    const saved = localStorage.getItem('report_test_v3_status');
    if (saved === 'accepted' || saved === 'reverted') return saved;
    return 'pending';
  });
  const testV3Active = testV3Status !== 'reverted';

  // *Test đánh số trang Word & PDF (cỡ nhỏ 8.5pt, trừ trang đầu, nằm trong lề dưới không ảnh hưởng nội dung)
  const [testPageNumStatus, setTestPageNumStatus] = useState<'pending' | 'accepted' | 'reverted'>(() => {
    const saved = localStorage.getItem('report_test_pagenum_status');
    if (saved === 'accepted' || saved === 'reverted') return saved;
    return 'pending';
  });
  const testPageNumActive = testPageNumStatus !== 'reverted';

  const loadFromDb = async (
    targetUnitId = unitId,
    targetDate = reportDate,
    targetRole = signerRole,
    silent = true
  ) => {
    setLoading(true);
    try {
      const fresh = await buildMau40DraftFromDb({
        unitId: targetUnitId,
        reportDate: targetDate,
        signerRole: targetRole
      });
      fresh.pending_patch_enabled = patchStatus !== 'reverted';
      fresh.test_v3_enabled = testV3Active;
      setDraft(fresh);
      setIsDirty(false);
      if (!silent) {
        showToast('Đã tải lại toàn bộ dữ liệu thật mới nhất từ cơ sở dữ liệu!');
      }
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    void loadFromDb(unitId, reportDate, signerRole, true);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [unitId]);

  // Live update date line & subtitle year when user changes reportDate without wiping table edits
  const handleDateChange = (nextDate: string) => {
    setReportDate(nextDate);
    setDraft((prev) => {
      if (!prev) return prev;
      const { dateLine, yearText } = formatReportDateLine(nextDate);
      const nextSub = prev.report_subtitle.replace(/năm\s+([^\s\n]+)$/i, `năm ${yearText}`);
      return {
        ...prev,
        date_line: dateLine,
        report_subtitle: nextSub
      };
    });
  };

  // Live update signer role, title & auto-fill name from unit without wiping table edits
  const handleSignerRoleChange = (nextRole: SignerRole) => {
    setSignerRole(nextRole);
    const selectedUnit = units.find((u) => u.id === unitId);
    const prof = getMau40UnitProfile(unitId, selectedUnit?.name);
    const autoName = selectedUnit
      ? nextRole === 'head'
        ? selectedUnit.head_name || ''
        : selectedUnit.deputy_head_name || ''
      : '';
    setDraft((prev) =>
      prev
        ? {
            ...prev,
            signer_role: nextRole,
            signer_title_text: prof.getSignerTitleText(nextRole),
            signer_name: autoName || prev.signer_name
          }
        : prev
    );
  };

  const updateDraft = (patch: Partial<Mau40DraftState>) => {
    setDraft((prev) => (prev ? { ...prev, ...patch } : prev));
    setIsDirty(true);
  };

  const updateTable11Row = (rowId: string, patch: Partial<Mau40Table11Row>) => {
    setDraft((prev) => {
      if (!prev) return prev;
      return {
        ...prev,
        table11_rows: prev.table11_rows.map((r) => (r.id === rowId ? { ...r, ...patch } : r))
      };
    });
    setIsDirty(true);
  };

  const addTable11Row = () => {
    setDraft((prev) => {
      if (!prev) return prev;
      const last = prev.table11_rows[prev.table11_rows.length - 1];
      const newRow: Mau40Table11Row = {
        id: crypto.randomUUID(),
        commune: last?.commune || '',
        village: last?.village || '',
        facility_id: `custom-${Date.now()}`,
        owner_and_address: '',
        vietnamese_name: '',
        scientific_name: '',
        is_endangered_or_cites: true,
        is_growth_only: false,
        bm_duc: '0',
        bm_cai: '0',
        k_duc: '0',
        k_cai: '0',
        k_cxd: '0',
        facility_code: '',
        cites_code: '',
        issue_date: '',
        purpose_symbol: '',
        note: ''
      };
      return { ...prev, table11_rows: [...prev.table11_rows, newRow] };
    });
    setIsDirty(true);
  };

  const removeTable11Row = async (rowId: string) => {
    if (!(await confirm('Xác nhận xóa dòng này khỏi bản nháp Bảng 1.1?'))) return;
    setDraft((prev) => {
      if (!prev) return prev;
      return { ...prev, table11_rows: prev.table11_rows.filter((r) => r.id !== rowId) };
    });
    setIsDirty(true);
  };

  const updateSection2Row = (rowId: string, patch: Partial<Mau40Section2Row>) => {
    setDraft((prev) => {
      if (!prev) return prev;
      return {
        ...prev,
        section2_rows: prev.section2_rows.map((r) => (r.id === rowId ? { ...r, ...patch } : r))
      };
    });
    setIsDirty(true);
  };

  const updateSection3Row = (rowId: string, patch: Partial<Mau40Section3Row>) => {
    setDraft((prev) => {
      if (!prev) return prev;
      return {
        ...prev,
        section3_rows: prev.section3_rows.map((r) => (r.id === rowId ? { ...r, ...patch } : r))
      };
    });
    setIsDirty(true);
  };

  const table12Live = useMemo(() => {
    if (!draft) {
      return {
        groupI: [],
        groupII: [],
        totalIndividuals: 0,
        totalFacilities: 0,
        multiSpeciesFacilityCount: 0,
        autoTotalNote: ''
      };
    }
    return computeMau40Table12FromDraft(draft.table11_rows, draft.table12_notes);
  }, [draft]);

  const handleExport = async () => {
    if (!draft) return;
    setExporting(true);
    try {
      const safeUnit = (draft.unit_name || 'BaoCao')
        .replace(/[^a-zA-Z0-9\u00C0-\u1EF9]+/g, '_')
        .slice(0, 35);
      const fileName = `Bao_cao_Mau_so_40_${safeUnit}_${formatDateForFilename()}.xlsx`;
      const { exportMau40ReportExcel } = await import('../utils/excelStyleHelper');
      await exportMau40ReportExcel({ ...draft, test_v3_enabled: testV3Active }, fileName);
      await logAudit(
        'EXPORT_MAU_40',
        'reports',
        unitId,
        `Xuất Báo cáo Mẫu số 40 (.xlsx) WYSIWYG — ${draft.unit_name} (${draft.table11_rows.length} dòng Bảng 1.1)`
      );
      showToast(`Đã xuất Báo cáo Mẫu số 40 (.xlsx) khớp 100% bản xem trước!`);
    } catch (err: any) {
      showToast(`Lỗi xuất Báo cáo Mẫu số 40: ${err?.message || 'Thử lại sau'}`);
    } finally {
      setExporting(false);
    }
  };

  const handleExportWord = async () => {
    if (!draft) return;
    setExportingWord(true);
    try {
      const unitSlug = (draft.unit_name || 'Toan_Chi_Cuc')
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .replace(/đ/g, 'd')
        .replace(/Đ/g, 'D')
        .replace(/[^a-zA-Z0-9]+/g, '_')
        .slice(0, 35);
      const fname = `Bao_cao_Mau_40_${unitSlug}_${formatDateForFilename()}.docx`;
      const { exportMau40Word } = await import('../utils/mau40WordHelper');
      await exportMau40Word(draft, fname, {
        testWord13AndT12: testWord13Active,
        testV3: testV3Active,
        testPageNum: testPageNumActive
      });
      await logAudit(
        'EXPORT_MAU_40_WORD',
        'reports',
        unitId,
        `Xuất Báo cáo Mẫu số 40 (.docx) cho ${draft.unit_name} (${draft.table11_rows.length} dòng loài)`
      );
      showToast(`Đã xuất Báo cáo Mẫu số 40 (.docx) khớp 100% bản xem trước!`);
    } catch (err: any) {
      showToast(`Lỗi xuất Word Báo cáo Mẫu số 40: ${err?.message || 'Thử lại sau'}`);
    } finally {
      setExportingWord(false);
    }
  };

  if (loading || !draft) {
    return (
      <div className="bg-white rounded-xl border border-forest-200 p-6 text-sm text-slate-500">
        Đang tổng hợp dữ liệu thật từ IndexedDB cho Báo cáo Mẫu số 40...
      </div>
    );
  }

  return (
    <div className="space-y-4">
      {/* Sticky Filter & Export Toolbar */}
      <div className="bg-emerald-50/80 rounded-xl border border-emerald-300 p-4 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div>
            <h3 className="font-semibold text-emerald-950 text-sm flex items-center gap-2">
              Báo cáo Mẫu số 40 (Thông tư 65/2026/TT-BNNMT) — Xem trước &amp; Chỉnh sửa toàn bộ (WYSIWYG)
              {isDirty && (
                <span className="text-[11px] font-medium px-2 py-0.5 rounded bg-amber-100 text-amber-800 border border-amber-300">
                  Đang có chỉnh sửa trên bản nháp
                </span>
              )}
            </h3>
            <p className="text-xs text-emerald-800/90 mt-0.5 flex items-center gap-1">
              <ShieldCheck className="w-3.5 h-3.5 shrink-0" />
              100% dữ liệu thật từ IndexedDB. Mọi chỉnh sửa dưới đây chỉ áp dụng cho bản báo cáo xuất ra, tuyệt đối không làm thay đổi dữ liệu lõi.
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => void loadFromDb(unitId, reportDate, signerRole, false)}
              className="h-9 px-3 rounded-lg border border-emerald-400 bg-white hover:bg-emerald-50 text-emerald-900 text-xs font-medium inline-flex items-center gap-1.5"
            >
              <RotateCcw className="w-3.5 h-3.5" /> Tải lại từ dữ liệu gốc
            </button>
            <button
              type="button"
              disabled={exporting}
              onClick={handleExport}
              className="h-9 px-4 rounded-lg bg-emerald-700 hover:bg-emerald-800 disabled:bg-slate-400 text-white text-xs font-semibold inline-flex items-center gap-1.5 shadow-sm"
            >
              <Download className="w-4 h-4" />
              {exporting ? 'Đang tạo file Excel...' : 'Xuất Báo cáo Mẫu số 40 (.xlsx)'}
            </button>
            <button
              type="button"
              disabled={exportingWord}
              onClick={handleExportWord}
              className="h-9 px-4 rounded-lg bg-blue-600 hover:bg-blue-700 disabled:bg-slate-400 text-white text-xs font-semibold inline-flex items-center gap-1.5 shadow-sm"
            >
              <FileText className="w-4 h-4" />
              {exportingWord ? 'Đang tạo file Word...' : 'Xuất Word (.docx)'}
            </button>
            <button
              type="button"
              onClick={async () => {
                if (!draft) return;
                try {
                  const unitSlug = (draft.unit_name || 'HaiPhong')
                    .normalize('NFD')
                    .replace(/[\u0300-\u036f]/g, '')
                    .replace(/[đĐ]/g, 'd')
                    .replace(/[^a-zA-Z0-9]+/g, '_')
                    .slice(0, 35);
                  const yearTag = reportDate?.slice(0, 4) || String(new Date().getFullYear());
                  const pdfName = `Mau_40_${unitSlug}_${yearTag}_${formatDateForFilename()}.pdf`;
                  const { exportMau40Pdf } = await import('../utils/reportPdfPrintHelper');
      await exportMau40Pdf(draft, pdfName, {
                    testWord13AndT12: testWord13Active,
                    testV3: testV3Active,
                    testPageNum: testPageNumActive
                  });
                  showToast(`Đã tạo và tải xuống file PDF "${pdfName}"!`);
                } catch (err: any) {
                  showToast(`Lỗi xuất PDF Mẫu 40: ${err?.message || 'Thử lại sau'}`);
                }
              }}
              className="h-9 px-4 rounded-lg bg-rose-600 hover:bg-rose-700 text-white text-xs font-semibold inline-flex items-center gap-1.5 shadow-sm"
            >
              <FileText className="w-4 h-4" /> Xuất PDF
            </button>
          </div>
        </div>

        <div className="grid sm:grid-cols-2 lg:grid-cols-4 gap-3 text-xs">
          <div>
            <label className="block font-medium text-slate-700 mb-1">Đơn vị quản lý báo cáo</label>
            <select
              value={unitId}
              onChange={(e) => setUnitId(e.target.value)}
              className="w-full h-9 rounded-lg border border-emerald-300 bg-white px-2.5"
            >
              <option value="__ALL__">Chi cục Kiểm lâm Hải Phòng</option>
              {units
                .filter((u) => !/^chi\s*cục\s*kiểm\s*lâm\s*(tp\.?\s*|thành\s*phố\s*)?hải\s*phòng$/i.test(u.name.trim()))
                .map((u) => (
                <option key={u.id} value={u.id}>
                  {u.name}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label className="block font-medium text-slate-700 mb-1">Ngày báo cáo</label>
            <DateInputVN
              value={reportDate}
              onChange={handleDateChange}
              placeholder="Để trống nếu chưa điền ngày..."
              className="w-full h-9 rounded-lg border border-emerald-300 bg-white px-2.5 text-xs"
            />
          </div>

          <div>
            <label className="block font-medium text-slate-700 mb-1">Chức danh Người ký</label>
            <select
              value={signerRole}
              onChange={(e) => handleSignerRoleChange(e.target.value as SignerRole)}
              className="w-full h-9 rounded-lg border border-emerald-300 bg-white px-2.5"
            >
              <option value="head">{unitProfile.headLabel}</option>
              <option value="deputy">{unitProfile.deputyLabel}</option>
            </select>
          </div>

          <div>
            <label className="block font-medium text-slate-700 mb-1">Hạn nộp báo cáo</label>
            <input
              value={dueDate}
              onChange={(e) => {
                const val = e.target.value;
                setDueDate(val);
                setBuiltinReportDueDate('mau40', val);
              }}
              onBlur={() => {
                if (dueDate.trim()) {
                  showToast(`Đã lưu lịch nộp Báo cáo Mẫu 40 hàng năm (${dueDate.trim()}) — tự nhắc trước 2 ngày!`);
                }
              }}
              placeholder="VD: 15/12 hoặc 15/06, 15/12"
              className="w-full h-9 rounded-lg border border-emerald-300 bg-white px-2.5 text-xs"
            />
          </div>
        </div>

        {/* Pending Export Patch Approval / Revert Bar (standard principle for all periodic report edits) */}
        {patchStatus === 'pending' && (
          <div className="pt-2.5 border-t border-emerald-200/80 flex flex-wrap items-center justify-between gap-2 text-xs">
            <div className="text-amber-950 bg-amber-50 border border-amber-300 rounded-lg px-2.5 py-1.5 flex-1 min-w-[260px]">
              <b>Đang bật bản chỉnh sửa tạm thời (chờ phê duyệt):</b> Ô <code>5=6+7+8+9+10</code> cỡ <b>9</b> (1 dòng); ô Ghi chú dòng Tổng Biểu 1.2 (<code>M:O</code>) cỡ <b>10.5</b> (1 dòng); Tên người ký cỡ <b>13</b> (1 dòng, căn giữa dưới <i>Địa điểm khai thác</i>).
            </div>
            <div className="flex flex-wrap items-center gap-1.5">
              <button
                type="button"
                onClick={() => {
                  setPatchStatus('approved');
                  localStorage.setItem('mau40_patch_v2_status', 'approved');
                  updateDraft({ pending_patch_enabled: true });
                  showToast('Đã phê duyệt và áp dụng cố định bản chỉnh sửa Mẫu số 40!');
                }}
                className="h-8 px-3 rounded-lg bg-emerald-700 hover:bg-emerald-800 text-white font-semibold inline-flex items-center gap-1"
              >
                <Check className="w-3.5 h-3.5" /> Duyệt áp dụng chỉnh sửa
              </button>
              <button
                type="button"
                onClick={() => {
                  setPatchStatus('reverted');
                  localStorage.setItem('mau40_patch_v2_status', 'reverted');
                  updateDraft({ pending_patch_enabled: false });
                  showToast('Đã quay lại định dạng trước khi chỉnh sửa!');
                }}
                className="h-8 px-3 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 font-medium inline-flex items-center gap-1"
              >
                <Undo2 className="w-3.5 h-3.5" /> Quay lại trước khi sửa
              </button>
            </div>
          </div>
        )}
        {patchStatus === 'reverted' && (
          <div className="pt-2 border-t border-emerald-200/80 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600">
            <span>Đang xuất theo <b>định dạng trước khi sửa</b> (đã hủy bản chỉnh sửa tạm thời).</span>
            <button
              type="button"
              onClick={() => {
                setPatchStatus('pending');
                localStorage.setItem('mau40_patch_v2_status', 'pending');
                updateDraft({ pending_patch_enabled: true });
                showToast('Đã bật lại bản chỉnh sửa tạm thời để kiểm tra!');
              }}
              className="text-emerald-700 hover:underline font-medium"
            >
              Thử lại bản chỉnh sửa mới
            </button>
          </div>
        )}
        {/* *Test Mẫu 40 Word Banner: Chấp nhận / Không */}
        {testWord13Status === 'pending' && (
          <div className="pt-2.5 border-t border-emerald-200/80 flex flex-wrap items-center justify-between gap-2 text-xs">
            <div className="text-amber-950 bg-amber-50 border border-amber-300 rounded-lg px-2.5 py-1.5 flex-1 min-w-[260px]">
              <b>*Test (đang bật trên bản xuất Word Mẫu 40):</b> Toàn bộ chữ ngoài bảng biểu &amp; ngoài <i>Nơi nhận</i> dùng <b>cỡ chữ 13</b>; Biểu 1.2 căn chỉnh dòng Ghi chú của Tổng gọn trên <b>1 hàng</b> (bỏ chữ <i>&ldquo;có&rdquo;</i>, giảm giãn cách ký tự).
            </div>
            <div className="flex items-center gap-1.5">
              <button
                type="button"
                onClick={() => {
                  setTestWord13Status('accepted');
                  localStorage.setItem('mau40_test_word13_status', 'accepted');
                  showToast('Đã Chấp nhận áp dụng chính thức bản *Test xuất Word Mẫu 40!');
                }}
                className="h-8 px-3 rounded-lg bg-emerald-700 hover:bg-emerald-800 text-white font-semibold inline-flex items-center gap-1"
              >
                <Check className="w-3.5 h-3.5" /> Chấp nhận
              </button>
              <button
                type="button"
                onClick={() => {
                  setTestWord13Status('reverted');
                  localStorage.setItem('mau40_test_word13_status', 'reverted');
                  showToast('Đã chọn Không — quay lại định dạng Word Mẫu 40 trước khi *Test!');
                }}
                className="h-8 px-3 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-slate-700 font-semibold inline-flex items-center gap-1"
              >
                <Undo2 className="w-3.5 h-3.5" /> Không
              </button>
            </div>
          </div>
        )}
        {/* *Test đánh số trang Word & PDF Banner: Chấp nhận / Không */}
        {testPageNumStatus === 'pending' && (
          <div className="pt-2.5 border-t border-emerald-200/80 flex flex-wrap items-center justify-between gap-2 text-xs">
            <div className="text-indigo-950 bg-indigo-50 border border-indigo-300 rounded-lg px-2.5 py-1.5 flex-1 min-w-[260px]">
              <b>*Test (Đánh số trang Word &amp; PDF):</b> Tự động đánh số trang cỡ nhỏ (8.5pt, căn giữa lề dưới), <b>không đánh số trang đầu</b>, nằm hoàn toàn trong vùng lề sẵn có nên không làm thay đổi hay xuống dòng nội dung.
            </div>
            <div className="flex items-center gap-1.5">
              <button
                type="button"
                onClick={() => {
                  setTestPageNumStatus('accepted');
                  localStorage.setItem('report_test_pagenum_status', 'accepted');
                  showToast('Đã Chấp nhận áp dụng cố định đánh số trang khi xuất Word & PDF!');
                }}
                className="h-8 px-3 rounded-lg bg-emerald-700 hover:bg-emerald-800 text-white font-semibold inline-flex items-center gap-1"
              >
                <Check className="w-3.5 h-3.5" /> Chấp nhận
              </button>
              <button
                type="button"
                onClick={() => {
                  setTestPageNumStatus('reverted');
                  localStorage.setItem('report_test_pagenum_status', 'reverted');
                  showToast('Đã chọn Không — tắt đánh số trang khi xuất Word & PDF!');
                }}
                className="h-8 px-3 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-slate-700 font-semibold inline-flex items-center gap-1"
              >
                <Undo2 className="w-3.5 h-3.5" /> Không
              </button>
            </div>
          </div>
        )}
        {/* *Test v3 Banner: Chấp nhận / Không */}
        {testV3Status === 'pending' && (
          <div className="pt-2.5 border-t border-emerald-200/80 flex flex-wrap items-center justify-between gap-2 text-xs">
            <div className="text-blue-950 bg-blue-50 border border-blue-300 rounded-lg px-2.5 py-1.5 flex-1 min-w-[260px]">
              <b>*Test (Mẫu 40 — Excel &amp; Word):</b> Bảng 1.1 thu gọn <i>Ghi chú</i> &amp; <i>Mục đích nuôi</i> để <i>Mã số/ GCN BTĐDSH</i> gọn 2 dòng &amp; <i>Mã số cơ sở</i> không ngắt dòng, lấy đúng <i>Ngày cấp</i> từ CITES BTĐDSH; Bảng 1.2 toàn bộ <b>cỡ chữ 11</b> &amp; cột <i>Ghi chú</i> căn giữa; chống tách 1 cơ sở qua 2 trang.
            </div>
            <div className="flex items-center gap-1.5">
              <button
                type="button"
                onClick={() => {
                  setTestV3Status('accepted');
                  localStorage.setItem('report_test_v3_status', 'accepted');
                  updateDraft({ test_v3_enabled: true });
                  showToast('Đã Chấp nhận áp dụng chính thức bản *Test Mẫu 40 & Mẫu 41!');
                }}
                className="h-8 px-3 rounded-lg bg-emerald-700 hover:bg-emerald-800 text-white font-semibold inline-flex items-center gap-1"
              >
                <Check className="w-3.5 h-3.5" /> Chấp nhận
              </button>
              <button
                type="button"
                onClick={() => {
                  setTestV3Status('reverted');
                  localStorage.setItem('report_test_v3_status', 'reverted');
                  updateDraft({ test_v3_enabled: false });
                  showToast('Đã chọn Không — quay lại định dạng trước khi *Test!');
                }}
                className="h-8 px-3 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-slate-700 font-semibold inline-flex items-center gap-1"
              >
                <Undo2 className="w-3.5 h-3.5" /> Không
              </button>
            </div>
          </div>
        )}
      </div>

      {/* WYSIWYG Document Sheet */}
      <div className="bg-white rounded-xl border border-forest-200 shadow-sm p-5 space-y-5">
        {/* Document Header Block */}
        <div className="grid md:grid-cols-2 gap-4 items-start">
          <div className="text-center space-y-1">
            <input
              value={draft.governing_agency}
              onChange={(e) => updateDraft({ governing_agency: e.target.value })}
              className="w-full text-center text-xs font-medium text-slate-800 bg-transparent border border-transparent hover:border-forest-200 focus:border-forest-400 focus:bg-forest-50/30 rounded px-2 py-0.5 outline-none"
            />
            <input
              value={draft.unit_name}
              onChange={(e) =>
                updateDraft({
                  unit_name: e.target.value,
                  doc_suffix: getDocSuffixForUnit(e.target.value)
                })
              }
              className="w-full text-center text-xs font-bold uppercase text-slate-950 bg-transparent border border-transparent hover:border-forest-200 focus:border-forest-400 focus:bg-forest-50/30 rounded px-2 py-0.5 outline-none"
            />
            <div className="w-36 mx-auto border-b border-black pt-0.5" />
            <div className="flex items-center justify-center gap-1.5 pt-0.5">
              <label className="inline-flex items-center gap-1 text-[11px] text-slate-600 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={draft.include_doc_number}
                  onChange={(e) => updateDraft({ include_doc_number: e.target.checked })}
                  className="accent-forest-600"
                />
                Số báo cáo:
              </label>
              {draft.include_doc_number ? (
                <div className="inline-flex items-center border border-forest-300 bg-white rounded px-1.5 py-0.5 text-xs">
                  <span className="text-slate-600 mr-1">Số:</span>
                  <input
                    value={draft.doc_number}
                    onChange={(e) => updateDraft({ doc_number: e.target.value })}
                    placeholder=""
                    className="w-12 text-center text-xs text-slate-900 outline-none"
                  />
                  <input
                    value={draft.doc_suffix}
                    onChange={(e) => updateDraft({ doc_suffix: e.target.value })}
                    className="w-24 text-xs font-medium text-forest-800 outline-none"
                    title="Tự động điền theo Đơn vị quản lý (có thể sửa nhanh nếu cần)"
                  />
                </div>
              ) : (
                <span className="text-[11px] text-slate-400 italic">(Không in số báo cáo)</span>
              )}
            </div>
          </div>

          <div className="text-center space-y-1">
            <div className="text-xs font-bold text-slate-900">CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</div>
            <div>
              <span className="inline-block text-xs font-bold text-slate-900 border-b border-black pb-0.5">
                Độc lập - Tự do - Hạnh phúc
              </span>
            </div>
            <input
              value={draft.date_line}
              onChange={(e) => updateDraft({ date_line: e.target.value })}
              className="w-full text-center text-xs italic text-slate-800 bg-transparent border border-transparent hover:border-forest-200 focus:border-forest-400 focus:bg-forest-50/30 rounded px-2 py-0.5 outline-none"
            />
          </div>
        </div>

        {/* Title & Subtitle */}
        <div className="text-center space-y-1 max-w-3xl mx-auto">
          <input
            value={draft.report_title}
            onChange={(e) => updateDraft({ report_title: e.target.value })}
            className="w-full text-center text-base font-bold text-slate-950 bg-transparent border border-transparent hover:border-forest-200 focus:border-forest-400 rounded px-2 py-0.5 outline-none"
          />
          <textarea
            rows={2}
            value={draft.report_subtitle}
            onChange={(e) => updateDraft({ report_subtitle: e.target.value })}
            className="w-full text-center text-xs font-bold text-slate-900 bg-transparent border border-transparent hover:border-forest-200 focus:border-forest-400 rounded px-2 py-1 outline-none resize-y leading-snug"
          />
          <div className="w-40 mx-auto border-b border-black pt-0.5" />
          <textarea
            rows={draft.recipient.includes('\n') ? 2 : 1}
            value={draft.recipient}
            onChange={(e) => updateDraft({ recipient: e.target.value })}
            className="w-full mt-2 text-center text-xs font-semibold text-slate-900 bg-transparent border border-transparent hover:border-forest-200 focus:border-forest-400 rounded px-2 py-0.5 outline-none resize-y leading-snug whitespace-pre"
          />
        </div>

        {/* SECTION I: TABLE 1.1 */}
        <div className="space-y-2">
          <input
            value={draft.section1_title}
            onChange={(e) => updateDraft({ section1_title: e.target.value })}
            className="w-full text-xs font-bold text-forest-950 bg-transparent border border-transparent hover:border-forest-200 focus:border-forest-400 rounded px-1.5 py-0.5 outline-none"
          />
          <div className="flex flex-wrap items-center justify-between gap-2">
            <input
              value={draft.table11_title}
              onChange={(e) => updateDraft({ table11_title: e.target.value })}
              className="flex-1 min-w-[260px] text-xs font-semibold text-slate-900 bg-transparent border border-transparent hover:border-forest-200 focus:border-forest-400 rounded px-1.5 py-0.5 outline-none"
            />
            <button
              type="button"
              onClick={addTable11Row}
              className="h-7 px-2.5 rounded bg-forest-600 hover:bg-forest-700 text-white text-[11px] font-medium inline-flex items-center gap-1"
            >
              <Plus className="w-3.5 h-3.5" /> Thêm dòng Bảng 1.1
            </button>
          </div>

          <div className="overflow-x-auto scroll-thin border border-slate-300 rounded-lg">
            <table className="min-w-[1380px] w-full text-[11px] border-collapse">
              <thead className="bg-slate-100 text-slate-900">
                <tr>
                  <th rowSpan={3} className="border border-slate-300 px-1.5 py-1.5 text-center w-9">TT</th>
                  <th rowSpan={3} className="border border-slate-300 px-1.5 py-1.5 text-center w-28">Xã/Phường &amp; Thôn (Nhóm)</th>
                  <th rowSpan={3} className="border border-slate-300 px-1.5 py-1.5 text-center min-w-[175px]">Họ tên và địa chỉ chủ cơ sở nuôi</th>
                  <th colSpan={2} className="border border-slate-300 px-1.5 py-1 text-center">Tên loài nuôi</th>
                  <th colSpan={6} className="border border-slate-300 px-1.5 py-1 text-center">Số lượng cá thể nuôi</th>
                  <th rowSpan={3} className="border border-slate-300 px-1.5 py-1.5 text-center w-24">Mã số cơ sở nuôi, trồng</th>
                  <th rowSpan={3} className="border border-slate-300 px-1.5 py-1.5 text-center w-24">Mã số/GCN CITES</th>
                  <th rowSpan={3} className="border border-slate-300 px-1.5 py-1.5 text-center w-24">Ngày cấp</th>
                  <th rowSpan={3} className="border border-slate-300 px-1.5 py-1.5 text-center w-16">Mục đích nuôi</th>
                  <th rowSpan={3} className="border border-slate-300 px-1.5 py-1.5 text-center w-28">Ghi chú</th>
                  <th rowSpan={3} className="border border-slate-300 px-1 py-1.5 text-center w-8">Xóa</th>
                </tr>
                <tr>
                  <th rowSpan={2} className="border border-slate-300 px-1.5 py-1 text-center min-w-[120px]">Tên tiếng Việt</th>
                  <th rowSpan={2} className="border border-slate-300 px-1.5 py-1 text-center min-w-[120px]">Tên khoa học</th>
                  <th rowSpan={2} className="border border-slate-300 px-1 py-1 text-center w-14">Tổng</th>
                  <th colSpan={2} className="border border-slate-300 px-1 py-1 text-center">Bố mẹ</th>
                  <th colSpan={3} className="border border-slate-300 px-1 py-1 text-center">Các cá thể khác</th>
                </tr>
                <tr>
                  <th className="border border-slate-300 px-1 py-1 text-center w-12">Đực</th>
                  <th className="border border-slate-300 px-1 py-1 text-center w-12">Cái</th>
                  <th className="border border-slate-300 px-1 py-1 text-center w-12">Đực</th>
                  <th className="border border-slate-300 px-1 py-1 text-center w-12">Cái</th>
                  <th className="border border-slate-300 px-1 py-1 text-center w-14">Chưa XĐ</th>
                </tr>
              </thead>
              <tbody>
                {draft.table11_rows.map((row, idx) => {
                  const rowTotal = computeRowTotal(row);
                  return (
                    <tr key={row.id} className="hover:bg-forest-50/40">
                      <td className="border border-slate-300 px-1 py-1 text-center font-medium text-slate-600">{idx + 1}</td>
                      <td className="border border-slate-300 p-1 space-y-0.5">
                        <input
                          value={row.commune}
                          onChange={(e) => updateTable11Row(row.id, { commune: e.target.value })}
                          placeholder="Xã/Phường"
                          className="w-full px-1 py-0.5 text-[10px] font-semibold bg-forest-50/40 rounded border border-transparent focus:border-forest-400 outline-none"
                        />
                        <input
                          value={row.village}
                          onChange={(e) => updateTable11Row(row.id, { village: e.target.value })}
                          placeholder="Thôn/TDP"
                          className="w-full px-1 py-0.5 text-[10px] italic bg-transparent rounded border border-transparent focus:border-forest-400 outline-none"
                        />
                        <label className="flex items-center gap-1 text-[10px] text-slate-600 cursor-pointer">
                          <input
                            type="checkbox"
                            checked={row.is_endangered_or_cites}
                            onChange={(e) => updateTable11Row(row.id, { is_endangered_or_cites: e.target.checked })}
                            className="accent-forest-600"
                          />
                          Nhóm I (CITES/NCQH)
                        </label>
                      </td>
                      <td className="border border-slate-300 p-1">
                        <textarea
                          rows={2}
                          value={row.owner_and_address}
                          onChange={(e) => updateTable11Row(row.id, { owner_and_address: e.target.value })}
                          className="w-full px-1 py-0.5 bg-transparent rounded focus:bg-white focus:ring-1 focus:ring-forest-400 outline-none resize-y leading-snug"
                        />
                      </td>
                      <td className="border border-slate-300 p-1">
                        <input
                          value={row.vietnamese_name}
                          onChange={(e) => updateTable11Row(row.id, { vietnamese_name: e.target.value })}
                          className="w-full px-1 py-0.5 bg-transparent rounded focus:bg-white focus:ring-1 focus:ring-forest-400 outline-none"
                        />
                      </td>
                      <td className="border border-slate-300 p-1">
                        <input
                          value={row.scientific_name}
                          onChange={(e) => updateTable11Row(row.id, { scientific_name: e.target.value })}
                          className="w-full px-1 py-0.5 italic bg-transparent rounded focus:bg-white focus:ring-1 focus:ring-forest-400 outline-none"
                        />
                      </td>
                      <td className="border border-slate-300 px-1 py-1 text-center font-bold text-forest-900 bg-forest-50/40">
                        {rowTotal}
                      </td>
                      {(['bm_duc', 'bm_cai', 'k_duc', 'k_cai', 'k_cxd'] as const).map((field) => (
                        <td key={field} className="border border-slate-300 p-0.5">
                          <input
                            value={row[field]}
                            onChange={(e) => updateTable11Row(row.id, { [field]: e.target.value })}
                            className="w-full text-center px-0.5 py-0.5 bg-transparent rounded focus:bg-white focus:ring-1 focus:ring-forest-400 outline-none"
                          />
                        </td>
                      ))}
                      <td className="border border-slate-300 p-1">
                        <input
                          value={row.facility_code}
                          onChange={(e) => updateTable11Row(row.id, { facility_code: e.target.value })}
                          className="w-full text-center px-1 py-0.5 bg-transparent rounded focus:bg-white focus:ring-1 focus:ring-forest-400 outline-none"
                        />
                      </td>
                      <td className="border border-slate-300 p-1">
                        <input
                          value={row.cites_code}
                          onChange={(e) => updateTable11Row(row.id, { cites_code: e.target.value })}
                          className="w-full text-center px-1 py-0.5 bg-transparent rounded focus:bg-white focus:ring-1 focus:ring-forest-400 outline-none"
                        />
                      </td>
                      <td className="border border-slate-300 p-1">
                        <input
                          value={row.issue_date}
                          onChange={(e) => updateTable11Row(row.id, { issue_date: e.target.value })}
                          placeholder="dd/mm/yyyy"
                          className="w-full text-center px-1 py-0.5 bg-transparent rounded focus:bg-white focus:ring-1 focus:ring-forest-400 outline-none"
                        />
                      </td>
                      <td className="border border-slate-300 p-1">
                        <input
                          value={row.purpose_symbol}
                          onChange={(e) => updateTable11Row(row.id, { purpose_symbol: e.target.value })}
                          placeholder="(T)"
                          className="w-full text-center px-1 py-0.5 bg-transparent rounded focus:bg-white focus:ring-1 focus:ring-forest-400 outline-none"
                        />
                      </td>
                      <td className="border border-slate-300 p-1">
                        <input
                          value={row.note}
                          onChange={(e) => updateTable11Row(row.id, { note: e.target.value })}
                          className="w-full px-1 py-0.5 bg-transparent rounded focus:bg-white focus:ring-1 focus:ring-forest-400 outline-none"
                        />
                      </td>
                      <td className="border border-slate-300 p-1 text-center">
                        <button
                          type="button"
                          onClick={() => removeTable11Row(row.id)}
                          className="text-red-500 hover:text-red-700 p-0.5"
                          title="Xóa dòng này khỏi bản báo cáo"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </td>
                    </tr>
                  );
                })}
                {draft.table11_rows.length === 0 && (
                  <tr>
                    <td colSpan={17} className="p-5 text-center text-slate-500 italic">
                      Không phát sinh cơ sở nuôi nào trong phạm vi lọc. Bấm "+ Thêm dòng Bảng 1.1" nếu cần nhập bổ sung.
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </div>

        {/* TABLE 1.2 (Auto-aggregated live from Table 1.1) */}
        <div className="space-y-2">
          <input
            value={draft.table12_title}
            onChange={(e) => updateDraft({ table12_title: e.target.value })}
            className="w-full text-xs font-semibold text-slate-900 bg-transparent border border-transparent hover:border-forest-200 focus:border-forest-400 rounded px-1.5 py-0.5 outline-none"
          />
          <div className="overflow-x-auto scroll-thin border border-slate-300 rounded-lg">
            <table className="w-full text-[11px] border-collapse">
              <thead className="bg-slate-100 text-slate-900">
                <tr>
                  <th rowSpan={2} className="border border-slate-300 px-2 py-1.5 text-center w-12">TT</th>
                  <th colSpan={2} className="border border-slate-300 px-2 py-1 text-center">Tên loài</th>
                  <th rowSpan={2} className="border border-slate-300 px-2 py-1.5 text-center w-36">Tổng số cá thể</th>
                  <th rowSpan={2} className="border border-slate-300 px-2 py-1.5 text-center w-36">Tổng số cơ sở nuôi</th>
                  <th rowSpan={2} className="border border-slate-300 px-2 py-1.5 text-center">Ghi chú (sửa trực tiếp)</th>
                </tr>
                <tr>
                  <th className="border border-slate-300 px-2 py-1 text-center">Tên tiếng Việt</th>
                  <th className="border border-slate-300 px-2 py-1 text-center">Tên khoa học</th>
                </tr>
              </thead>
              <tbody>
                <tr className="bg-forest-50 font-bold text-forest-950">
                  <td className="border border-slate-300 px-2 py-1 text-center">I</td>
                  <td colSpan={5} className="border border-slate-300 px-2 py-1">
                    Loài nguy cấp, quý, hiếm; loài thuộc Phụ lục CITES
                  </td>
                </tr>
                {table12Live.groupI.length === 0 ? (
                  <tr>
                    <td colSpan={6} className="border border-slate-300 px-3 py-2 text-center italic text-slate-400">
                      Không phát sinh
                    </td>
                  </tr>
                ) : (
                  table12Live.groupI.map((sp, i) => (
                    <tr key={sp.id}>
                      <td className="border border-slate-300 px-2 py-1 text-center">{i + 1}</td>
                      <td className="border border-slate-300 px-2 py-1">{sp.vietnamese_name}</td>
                      <td className="border border-slate-300 px-2 py-1 italic">{sp.scientific_name}</td>
                      <td className="border border-slate-300 px-2 py-1 text-center font-medium">{sp.total_individuals}</td>
                      <td className="border border-slate-300 px-2 py-1 text-center">{sp.total_facilities}</td>
                      <td className="border border-slate-300 p-1">
                        <input
                          value={draft.table12_notes[sp.id] || ''}
                          onChange={(e) =>
                            updateDraft({
                              table12_notes: { ...draft.table12_notes, [sp.id]: e.target.value }
                            })
                          }
                          className="w-full px-1.5 py-0.5 bg-transparent rounded focus:bg-white focus:ring-1 focus:ring-forest-400 outline-none"
                        />
                      </td>
                    </tr>
                  ))
                )}

                <tr className="bg-forest-50 font-bold text-forest-950">
                  <td className="border border-slate-300 px-2 py-1 text-center">II</td>
                  <td colSpan={5} className="border border-slate-300 px-2 py-1">
                    Động vật rừng thông thường
                  </td>
                </tr>
                {table12Live.groupII.length === 0 ? (
                  <tr>
                    <td colSpan={6} className="border border-slate-300 px-3 py-2 text-center italic text-slate-400">
                      Không phát sinh
                    </td>
                  </tr>
                ) : (
                  table12Live.groupII.map((sp, i) => (
                    <tr key={sp.id}>
                      <td className="border border-slate-300 px-2 py-1 text-center">{i + 1}</td>
                      <td className="border border-slate-300 px-2 py-1">{sp.vietnamese_name}</td>
                      <td className="border border-slate-300 px-2 py-1 italic">{sp.scientific_name}</td>
                      <td className="border border-slate-300 px-2 py-1 text-center font-medium">{sp.total_individuals}</td>
                      <td className="border border-slate-300 px-2 py-1 text-center">{sp.total_facilities}</td>
                      <td className="border border-slate-300 p-1">
                        <input
                          value={draft.table12_notes[sp.id] || ''}
                          onChange={(e) =>
                            updateDraft({
                              table12_notes: { ...draft.table12_notes, [sp.id]: e.target.value }
                            })
                          }
                          className="w-full px-1.5 py-0.5 bg-transparent rounded focus:bg-white focus:ring-1 focus:ring-forest-400 outline-none"
                        />
                      </td>
                    </tr>
                  ))
                )}

                <tr className="bg-slate-100 font-bold text-slate-900">
                  <td colSpan={3} className="border border-slate-300 px-2 py-1.5 text-center">Tổng</td>
                  <td className="border border-slate-300 px-2 py-1.5 text-center">{table12Live.totalIndividuals}</td>
                  <td className="border border-slate-300 px-2 py-1.5 text-center" title="Số cơ sở nuôi duy nhất thực tế (không tính trùng cơ sở nuôi nhiều loài)">
                    {table12Live.totalFacilities}
                  </td>
                  <td className="border border-slate-300 p-1">
                    <input
                      value={draft.table12_total_note ?? table12Live.autoTotalNote}
                      onChange={(e) => updateDraft({ table12_total_note: e.target.value })}
                      placeholder="Ghi chú dòng Tổng..."
                      className="w-full px-1.5 py-0.5 font-normal italic text-slate-700 bg-transparent rounded focus:bg-white focus:ring-1 focus:ring-forest-400 outline-none"
                    />
                  </td>
                </tr>
              </tbody>
            </table>
          </div>
        </div>

        {/* SECTION II: PLANTING */}
        <div className="space-y-2">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <input
              value={draft.section2_title}
              onChange={(e) => updateDraft({ section2_title: e.target.value })}
              className="flex-1 min-w-[260px] text-xs font-bold text-forest-950 bg-transparent border border-transparent hover:border-forest-200 focus:border-forest-400 rounded px-1.5 py-0.5 outline-none"
            />
            <button
              type="button"
              onClick={() => updateDraft({ section2_rows: [...draft.section2_rows, createEmptyMau40Section2Row()] })}
              className="h-7 px-2.5 rounded border border-forest-300 bg-forest-50 hover:bg-forest-100 text-forest-800 text-[11px] font-medium inline-flex items-center gap-1"
            >
              <Plus className="w-3.5 h-3.5" /> Thêm dòng Mục II
            </button>
          </div>
          <div className="overflow-x-auto scroll-thin border border-slate-300 rounded-lg">
            <table className="min-w-[1150px] w-full text-[11px] border-collapse">
              <thead className="bg-slate-100 text-slate-900">
                <tr>
                  <th className="border border-slate-300 px-1.5 py-1.5 w-9">TT</th>
                  <th className="border border-slate-300 px-1.5 py-1.5">Tên tổ chức, cá nhân trồng</th>
                  <th className="border border-slate-300 px-1.5 py-1.5">Tên phổ thông</th>
                  <th className="border border-slate-300 px-1.5 py-1.5">Tên khoa học</th>
                  <th className="border border-slate-300 px-1.5 py-1.5 w-16">Số lượng</th>
                  <th className="border border-slate-300 px-1.5 py-1.5 w-16">ĐVT</th>
                  <th className="border border-slate-300 px-1.5 py-1.5 w-16">DT (ha)</th>
                  <th className="border border-slate-300 px-1.5 py-1.5 w-16">Năm trồng</th>
                  <th className="border border-slate-300 px-1.5 py-1.5 w-24">Mã số CS</th>
                  <th className="border border-slate-300 px-1.5 py-1.5 w-24">Mã CITES</th>
                  <th className="border border-slate-300 px-1.5 py-1.5 w-24">Ngày cấp</th>
                  <th className="border border-slate-300 px-1.5 py-1.5 w-20">Mục đích</th>
                  <th className="border border-slate-300 px-1.5 py-1.5">Ghi chú</th>
                  <th className="border border-slate-300 px-1 py-1.5 w-8">Xóa</th>
                </tr>
              </thead>
              <tbody>
                {draft.section2_rows.map((r, i) => (
                  <tr key={r.id}>
                    <td className="border border-slate-300 px-1 py-1 text-center">{i + 1}</td>
                    {(
                      [
                        'owner_name',
                        'common_name',
                        'scientific_name',
                        'quantity',
                        'unit',
                        'area_ha',
                        'plant_year',
                        'facility_code',
                        'cites_code',
                        'issue_date',
                        'purpose',
                        'note'
                      ] as const
                    ).map((k) => (
                      <td key={k} className="border border-slate-300 p-0.5">
                        <input
                          value={r[k]}
                          onChange={(e) => updateSection2Row(r.id, { [k]: e.target.value })}
                          className={`w-full px-1 py-0.5 bg-transparent rounded focus:bg-white focus:ring-1 focus:ring-forest-400 outline-none ${
                            k === 'scientific_name' ? 'italic' : ''
                          }`}
                        />
                      </td>
                    ))}
                    <td className="border border-slate-300 p-1 text-center">
                      <button
                        type="button"
                        onClick={async () => {
                          if (!(await confirm('Xác nhận xóa dòng này khỏi Mục II?'))) return;
                          updateDraft({ section2_rows: draft.section2_rows.filter((x) => x.id !== r.id) });
                        }}
                        className="text-red-500 hover:text-red-700"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </td>
                  </tr>
                ))}
                {draft.section2_rows.length === 0 && (
                  <tr>
                    <td colSpan={14} className="p-3 text-center text-slate-400 italic">
                      Không phát sinh (khi xuất sẽ giữ khung bảng trống chuẩn Mẫu 40)
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </div>

        {/* SECTION III: WILD HARVEST */}
        <div className="space-y-2">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <input
              value={draft.section3_title}
              onChange={(e) => updateDraft({ section3_title: e.target.value })}
              className="flex-1 min-w-[260px] text-xs font-bold text-forest-950 bg-transparent border border-transparent hover:border-forest-200 focus:border-forest-400 rounded px-1.5 py-0.5 outline-none"
            />
            <button
              type="button"
              onClick={() => updateDraft({ section3_rows: [...draft.section3_rows, createEmptyMau40Section3Row()] })}
              className="h-7 px-2.5 rounded border border-forest-300 bg-forest-50 hover:bg-forest-100 text-forest-800 text-[11px] font-medium inline-flex items-center gap-1"
            >
              <Plus className="w-3.5 h-3.5" /> Thêm dòng Mục III
            </button>
          </div>
          <div className="overflow-x-auto scroll-thin border border-slate-300 rounded-lg">
            <table className="min-w-[1050px] w-full text-[11px] border-collapse">
              <thead className="bg-slate-100 text-slate-900">
                <tr>
                  <th className="border border-slate-300 px-1.5 py-1.5 w-9">TT</th>
                  <th className="border border-slate-300 px-1.5 py-1.5">Tổ chức, cá nhân khai thác</th>
                  <th className="border border-slate-300 px-1.5 py-1.5">Địa chỉ</th>
                  <th className="border border-slate-300 px-1.5 py-1.5">Tên phổ thông</th>
                  <th className="border border-slate-300 px-1.5 py-1.5">Tên khoa học</th>
                  <th className="border border-slate-300 px-1.5 py-1.5">Loại mẫu vật</th>
                  <th className="border border-slate-300 px-1.5 py-1.5 w-20">Số lượng</th>
                  <th className="border border-slate-300 px-1.5 py-1.5 w-16">ĐVT</th>
                  <th className="border border-slate-300 px-1.5 py-1.5">Địa điểm khai thác</th>
                  <th className="border border-slate-300 px-1.5 py-1.5">Ghi chú</th>
                  <th className="border border-slate-300 px-1 py-1.5 w-8">Xóa</th>
                </tr>
              </thead>
              <tbody>
                {draft.section3_rows.map((r, i) => (
                  <tr key={r.id}>
                    <td className="border border-slate-300 px-1 py-1 text-center">{i + 1}</td>
                    {(
                      [
                        'org_name',
                        'org_address',
                        'common_name',
                        'scientific_name',
                        'specimen_type',
                        'quantity',
                        'unit',
                        'location',
                        'note'
                      ] as const
                    ).map((k) => (
                      <td key={k} className="border border-slate-300 p-0.5">
                        <input
                          value={r[k]}
                          onChange={(e) => updateSection3Row(r.id, { [k]: e.target.value })}
                          className={`w-full px-1 py-0.5 bg-transparent rounded focus:bg-white focus:ring-1 focus:ring-forest-400 outline-none ${
                            k === 'scientific_name' ? 'italic' : ''
                          }`}
                        />
                      </td>
                    ))}
                    <td className="border border-slate-300 p-1 text-center">
                      <button
                        type="button"
                        onClick={async () => {
                          if (!(await confirm('Xác nhận xóa dòng này khỏi Mục III?'))) return;
                          updateDraft({ section3_rows: draft.section3_rows.filter((x) => x.id !== r.id) });
                        }}
                        className="text-red-500 hover:text-red-700"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </td>
                  </tr>
                ))}
                {draft.section3_rows.length === 0 && (
                  <tr>
                    <td colSpan={11} className="p-3 text-center text-slate-400 italic">
                      Không phát sinh (khi xuất sẽ giữ khung bảng trống chuẩn Mẫu 40)
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </div>

        {/* Footer & Signature Block (NO "(Ký, ghi rõ họ tên và đóng dấu)" line!) */}
        <div className="grid md:grid-cols-2 gap-6 pt-4 border-t border-slate-200 items-start">
          <div>
            <label className="block text-[11px] font-semibold text-slate-600 mb-1">Nơi nhận (chỉnh sửa mỗi dòng)</label>
            <textarea
              rows={4}
              value={draft.recipients_lines.join('\n')}
              onChange={(e) => updateDraft({ recipients_lines: e.target.value.split('\n') })}
              className="w-full text-xs text-slate-800 border border-slate-200 rounded-lg p-2 focus:border-forest-400 outline-none"
            />
          </div>
          <div className="text-center space-y-1">
            <textarea
              rows={2}
              value={draft.signer_title_text}
              onChange={(e) => updateDraft({ signer_title_text: e.target.value })}
              placeholder="HẠT TRƯỞNG / ĐỘI TRƯỞNG / CHI CỤC TRƯỞNG..."
              className="w-full max-w-xs mx-auto block text-center text-xs font-bold uppercase text-slate-900 bg-transparent border border-dashed border-slate-300 hover:border-forest-400 focus:border-forest-500 rounded px-2 py-1 outline-none resize-none leading-snug"
            />
            <div className="h-14 flex items-center justify-center text-[11px] text-slate-400 italic select-none">
              (Khoảng trống ký &amp; đóng dấu — không in dòng ghi chú ký tên)
            </div>
            <input
              value={draft.signer_name}
              onChange={(e) => updateDraft({ signer_name: e.target.value })}
              placeholder="Nhập họ tên người ký..."
              className="w-full max-w-xs mx-auto text-center text-xs font-bold text-slate-950 border border-dashed border-slate-300 hover:border-forest-400 focus:border-forest-500 rounded px-2 py-1 outline-none"
            />
          </div>
        </div>
      </div>
    </div>
  );
};
