import React, { useEffect, useMemo, useState } from 'react';
import { useConfirm } from '../components/ConfirmProvider';
import {
  AlertTriangle,
  Building2,
  Check,
  Download,
  ExternalLink,
  FileText,
  Plus,
  RotateCcw,
  Search,
  Trash2,
  Undo2
} from 'lucide-react';
import { logAudit, type Facility, type ManagementUnitRecord } from '../db/database';
import {
  buildMau41ReportsFromDb,
  formatMau41DateLine,
  type Mau41AnimalRow,
  type Mau41FacilityReportDraft,
  type Mau41PlantRow
} from '../engines/reportDataEngine';
// Export helpers (mau41ExportHelper, reportPdfPrintHelper) are loaded via dynamic import() on click for faster startup (P2-1)
import { formatDateForFilename, getEffectiveFacilityCode } from '../utils/formatters';
import { sortFacilitiesABC } from '../utils/facilitySort';
import { DateInputVN } from '../components/DateInputVN';
import { SmartAutocomplete } from '../components/AutocompleteInput';
import { getBuiltinReportDueDates, setBuiltinReportDueDate } from '../utils/offlineGuard';

interface Props {
  units: ManagementUnitRecord[];
  facilities: Facility[];
  showToast: (msg: string) => void;
  onOpenFacility?: (facilityId: string) => void;
}

export const Mau41PreviewEditor: React.FC<Props> = ({
  units,
  facilities,
  showToast,
  onOpenFacility
}) => {
  const confirm = useConfirm();
  const [mode, setMode] = useState<'unit' | 'facility'>('unit');
  const [unitId, setUnitId] = useState<string>(units[0]?.id || '__ALL__');
  const [facilityQuery, setFacilityQuery] = useState<string>('');
  const [selectedFacilityIds, setSelectedFacilityIds] = useState<string[]>([]);
  const [locationName, setLocationName] = useState<string>('Hải Phòng');
  const [reportDate, setReportDate] = useState<string>(() => new Date().toISOString().slice(0, 10));
  const [dueDate, setDueDate] = useState<string>(() => {
    const saved = getBuiltinReportDueDates().mau41 || '';
    const m = saved.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    return m ? `${m[3]}/${m[2]}` : saved;
  });

  const [reports, setReports] = useState<Mau41FacilityReportDraft[]>([]);
  const [skippedFacilities, setSkippedFacilities] = useState<
    Array<{ id: string; code: string; name: string; reasons: string[] }>
  >([]);
  const [activeIdx, setActiveIdx] = useState<number>(0);
  const [loading, setLoading] = useState<boolean>(false);
  const [exporting, setExporting] = useState<null | 'excel_all' | 'word_all' | 'excel_one' | 'word_one'>(null);
  // *Thử nghiệm 1: cỡ chữ 13 cho mọi ô ngoài bảng biểu & ngoài khối Nơi nhận (Chấp nhận / Không)
  const [expFont13Status, setExpFont13Status] = useState<'pending' | 'accepted' | 'reverted'>(() => {
    const saved = localStorage.getItem('mau41_exp_font13_status');
    if (saved === 'accepted' || saved === 'reverted') return saved;
    return 'pending';
  });
  const expFont13Active = expFont13Status !== 'reverted';

  // *Test v3 (Mẫu 41): Trừ cột Tên loài nuôi giữ nguyên, các cột khác căn giữa trên dưới & trái phải; 1 cơ sở không tách qua 2 trang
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

  const facilityOptions = useMemo(() => {
    return sortFacilitiesABC(facilities.filter((f) => !f.is_deleted)).map((f) => {
      const code = getEffectiveFacilityCode(f);
      const owner = f.owner_name ? ` — ${f.owner_name}` : '';
      const unit = f.management_unit ? ` (${f.management_unit})` : '';
      return {
        id: f.id,
        shortName: f.facility_name || f.owner_name || '(Chưa đặt tên)',
        label: `${f.facility_name || '(Chưa đặt tên)'}${code ? ` [${code}]` : ''}${owner}${unit}`
      };
    });
  }, [facilities]);

  const reloadDrafts = async (showNotice = false) => {
    if (mode === 'facility' && selectedFacilityIds.length === 0) {
      setReports([]);
      setSkippedFacilities([]);
      return;
    }
    setLoading(true);
    try {
      const res = await buildMau41ReportsFromDb({
        mode,
        unitId,
        facilityIds: selectedFacilityIds,
        reportDateISO: reportDate,
        locationName
      });
      setReports(res.reports);
      setSkippedFacilities(res.skippedFacilities);
      setActiveIdx(0);
      if (showNotice) {
        showToast(
          res.reports.length > 0
            ? `Đã tổng hợp ${res.reports.length} Báo cáo Mẫu số 41 từ dữ liệu thực tế (${res.resolvedUnitName})!`
            : 'Không tìm thấy cơ sở nào phù hợp để lập Báo cáo Mẫu số 41.'
        );
      }
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    void reloadDrafts(false);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [mode, unitId, selectedFacilityIds]);

  const handleDateChange = (nextIso: string) => {
    setReportDate(nextIso);
    const { dateLine, year } = formatMau41DateLine(nextIso, locationName);
    setReports((prev) =>
      prev.map((r) => ({
        ...r,
        location_date_line: dateLine,
        report_year: year,
        report_subtitle: (r.report_subtitle || '').replace(/năm\s+([^\s\n]+)$/i, `năm ${year || '...'}`)
      }))
    );
  };

  const handleLocationChange = (nextLoc: string) => {
    setLocationName(nextLoc);
    const { dateLine } = formatMau41DateLine(reportDate, nextLoc);
    setReports((prev) => prev.map((r) => ({ ...r, location_date_line: dateLine })));
  };

  const activeReport = reports[activeIdx] || reports[0];

  const updateActiveReport = (updater: (prev: Mau41FacilityReportDraft) => Mau41FacilityReportDraft) => {
    setReports((prev) => prev.map((item, idx) => (idx === activeIdx ? updater(item) : item)));
  };

  const updateAnimalCell = (rowId: string, field: keyof Mau41AnimalRow, value: string) => {
    updateActiveReport((prev) => ({
      ...prev,
      animals: prev.animals.map((a) => (a.id === rowId ? { ...a, [field]: value } : a))
    }));
  };

  const addAnimalRow = () => {
    updateActiveReport((prev) => ({
      ...prev,
      animals: [
        ...prev.animals,
        {
          id: `manual-an-${Date.now()}`,
          species_id: '',
          vietnamese_name: '',
          scientific_name: '',
          bm_duc: '0',
          bm_cai: '0',
          k_duc: '0',
          k_cai: '0',
          k_cxd: '0',
          purpose: '',
          note: ''
        }
      ]
    }));
  };

  const removeAnimalRow = async (rowId: string) => {
    if (!(await confirm('Xác nhận xóa dòng loài động vật này khỏi bản nháp?'))) return;
    updateActiveReport((prev) => ({
      ...prev,
      animals: prev.animals.filter((a) => a.id !== rowId)
    }));
  };

  const updatePlantCell = (rowId: string, field: keyof Mau41PlantRow, value: string) => {
    updateActiveReport((prev) => ({
      ...prev,
      plants: prev.plants.map((p) => (p.id === rowId ? { ...p, [field]: value } : p))
    }));
  };

  const addPlantRow = () => {
    updateActiveReport((prev) => ({
      ...prev,
      plants: [
        ...prev.plants,
        {
          id: `manual-pl-${Date.now()}`,
          common_name: '',
          scientific_name: '',
          quantity: '',
          unit: '',
          area_ha: '',
          planting_year: '',
          purpose: '',
          note: ''
        }
      ]
    }));
  };

  const removePlantRow = async (rowId: string) => {
    if (!(await confirm('Xác nhận xóa dòng thực vật này khỏi bản nháp?'))) return;
    updateActiveReport((prev) => ({
      ...prev,
      plants: prev.plants.filter((p) => p.id !== rowId)
    }));
  };

  const slugify = (s: string) =>
    String(s || 'BaoCao')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/đ/g, 'd')
      .replace(/Đ/g, 'D')
      .replace(/[^a-zA-Z0-9]+/g, '_')
      .replace(/^_+|_+$/g, '')
      .slice(0, 40);

  const handleExport = async (kind: 'excel_all' | 'word_all' | 'excel_one' | 'word_one') => {
    const targetList =
      kind === 'excel_one' || kind === 'word_one'
        ? activeReport
          ? [activeReport]
          : []
        : reports;
    if (!targetList.length) {
      showToast('Chưa có báo cáo cơ sở nào để xuất!');
      return;
    }
    setExporting(kind);
    try {
      const dateTag = formatDateForFilename();
      const baseSlug =
        targetList.length === 1
          ? slugify(targetList[0].facility_name)
          : slugify(
              unitId === '__ALL__'
                ? 'Toan_Chi_Cuc'
                : units.find((u) => u.id === unitId)?.name || 'Don_Vi'
            );
      if (kind === 'excel_all' || kind === 'excel_one') {
        const fname = `Bao_cao_Mau_41_${baseSlug}_${dateTag}.xlsx`;
        const { exportMau41Excel } = await import('../utils/mau41ExportHelper');
      await exportMau41Excel(targetList, fname, {
          expFont13: expFont13Active,
          testV3: testV3Active
        });
        await logAudit(
          'EXPORT_MAU_41_EXCEL',
          'reports',
          baseSlug,
          `Xuất Báo cáo Mẫu số 41 Excel (${targetList.length} cơ sở): ${fname}`
        );
        showToast(`Đã xuất file Excel "${fname}" (${targetList.length} cơ sở)!`);
      } else {
        const fname = `Bao_cao_Mau_41_${baseSlug}_${dateTag}.docx`;
        const { exportMau41Word } = await import('../utils/mau41ExportHelper');
      await exportMau41Word(targetList, fname, {
          expFont13: expFont13Active,
          testV3: testV3Active,
          testPageNum: testPageNumActive
        });
        await logAudit(
          'EXPORT_MAU_41_WORD',
          'reports',
          baseSlug,
          `Xuất Báo cáo Mẫu số 41 Word (${targetList.length} cơ sở): ${fname}`
        );
        showToast(`Đã xuất file Word "${fname}" (${targetList.length} cơ sở)!`);
      }
    } catch (err: any) {
      showToast(err?.message || 'Lỗi khi xuất Báo cáo Mẫu số 41');
    } finally {
      setExporting(null);
    }
  };

  return (
    <div className="space-y-4">
      {/* Control Bar */}
      <div className="bg-white rounded-xl border border-emerald-300 p-4 space-y-3 shadow-sm">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div>
            <h3 className="font-bold text-emerald-950 text-sm">
              Báo cáo Mẫu số 41 (Thông tư 65/2026/TT-BNNMT) — Xem trước &amp; Chỉnh sửa trực tiếp
            </h3>
            <p className="text-xs text-slate-600">
              Lập tự động cho toàn bộ cơ sở theo Đơn vị quản lý hoặc tìm chọn riêng 1 cơ sở (tự nhận dạng Đơn vị quản lý điền vào Kính gửi &amp; Nơi nhận).
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => void reloadDrafts(true)}
              className="h-9 px-3 rounded-lg border border-emerald-300 bg-emerald-50 hover:bg-emerald-100 text-emerald-900 text-xs font-medium inline-flex items-center gap-1.5"
            >
              <RotateCcw className="w-3.5 h-3.5" /> Tải lại dữ liệu gốc
            </button>
            <button
              type="button"
              disabled={Boolean(exporting) || reports.length === 0}
              onClick={() => void handleExport('excel_all')}
              className="h-9 px-3.5 rounded-lg bg-emerald-700 hover:bg-emerald-800 disabled:bg-slate-400 text-white text-xs font-semibold inline-flex items-center gap-1.5 shadow-sm"
            >
              <Download className="w-4 h-4" />
              {exporting === 'excel_all'
                ? 'Đang tạo Excel...'
                : reports.length > 1
                  ? `Xuất Excel (.xlsx) — Tất cả (${reports.length})`
                  : 'Xuất Excel (.xlsx)'}
            </button>
            <button
              type="button"
              disabled={Boolean(exporting) || reports.length === 0}
              onClick={() => void handleExport('word_all')}
              className="h-9 px-3.5 rounded-lg bg-blue-600 hover:bg-blue-700 disabled:bg-slate-400 text-white text-xs font-semibold inline-flex items-center gap-1.5 shadow-sm"
            >
              <FileText className="w-4 h-4" />
              {exporting === 'word_all'
                ? 'Đang tạo Word...'
                : reports.length > 1
                  ? `Xuất Word (.docx) — Tất cả (${reports.length})`
                  : 'Xuất Word (.docx)'}
            </button>
            <button
              type="button"
              disabled={Boolean(exporting) || reports.length === 0}
              onClick={async () => {
                try {
                  const baseSlug =
                    reports.length === 1
                      ? slugify(reports[0].facility_name)
                      : slugify(
                          unitId === '__ALL__'
                            ? 'Chi_cuc_KL_Hai_Phong'
                            : units.find((u) => u.id === unitId)?.name || 'Don_Vi'
                        );
                  const yearTag = reportDate?.slice(0, 4) || String(new Date().getFullYear());
                  const pdfName = `Mau_41_${baseSlug}_${yearTag}_${formatDateForFilename()}.pdf`;
                  const { exportMau41Pdf } = await import('../utils/reportPdfPrintHelper');
      await exportMau41Pdf(reports, pdfName, {
                    expFont13: expFont13Active,
                    testV3: testV3Active,
                    testPageNum: testPageNumActive
                  });
                  showToast(`Đã tạo và tải xuống file PDF "${pdfName}" (${reports.length} cơ sở)!`);
                } catch (err: any) {
                  showToast(`Lỗi xuất PDF Mẫu 41: ${err?.message || 'Thử lại sau'}`);
                }
              }}
              className="h-9 px-3.5 rounded-lg bg-rose-600 hover:bg-rose-700 disabled:bg-slate-400 text-white text-xs font-semibold inline-flex items-center gap-1.5 shadow-sm"
            >
              <FileText className="w-4 h-4" />
              {reports.length > 1 ? `Xuất PDF — Tất cả (${reports.length})` : 'Xuất PDF'}
            </button>
          </div>
        </div>

        {/* Mode Switcher */}
        <div className="flex flex-wrap items-center gap-2 pt-1 border-t border-emerald-100 text-xs">
          <span className="font-semibold text-slate-700">Chế độ lập báo cáo:</span>
          <button
            type="button"
            onClick={() => setMode('unit')}
            className={`h-8 px-3 rounded-lg border font-semibold inline-flex items-center gap-1.5 transition ${
              mode === 'unit'
                ? 'bg-emerald-700 text-white border-emerald-700'
                : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
            }`}
          >
            <Building2 className="w-3.5 h-3.5" /> Theo Đơn vị quản lý (hàng loạt)
          </button>
          <button
            type="button"
            onClick={() => setMode('facility')}
            className={`h-8 px-3 rounded-lg border font-semibold inline-flex items-center gap-1.5 transition ${
              mode === 'facility'
                ? 'bg-emerald-700 text-white border-emerald-700'
                : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
            }`}
          >
            <Search className="w-3.5 h-3.5" /> Chọn riêng Cơ sở nuôi
          </button>
        </div>

        {/* Filter Inputs (4 columns — kèm Ngày cần nộp báo cáo thông báo trước 2 ngày) */}
        <div className="grid sm:grid-cols-2 lg:grid-cols-4 gap-3 text-xs">
          {mode === 'unit' ? (
            <div>
              <label className="block font-medium text-slate-700 mb-1">Đơn vị quản lý</label>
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
          ) : (
            <div className="space-y-1.5">
              <label className="block font-medium text-slate-700">
                Tìm &amp; chọn nhiều Cơ sở nuôi ({selectedFacilityIds.length} đã chọn)
              </label>
              <SmartAutocomplete
                value={facilityQuery}
                onChange={(val) => {
                  setFacilityQuery(val);
                  const hit = facilityOptions.find((o) => o.label === val);
                  if (hit) {
                    setSelectedFacilityIds((prev) => (prev.includes(hit.id) ? prev : [...prev, hit.id]));
                    setFacilityQuery('');
                  }
                }}
                options={facilityOptions
                  .filter((o) => !selectedFacilityIds.includes(o.id))
                  .map((o) => o.label)}
                placeholder="Gõ tên cơ sở, mã số hoặc chủ cơ sở để thêm..."
                clearable
              />
              {selectedFacilityIds.length > 0 && (
                <div className="flex flex-wrap items-center gap-1 pt-0.5">
                  {selectedFacilityIds.map((fid) => {
                    const opt = facilityOptions.find((o) => o.id === fid);
                    return (
                      <span
                        key={fid}
                        className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full bg-emerald-100 text-emerald-900 border border-emerald-300 text-[11px] font-medium"
                      >
                        <span className="max-w-[140px] truncate">{opt?.shortName || fid}</span>
                        <button
                          type="button"
                          onClick={() => setSelectedFacilityIds((prev) => prev.filter((id) => id !== fid))}
                          className="hover:text-red-700 font-bold"
                          title="Bỏ chọn cơ sở này"
                        >
                          ×
                        </button>
                      </span>
                    );
                  })}
                  <button
                    type="button"
                    onClick={() => setSelectedFacilityIds([])}
                    className="text-[11px] text-red-600 hover:underline font-medium ml-1"
                  >
                    Xóa tất cả
                  </button>
                </div>
              )}
            </div>
          )}

          <div>
            <label className="block font-medium text-slate-700 mb-1">Địa danh</label>
            <input
              value={locationName}
              onChange={(e) => handleLocationChange(e.target.value)}
              placeholder="VD: Hải Phòng"
              className="w-full h-9 rounded-lg border border-emerald-300 bg-white px-2.5"
            />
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
            <label className="block font-medium text-slate-700 mb-1">Hạn nộp báo cáo</label>
            <input
              value={dueDate}
              onChange={(e) => {
                const val = e.target.value;
                setDueDate(val);
                setBuiltinReportDueDate('mau41', val);
              }}
              onBlur={() => {
                if (dueDate.trim()) {
                  showToast(`Đã lưu lịch nộp Báo cáo Mẫu 41 hàng năm (${dueDate.trim()}) — tự nhắc trước 2 ngày!`);
                }
              }}
              placeholder="VD: 15/12 hoặc 15/06, 15/12"
              className="w-full h-9 rounded-lg border border-emerald-300 bg-white px-2.5 text-xs"
            />
          </div>
        </div>

        {/* Facility Selector Strip when multiple reports generated */}
        {reports.length > 1 && (
          <div className="pt-2 border-t border-emerald-100 space-y-1.5">
            <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
              <span className="font-semibold text-emerald-950">
                Danh sách cơ sở đã tạo báo cáo ({reports.length} cơ sở — bấm vào từng cơ sở để xem trước &amp; chỉnh sửa):
              </span>
              {activeReport && (
                <div className="flex items-center gap-1.5">
                  <button
                    type="button"
                    disabled={Boolean(exporting)}
                    onClick={() => void handleExport('excel_one')}
                    className="h-7 px-2.5 rounded border border-emerald-300 bg-emerald-50 hover:bg-emerald-100 text-emerald-900 font-medium inline-flex items-center gap-1"
                  >
                    <Download className="w-3 h-3" /> Xuất riêng Excel cơ sở này
                  </button>
                  <button
                    type="button"
                    disabled={Boolean(exporting)}
                    onClick={() => void handleExport('word_one')}
                    className="h-7 px-2.5 rounded border border-blue-300 bg-blue-50 hover:bg-blue-100 text-blue-900 font-medium inline-flex items-center gap-1"
                  >
                    <FileText className="w-3 h-3" /> Xuất riêng Word cơ sở này
                  </button>
                </div>
              )}
            </div>
            <div className="flex flex-wrap gap-1.5 max-h-28 overflow-y-auto scroll-thin">
              {reports.map((rep, idx) => (
                <button
                  key={rep.facility_id}
                  type="button"
                  onClick={() => setActiveIdx(idx)}
                  className={`px-2.5 py-1 rounded-lg border text-xs font-medium transition ${
                    idx === activeIdx
                      ? 'bg-emerald-700 text-white border-emerald-700'
                      : 'bg-white text-slate-700 border-slate-300 hover:bg-emerald-50'
                  }`}
                >
                  {idx + 1}. {rep.facility_name} ({rep.animals.length} loài)
                </button>
              ))}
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
              <b>*Test (Mẫu 41 — Excel &amp; Word):</b> Trừ cột <i>Tên loài nuôi</i> giữ nguyên, toàn bộ các cột khác căn giữa trên dưới &amp; trái phải; 1 cơ sở không bị tách qua 2 trang giấy.
            </div>
            <div className="flex items-center gap-1.5">
              <button
                type="button"
                onClick={() => {
                  setTestV3Status('accepted');
                  localStorage.setItem('report_test_v3_status', 'accepted');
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
                  showToast('Đã chọn Không — quay lại định dạng trước khi *Test!');
                }}
                className="h-8 px-3 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-slate-700 font-semibold inline-flex items-center gap-1"
              >
                <Undo2 className="w-3.5 h-3.5" /> Không
              </button>
            </div>
          </div>
        )}
        {/* *Test Banner: Chấp nhận / Không */}
        {expFont13Status === 'pending' && (
          <div className="pt-2.5 border-t border-emerald-100 flex flex-wrap items-center justify-between gap-2 text-xs">
            <div className="text-amber-950 bg-amber-50 border border-amber-300 rounded-lg px-2.5 py-1.5 flex-1 min-w-[260px]">
              <b>*Test (đang bật trên bản xuất Excel &amp; Word):</b> Tất cả các ô ngoài bảng biểu và ngoài khối <i>Nơi nhận</i> dùng <b>cỡ chữ 13</b> (bảng biểu và Nơi nhận giữ nguyên).
            </div>
            <div className="flex items-center gap-1.5">
              <button
                type="button"
                onClick={() => {
                  setExpFont13Status('accepted');
                  localStorage.setItem('mau41_exp_font13_status', 'accepted');
                  showToast('Đã Chấp nhận áp dụng chính thức cỡ chữ 13 cho Mẫu số 41 (Excel & Word)!');
                }}
                className="h-8 px-3 rounded-lg bg-emerald-700 hover:bg-emerald-800 text-white font-semibold inline-flex items-center gap-1"
              >
                <Check className="w-3.5 h-3.5" /> Chấp nhận
              </button>
              <button
                type="button"
                onClick={() => {
                  setExpFont13Status('reverted');
                  localStorage.setItem('mau41_exp_font13_status', 'reverted');
                  showToast('Đã chọn Không — quay lại cỡ chữ trước khi thử nghiệm!');
                }}
                className="h-8 px-3 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-slate-700 font-semibold inline-flex items-center gap-1"
              >
                <Undo2 className="w-3.5 h-3.5" /> Không
              </button>
            </div>
          </div>
        )}
      </div>

      {/* Helpful notice only if the currently viewed facility hasn't filled Hình thức nuôi, trồng in its profile yet */}
      {activeReport &&
        !activeReport.form_nuoi_sinh_san &&
        !activeReport.form_nuoi_sinh_truong &&
        !activeReport.form_trong_cay_nhan_tao &&
        !activeReport.form_co_so_btddsh && (
          <div className="bg-amber-50/90 border border-amber-300 rounded-xl p-3 text-xs text-amber-950 flex flex-wrap items-center justify-between gap-2">
            <span className="flex items-center gap-1.5">
              <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0" />
              Cơ sở <b>{activeReport.facility_name}</b> chưa chọn <b>Hình thức nuôi, trồng</b> trong hồ sơ cơ sở — bạn có thể tick trực tiếp ở Mục I.3 bên dưới hoặc bổ sung cố định trong hồ sơ cơ sở.
            </span>
            {onOpenFacility && (
              <button
                type="button"
                onClick={() => onOpenFacility(activeReport.facility_id)}
                className="text-emerald-700 hover:underline font-semibold inline-flex items-center gap-1"
              >
                Mở hồ sơ cơ sở <ExternalLink className="w-3 h-3" />
              </button>
            )}
          </div>
        )}

      {/* Warning for skipped facilities missing Tên cơ sở / Chủ cơ sở */}
      {skippedFacilities.length > 0 && (
        <div className="bg-amber-50 border border-amber-300 rounded-xl p-3.5 space-y-2 text-xs">
          <div className="font-semibold text-amber-950 flex items-center gap-1.5">
            <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0" />
            Có {skippedFacilities.length} cơ sở chưa tạo Báo cáo Mẫu số 41 do thiếu thông tin định danh:
          </div>
          <div className="space-y-1">
            {skippedFacilities.map((sf) => (
              <div key={sf.id} className="flex flex-wrap items-center justify-between gap-2 bg-white/80 rounded px-2.5 py-1.5 border border-amber-200">
                <span>
                  <b>{sf.name}</b> ({sf.code}) — <span className="text-red-700">{sf.reasons.join(', ')}</span>
                </span>
                {onOpenFacility && (
                  <button
                    type="button"
                    onClick={() => onOpenFacility(sf.id)}
                    className="text-emerald-700 hover:underline font-semibold inline-flex items-center gap-1"
                  >
                    Mở hồ sơ bổ sung <ExternalLink className="w-3 h-3" />
                  </button>
                )}
              </div>
            ))}
          </div>
        </div>
      )}

      {/* WYSIWYG Preview & Editor */}
      {loading ? (
        <div className="p-8 text-center text-sm text-slate-500 bg-white rounded-xl border border-forest-200">
          Đang tổng hợp dữ liệu Báo cáo Mẫu số 41 từ IndexedDB...
        </div>
      ) : !activeReport ? (
        <div className="p-8 text-center text-sm text-slate-500 bg-white rounded-xl border border-forest-200">
          {mode === 'facility'
            ? 'Hãy gõ và chọn tên một Cơ sở nuôi ở ô tìm kiếm phía trên để tự động lập Báo cáo Mẫu số 41.'
            : 'Đơn vị quản lý đang chọn hiện chưa có cơ sở nuôi nào có đủ thông tin định danh.'}
        </div>
      ) : (
        <div
          className="bg-white rounded-xl border border-slate-300 shadow-sm p-5 sm:p-7 space-y-4 overflow-x-auto"
          style={{ fontFamily: "'Times New Roman', Times, serif" }}
        >
          {/* National Motto */}
          <div className="text-center space-y-0.5">
            <div className="font-bold text-base uppercase text-slate-900">
              CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM
            </div>
            <div>
              <span className="inline-block font-bold text-sm text-slate-900 border-b border-black pb-0.5">
                Độc lập - Tự do - Hạnh phúc
              </span>
            </div>
          </div>

          {/* Location & Date (lùi về bên trái 5 ký tự) */}
          <div className="flex justify-end pr-10">
            <input
              value={activeReport.location_date_line}
              onChange={(e) =>
                updateActiveReport((prev) => ({ ...prev, location_date_line: e.target.value }))
              }
              className="text-right italic text-sm text-slate-800 border-b border-dashed border-slate-300 focus:border-emerald-600 outline-none w-72 bg-transparent"
            />
          </div>

          {/* Report Title — editable subtitle */}
          <div className="text-center space-y-0.5">
            <div className="font-bold text-lg text-slate-950">BÁO CÁO</div>
            <textarea
              rows={2}
              value={activeReport.report_subtitle}
              onChange={(e) =>
                updateActiveReport((prev) => ({ ...prev, report_subtitle: e.target.value }))
              }
              className="w-full max-w-3xl mx-auto block text-center font-bold text-sm text-slate-900 leading-snug bg-transparent border border-transparent hover:border-emerald-300 focus:border-emerald-500 rounded px-2 py-0.5 outline-none resize-y"
            />
            <div className="w-44 mx-auto border-b border-black pt-0.5" />
          </div>

          {/* Kính gửi (xuống thấp hơn nửa dòng) */}
          <div className="pt-2 flex items-center justify-center gap-1.5 text-sm">
            <span>Kính gửi:</span>
            <input
              value={activeReport.kinh_gui}
              onChange={(e) =>
                updateActiveReport((prev) => ({ ...prev, kinh_gui: e.target.value }))
              }
              className="w-80 border-b border-dashed border-slate-400 focus:border-emerald-600 outline-none bg-transparent font-medium text-slate-900"
            />
          </div>

          {/* SECTION I */}
          <div className="space-y-2 text-sm text-slate-900">
            <div className="font-bold">I. THÔNG TIN TỔ CHỨC, CÁ NHÂN BÁO CÁO</div>
            <div className="font-bold">1. Tên và địa chỉ:</div>
            <div className="flex flex-wrap items-center gap-1.5">
              <span>- Tên tổ chức/ Họ và tên cá nhân:</span>
              <input
                value={activeReport.org_or_person_name}
                onChange={(e) =>
                  updateActiveReport((prev) => ({ ...prev, org_or_person_name: e.target.value }))
                }
                className="flex-1 min-w-[220px] border-b border-dashed border-slate-300 focus:border-emerald-600 outline-none bg-transparent font-medium"
              />
            </div>
            <div className="flex flex-wrap items-center gap-1.5 text-justify">
              <span>
                - Số định danh cá nhân/Hộ chiếu (<i>đối với cá nhân</i>)/ Mã số thuế/ Mã số doanh nghiệp (<i>đối với tổ chức</i>):
              </span>
              <input
                value={activeReport.id_or_tax_number}
                onChange={(e) =>
                  updateActiveReport((prev) => ({ ...prev, id_or_tax_number: e.target.value }))
                }
                className="flex-1 min-w-[180px] border-b border-dashed border-slate-300 focus:border-emerald-600 outline-none bg-transparent"
              />
            </div>
            <div className="flex flex-wrap items-center gap-1.5 text-justify">
              <span>- Địa chỉ trụ sở chính (đối với tổ chức)/ địa chỉ thường trú (đối với cá nhân):</span>
              <input
                value={activeReport.owner_permanent_address}
                onChange={(e) =>
                  updateActiveReport((prev) => ({ ...prev, owner_permanent_address: e.target.value }))
                }
                className="flex-1 min-w-[240px] border-b border-dashed border-slate-300 focus:border-emerald-600 outline-none bg-transparent"
              />
            </div>
            <div className="flex flex-wrap items-center gap-1.5">
              <span className="font-bold">2. Địa chỉ cơ sở nuôi, cơ sở trồng:</span>
              <input
                value={activeReport.facility_address}
                onChange={(e) =>
                  updateActiveReport((prev) => ({ ...prev, facility_address: e.target.value }))
                }
                className="flex-1 min-w-[240px] border-b border-dashed border-slate-300 focus:border-emerald-600 outline-none bg-transparent"
              />
            </div>

            <div className="flex flex-wrap items-center gap-x-6 gap-y-1.5">
              <span className="font-bold">3. Hình thức nuôi, trồng:</span>
              {(
                [
                  ['form_nuoi_sinh_san', 'Nuôi sinh sản'],
                  ['form_nuoi_sinh_truong', 'Nuôi sinh trưởng'],
                  ['form_trong_cay_nhan_tao', 'Trồng cấy nhân tạo'],
                  ['form_co_so_btddsh', 'Cơ sở bảo tồn đa dạng sinh học']
                ] as const
              ).map(([field, label]) => (
                <label key={field} className="inline-flex items-center gap-1.5 cursor-pointer select-none">
                  <input
                    type="checkbox"
                    checked={activeReport[field]}
                    onChange={(e) =>
                      updateActiveReport((prev) => ({ ...prev, [field]: e.target.checked }))
                    }
                    className="w-4 h-4 accent-emerald-700"
                  />
                  <span>{label}</span>
                </label>
              ))}
            </div>

            <div className="font-bold">4. Mã số cơ sở nuôi, trồng/ Giấy chứng nhận cơ sở bảo tồn:</div>
            <div className="flex flex-wrap items-center gap-1.5">
              <span>- Mã số cơ sở nuôi, trồng và ngày cấp (nếu có):</span>
              <input
                value={activeReport.facility_code_info}
                onChange={(e) =>
                  updateActiveReport((prev) => ({ ...prev, facility_code_info: e.target.value }))
                }
                placeholder="Trống nếu chưa được cấp mã hiện hành..."
                className="flex-1 min-w-[220px] border-b border-dashed border-slate-300 focus:border-emerald-600 outline-none bg-transparent"
              />
            </div>
            <div className="flex flex-wrap items-center gap-1.5 text-justify">
              <span>
                - Số Giấy chứng nhận cơ sở bảo tồn đa dạng sinh học và ngày cấp đối với cơ sở bảo tồn đa dạng sinh học (nếu có):
              </span>
              <input
                value={activeReport.btddsh_cert_info}
                onChange={(e) =>
                  updateActiveReport((prev) => ({ ...prev, btddsh_cert_info: e.target.value }))
                }
                className="flex-1 min-w-[200px] border-b border-dashed border-slate-300 focus:border-emerald-600 outline-none bg-transparent"
              />
            </div>
            <div className="flex flex-wrap items-center gap-1.5 text-justify">
              <span>
                - Mã số do Ban Thư ký CITES cấp cho cơ sở nuôi, cơ sở trồng loài thuộc Phụ lục I CITES để xuất khẩu vì mục đích thương mại và ngày cấp (nếu có):
              </span>
              <input
                value={activeReport.cites_secretariat_code_info}
                onChange={(e) =>
                  updateActiveReport((prev) => ({
                    ...prev,
                    cites_secretariat_code_info: e.target.value
                  }))
                }
                className="flex-1 min-w-[200px] border-b border-dashed border-slate-300 focus:border-emerald-600 outline-none bg-transparent"
              />
            </div>
          </div>

          {/* SECTION II: ANIMALS TABLE */}
          <div className="pt-2 space-y-2">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="font-bold text-sm text-slate-900">
                II. SỐ LƯỢNG ĐỘNG VẬT NGUY CẤP, QUÝ, HIẾM, PHỤ LỤC CITES, ĐỘNG VẬT RỪNG THÔNG THƯỜNG HIỆN ĐANG NUÔI TẠI CƠ SỞ
              </div>
              <button
                type="button"
                onClick={addAnimalRow}
                className="h-7 px-2.5 rounded border border-emerald-300 bg-emerald-50 hover:bg-emerald-100 text-emerald-900 text-xs font-sans font-medium inline-flex items-center gap-1"
              >
                <Plus className="w-3.5 h-3.5" /> Thêm dòng loài
              </button>
            </div>

            <div className="overflow-x-auto">
              <table className="w-full border-collapse border border-slate-800 text-xs">
                <thead>
                  <tr className="bg-slate-50 text-slate-950 font-bold">
                    <th rowSpan={2} className="border border-slate-800 px-1.5 py-1.5 w-10">TT</th>
                    <th colSpan={2} className="border border-slate-800 px-1.5 py-1.5">Tên loài nuôi</th>
                    <th rowSpan={2} className="border border-slate-800 px-1.5 py-1.5 w-20">Tổng</th>
                    <th colSpan={2} className="border border-slate-800 px-1.5 py-1.5">Bố mẹ</th>
                    <th colSpan={3} className="border border-slate-800 px-1.5 py-1.5">Các cá thể khác</th>
                    <th rowSpan={2} className="border border-slate-800 px-1.5 py-1.5 min-w-[160px]">Mục đích nuôi</th>
                    <th rowSpan={2} className="border border-slate-800 px-1.5 py-1.5 min-w-[110px]">Ghi chú</th>
                    <th rowSpan={2} className="border border-slate-800 px-1 py-1.5 w-8 print:hidden" />
                  </tr>
                  <tr className="bg-slate-50 text-slate-950 font-bold">
                    <th className="border border-slate-800 px-1.5 py-1.5 min-w-[130px]">Tên tiếng Việt</th>
                    <th className="border border-slate-800 px-1.5 py-1.5 min-w-[140px]">Tên khoa học</th>
                    <th className="border border-slate-800 px-1.5 py-1.5 w-14">Đực</th>
                    <th className="border border-slate-800 px-1.5 py-1.5 w-14">Cái</th>
                    <th className="border border-slate-800 px-1.5 py-1.5 w-14">Đực</th>
                    <th className="border border-slate-800 px-1.5 py-1.5 w-14">Cái</th>
                    <th className="border border-slate-800 px-1.5 py-1.5 w-24">Chưa xác định được giới tính</th>
                  </tr>
                  <tr className="italic text-slate-700 bg-white">
                    {['1', '2', '3', '4=5+6+7+8+9', '5', '6', '7', '8', '9', '10', '11'].map((lbl, idx) => (
                      <td
                        key={lbl}
                        className={`border border-slate-800 px-1 py-1 text-center ${idx === 3 ? 'text-[10px]' : ''}`}
                      >
                        {lbl}
                      </td>
                    ))}
                    <td className="border border-slate-800 print:hidden" />
                  </tr>
                </thead>
                <tbody>
                  {activeReport.animals.map((row, idx) => {
                    const rowSum =
                      (Number(row.bm_duc) || 0) +
                      (Number(row.bm_cai) || 0) +
                      (Number(row.k_duc) || 0) +
                      (Number(row.k_cai) || 0) +
                      (Number(row.k_cxd) || 0);
                    return (
                      <tr key={row.id} className="hover:bg-emerald-50/30">
                        <td className="border border-slate-800 px-1.5 py-1 text-center">{idx + 1}</td>
                        <td className="border border-slate-800 px-1 py-0.5">
                          <input
                            value={row.vietnamese_name}
                            onChange={(e) => updateAnimalCell(row.id, 'vietnamese_name', e.target.value)}
                            className="w-full bg-transparent outline-none px-1"
                          />
                        </td>
                        <td className="border border-slate-800 px-1 py-0.5">
                          <input
                            value={row.scientific_name}
                            onChange={(e) => updateAnimalCell(row.id, 'scientific_name', e.target.value)}
                            className="w-full bg-transparent outline-none italic px-1"
                          />
                        </td>
                        <td className="border border-slate-800 px-1.5 py-1 text-center font-bold">
                          {rowSum.toLocaleString('vi-VN')}
                        </td>
                        {(['bm_duc', 'bm_cai', 'k_duc', 'k_cai', 'k_cxd'] as const).map((f) => (
                          <td key={f} className="border border-slate-800 px-0.5 py-0.5">
                            <input
                              value={row[f]}
                              onChange={(e) => updateAnimalCell(row.id, f, e.target.value)}
                              className="w-full text-center bg-transparent outline-none"
                            />
                          </td>
                        ))}
                        <td className="border border-slate-800 px-1 py-0.5">
                          <input
                            value={row.purpose}
                            onChange={(e) => updateAnimalCell(row.id, 'purpose', e.target.value)}
                            className="w-full bg-transparent outline-none px-1"
                          />
                        </td>
                        <td className="border border-slate-800 px-1 py-0.5">
                          <input
                            value={row.note}
                            onChange={(e) => updateAnimalCell(row.id, 'note', e.target.value)}
                            className="w-full bg-transparent outline-none px-1"
                          />
                        </td>
                        <td className="border border-slate-800 px-1 text-center print:hidden">
                          <button
                            type="button"
                            onClick={() => removeAnimalRow(row.id)}
                            className="text-red-500 hover:text-red-700"
                            title="Xóa dòng"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </td>
                      </tr>
                    );
                  })}
                  {activeReport.animals.length === 0 && (
                    <tr>
                      <td colSpan={12} className="border border-slate-800 p-3 text-center italic text-slate-500">
                        Chưa ghi nhận loài động vật nào tại cơ sở này.
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          </div>

          {/* SECTION III: PLANTS TABLE */}
          <div className="pt-2 space-y-2">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="font-bold text-sm text-slate-900">
                III. SỐ LƯỢNG THỰC VẬT NGUY CẤP, QUÝ, HIẾM, PHỤ LỤC CITES ĐANG TRỒNG TẠI CƠ SỞ
              </div>
              <button
                type="button"
                onClick={addPlantRow}
                className="h-7 px-2.5 rounded border border-emerald-300 bg-emerald-50 hover:bg-emerald-100 text-emerald-900 text-xs font-sans font-medium inline-flex items-center gap-1"
              >
                <Plus className="w-3.5 h-3.5" /> Thêm dòng thực vật
              </button>
            </div>

            <div className="overflow-x-auto">
              <table className="w-full border-collapse border border-slate-800 text-xs">
                <thead>
                  <tr className="bg-slate-50 text-slate-950 font-bold">
                    <th rowSpan={2} className="border border-slate-800 px-1.5 py-1.5 w-10">TT</th>
                    <th colSpan={2} className="border border-slate-800 px-1.5 py-1.5">Loài thực vật trồng</th>
                    <th colSpan={3} className="border border-slate-800 px-1.5 py-1.5">Số lượng trồng hiện tại</th>
                    <th rowSpan={2} className="border border-slate-800 px-1.5 py-1.5 w-20">Năm trồng</th>
                    <th rowSpan={2} className="border border-slate-800 px-1.5 py-1.5 min-w-[120px]">Mục đích trồng</th>
                    <th rowSpan={2} className="border border-slate-800 px-1.5 py-1.5 min-w-[110px]">Ghi chú</th>
                    <th rowSpan={2} className="border border-slate-800 px-1 py-1.5 w-8 print:hidden" />
                  </tr>
                  <tr className="bg-slate-50 text-slate-950 font-bold">
                    <th className="border border-slate-800 px-1.5 py-1.5 min-w-[130px]">Tên phổ thông</th>
                    <th className="border border-slate-800 px-1.5 py-1.5 min-w-[140px]">Tên khoa học</th>
                    <th className="border border-slate-800 px-1.5 py-1.5 w-20">Số lượng</th>
                    <th className="border border-slate-800 px-1.5 py-1.5 w-20">Đơn vị tính</th>
                    <th className="border border-slate-800 px-1.5 py-1.5 w-24">Diện tích (ha)</th>
                  </tr>
                  <tr className="italic text-slate-700 bg-white">
                    {['1', '2', '3', '4', '5', '6', '7', '8', '9'].map((lbl) => (
                      <td key={lbl} className="border border-slate-800 px-1 py-1 text-center">
                        {lbl}
                      </td>
                    ))}
                    <td className="border border-slate-800 print:hidden" />
                  </tr>
                </thead>
                <tbody>
                  {activeReport.plants.map((prow, idx) => {
                    const hasData = Boolean(
                      prow.common_name.trim() || prow.scientific_name.trim() || prow.quantity.trim()
                    );
                    return (
                      <tr key={prow.id} className="hover:bg-emerald-50/30">
                        <td className="border border-slate-800 px-1.5 py-1 text-center">
                          {hasData ? idx + 1 : ''}
                        </td>
                        <td className="border border-slate-800 px-1 py-0.5">
                          <input
                            value={prow.common_name}
                            onChange={(e) => updatePlantCell(prow.id, 'common_name', e.target.value)}
                            className="w-full bg-transparent outline-none px-1"
                          />
                        </td>
                        <td className="border border-slate-800 px-1 py-0.5">
                          <input
                            value={prow.scientific_name}
                            onChange={(e) => updatePlantCell(prow.id, 'scientific_name', e.target.value)}
                            className="w-full bg-transparent outline-none italic px-1"
                          />
                        </td>
                        {(['quantity', 'unit', 'area_ha', 'planting_year'] as const).map((f) => (
                          <td key={f} className="border border-slate-800 px-0.5 py-0.5">
                            <input
                              value={prow[f]}
                              onChange={(e) => updatePlantCell(prow.id, f, e.target.value)}
                              className="w-full text-center bg-transparent outline-none"
                            />
                          </td>
                        ))}
                        <td className="border border-slate-800 px-1 py-0.5">
                          <input
                            value={prow.purpose}
                            onChange={(e) => updatePlantCell(prow.id, 'purpose', e.target.value)}
                            className="w-full bg-transparent outline-none px-1"
                          />
                        </td>
                        <td className="border border-slate-800 px-1 py-0.5">
                          <input
                            value={prow.note}
                            onChange={(e) => updatePlantCell(prow.id, 'note', e.target.value)}
                            className="w-full bg-transparent outline-none px-1"
                          />
                        </td>
                        <td className="border border-slate-800 px-1 text-center print:hidden">
                          <button
                            type="button"
                            onClick={() => removePlantRow(prow.id)}
                            className="text-red-500 hover:text-red-700"
                            title="Xóa dòng"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>

          {/* FOOTER: Nơi nhận (lùi về bên trái 5 ký tự) & Tiêu đề CHỦ CƠ SỞ (tùy chỉnh được, bỏ dòng Ký & tên bên dưới) */}
          <div className="pt-4 grid sm:grid-cols-2 gap-6 text-sm">
            <div className="pl-2 max-w-[230px] text-center space-y-1">
              <div className="font-bold italic text-xs text-slate-900">Nơi nhận:</div>
              <textarea
                rows={2}
                value={activeReport.recipients.join('\n')}
                onChange={(e) =>
                  updateActiveReport((prev) => ({
                    ...prev,
                    recipients: e.target.value.split('\n')
                  }))
                }
                className="w-full text-center text-xs text-slate-800 border border-dashed border-slate-300 rounded p-1.5 bg-transparent outline-none focus:border-emerald-600"
              />
            </div>
            <div className="text-center space-y-1">
              <input
                value={activeReport.signer_title}
                onChange={(e) =>
                  updateActiveReport((prev) => ({ ...prev, signer_title: e.target.value }))
                }
                placeholder="CHỦ CƠ SỞ"
                className="w-64 text-center font-bold uppercase text-sm text-slate-950 border-b border-dashed border-slate-400 focus:border-emerald-600 outline-none bg-transparent"
              />
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
