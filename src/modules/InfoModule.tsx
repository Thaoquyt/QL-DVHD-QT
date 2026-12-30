import React from 'react';
import { useLiveQuery } from 'dexie-react-hooks';
import { db } from '../db/database';
import {
  Trees,
  ShieldCheck,
  Database,
  FileSpreadsheet,
  CloudCog,
  Scale,
  MapPin,
  Sparkles,
  Award
} from 'lucide-react';

export const APP_VERSION = `v${typeof __APP_VERSION__ !== 'undefined' ? __APP_VERSION__ : '1.0.0'}`;

interface Props {
  appName: string;
  appSubtitle: string;
  logoBase64?: string;
  activeCircular?: string;
  facCount?: number;
}

export const InfoModule: React.FC<Props> = ({
  appName,
  appSubtitle,
  logoBase64,
  activeCircular = '85/2025/TT-BNNMT',
  facCount = 0
}) => {
  const liveStats = useLiveQuery(async () => {
    const [facilities, species, units, purposes, registry, legalDocs] = await Promise.all([
      db.facilities.filter((f) => !f.is_deleted).toArray(),
      db.species.filter((s) => !s.is_deleted).toArray(),
      db.management_units.filter((u) => !u.is_deleted).toArray(),
      db.breeding_purposes.filter((p) => !p.is_deleted).toArray(),
      db.field_registry.filter((r) => !r.is_deleted).toArray(),
      db.legal_documents.filter((d) => !d.is_deleted).toArray()
    ]);
    const gpsCount = facilities.filter((f) => f.lat !== null && f.lng !== null && Number.isFinite(Number(f.lat)) && Number.isFinite(Number(f.lng))).length;
    const activeCites = legalDocs.find((d) => d.domain === 'CITES_APPENDIX' && d.status === 'ACTIVE')?.code || 'CITES-CoP20';
    const pendingLegalCount = legalDocs.filter((d) => d.status === 'PENDING_EFFECTIVE').length;
    return {
      facCount: facilities.length,
      spCount: species.length,
      unitCount: units.length,
      purposeCount: purposes.length,
      fieldCount: registry.length,
      gpsCount,
      activeCites,
      pendingLegalCount
    };
  }, []);

  const totalFac = liveStats?.facCount ?? facCount;
  const totalSp = liveStats?.spCount ?? 0;

  const highlights = [
    {
      icon: Database,
      title: 'Kiến trúc Offline-first & PWA',
      desc: `Hoạt động mượt mà ngay cả khi không có Internet trên Windows, máy tính bảng và điện thoại; quản lý đồng bộ ${liveStats?.fieldCount ?? 0} trường dữ liệu lõi trong IndexedDB kèm cơ chế bảo vệ chống xóa và dự phòng S_best.`
    },
    {
      icon: MapPin,
      title: 'Quản lý toàn diện Cơ sở nuôi & Bản đồ',
      desc: `Theo dõi ${totalFac} cơ sở nuôi thuộc ${liveStats?.unitCount ?? 0} đơn vị quản lý (${liveStats?.gpsCount ?? 0} cơ sở có tọa độ GPS), chọn nhiều Mục đích nuôi (${liveStats?.purposeCount ?? 0} danh mục), Hình thức nuôi theo từng loài, Lịch sử Giấy ĐKKD, giấy tờ pháp lý, vi phạm và bản đồ Leaflet tự căn khung.`
    },
    {
      icon: FileSpreadsheet,
      title: 'Báo cáo Mẫu 40, Mẫu 41 & Excel 3 tầng',
      desc: 'Tổng hợp trung thực 100% từ dữ liệu thật, xem trước & chỉnh sửa trực tiếp (WYSIWYG), xuất Excel/Word/PDF chuẩn A4; nhập/xuất Excel 3 tầng có tùy chỉnh & đánh số nhóm cột và tự tạo danh sách chọn (Dropdown) trong file Excel.'
    },
    {
      icon: CloudCog,
      title: 'Đồng bộ 2 luồng Google Drive & Ổ cứng Windows',
      desc: 'Tách riêng dữ liệu lõi JSON siêu nhẹ và luồng tệp ảnh/PDF nhị phân, tự động đồng bộ đa thiết bị theo mã thiết bị (devId) và sao lưu gương cục bộ trên ổ cứng Windows.'
    },
    {
      icon: Scale,
      title: 'Tự động rà soát Pháp lý (VN & CITES)',
      desc: `Tách bạch nhánh Thông tư Việt Nam (đang áp dụng: ${activeCircular}) và Phụ lục CITES (đang áp dụng: ${liveStats?.activeCites || 'CITES-CoP20'})${
        liveStats?.pendingLegalCount ? `, hiện có ${liveStats.pendingLegalCount} văn bản chờ hiệu lực` : ''
      }; tự đối chiếu tác động cơ sở nuôi và chỉ ghi khi cán bộ duyệt xác nhận.`
    },
    {
      icon: ShieldCheck,
      title: 'Nhật ký thao tác & Kiểm soát an toàn',
      desc: 'Ghi nhận đầy đủ lịch sử thao tác, thùng rác xóa mềm đồng bộ đa máy, yêu cầu xác nhận trước mọi thao tác xóa và cảnh báo ghi đè khi mở nhiều tab trình duyệt.'
    }
  ];

  return (
    <div className="max-w-4xl mx-auto space-y-5">
      {/* Hero Card with Dynamic Logo & Ownership */}
      <div className="bg-white rounded-2xl border border-forest-200 shadow-sm overflow-hidden">
        <div className="bg-gradient-to-r from-forest-700 via-forest-600 to-emerald-600 px-6 py-7 text-white flex flex-col sm:flex-row items-center gap-5">
          {logoBase64 ? (
            <img
              src={logoBase64}
              alt="Logo phần mềm"
              className="w-24 h-24 rounded-2xl object-cover border-2 border-white/80 shadow-lg bg-white shrink-0"
            />
          ) : (
            <div className="w-24 h-24 rounded-2xl bg-white/15 backdrop-blur border-2 border-white/40 grid place-items-center shadow-lg shrink-0">
              <Trees className="w-12 h-12 text-white" />
            </div>
          )}

          <div className="text-center sm:text-left space-y-1.5 flex-1 min-w-0">
            <div className="inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-full bg-white/20 text-xs font-semibold">
              <Sparkles className="w-3.5 h-3.5" /> Phiên bản {APP_VERSION}
            </div>
            <h1 className="text-xl sm:text-2xl font-bold leading-snug">
              {appName || 'QL Cơ sở nuôi ĐVHD'}
            </h1>
            <p className="text-sm text-forest-100">
              {appSubtitle || 'Kiểm lâm Việt Nam'}
            </p>
          </div>
        </div>

        {/* Key Metadata Strip */}
        <div className="grid sm:grid-cols-3 divide-y sm:divide-y-0 sm:divide-x divide-forest-100 bg-forest-50/60 text-sm">
          <div className="px-5 py-3.5 flex items-center gap-3">
            <Award className="w-5 h-5 text-forest-700 shrink-0" />
            <div>
              <div className="text-[11px] text-slate-500 font-medium">Phần mềm thuộc về</div>
              <div className="font-bold text-forest-950 text-base">Q’s corner</div>
            </div>
          </div>
          <div className="px-5 py-3.5">
            <div className="text-[11px] text-slate-500 font-medium">Phiên bản hiện tại</div>
            <div className="font-bold text-forest-900">{APP_VERSION}</div>
          </div>
          <div className="px-5 py-3.5">
            <div className="text-[11px] text-slate-500 font-medium">Dữ liệu trên thiết bị</div>
            <div className="font-semibold text-forest-900">
              {totalFac} cơ sở nuôi · {totalSp} loài
            </div>
          </div>
        </div>
      </div>

      {/* App Summary Grid (auto-synced with live IndexedDB state) */}
      <div className="bg-white rounded-2xl border border-forest-200 shadow-sm p-5 space-y-4">
        <div>
          <h2 className="font-semibold text-forest-950 text-base">Tóm tắt tính năng chính của phần mềm</h2>
          <p className="text-xs text-slate-500 mt-0.5">
            Ứng dụng hỗ trợ nghiệp vụ theo dõi, thống kê, kiểm tra và báo cáo cơ sở gây nuôi động vật hoang dã theo quy định hiện hành.
          </p>
        </div>

        <div className="grid md:grid-cols-2 gap-3.5">
          {highlights.map((item) => {
            const Icon = item.icon;
            return (
              <div
                key={item.title}
                className="p-3.5 rounded-xl border border-forest-100 bg-forest-50/40 flex items-start gap-3"
              >
                <div className="w-9 h-9 rounded-lg bg-forest-100 text-forest-700 grid place-items-center shrink-0 mt-0.5">
                  <Icon className="w-5 h-5" />
                </div>
                <div className="space-y-1 min-w-0">
                  <div className="font-semibold text-forest-900 text-sm">{item.title}</div>
                  <p className="text-xs text-slate-600 leading-relaxed">{item.desc}</p>
                </div>
              </div>
            );
          })}
        </div>

        <div className="pt-3 border-t border-forest-100 flex items-center justify-end text-xs">
          <span className="font-semibold text-forest-800">© Q’s corner · {APP_VERSION}</span>
        </div>
      </div>
    </div>
  );
};
