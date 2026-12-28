import React from 'react';
import {
  LayoutDashboard,
  Building2,
  ArrowLeftRight,
  PawPrint,
  FileSpreadsheet,
  TableProperties,
  ShieldAlert,
  CloudCog,
  Info
} from 'lucide-react';

export type ModuleId =
  | 'dashboard'
  | 'facilities'
  | 'inventory'
  | 'species'
  | 'reports'
  | 'excel'
  | 'audit'
  | 'sync'
  | 'info';

export interface NavModuleItem {
  id: ModuleId;
  shortLabel: string;
  label: string;
  subtitle: string;
  icon: React.ComponentType<{ className?: string }>;
}

export const MODULES: NavModuleItem[] = [
  {
    id: 'dashboard',
    shortLabel: 'Tổng quan',
    label: '1. Tổng quan',
    subtitle: 'Dashboard & biểu đồ thống kê',
    icon: LayoutDashboard
  },
  {
    id: 'facilities',
    shortLabel: 'Cơ sở nuôi',
    label: '2. Cơ sở nuôi',
    subtitle: 'Danh sách, chi tiết & bản đồ Leaflet',
    icon: Building2
  },
  {
    id: 'inventory',
    shortLabel: 'Biến động',
    label: '3. Tồn kho & Biến động',
    subtitle: 'Cơ cấu 5 nhóm & sổ giao dịch',
    icon: ArrowLeftRight
  },
  {
    id: 'species',
    shortLabel: 'Loài nuôi',
    label: '4. Danh mục loài',
    subtitle: 'Phân loại TT 85/2025 & CITES',
    icon: PawPrint
  },
  {
    id: 'reports',
    shortLabel: 'Báo cáo',
    label: '5. Báo cáo định kỳ',
    subtitle: 'Tổng hợp số liệu theo kỳ độc lập',
    icon: FileSpreadsheet
  },
  {
    id: 'excel',
    shortLabel: 'Excel 3 tầng',
    label: '6. Xuất/Nhập Excel',
    subtitle: 'Header gộp 3 tầng & danh mục phụ trợ',
    icon: TableProperties
  },
  {
    id: 'audit',
    shortLabel: 'Rà soát',
    label: '7. Rà soát & Cấu hình',
    subtitle: '3 mức cảnh báo & Field Registry',
    icon: ShieldAlert
  },
  {
    id: 'sync',
    shortLabel: 'Sao lưu',
    label: '8. Đồng bộ & Sao lưu',
    subtitle: 'Google Drive, JSON & Dữ liệu mẫu',
    icon: CloudCog
  },
  {
    id: 'info',
    shortLabel: 'Thông tin',
    label: '9. Thông tin',
    subtitle: 'Giới thiệu và Phiên bản',
    icon: Info
  }
];

export function StatusBadge({ value }: { value: string }) {
  const v = value || 'Chưa rõ';
  let cls = 'bg-slate-100 text-slate-700';
  if (['Đang hoạt động', 'Hoạt động', 'Hiện hành', 'Còn hiệu lực', 'Có mã', 'Đã xử lý', 'Đã chấp hành', 'Đang áp dụng', 'Đã nộp'].includes(v)) {
    cls = 'bg-forest-100 text-forest-800 border border-forest-200';
  } else if (['Chưa có mã', 'Chưa cấp', 'Tạm ngừng hoạt động', 'Đang xử lý', 'Nháp', 'Đã tổng hợp'].includes(v)) {
    cls = 'bg-amber-100 text-amber-800 border border-amber-200';
  } else if (['Đã thu hồi', 'Thu hồi mã', 'Đã xử phạt', 'Chưa chấp hành', 'Hết hiệu lực'].includes(v)) {
    cls = 'bg-red-100 text-red-700 border border-red-200';
  } else if (['Ngừng hoạt động', 'Đã dừng hoạt động', 'Chưa xử phạt', 'Không vi phạm', 'Không'].includes(v)) {
    cls = 'bg-slate-100 text-slate-600 border border-slate-200';
  }
  return (
    <span className={`inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-medium whitespace-nowrap ${cls}`}>
      {v}
    </span>
  );
}
