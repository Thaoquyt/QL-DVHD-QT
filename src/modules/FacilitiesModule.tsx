import React, { useEffect, useMemo, useState } from 'react';
import { useLiveQuery } from 'dexie-react-hooks';
import * as XLSX from 'xlsx';
import {
  Search,
  Table2,
  Map as MapIcon,
  Plus,
  Columns3,
  Eye,
  Trash2,
  X,
  Pencil,
  Download,
  ArrowLeft,
  ArrowRight,
  GripVertical,
  Check
} from 'lucide-react';
import { MapContainer, TileLayer, Marker, Popup, useMap } from 'react-leaflet';
import L from 'leaflet';
import 'leaflet/dist/leaflet.css';
import { db, createBaseMeta, logAudit, type Facility, type Species } from '../db/database';
import { runDataAudit } from '../db/seed';
import { exportFacilitiesKML, exportStandaloneOfflineMapHTML } from '../utils/mapExport';
import type { ExcelColumnDropdown } from '../utils/excelStyleHelper';
import {
  formatDateVN,
  formatDateForFilename,
  hasActiveFacilityCode,
  hasActiveCitesCode,
  isCodeRevokedStatus,
  computeFacilityCodeStatusLabel,
  sanitizeFacilityCode,
  normalizeProvinceName
} from '../utils/formatters';
import { SmartAutocomplete } from '../components/AutocompleteInput';
import { ConfirmActionModal, type ConfirmActionState } from '../components/ConfirmActionModal';
import { useConfirm } from '../components/ConfirmProvider';
import { findDuplicateFacilities, type DuplicateFacilityHit } from '../engines/excelEngine';
import { sortFacilitiesABC } from '../utils/facilitySort';
import { StatusBadge } from '../types/navigation';
import { isSpeciesPriorityForDoc, usesSeparatePriorityField } from '../engines/legalUpdateEngine';
import {
  FACILITIES_COL_TEMPLATES_EVENT,
  hydrateFacilitiesColTemplatesFromDb,
  saveFacilitiesColTemplatesToDb
} from '../utils/uiConfigSync';
import { FacilityDetailView } from './FacilityDetailView';

interface ColumnDef {
  k: string;
  g: string[];
  l: string;
  scope: 'facility' | 'species';
  isDate?: boolean;
  regKey?: string;
}

const FitBoundsToMarkers: React.FC<{ points: Array<[number, number]> }> = ({ points }) => {
  const map = useMap();
  const pointsKey = points.map((p) => `${p[0].toFixed(5)},${p[1].toFixed(5)}`).join('|');
  useEffect(() => {
    if (!points.length) return;
    const timer = window.setTimeout(() => {
      map.invalidateSize();
      if (points.length === 1) {
        map.setView(points[0], 14, { animate: false });
      } else {
        const bounds = L.latLngBounds(points);
        map.fitBounds(bounds, { padding: [40, 40], maxZoom: 15, animate: false });
      }
    }, 80);
    return () => window.clearTimeout(timer);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [map, pointsKey]);
  return null;
};

const BASE_COLS: ColumnDef[] = [
  { k: 'facility_name', g: [], l: 'Tên cơ sở', scope: 'facility', regKey: 'facility_name' },
  { k: 'facility_code', g: ['Mã số nuôi trồng'], l: 'Mã số', scope: 'facility', regKey: 'breeding_code_number' },
  { k: 'code_issue_date', g: ['Mã số nuôi trồng'], l: 'Ngày cấp', scope: 'facility', isDate: true, regKey: 'breeding_code_issue_date' },
  { k: 'code_status_label', g: ['Mã số nuôi trồng'], l: 'Tình trạng', scope: 'facility', regKey: 'breeding_code_status' },
  { k: 'cites_code', g: ['Mã CITES BTĐDSH'], l: 'Mã CITES', scope: 'facility', regKey: 'cites_code_number' },
  { k: 'cites_code_issue_date', g: ['Mã CITES BTĐDSH'], l: 'Ngày cấp', scope: 'facility', isDate: true, regKey: 'cites_code_issue_date' },
  { k: 'cites_code_status', g: ['Mã CITES BTĐDSH'], l: 'Tình trạng', scope: 'facility', regKey: 'cites_code_status' },
  { k: 'cites_secretariat_code', g: ['Mã số Ban Thư ký CITES (Phụ lục I XK)'], l: 'Mã số Ban Thư ký CITES', scope: 'facility', regKey: 'cites_secretariat_code' },
  { k: 'cites_secretariat_issue_date', g: ['Mã số Ban Thư ký CITES (Phụ lục I XK)'], l: 'Ngày cấp', scope: 'facility', isDate: true, regKey: 'cites_secretariat_issue_date' },
  { k: 'owner_name', g: ['Chủ sở hữu'], l: 'Họ tên', scope: 'facility', regKey: 'owner_name' },
  { k: 'owner_cccd', g: ['Chủ sở hữu', 'Định danh/CCCD'], l: 'Số', scope: 'facility', regKey: 'owner_id_number' },
  { k: 'owner_cccd_issue_date', g: ['Chủ sở hữu', 'Định danh/CCCD'], l: 'Ngày cấp', scope: 'facility', isDate: true, regKey: 'owner_id_issue_date' },
  { k: 'owner_phone', g: ['Chủ sở hữu'], l: 'Điện thoại', scope: 'facility', regKey: 'owner_phone' },
  { k: 'owner_address', g: ['Chủ sở hữu'], l: 'Địa chỉ', scope: 'facility', regKey: 'owner_address_detail' },
  { k: 'business_reg_number', g: ['Giấy ĐKKD'], l: 'Số ĐKKD', scope: 'facility', regKey: 'business_reg_number' },
  { k: 'business_reg_issue_date', g: ['Giấy ĐKKD'], l: 'Ngày cấp', scope: 'facility', isDate: true, regKey: 'business_reg_issue_date' },
  { k: 'owner_tax_code', g: ['Mã số doanh nghiệp/Mã số thuế'], l: 'Số MSDN/MST', scope: 'facility', regKey: 'tax_code_number' },
  { k: 'tax_code_issue_date', g: ['Mã số doanh nghiệp/Mã số thuế'], l: 'Ngày cấp', scope: 'facility', isDate: true, regKey: 'tax_code_issue_date' },
  { k: 'manager_name', g: ['Người quản lý'], l: 'Họ tên', scope: 'facility', regKey: 'manager_name' },
  { k: 'manager_phone', g: ['Người quản lý'], l: 'Điện thoại', scope: 'facility', regKey: 'manager_phone' },
  { k: 'manager_cccd', g: ['Người quản lý', 'CCCD'], l: 'Số', scope: 'facility', regKey: 'manager_id_number' },
  { k: 'manager_cccd_issue_date', g: ['Người quản lý', 'CCCD'], l: 'Ngày cấp', scope: 'facility', isDate: true, regKey: 'manager_id_issue_date' },
  { k: 'manager_address', g: ['Người quản lý'], l: 'Địa chỉ', scope: 'facility', regKey: 'manager_address_detail' },
  { k: 'management_unit', g: ['Địa bàn & Quản lý'], l: 'Đơn vị quản lý', scope: 'facility', regKey: 'management_unit' },
  { k: 'village', g: ['Địa bàn & Quản lý', 'Hành chính'], l: 'Thôn/TDP', scope: 'facility', regKey: 'facility_village' },
  { k: 'commune', g: ['Địa bàn & Quản lý', 'Hành chính'], l: 'Xã/Phường', scope: 'facility', regKey: 'facility_commune' },
  { k: 'province', g: ['Địa bàn & Quản lý', 'Hành chính'], l: 'Tỉnh/Thành phố', scope: 'facility', regKey: 'facility_province' },
  { k: 'address_full', g: ['Địa bàn & Quản lý', 'Hành chính'], l: 'Địa chỉ chi tiết cơ sở', scope: 'facility', regKey: 'facility_address_detail' },
  { k: 'breeding_purpose', g: [], l: 'Mục đích nuôi', scope: 'facility', regKey: 'breeding_purpose' },
  { k: 'lat', g: ['Tọa độ Google'], l: 'X', scope: 'facility', regKey: 'coord_google_x' },
  { k: 'lng', g: ['Tọa độ Google'], l: 'Y', scope: 'facility', regKey: 'coord_google_y' },
  // Species-level columns (1 row per species, facility columns merge vertically via rowSpan)
  { k: 'species_vietnamese_name', g: ['Tên loài'], l: 'Tên Việt Nam', scope: 'species', regKey: 'species_vietnamese_name' },
  { k: 'species_scientific_name', g: ['Tên loài'], l: 'Tên khoa học', scope: 'species', regKey: 'species_scientific_name' },
  { k: 'species_farming_form', g: ['Tên loài'], l: 'Hình thức nuôi', scope: 'species' },
  { k: 'vn_classification', g: ['Phân loại'], l: 'Việt Nam', scope: 'species', regKey: 'vn_classification' },
  { k: 'vn_priority_label', g: ['Phân loại'], l: 'Ưu tiên bảo vệ', scope: 'species', regKey: 'vn_priority' },
  { k: 'cites_appendix', g: ['Phân loại'], l: 'CITES', scope: 'species', regKey: 'cites_classification' },
  { k: 'bm_duc', g: ['Số lượng', 'Bố mẹ'], l: 'Đực', scope: 'species', regKey: 'quantity_parent_male' },
  { k: 'bm_cai', g: ['Số lượng', 'Bố mẹ'], l: 'Cái', scope: 'species', regKey: 'quantity_parent_female' },
  { k: 'k_duc', g: ['Số lượng', 'Cá thể khác'], l: 'Đực', scope: 'species', regKey: 'quantity_other_male' },
  { k: 'k_cai', g: ['Số lượng', 'Cá thể khác'], l: 'Cái', scope: 'species', regKey: 'quantity_other_female' },
  { k: 'k_cxd', g: ['Số lượng', 'Cá thể khác'], l: 'Chưa XĐ', scope: 'species', regKey: 'quantity_other_unknown' },
  { k: 'species_total', g: ['Số lượng'], l: 'Tổng loài', scope: 'species', regKey: 'quantity_total' },
  { k: 'last_violation', g: ['Vi phạm'], l: 'QĐ gần nhất', scope: 'facility', regKey: 'violation_decision_number' },
  { k: 'violation_status', g: ['Vi phạm'], l: 'Tình trạng', scope: 'facility', regKey: 'violation_status' },
  { k: 'activity_status', g: [], l: 'Hoạt động', scope: 'facility', regKey: 'activity_status' },
  { k: 'note', g: [], l: 'Ghi chú', scope: 'facility', regKey: 'notes' },
  { k: 'total_animals', g: [], l: 'Tổng ĐV cơ sở', scope: 'facility' }
];

interface SavedTemplate {
  name: string;
  cols: string[];
}

const DEFAULT_TEMPLATES: SavedTemplate[] = [
  {
    name: 'Rút gọn',
    cols: ['facility_name', 'facility_code', 'owner_name', 'commune', 'species_vietnamese_name', 'vn_classification', 'cites_appendix', 'species_total', 'activity_status']
  },
  { name: 'Đầy đủ', cols: BASE_COLS.map((c) => c.k) },
  {
    name: 'Pháp lý & mã số',
    cols: ['facility_name', 'facility_code', 'code_issue_date', 'code_status_label', 'cites_code', 'owner_name', 'owner_cccd', 'owner_cccd_issue_date', 'business_reg_number', 'business_reg_issue_date', 'owner_tax_code']
  },
  {
    name: 'Địa bàn & Loài nuôi',
    cols: ['facility_name', 'management_unit', 'village', 'commune', 'species_vietnamese_name', 'species_scientific_name', 'species_farming_form', 'bm_duc', 'bm_cai', 'k_duc', 'k_cai', 'k_cxd', 'species_total']
  },
  {
    name: 'Theo dõi vi phạm',
    cols: ['facility_name', 'owner_name', 'last_violation', 'violation_status', 'activity_status', 'total_animals']
  }
];

function loadSavedTemplates(): SavedTemplate[] {
  const LEGACY_KEY_MAP: Record<string, string> = {
    farming_forms_label: 'species_farming_form',
    facility_province: 'province',
    facility_address_detail: 'address_full',
    coord_google_x: 'lat',
    coord_google_y: 'lng',
    notes: 'note',
    manager_id_number: 'manager_cccd',
    manager_id_issue_date: 'manager_cccd_issue_date',
    owner_address_detail: 'owner_address',
    manager_address_detail: 'manager_address'
  };
  try {
    const raw = localStorage.getItem('wf_col_templates_v2');
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed) && parsed.length === 5) {
        return parsed.map((t: SavedTemplate, idx: number) => {
          const cols = [
            ...new Set((t.cols || []).map((k) => LEGACY_KEY_MAP[k] || k))
          ];
          // Ensure "Đầy đủ" (index 1) includes business_reg_issue_date & province
          if (idx === 1 && !cols.includes('business_reg_issue_date')) {
            const brIdx = cols.indexOf('business_reg_number');
            if (brIdx >= 0) cols.splice(brIdx + 1, 0, 'business_reg_issue_date');
            else cols.push('business_reg_issue_date');
          }
          if (idx === 1 && !cols.includes('province')) {
            const cIdx = cols.indexOf('commune');
            if (cIdx >= 0) cols.splice(cIdx + 1, 0, 'province');
            else cols.push('province');
          }
          return { ...t, cols };
        });
      }
    }
  } catch {
    // ignore
  }
  return DEFAULT_TEMPLATES;
}

const norm = (s: unknown) =>
  String(s ?? '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'd')
    .toLowerCase();

function createPinIcon(status: string, codeStatus: string) {
  let color = '#2f7a47';
  if (codeStatus === 'Đã thu hồi' || status === 'Thu hồi mã') color = '#dc2626';
  else if (['Ngừng hoạt động', 'Đã dừng hoạt động', 'Tạm ngừng hoạt động'].includes(status)) color = '#64748b';
  return L.divIcon({
    className: 'custom-leaflet-pin',
    html: `<div style="width:28px;height:28px;border-radius:50% 50% 50% 0;background:${color};transform:rotate(-45deg);border:2.5px solid #fff;box-shadow:0 2px 6px rgba(0,0,0,0.3);"></div>`,
    iconSize: [28, 28],
    iconAnchor: [14, 28],
    popupAnchor: [0, -26]
  });
}

/**
 * Auto-cluster columns that share the same group_l1 (and group_l2) together while respecting user order!
 */
function clusterColumnsByTier(cols: ColumnDef[]): ColumnDef[] {
  const result: ColumnDef[] = [];
  const used = new Set<string>();
  for (const col of cols) {
    if (used.has(col.k)) continue;
    if (!col.g.length) {
      result.push(col);
      used.add(col.k);
    } else {
      const l1 = col.g[0];
      const sameL1 = cols.filter((c) => !used.has(c.k) && c.g[0] === l1);
      // Within same L1, cluster same L2 together
      const l2Used = new Set<string>();
      for (const c1 of sameL1) {
        if (l2Used.has(c1.k)) continue;
        if (c1.g.length < 2) {
          result.push(c1);
          l2Used.add(c1.k);
          used.add(c1.k);
        } else {
          const l2 = c1.g[1];
          for (const c2 of sameL1.filter((x) => !l2Used.has(x.k) && x.g[1] === l2)) {
            result.push(c2);
            l2Used.add(c2.k);
            used.add(c2.k);
          }
        }
      }
    }
  }
  return result;
}

interface Chip {
  field: string;
  label: string;
  value: string;
}

interface Props {
  presetFilter?: Record<string, string> | null;
  focusFacilityId?: string | null;
  onClearPreset?: () => void;
  onDirtyChange?: (dirty: boolean) => void;
  registerSaveHandler?: (fn: (() => Promise<void>) | null) => void;
  showToast: (msg: string) => void;
}

export const FacilitiesModule: React.FC<Props> = ({
  presetFilter,
  focusFacilityId,
  onClearPreset,
  onDirtyChange,
  registerSaveHandler,
  showToast
}) => {
  const confirm = useConfirm();
  const [viewMode, setViewMode] = useState<'table' | 'map'>('table');
  const [selectedId, setSelectedId] = useState<string | null>(null);
  const [query, setQuery] = useState('');
  const [chips, setChips] = useState<Chip[]>([]);

  // 5 editable templates + column ordering
  const [templates, setTemplates] = useState<SavedTemplate[]>(loadSavedTemplates);
  const [tplIdx, setTplIdx] = useState<number>(() => Number(localStorage.getItem('wf_col_tpl') || 0));
  const [renamingIdx, setRenamingIdx] = useState<number | null>(null);
  const [renameDraft, setRenameDraft] = useState('');
  const [showColPicker, setShowColPicker] = useState(false);
  const [dragColKey, setDragColKey] = useState<string | null>(null);

  // Add Facility Quick Modal + Filter Species Toggle + Confirm Modal
  const [addFacModal, setAddFacModal] = useState<Partial<Facility> | null>(null);
  const [manualDupPrompt, setManualDupPrompt] = useState<{
    pendingRec: Facility;
    hits: DuplicateFacilityHit<Facility>[];
  } | null>(null);
  const [coordAuditOpen, setCoordAuditOpen] = useState(false);
  const [onlyMatchedSpecies, setOnlyMatchedSpecies] = useState(false);
  const [confirmAction, setConfirmAction] = useState<ConfirmActionState | null>(null);

  // Convert Dashboard KPI click presets directly into Filter Chips!
  useEffect(() => {
    if (presetFilter) {
      setSelectedId(null);
      const nextChips: Chip[] = [];
      if (presetFilter.status) nextChips.push({ field: 'activity_status', label: 'Trạng thái', value: presetFilter.status });
      if (presetFilter.code === 'coded') nextChips.push({ field: 'code_status_label', label: 'Tình trạng mã', value: 'Hiện hành' });
      if (presetFilter.violation === 'co') nextChips.push({ field: 'violation_status', label: 'Vi phạm', value: 'Đã xử phạt' });
      if (nextChips.length) setChips(nextChips);
      onClearPreset?.();
    }
  }, [presetFilter, onClearPreset]);

  useEffect(() => {
    if (focusFacilityId) {
      setSelectedId(focusFacilityId);
      onClearPreset?.();
    }
  }, [focusFacilityId, onClearPreset]);

  const raw = useLiveQuery(async () => {
    const [
      facilities,
      species,
      facilitySpecies,
      inventories,
      violations,
      units,
      registry,
      ownerHistory,
      codeHistory,
      documents,
      transactions,
      purposes,
      locations,
      activeVnDocs
    ] = await Promise.all([
      db.facilities.filter((f) => !f.is_deleted).toArray(),
      db.species.filter((s) => !s.is_deleted).toArray(),
      db.facility_species.filter((fs) => !fs.is_deleted).toArray(),
      db.inventory.filter((i) => !i.is_deleted).toArray(),
      db.violations.filter((v) => !v.is_deleted).toArray(),
      db.management_units.filter((u) => !u.is_deleted).toArray(),
      db.field_registry.filter((r) => !r.is_deleted).toArray(),
      db.facility_owner_history.filter((o) => !o.is_deleted).toArray(),
      db.facility_code_history.filter((c) => !c.is_deleted).toArray(),
      db.documents.filter((d) => !d.is_deleted).toArray(),
      db.transactions.filter((t) => !t.is_deleted).toArray(),
      db.breeding_purposes.filter((p) => !p.is_deleted).toArray(),
      db.locations.filter((l) => !l.is_deleted).toArray(),
      db.legal_documents
        .filter((d) => !d.is_deleted && d.domain === 'VN_APPENDIX' && d.status === 'ACTIVE')
        .toArray()
    ]);
    const latestVnDoc = [...activeVnDocs].sort((a, b) =>
      (b.effective_date || '').localeCompare(a.effective_date || '')
    )[0];
    const activeVnDocCode = latestVnDoc?.code || '85/2025/TT-BNNMT';
    return {
      facilities,
      species,
      facilitySpecies,
      inventories,
      violations,
      units,
      registry,
      ownerHistory,
      codeHistory,
      documents,
      transactions,
      purposes,
      locations,
      activeVnDocCode
    };
  }, []);

  const activeVnDocCode = raw?.activeVnDocCode || '85/2025/TT-BNNMT';
  const usesSeparatePriority = usesSeparatePriorityField(activeVnDocCode);

  const { allCols, customFacFields, docCategories } = useMemo(() => {
    const reg = raw?.registry || [];
    const facReg = reg.filter((r) => (r.entity_type || 'facility') === 'facility');
    const spReg = reg.filter((r) => r.entity_type === 'species');
    const regMap = new Map([...facReg, ...spReg].map((r) => [r.key, r]));

    const spNameReg = regMap.get('species_vietnamese_name');
    const spNameTier = [spNameReg?.group_l1, spNameReg?.group_l2].filter(Boolean) as string[];
    const mappedBase: ColumnDef[] = BASE_COLS.map((c) => {
      if (c.k === 'species_farming_form') {
        return { ...c, g: spNameTier.length ? spNameTier : ['Tên loài'] };
      }
      const r = c.regKey ? regMap.get(c.regKey) : regMap.get(c.k);
      if (!r) return c;
      const g = [r.group_l1, r.group_l2].filter(Boolean) as string[];
      return { ...c, l: r.label, g: g.length ? g : c.g };
    });

    const baseRegKeys = new Set(mappedBase.flatMap((c) => [c.k, c.regKey].filter(Boolean) as string[]));
    const extraFacCols: ColumnDef[] = facReg
      .filter((r) => !baseRegKeys.has(r.key))
      .map((cf) => ({
        k: cf.key,
        g: [cf.group_l1, cf.group_l2].filter(Boolean) as string[],
        l: cf.label,
        scope: 'facility',
        isDate: cf.data_type === 'date',
        regKey: cf.key
      }));
    const extraSpCols: ColumnDef[] = spReg
      .filter((r) => !baseRegKeys.has(r.key))
      .map((cf) => ({
        k: cf.key,
        g: [cf.group_l1 || 'Loài nuôi', cf.group_l2].filter(Boolean) as string[],
        l: cf.label,
        scope: 'species',
        isDate: cf.data_type === 'date',
        regKey: cf.key
      }));

    const NON_FACILITY_OR_FIXED_KEYS = new Set([
      'lat', 'lng', 'cites_appendix', 'cites_note', 'address', 'area', 'leader_name', 'name', 'phone',
      'legal_basis', 'vn_group', 'vn_priority', 'vietnamese_name', 'scientific_name', 'species_code'
    ]);
    const customFields = facReg.filter(
      (r) => r.entity_type === 'facility' && r.is_custom === true && !NON_FACILITY_OR_FIXED_KEYS.has(r.key)
    );

    const docCatField = reg.find((r) => r.entity_type === 'document' && r.key === 'doc_category');
    const cats =
      docCatField?.options && docCatField.options.length > 0
        ? docCatField.options
        : ['CITES', 'Vận chuyển', 'Nguồn gốc', 'Giấy phép nuôi', 'Khác'];

    const combinedCols = [...mappedBase, ...extraFacCols, ...extraSpCols].filter(
      (c) => usesSeparatePriority || (c.k !== 'vn_priority_label' && c.regKey !== 'vn_priority')
    );

    return {
      allCols: combinedCols,
      customFacFields: customFields,
      docCategories: cats
    };
  }, [raw, usesSeparatePriority]);

  const currentTemplate = templates[tplIdx] || templates[0];

  // Display-only search filter inside "Các cột đang ẩn" (lọc trực tiếp danh sách cột ẩn phía dưới, không dropdown, không đổi bảng chính hay mẫu cột đã lưu)
  const [hiddenColQuery, setHiddenColQuery] = useState('');

  const normViText = (s: string) =>
    String(s || '')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/đ/g, 'd')
      .replace(/Đ/g, 'D')
      .toLowerCase()
      .trim();

  // Sync column templates from IndexedDB (after Drive sync / JSON restore on new device)
  useEffect(() => {
    void hydrateFacilitiesColTemplatesFromDb();
    const onTemplatesUpdated = () => {
      setTemplates(loadSavedTemplates());
    };
    window.addEventListener(FACILITIES_COL_TEMPLATES_EVENT, onTemplatesUpdated);
    return () => window.removeEventListener(FACILITIES_COL_TEMPLATES_EVENT, onTemplatesUpdated);
  }, []);

  const saveTemplates = (next: SavedTemplate[]) => {
    setTemplates(next);
    void saveFacilitiesColTemplatesToDb(next);
  };

  // Ordered, clustered active columns (saved template — never mutated by hidden-column search)
  const activeCols = useMemo(() => {
    const colMap = new Map(allCols.map((c) => [c.k, c]));
    const ordered = currentTemplate.cols
      .map((k) => colMap.get(k))
      .filter(Boolean) as ColumnDef[];
    if (!ordered.length && allCols[0]) ordered.push(allCols[0]);
    return clusterColumnsByTier(ordered);
  }, [allCols, currentTemplate]);

  const displayedCols = activeCols;

  // Partition activeCols into contiguous top-level (L1) groups for 1-based group numbering & jump-to-position
  const colGroupMeta = useMemo(() => {
    const blocks: Array<{ blockId: string; keys: string[] }> = [];
    const groupNumByKey = new Map<string, number>();
    for (const c of activeCols) {
      const l1 = c.g[0] || '';
      const last = blocks[blocks.length - 1];
      if (l1 && last && last.blockId === `L1::${l1}`) {
        last.keys.push(c.k);
      } else {
        blocks.push({ blockId: l1 ? `L1::${l1}` : `COL::${c.k}`, keys: [c.k] });
      }
      groupNumByKey.set(c.k, blocks.length);
    }
    return { blocks, totalGroups: blocks.length, groupNumByKey };
  }, [activeCols]);

  const moveGroupToPosition = (colKey: string, rawTargetPos: number) => {
    const { blocks } = colGroupMeta;
    if (!blocks.length || !Number.isFinite(rawTargetPos)) return;
    const oldIdx = blocks.findIndex((b) => b.keys.includes(colKey));
    if (oldIdx < 0) return;
    const clampedTarget = Math.max(1, Math.min(blocks.length, Math.round(rawTargetPos))) - 1;
    if (clampedTarget === oldIdx) return;
    const nextBlocks = [...blocks];
    const [moved] = nextBlocks.splice(oldIdx, 1);
    nextBlocks.splice(clampedTarget, 0, moved);
    const nextKeys = nextBlocks.flatMap((b) => b.keys);
    const nextTpls = templates.map((t, i) => (i === tplIdx ? { ...t, cols: nextKeys } : t));
    saveTemplates(nextTpls);
  };

  const enriched = useMemo(() => {
    if (!raw) return [];
    const spMap = new Map<string, Species>(raw.species.map((s) => [s.id, s]));

    return raw.facilities.map((f) => {
      const invs = raw.inventories.filter((i) => i.facility_id === f.id);
      const totalAnimals = invs.reduce((sum, i) => sum + (i.total || 0), 0);
      const facFsList = raw.facilitySpecies.filter((fs) => fs.facility_id === f.id);
      const speciesRows = invs.map((inv) => {
        const sp = spMap.get(inv.species_id);
        const fsRec =
          facFsList.find((fs) => fs.id === inv.facility_species_id) ||
          facFsList.find((fs) => fs.species_id === inv.species_id);
        return {
          inv_id: inv.id,
          species_id: inv.species_id,
          species_vietnamese_name: sp?.vietnamese_name || 'Chưa xác định',
          species_scientific_name: sp?.scientific_name || '',
          species_farming_form: fsRec?.farming_form || '',
          vn_classification: sp?.vn_classification || 'Thông thường',
          vn_priority_label: isSpeciesPriorityForDoc(sp, activeVnDocCode) ? 'Có' : 'Không',
          cites_appendix: sp?.cites_appendix || 'Không',
          bm_duc: inv.bm_duc || 0,
          bm_cai: inv.bm_cai || 0,
          k_duc: inv.k_duc || 0,
          k_cai: inv.k_cai || 0,
          k_cxd: inv.k_cxd || 0,
          species_total: inv.total || 0
        };
      });

      const vios = raw.violations
        .filter((v) => v.facility_id === f.id)
        .sort((a, b) => (a.decision_date || '').localeCompare(b.decision_date || ''));
      const lastVio = vios[vios.length - 1];
      const facDocs = raw.documents.filter((d) => d.facility_id === f.id && d.doc_type !== 'photo');
      const facCodeHist = raw.codeHistory.filter((h) => h.facility_id === f.id);

      const activeFacCode = hasActiveFacilityCode(f);
      const activeCitesCode = hasActiveCitesCode(f);
      const hasRevokedCode =
        isCodeRevokedStatus(f.code_status) ||
        isCodeRevokedStatus(f.cites_code_status) ||
        facCodeHist.some((h) => isCodeRevokedStatus(h.event_type));
      const everCoded =
        activeFacCode ||
        activeCitesCode ||
        hasRevokedCode ||
        facCodeHist.length > 0;

      const codeStatusLabel = computeFacilityCodeStatusLabel(f, speciesRows);

      const codeFilterTags: string[] = [];
      if (activeFacCode) codeFilterTags.push('Có mã số nuôi trồng');
      if (activeCitesCode) codeFilterTags.push('Có mã CITES BTĐDSH');
      if (everCoded) codeFilterTags.push('Đã từng được cấp mã');
      if (hasRevokedCode) codeFilterTags.push('Đã thu hồi mã');
      if (!activeFacCode && !activeCitesCode) codeFilterTags.push('Chưa có mã hiện hành');

      const addrParts = (f.address_full || '').split(',').map((x) => x.trim());
      const knownProvinces = [...new Set((raw.locations || []).map((l) => l.province).filter(Boolean))];
      const normalizedProv =
        normalizeProvinceName(f.province || (f as any).facility_province, knownProvinces) ||
        (addrParts.length >= 2 ? normalizeProvinceName(addrParts[addrParts.length - 1], knownProvinces) : '');

      return {
        ...f,
        facility_code: sanitizeFacilityCode(f.facility_code),
        cites_code: sanitizeFacilityCode(f.cites_code),
        province: normalizedProv,
        facility_province: normalizedProv,
        facility_address_detail: f.address_full || '',
        coord_google_x: f.lat,
        coord_google_y: f.lng,
        notes: f.note || '',
        village: f.village || (addrParts.length >= 3 ? addrParts[0] : ''),
        commune: f.commune || (addrParts.length >= 2 ? addrParts[addrParts.length - 2] : f.address_full),
        code_status_label: codeStatusLabel,
        code_filter_tags: codeFilterTags,
        breeding_purpose: (() => {
          const purposeByCode = new Map(raw.purposes.map((p) => [p.code.trim().toUpperCase(), p.name]));
          const rawTokens =
            Array.isArray(f.breeding_purposes) && f.breeding_purposes.length > 0
              ? f.breeding_purposes.map((x) => String(x || '').trim()).filter(Boolean)
              : facFsList.flatMap((fs) =>
                  String(fs.purpose || '')
                    .split(/[,;/]+/)
                    .map((t) => t.trim())
                    .filter(Boolean)
                );
          return [...new Set(rawTokens.map((t) => purposeByCode.get(t.toUpperCase()) || t))].join(', ');
        })(),
        farming_forms_label: (() => {
          const fromSpecies = [
            ...new Set(
              raw.facilitySpecies
                .filter((fs) => fs.facility_id === f.id && fs.farming_form?.trim())
                .map((fs) => fs.farming_form!.trim())
            )
          ];
          const finalForms = fromSpecies.length ? fromSpecies : Array.isArray(f.farming_forms) ? f.farming_forms : [];
          return finalForms.join(', ');
        })(),
        total_animals: totalAnimals,
        species_rows: speciesRows,
        violations_list: vios,
        violation_numbers: vios.map((v) => v.decision_number).filter(Boolean),
        doc_numbers: facDocs.map((d) => d.doc_number).filter(Boolean) as string[],
        last_violation: lastVio ? lastVio.decision_number : '—'
      };
    });
  }, [raw]);

  // All-field granular Filter Chip autocomplete suggestions (Requirement #2)
  const suggestions = useMemo(() => {
    const q = norm(query.trim());
    const out: Chip[] = [];
    const seen = new Set<string>();

    const extractors: Array<{ field: string; label: string; getVals: (f: (typeof enriched)[number]) => string[] }> = [
      { field: 'facility_name', label: 'Tên cơ sở', getVals: (f) => [f.facility_name] },
      { field: 'activity_status', label: 'Trạng thái', getVals: (f) => [f.activity_status] },
      { field: 'code_status_label', label: 'Tình trạng mã', getVals: (f) => [f.code_status_label] },
      { field: 'code_filter_tags', label: 'Phân loại cấp mã', getVals: (f) => f.code_filter_tags },
      { field: 'facility_code', label: 'Mã cơ sở', getVals: (f) => [hasActiveFacilityCode(f) ? f.facility_code : ''] },
      { field: 'management_unit', label: 'Đơn vị QL', getVals: (f) => [f.management_unit] },
      { field: 'commune', label: 'Xã/Phường', getVals: (f) => [f.commune || ''] },
      { field: 'village', label: 'Thôn/TDP', getVals: (f) => [f.village || ''] },
      { field: 'owner_name', label: 'Chủ sở hữu', getVals: (f) => [f.owner_name] },
      { field: 'manager_name', label: 'Người quản lý', getVals: (f) => [f.manager_name] },
      { field: 'species_vietnamese_name', label: 'Tên loài', getVals: (f) => f.species_rows.map((s) => s.species_vietnamese_name) },
      { field: 'species_scientific_name', label: 'Tên khoa học', getVals: (f) => f.species_rows.map((s) => s.species_scientific_name) },
      { field: 'species_farming_form', label: 'Hình thức nuôi', getVals: (f) => f.species_rows.map((s) => s.species_farming_form) },
      {
        field: 'breeding_purpose',
        label: 'Mục đích nuôi',
        getVals: (f) =>
          String((f as any).breeding_purpose || '')
            .split(/[,;/]+/)
            .map((x) => x.trim())
            .filter(Boolean)
      },
      { field: 'vn_classification', label: 'Phân loại VN', getVals: (f) => f.species_rows.map((s) => s.vn_classification) },
      { field: 'cites_appendix', label: 'Phụ lục CITES', getVals: (f) => f.species_rows.map((s) => s.cites_appendix) },
      { field: 'violation_status', label: 'Vi phạm', getVals: (f) => [f.violation_status] },
      { field: 'violation_numbers', label: 'Số QĐ xử phạt', getVals: (f) => f.violation_numbers },
      { field: 'doc_numbers', label: 'Số giấy phép', getVals: (f) => f.doc_numbers },
      ...customFacFields.map((cf) => ({
        field: cf.key,
        label: cf.label,
        getVals: (f: (typeof enriched)[number]) => [String((f as any)[cf.key] || '')]
      }))
    ];

    for (const ex of extractors) {
      const uniqueVals = [...new Set(enriched.flatMap(ex.getVals).map((v) => String(v || '').trim()).filter(Boolean))];
      for (const v of uniqueVals) {
        if (!q || norm(v).includes(q) || norm(ex.label).includes(q)) {
          const k = `${ex.field}:${v}`;
          if (!seen.has(k)) {
            seen.add(k);
            out.push({ field: ex.field, label: ex.label, value: v });
            if (out.length >= (q ? 16 : 12)) return out;
          }
        }
      }
    }
    return out;
  }, [query, enriched, customFacFields]);

  // Apply Filter Chips across both Table & Map, sorted ABC in Vietnamese (localeCompare 'vi')
  const filtered = useMemo(() => {
    const matched = enriched.filter((f) =>
      chips.every((c) => {
        const target = norm(c.value);
        if (c.field === 'all') {
          const hay = [
            f.facility_name,
            f.facility_code,
            f.code_status_label,
            f.activity_status,
            f.owner_name,
            f.manager_name,
            f.address_full,
            f.management_unit,
            f.violation_status,
            ...f.violation_numbers,
            ...f.doc_numbers,
            ...f.species_rows.flatMap((s) => [s.species_vietnamese_name, s.species_scientific_name, s.vn_classification, s.cites_appendix])
          ].join(' ');
          return norm(hay).includes(target);
        }
        if (c.field === 'vn_classification' && target === norm('Ưu tiên bảo vệ')) {
          return f.species_rows.some((s) =>
            usesSeparatePriority
              ? s.vn_priority_label === 'Có' || norm(s.vn_classification) === target
              : norm(s.vn_classification) === target
          );
        }
        if (['species_vietnamese_name', 'species_scientific_name', 'species_farming_form', 'vn_classification', 'cites_appendix'].includes(c.field)) {
          return f.species_rows.some((s) => norm((s as any)[c.field]).includes(target));
        }
        if (c.field === 'code_filter_tags') return f.code_filter_tags.some((t) => norm(t) === target || norm(t).includes(target));
        if (c.field === 'violation_numbers') return f.violation_numbers.some((v) => norm(v).includes(target));
        if (c.field === 'doc_numbers') return f.doc_numbers.some((d) => norm(d).includes(target));
        return norm((f as any)[c.field]).includes(target);
      })
    );
    // Rule #3: Sort facilities read-only by Vietnamese Tên -> Tên đệm -> Họ (never mutating display names!)
    return sortFacilitiesABC(matched);
  }, [enriched, chips, usesSeparatePriority]);

  const SPECIES_FILTER_FIELDS = useMemo(
    () =>
      new Set([
        'species_vietnamese_name',
        'species_scientific_name',
        'species_farming_form',
        'vn_classification',
        'cites_appendix'
      ]),
    []
  );

  // Rule #3: Display-only species filter helper ("Chỉ hiển thị loài lọc" toggle — never mutates IndexedDB!)
  const getVisibleSpeciesRows = (f: (typeof enriched)[number]) => {
    if (!onlyMatchedSpecies || chips.length === 0) return f.species_rows;
    const activeSpeciesChips = chips.filter((c) => SPECIES_FILTER_FIELDS.has(c.field));
    const activeAllChips = chips.filter((c) => c.field === 'all');
    if (activeSpeciesChips.length === 0 && activeAllChips.length === 0) return f.species_rows;

    const matchSpecies = (s: (typeof f.species_rows)[number]) => {
      const okSpecies = activeSpeciesChips.every((c) => {
        const target = norm(c.value);
        if (c.field === 'vn_classification' && target === norm('Ưu tiên bảo vệ')) {
          return usesSeparatePriority
            ? s.vn_priority_label === 'Có' || norm(s.vn_classification) === target
            : norm(s.vn_classification) === target;
        }
        return norm((s as any)[c.field]).includes(target);
      });
      if (!okSpecies) return false;
      if (activeAllChips.length > 0 && activeSpeciesChips.length === 0) {
        const spHay = norm([s.species_vietnamese_name, s.species_scientific_name, s.vn_classification, s.cites_appendix, s.species_farming_form].join(' '));
        const anySpMatchesAll = f.species_rows.some((row) => {
          const h = norm([row.species_vietnamese_name, row.species_scientific_name, row.vn_classification, row.cites_appendix, row.species_farming_form].join(' '));
          return activeAllChips.every((c) => h.includes(norm(c.value)));
        });
        if (anySpMatchesAll) {
          return activeAllChips.every((c) => spHay.includes(norm(c.value)));
        }
      }
      return true;
    };

    const filteredRows = f.species_rows.filter(matchSpecies);
    return filteredRows.length > 0 ? filteredRows : f.species_rows;
  };

  // Build multi-tier grouped table headers (centered vertically & horizontally)
  const headerRows = useMemo(() => {
    const depth = Math.max(0, ...displayedCols.map((c) => c.g.length)) + 1;
    const rows: Array<Array<{ label: string; colSpan: number; rowSpan: number; isSticky?: boolean }>> = [];
    for (let level = 0; level < depth; level++) {
      const cells: Array<{ label: string; colSpan: number; rowSpan: number; isSticky?: boolean }> = [];
      let i = 0;
      while (i < displayedCols.length) {
        const col = displayedCols[i];
        if (col.g.length > level) {
          const prefix = col.g.slice(0, level + 1).join('>');
          let j = i;
          while (j < displayedCols.length && displayedCols[j].g.slice(0, level + 1).join('>') === prefix) j++;
          cells.push({ label: col.g[level], colSpan: j - i, rowSpan: 1 });
          i = j;
        } else {
          if (col.g.length === level) {
            cells.push({ label: col.l, colSpan: 1, rowSpan: depth - level, isSticky: col.k === 'facility_name' });
          }
          i++;
        }
      }
      if (level === 0) cells.push({ label: 'Thao tác', colSpan: 1, rowSpan: depth });
      rows.push(cells);
    }
    return rows;
  }, [displayedCols]);

  // Export filtered table directly to Excel preserving multi-tier headers, vertical rowSpan merges & real Excel borders!
  const handleExportFilteredExcel = async () => {
    const exportCols: ColumnDef[] = [
      { k: '__stt', g: [], l: 'STT', scope: 'facility' },
      ...activeCols
    ];
    const depth = Math.max(0, ...exportCols.map((c) => c.g.length)) + 1;
    const grid: any[][] = Array.from({ length: depth }, () => Array(exportCols.length).fill(''));
    const merges: XLSX.Range[] = [];

    exportCols.forEach((col, cIdx) => {
      const tiers = [...col.g, col.l];
      tiers.forEach((t, rIdx) => (grid[rIdx][cIdx] = t));
      if (tiers.length < depth) {
        merges.push({ s: { r: tiers.length - 1, c: cIdx }, e: { r: depth - 1, c: cIdx } });
      }
    });
    for (let r = 0; r < depth - 1; r++) {
      let s = 0;
      for (let c = 1; c <= exportCols.length; c++) {
        const same =
          c < exportCols.length &&
          exportCols[c].g.length > r &&
          exportCols[s].g.length > r &&
          grid[r][c] === grid[r][s] &&
          (r === 0 || grid[0][c] === grid[0][s]);
        if (!same) {
          if (c - 1 > s && exportCols[s].g.length > r) {
            merges.push({ s: { r, c: s }, e: { r, c: c - 1 } });
          }
          s = c;
        }
      }
    }

    const body: any[][] = [];
    const keepTogetherBlocks: Array<{ startRow: number; endRow: number }> = [];
    let currentRowIdx = depth;
    const hasSpeciesCol = activeCols.some((c) => c.scope === 'species');

    filtered.forEach((f, fIdx) => {
      const visibleSp = getVisibleSpeciesRows(f);
      const spRows = hasSpeciesCol && visibleSp.length > 0 ? visibleSp : [null];
      const startRow = currentRowIdx;

      spRows.forEach((spRow, idx) => {
        const line = exportCols.map((col) => {
          if (col.k === '__stt') return idx === 0 ? fIdx + 1 : '';
          if (col.scope === 'species') {
            return spRow ? (spRow as any)[col.k] ?? '' : '';
          }
          if (idx > 0) return '';
          const v = (f as any)[col.k];
          if (col.isDate) return formatDateVN(v);
          return v ?? '';
        });
        body.push(line);
        currentRowIdx++;
      });

      keepTogetherBlocks.push({ startRow: startRow + 1, endRow: currentRowIdx });

      if (spRows.length > 1) {
        exportCols.forEach((col, cIdx) => {
          if (col.scope === 'facility') {
            merges.push({ s: { r: startRow, c: cIdx }, e: { r: startRow + spRows.length - 1, c: cIdx } });
          }
        });
      }
    });

    const aoa = [...grid, ...body];
    const { buildStyledWorksheet, writeStyledWorkbook } = await import('../utils/excelStyleHelper');
    const ws = buildStyledWorksheet({
      aoa,
      merges,
      headerStartRow: 0,
      headerRowCount: depth,
      dataStartRow: depth,
      dataEndRow: aoa.length - 1,
      colCount: exportCols.length,
      centerColIndices: [0]
    });

    // Build live Excel Data Validation dropdowns for every select/boolean column
    const regByKey = new Map((raw?.registry || []).map((r) => [r.key, r]));
    const unitNames = (raw?.units || []).map((u) => u.name).filter(Boolean);
    const purposeNames = (raw?.purposes || []).map((p) => p.name).filter(Boolean);
    const provinceNames = [...new Set((raw?.locations || []).map((l) => l.province).filter(Boolean))].sort();
    const communeNames = [...new Set((raw?.locations || []).map((l) => l.commune).filter(Boolean))].sort();
    const dropdowns: ExcelColumnDropdown[] = [];
    const endRow = Math.max(aoa.length + 100, 300);

    exportCols.forEach((col, cIdx) => {
      if (col.k === '__stt') return;
      const reg = (col.regKey ? regByKey.get(col.regKey) : undefined) || regByKey.get(col.k);
      let opts: string[] = [];
      if (col.k === 'management_unit' && unitNames.length) {
        opts = unitNames;
      } else if (col.k === 'province' || col.k === 'facility_province') {
        opts = provinceNames;
      } else if (col.k === 'commune' || col.k === 'facility_commune') {
        opts = communeNames;
      } else if (col.k === 'species_farming_form') {
        opts = ['Nuôi sinh sản', 'Nuôi sinh trưởng', 'Trồng cấy nhân tạo', 'Cơ sở BTĐDSH'];
      } else if (col.k === 'breeding_purpose' && purposeNames.length) {
        opts = purposeNames;
      } else if (col.k === 'vn_priority_label' || col.k === 'owner_is_manager' || reg?.data_type === 'boolean') {
        opts = ['Có', 'Không'];
      } else if (reg?.options && reg.options.length > 0) {
        opts = reg.options;
      } else if (col.k === 'code_status_label' || col.k === 'cites_code_status') {
        opts = ['Hiện hành', 'Chưa cấp', 'Đã thu hồi'];
      } else if (col.k === 'activity_status') {
        opts = ['Đang hoạt động', 'Tạm ngừng hoạt động', 'Ngừng hoạt động', 'Đã dừng hoạt động'];
      } else if (col.k === 'violation_status') {
        opts = ['Chưa xử phạt', 'Đang xử lý', 'Đã xử phạt'];
      }
      if (opts.length > 0) {
        dropdowns.push({
          colIndex: cIdx,
          startRow: depth + 1,
          endRow,
          label: col.l,
          options: opts,
          allowCustomMulti: col.k === 'breeding_purpose'
        });
      }
    });

    await writeStyledWorkbook(
      [
        {
          name: 'CoSoNuoi',
          ws,
          dropdowns,
          forceLandscape: true,
          narrowMargins: true,
          keepTogetherBlocks
        }
      ],
      `danh_sach_co_so_nuoi_${formatDateForFilename()}.xlsx`
    );
    showToast(`Đã xuất Excel A4 ngang (không tách cơ sở qua 2 trang, lặp tiêu đề 3 cấp · ${filtered.length} cơ sở)!`);
  };

  const handleSoftDelete = async (fac: Facility) => {
    const ok = await confirm({
      title: 'Xác nhận xóa mềm cơ sở nuôi',
      message: `Chuyển cơ sở "${fac.facility_name}" vào Thùng rác xóa mềm?`,
      detail: 'Cơ sở sẽ được ẩn khỏi danh sách đang hoạt động và có thể khôi phục trong Tab 8 (Đồng bộ & Sao lưu).',
      confirmLabel: 'Xác nhận xóa',
      cancelLabel: 'Hủy',
      tone: 'danger'
    });
    if (!ok) return;
    await db.facilities.update(fac.id, {
      is_deleted: true,
      updated_at: new Date().toISOString(),
      version: (fac.version || 1) + 1,
      sync_status: 'pending'
    });
    await logAudit('SOFT_DELETE', 'facilities', fac.id, `Xóa mềm cơ sở ${fac.facility_name}`);
    await runDataAudit();
    if (selectedId === fac.id) setSelectedId(null);
    showToast(`Đã chuyển "${fac.facility_name}" vào thùng rác`);
  };

  const toggleColInCurrentTemplate = (colKey: string) => {
    if (colKey === 'facility_name') return;
    const nextTpls = templates.map((t, i) => {
      if (i !== tplIdx) return t;
      const exists = t.cols.includes(colKey);
      return {
        ...t,
        cols: exists ? t.cols.filter((k) => k !== colKey) : [...t.cols, colKey]
      };
    });
    saveTemplates(nextTpls);
  };

  const reorderColByDrag = (srcKey: string, dstKey: string) => {
    if (!srcKey || !dstKey || srcKey === dstKey) return;
    const orderedKeys = activeCols.map((c) => c.k);
    const srcIdx = orderedKeys.indexOf(srcKey);
    const dstIdx = orderedKeys.indexOf(dstKey);
    if (srcIdx < 0 || dstIdx < 0) return;

    const colMap = new Map(activeCols.map((c) => [c.k, c]));
    const srcL1 = colMap.get(srcKey)?.g[0] || '';
    const dstL1 = colMap.get(dstKey)?.g[0] || '';

    let nextKeys: string[];
    if (srcL1 === dstL1) {
      // Same tier group: move single column smoothly
      nextKeys = orderedKeys.filter((k) => k !== srcKey);
      const insertAt = nextKeys.indexOf(dstKey);
      nextKeys.splice(srcIdx < dstIdx ? insertAt + 1 : insertAt, 0, srcKey);
    } else {
      // Different tier groups: move entire contiguous L1 block of srcKey to dstKey's tier block position
      const getBlockBounds = (startIdx: number, l1: string) => {
        if (!l1) return [startIdx, startIdx];
        let s = startIdx;
        let e = startIdx;
        while (s > 0 && (colMap.get(orderedKeys[s - 1])?.g[0] || '') === l1) s--;
        while (e < orderedKeys.length - 1 && (colMap.get(orderedKeys[e + 1])?.g[0] || '') === l1) e++;
        return [s, e];
      };
      const [sS, sE] = getBlockBounds(srcIdx, srcL1);
      const srcBlock = orderedKeys.slice(sS, sE + 1);
      const srcSet = new Set(srcBlock);
      const remaining = orderedKeys.filter((k) => !srcSet.has(k));

      // Find dst's block bounds in remaining
      const dstIdxRem = remaining.indexOf(dstKey);
      if (dstIdxRem < 0) return;
      let dS = dstIdxRem;
      let dE = dstIdxRem;
      if (dstL1) {
        while (dS > 0 && (colMap.get(remaining[dS - 1])?.g[0] || '') === dstL1) dS--;
        while (dE < remaining.length - 1 && (colMap.get(remaining[dE + 1])?.g[0] || '') === dstL1) dE++;
      }
      const insertPos = srcIdx < dstIdx ? dE + 1 : dS;
      nextKeys = [...remaining.slice(0, insertPos), ...srcBlock, ...remaining.slice(insertPos)];
    }

    const nextTpls = templates.map((t, i) => (i === tplIdx ? { ...t, cols: nextKeys } : t));
    saveTemplates(nextTpls);
  };

  const moveColInCurrentTemplate = (colKey: string, dir: -1 | 1) => {
    const orderedKeys = activeCols.map((c) => c.k);
    const idx = orderedKeys.indexOf(colKey);
    if (idx < 0) return;
    const colMap = new Map(activeCols.map((c) => [c.k, c]));
    const curCol = colMap.get(colKey);
    if (!curCol) return;

    const targetIdx = idx + dir;
    if (targetIdx < 0 || targetIdx >= orderedKeys.length) return;
    const neighborCol = colMap.get(orderedKeys[targetIdx]);
    if (!neighborCol) return;

    const curL1 = curCol.g[0] || '';
    const neighL1 = neighborCol.g[0] || '';

    let nextKeys: string[];
    if (curL1 === neighL1) {
      nextKeys = [...orderedKeys];
      [nextKeys[idx], nextKeys[targetIdx]] = [nextKeys[targetIdx], nextKeys[idx]];
    } else {
      const getBlockBounds = (startIdx: number, l1: string) => {
        if (!l1) return [startIdx, startIdx];
        let s = startIdx;
        let e = startIdx;
        while (s > 0 && (colMap.get(orderedKeys[s - 1])?.g[0] || '') === l1) s--;
        while (e < orderedKeys.length - 1 && (colMap.get(orderedKeys[e + 1])?.g[0] || '') === l1) e++;
        return [s, e];
      };
      const [cS, cE] = getBlockBounds(idx, curL1);
      const [nS, nE] = getBlockBounds(targetIdx, neighL1);
      const curBlock = orderedKeys.slice(cS, cE + 1);
      const neighBlock = orderedKeys.slice(nS, nE + 1);

      if (dir === -1) {
        nextKeys = [...orderedKeys.slice(0, nS), ...curBlock, ...neighBlock, ...orderedKeys.slice(cE + 1)];
      } else {
        nextKeys = [...orderedKeys.slice(0, cS), ...neighBlock, ...curBlock, ...orderedKeys.slice(nE + 1)];
      }
    }

    const nextTpls = templates.map((t, i) => (i === tplIdx ? { ...t, cols: nextKeys } : t));
    saveTemplates(nextTpls);
  };

  if (!raw) return <div className="p-6 text-sm text-slate-500">Đang tải danh sách cơ sở nuôi...</div>;

  const selectedFacility = selectedId ? raw.facilities.find((f) => f.id === selectedId) || null : null;
  if (selectedFacility) {
    return (
      <FacilityDetailView
        facility={selectedFacility}
        speciesList={raw.species}
        inventories={raw.inventories.filter((i) => i.facility_id === selectedFacility.id)}
        violations={raw.violations.filter((v) => v.facility_id === selectedFacility.id)}
        ownerHistory={raw.ownerHistory.filter((o) => o.facility_id === selectedFacility.id)}
        codeHistory={raw.codeHistory
          .filter((c) => c.facility_id === selectedFacility.id)
          .sort((a, b) => (b.event_date || '').localeCompare(a.event_date || ''))}
        documents={raw.documents.filter((d) => d.facility_id === selectedFacility.id)}
        transactions={raw.transactions.filter((t) => t.facility_id === selectedFacility.id)}
        customFacFields={customFacFields}
        docCategories={docCategories}
        units={raw.units}
        purposes={raw.purposes}
        locations={raw.locations}
        onBack={() => setSelectedId(null)}
        onSoftDelete={handleSoftDelete}
        onDirtyChange={onDirtyChange}
        registerSaveHandler={registerSaveHandler}
        showToast={showToast}
      />
    );
  }

  const hasSpeciesCol = displayedCols.some((c) => c.scope === 'species');

  const coordIssues = filtered
    .map((f) => {
      if (f.lat === null || f.lng === null || f.lat === undefined || f.lng === undefined) {
        return { facility: f, issue: 'Thiếu tọa độ GPS (Latitude / Longitude)' };
      }
      if (Math.abs(Number(f.lat)) > 90 || Math.abs(Number(f.lng)) > 180) {
        return { facility: f, issue: `Tọa độ vượt giới hạn WGS84 (${f.lat}, ${f.lng})` };
      }
      if (Number(f.lat) < 8 || Number(f.lat) > 24 || Number(f.lng) < 102 || Number(f.lng) > 110) {
        return { facility: f, issue: `Tọa độ nằm ngoài lãnh thổ Việt Nam (${f.lat}, ${f.lng})` };
      }
      return null;
    })
    .filter(Boolean) as Array<{ facility: (typeof filtered)[number]; issue: string }>;

  const mapFacilities = filtered.filter(
    (f) => f.lat !== null && f.lng !== null && Math.abs(Number(f.lat)) <= 90 && Math.abs(Number(f.lng)) <= 180
  );
  const mapCenter: [number, number] = mapFacilities.length
    ? [Number(mapFacilities[0].lat), Number(mapFacilities[0].lng)]
    : [20.82, 106.65];

  return (
    <div className="space-y-3">
      <div className="bg-white rounded-xl border border-forest-200 p-3 md:p-4 space-y-3">
        {/* Unified All-Field Filter Chip Search Bar using SmartAutocomplete Portal */}
        <div className="relative">
          <Search className="w-4 h-4 absolute left-3 top-1/2 -translate-y-1/2 text-slate-400 z-10 pointer-events-none" />
          <SmartAutocomplete
            value={query}
            onChange={setQuery}
            options={suggestions.map((s) => ({
              value: `${s.field}:::${s.label}:::${s.value}`,
              label: s.value,
              badge: s.label
            }))}
            onSelectOption={(opt) => {
              const [field, label, ...rest] = opt.value.split(':::');
              const val = rest.join(':::');
              if (val && !chips.some((c) => c.field === field && c.value === val)) {
                setChips([...chips, { field, label, value: val }]);
              }
              setQuery('');
            }}
            onEnterNoSelection={(rawVal) => {
              if (rawVal.trim()) {
                setChips([...chips, { field: 'all', label: 'Từ khóa', value: rawVal.trim() }]);
                setQuery('');
              }
            }}
            footerAction={
              query.trim()
                ? {
                    label: `+ Tạo thẻ lọc “${query.trim()}” trên toàn bộ các trường`,
                    onClick: () => {
                      setChips([...chips, { field: 'all', label: 'Mọi trường', value: query.trim() }]);
                      setQuery('');
                    }
                  }
                : undefined
            }
            placeholder="Bấm hoặc gõ để tạo thẻ lọc chi tiết theo mọi trường (Tên loài, Tên khoa học, Chủ sở hữu, Số QĐ xử phạt, Số giấy phép, Xã/phường, Trạng thái, Đơn vị QL…)"
            className="w-full h-11 pl-9 pr-3 rounded-lg border border-slate-300 focus:border-forest-500 focus:ring-2 focus:ring-forest-200 outline-none text-sm bg-white"
          />
        </div>

        {/* Active Filter Chips Bar */}
        {chips.length > 0 && (
          <div className="flex flex-wrap items-center gap-2">
            {chips.map((c, idx) => (
              <span key={idx} className="inline-flex items-center gap-1.5 pl-3 pr-1.5 py-1 rounded-full bg-forest-100 text-forest-900 text-xs border border-forest-200">
                <span className="text-forest-700">{c.label}:</span> <b>{c.value}</b>
                <button onClick={() => setChips(chips.filter((_, i) => i !== idx))} className="w-5 h-5 grid place-items-center rounded-full hover:bg-forest-200">
                  <X className="w-3 h-3" />
                </button>
              </span>
            ))}
            <button onClick={() => setChips([])} className="text-xs text-forest-700 hover:underline font-medium px-1">
              Xóa tất cả thẻ lọc
            </button>
          </div>
        )}

        {/* View Switcher + Export Excel + Add Button */}
        <div className="flex flex-wrap items-center gap-2 justify-between">
          <div className="inline-flex p-1 rounded-lg bg-forest-100 border border-forest-200">
            <button
              onClick={() => setViewMode('table')}
              className={`px-3 py-1.5 rounded-md text-sm font-medium flex items-center gap-1.5 ${
                viewMode === 'table' ? 'bg-white text-forest-800 shadow-sm' : 'text-forest-700'
              }`}
            >
              <Table2 className="w-4 h-4" /> Bảng dữ liệu
            </button>
            <button
              onClick={() => setViewMode('map')}
              className={`px-3 py-1.5 rounded-md text-sm font-medium flex items-center gap-1.5 ${
                viewMode === 'map' ? 'bg-white text-forest-800 shadow-sm' : 'text-forest-700'
              }`}
            >
              <MapIcon className="w-4 h-4" /> Bản đồ Leaflet
            </button>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <span className="text-sm text-slate-500">
              {filtered.length}/{enriched.length} cơ sở
            </span>
            {viewMode === 'table' && (
              <>
                <button
                  type="button"
                  onClick={() => setOnlyMatchedSpecies((prev) => !prev)}
                  className={`h-9 px-3 rounded-lg text-xs sm:text-sm font-medium flex items-center gap-1.5 transition ${
                    onlyMatchedSpecies
                      ? 'bg-[#FFEDD5] border-2 border-[#35522E] text-[#9A3412] shadow-sm font-semibold'
                      : 'bg-[#FFF9F2] hover:bg-[#FFEDD5]/70 border border-[#35522E]/45 text-[#9A3412]/80'
                  }`}
                  title="Khi bật: trong từng cơ sở chỉ hiển thị các dòng loài thỏa mãn điều kiện lọc hiện tại (không làm mất dữ liệu gốc)"
                >
                  {onlyMatchedSpecies ? <Check className="w-3.5 h-3.5 text-[#35522E]" /> : null}
                  Chỉ hiển thị loài lọc
                </button>
                <button
                  onClick={handleExportFilteredExcel}
                  className="h-9 px-3 rounded-lg border border-forest-300 bg-white hover:bg-forest-50 text-forest-800 text-xs sm:text-sm font-medium flex items-center gap-1.5"
                >
                  <Download className="w-4 h-4" /> Xuất Excel
                </button>
              </>
            )}
            <button
              onClick={() =>
                setAddFacModal({
                  activity_status: 'Đang hoạt động',
                  owner_type: 'Cá nhân',
                  owner_is_manager: true,
                  violation_status: 'Chưa xử phạt',
                  province: 'Hải Phòng'
                })
              }
              className="h-9 px-3 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-xs sm:text-sm font-medium flex items-center gap-1.5"
            >
              <Plus className="w-4 h-4" /> Thêm cơ sở
            </button>
          </div>
        </div>

        {/* 5 Editable Column Templates + Column Reorder Picker */}
        {viewMode === 'table' && (
          <div className="hidden md:flex flex-wrap items-center gap-2 pt-3 border-t border-forest-100">
            <span className="text-xs text-slate-500 mr-1">Mẫu cột (5 mẫu):</span>
            {templates.map((t, idx) => (
              <div key={idx} className="inline-flex items-center">
                {renamingIdx === idx ? (
                  <div className="inline-flex items-center gap-1 bg-forest-50 border border-forest-400 rounded-full pl-2.5 pr-1 py-0.5">
                    <input
                      autoFocus
                      value={renameDraft}
                      onChange={(e) => setRenameDraft(e.target.value)}
                      onKeyDown={(e) => {
                        if (e.key === 'Enter') {
                          const next = templates.map((item, i) => (i === idx ? { ...item, name: renameDraft.trim() || item.name } : item));
                          saveTemplates(next);
                          setRenamingIdx(null);
                        }
                      }}
                      className="w-28 text-xs bg-transparent outline-none"
                    />
                    <button
                      onClick={() => {
                        const next = templates.map((item, i) => (i === idx ? { ...item, name: renameDraft.trim() || item.name } : item));
                        saveTemplates(next);
                        setRenamingIdx(null);
                      }}
                      className="w-6 h-6 rounded-full bg-forest-600 text-white grid place-items-center"
                    >
                      <Check className="w-3.5 h-3.5" />
                    </button>
                  </div>
                ) : (
                  <div
                    className={`inline-flex items-center h-8 rounded-full text-xs font-medium border transition overflow-hidden ${
                      idx === tplIdx
                        ? 'bg-forest-600 text-white border-forest-600'
                        : 'border-forest-300 text-forest-800 hover:bg-forest-50'
                    }`}
                  >
                    <button
                      onClick={() => {
                        setTplIdx(idx);
                        localStorage.setItem('wf_col_tpl', String(idx));
                      }}
                      className="px-3 h-full"
                    >
                      {t.name}
                    </button>
                    {idx === tplIdx && (
                      <button
                        onClick={() => {
                          setRenamingIdx(idx);
                          setRenameDraft(t.name);
                        }}
                        className="pr-2.5 pl-1 h-full hover:bg-forest-700"
                        title="Đổi tên mẫu cột"
                      >
                        <Pencil className="w-3 h-3" />
                      </button>
                    )}
                  </div>
                )}
              </div>
            ))}

            <div className="ml-auto">
              <button
                onClick={() => setShowColPicker(!showColPicker)}
                className={`h-8 px-3 rounded-lg border text-xs font-medium flex items-center gap-1.5 transition ${
                  showColPicker
                    ? 'bg-forest-600 text-white border-forest-600'
                    : 'border-forest-300 text-forest-800 hover:bg-forest-50'
                }`}
              >
                <Columns3 className="w-4 h-4" /> Chọn &amp; xếp vị trí cột ({activeCols.length}/{allCols.length})
              </button>
            </div>
          </div>
        )}

        {/* Horizontal Drag-and-Drop & Left/Right Column Organizer Bar */}
        {viewMode === 'table' && showColPicker && (
          <div className="hidden md:block pt-3 border-t border-forest-200 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="text-xs font-semibold text-forest-900">
                Thứ tự cột đang hiển thị (Kéo thả, bấm ← / →, hoặc sửa số thứ tự nhóm 1–{colGroupMeta.totalGroups} rồi Enter để di chuyển cả nhóm):
              </div>
              <button
                onClick={() => setShowColPicker(false)}
                className="text-xs text-slate-500 hover:text-forest-800 inline-flex items-center gap-1"
              >
                Thu gọn <X className="w-3.5 h-3.5" />
              </button>
            </div>

            {/* Horizontal ordered strip matching exact table order */}
            <div className="flex items-stretch gap-1.5 overflow-x-auto pb-2 scroll-thin">
              {activeCols.map((c, idx) => {
                const groupNum = colGroupMeta.groupNumByKey.get(c.k) ?? idx + 1;
                return (
                <div
                  key={c.k}
                  draggable
                  onDragStart={() => setDragColKey(c.k)}
                  onDragOver={(e) => e.preventDefault()}
                  onDrop={() => {
                    if (dragColKey) reorderColByDrag(dragColKey, c.k);
                    setDragColKey(null);
                  }}
                  onDragEnd={() => setDragColKey(null)}
                  className={`shrink-0 w-36 rounded-lg border p-2 bg-forest-50/70 hover:bg-forest-50 cursor-grab active:cursor-grabbing flex flex-col justify-between gap-1.5 transition ${
                    dragColKey === c.k ? 'border-forest-600 opacity-50' : 'border-forest-200'
                  }`}
                >
                  <div className="flex items-center justify-between gap-1 pb-1 border-b border-forest-200/60">
                    <label
                      className="inline-flex items-center gap-1 text-[10px] font-semibold text-forest-800"
                      title={`Số thứ tự nhóm cột (1–${colGroupMeta.totalGroups}). Sửa số và nhấn Enter hoặc bấm ra ngoài để di chuyển cả nhóm.`}
                      onMouseDown={(e) => e.stopPropagation()}
                      onClick={(e) => e.stopPropagation()}
                    >
                      <span>Nhóm</span>
                      <input
                        key={`${c.k}-g${groupNum}`}
                        type="number"
                        min={1}
                        max={colGroupMeta.totalGroups}
                        defaultValue={groupNum}
                        draggable={false}
                        onMouseDown={(e) => e.stopPropagation()}
                        onKeyDown={(e) => {
                          if (e.key === 'Enter') {
                            const val = Number((e.currentTarget as HTMLInputElement).value);
                            moveGroupToPosition(c.k, val);
                            (e.currentTarget as HTMLInputElement).blur();
                          }
                        }}
                        onBlur={(e) => {
                          const val = Number(e.currentTarget.value);
                          if (Number.isFinite(val) && val !== groupNum) {
                            moveGroupToPosition(c.k, val);
                          } else {
                            e.currentTarget.value = String(groupNum);
                          }
                        }}
                        className="w-10 h-5 px-1 text-center text-[11px] font-bold text-forest-900 bg-white border border-forest-300 rounded focus:border-forest-600 outline-none"
                      />
                    </label>
                    <GripVertical className="w-3.5 h-3.5 text-slate-400 shrink-0" />
                  </div>
                  <div className="min-w-0">
                    {c.g.length > 0 && (
                      <div className="text-[10px] text-forest-700 font-medium truncate" title={c.g.join(' › ')}>
                        {c.g.join(' › ')}
                      </div>
                    )}
                    <div className="text-xs font-semibold text-forest-950 truncate" title={c.l}>
                      {c.l}
                    </div>
                  </div>
                  <div className="flex items-center justify-between gap-1 pt-1 border-t border-forest-200/70">
                    <button
                      type="button"
                      disabled={idx === 0}
                      onClick={() => moveColInCurrentTemplate(c.k, -1)}
                      className="h-6 px-1.5 rounded border border-slate-200 bg-white hover:bg-forest-100 text-slate-700 disabled:opacity-30"
                      title="Dịch sang trái"
                    >
                      <ArrowLeft className="w-3 h-3" />
                    </button>
                    {c.k !== 'facility_name' ? (
                      <button
                        type="button"
                        onClick={() => toggleColInCurrentTemplate(c.k)}
                        className="h-6 px-1.5 rounded text-red-600 hover:bg-red-50 text-[10px] font-medium"
                        title="Ẩn cột này"
                      >
                        Ẩn
                      </button>
                    ) : (
                      <span className="text-[10px] text-slate-400">Cố định</span>
                    )}
                    <button
                      type="button"
                      disabled={idx === activeCols.length - 1}
                      onClick={() => moveColInCurrentTemplate(c.k, 1)}
                      className="h-6 px-1.5 rounded border border-slate-200 bg-white hover:bg-forest-100 text-slate-700 disabled:opacity-30"
                      title="Dịch sang phải"
                    >
                      <ArrowRight className="w-3 h-3" />
                    </button>
                  </div>
                </div>
                );
              })}
            </div>

            {/* Hidden columns quick-add strip with direct inline filtering (no dropdown, display-only) */}
            {(() => {
              const activeKeySet = new Set(activeCols.map((x) => x.k));
              const hiddenCols = allCols.filter((x) => !activeKeySet.has(x.k));
              if (!hiddenCols.length) return null;
              const qNorm = normViText(hiddenColQuery);
              const matchedHiddenCols = qNorm
                ? hiddenCols.filter((c) => normViText(`${c.l} ${c.g.join(' ')} ${c.k}`).includes(qNorm))
                : hiddenCols;
              return (
                <div className="pt-2 border-t border-forest-100 space-y-2">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div className="text-[11px] font-semibold text-slate-600">
                      Các cột đang ẩn ({qNorm ? `${matchedHiddenCols.length}/${hiddenCols.length}` : hiddenCols.length} cột — bấm để thêm lại vào bảng):
                    </div>
                  </div>

                  {/* Direct inline filter input (supports Vietnamese with/without diacritics, no dropdown) */}
                  <div className="relative max-w-md">
                    <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                    <input
                      type="text"
                      value={hiddenColQuery}
                      onChange={(e) => setHiddenColQuery(e.target.value)}
                      placeholder="Tìm lọc cột đang ẩn (có dấu hoặc không dấu, VD: giay phep, cccd, toa do...)"
                      className="w-full h-8 pl-8 pr-7 rounded-lg border border-forest-300 bg-white text-xs text-slate-800 focus:outline-none focus:ring-2 focus:ring-forest-400"
                    />
                    {hiddenColQuery && (
                      <button
                        type="button"
                        onClick={() => setHiddenColQuery('')}
                        className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700"
                        title="Xóa từ khóa tìm kiếm"
                      >
                        <X className="w-3.5 h-3.5" />
                      </button>
                    )}
                  </div>

                  <div className="flex flex-wrap gap-1.5 max-h-36 overflow-y-auto scroll-thin">
                    {(() => {
                      // Đếm số lần xuất hiện cùng (nhóm, nhãn) để phân biệt rõ bằng [key] nếu có 2 cột thực sự khác nhau trùng tên
                      const labelCounts = new Map<string, number>();
                      for (const c of matchedHiddenCols) {
                        const sig = `${c.g.join('›')}|${c.l.trim().toLowerCase()}`;
                        labelCounts.set(sig, (labelCounts.get(sig) || 0) + 1);
                      }
                      return matchedHiddenCols.map((c) => {
                        const sig = `${c.g.join('›')}|${c.l.trim().toLowerCase()}`;
                        const isDupLabel = (labelCounts.get(sig) || 0) > 1;
                        return (
                          <button
                            key={c.k}
                            type="button"
                            onClick={() => toggleColInCurrentTemplate(c.k)}
                            className="px-2.5 py-1 rounded-full border border-dashed border-forest-300 bg-white hover:bg-forest-50 text-[11px] text-forest-800 inline-flex items-center gap-1"
                            title={`Mã cột: ${c.k} — Bấm để thêm cột này vào bảng`}
                          >
                            <Plus className="w-3 h-3 text-forest-600" />
                            {c.g.length > 0 && <span className="text-slate-400">{c.g.join(' › ')} ·</span>}
                            <span>{c.l}</span>
                            {isDupLabel && (
                              <span className="text-[10px] font-mono text-slate-400">({c.k})</span>
                            )}
                          </button>
                        );
                      });
                    })()}
                    {matchedHiddenCols.length === 0 && qNorm && (
                      <span className="text-[11px] text-slate-400 italic">
                        Không có cột đang ẩn nào khớp từ khóa &ldquo;{hiddenColQuery}&rdquo;.
                      </span>
                    )}
                  </div>
                </div>
              );
            })()}
          </div>
        )}
      </div>

      {/* Table View (with STT + sticky 3-tier header + rowSpan vertical merging across multi-species facilities!) */}
      {viewMode === 'table' ? (
        <>
          <div className="hidden md:block bg-white rounded-xl border border-forest-200 overflow-auto max-h-[calc(100vh-230px)] scroll-thin relative">
            <table className="min-w-full text-sm border-separate border-spacing-0">
              <thead className="sticky top-0 z-20">
                {headerRows.map((r, rIdx) => (
                  <tr key={rIdx}>
                    {rIdx === 0 && (
                      <th
                        rowSpan={headerRows.length}
                        className="sticky left-0 z-30 border-b border-r border-forest-200 bg-forest-100 text-forest-900 px-2.5 py-2 font-semibold whitespace-nowrap text-center align-middle w-12 min-w-[48px]"
                      >
                        STT
                      </th>
                    )}
                    {r.map((cell, cIdx) => (
                      <th
                        key={cIdx}
                        colSpan={cell.colSpan}
                        rowSpan={cell.rowSpan}
                        className={`border-b border-r border-forest-200 bg-forest-100 text-forest-900 px-3 py-2 font-semibold whitespace-nowrap text-center align-middle ${
                          cell.isSticky ? 'sticky left-12 z-30 bg-forest-100 shadow-[2px_0_4px_-2px_rgba(0,0,0,0.12)]' : ''
                        }`}
                      >
                        {cell.label}
                      </th>
                    ))}
                  </tr>
                ))}
              </thead>
              <tbody>
                {filtered.map((f, fIdx) => {
                  const visibleSp = getVisibleSpeciesRows(f);
                  const isSpeciesFiltered = onlyMatchedSpecies && visibleSp.length < f.species_rows.length;
                  const spRows = hasSpeciesCol && visibleSp.length > 0 ? visibleSp : [null];
                  return spRows.map((spRow, rowIdx) => (
                    <tr key={`${f.id}-${spRow?.inv_id || 'empty'}-${rowIdx}`} className="hover:bg-forest-50/60">
                      {rowIdx === 0 && (
                        <td
                          rowSpan={spRows.length}
                          className="sticky left-0 z-10 bg-white border-b border-r border-forest-100 px-2.5 py-2 text-center align-middle font-semibold text-slate-600 w-12 min-w-[48px]"
                        >
                          {fIdx + 1}
                        </td>
                      )}
                      {displayedCols.map((c) => {
                        if (c.scope === 'facility') {
                          if (rowIdx > 0) return null; // merged vertically via rowSpan!
                          const val = (f as any)[c.k];
                          return (
                            <td
                              key={c.k}
                              rowSpan={spRows.length}
                              className={`border-b border-r border-forest-100 px-3 py-2 align-middle whitespace-nowrap ${
                                c.k === 'total_animals' ? 'text-right font-semibold' : ''
                              } ${c.k === 'facility_name' ? 'sticky left-12 z-10 bg-white shadow-[2px_0_4px_-2px_rgba(0,0,0,0.08)]' : ''}`}
                            >
                              {c.k === 'facility_name' ? (
                                <div>
                                  <button onClick={() => setSelectedId(f.id)} className="font-medium text-forest-700 hover:underline text-left">
                                    {f.facility_name}
                                  </button>
                                  {isSpeciesFiltered && (
                                    <div className="text-[10px] text-amber-700 font-medium">
                                      Đang lọc {visibleSp.length}/{f.species_rows.length} loài
                                    </div>
                                  )}
                                </div>
                              ) : ['activity_status', 'code_status_label', 'cites_code_status', 'violation_status'].includes(c.k) ? (
                                val ? <StatusBadge value={String(val)} /> : <span className="text-slate-400">—</span>
                              ) : c.isDate ? (
                                formatDateVN(val) || <span className="text-slate-400">—</span>
                              ) : (
                                val || <span className="text-slate-400">—</span>
                              )}
                            </td>
                          );
                        }

                        // Species-level cell
                        const spVal = spRow ? (spRow as any)[c.k] : null;
                        return (
                          <td
                            key={c.k}
                            className={`border-b border-r border-forest-100 px-3 py-2 whitespace-nowrap ${
                              ['bm_duc', 'bm_cai', 'k_duc', 'k_cai', 'k_cxd', 'species_total'].includes(c.k)
                                ? 'text-center'
                                : ''
                            } ${c.k === 'species_total' ? 'font-bold text-forest-800 bg-forest-50/40' : ''} ${
                              c.k === 'species_scientific_name' ? 'italic text-slate-600' : ''
                            }`}
                          >
                            {spVal !== null && spVal !== undefined && spVal !== '' ? (
                              c.k === 'vn_classification' ? (
                                <span className="px-2 py-0.5 rounded bg-forest-100 text-forest-800 text-xs font-semibold">{spVal}</span>
                              ) : c.k === 'cites_appendix' ? (
                                <span className="px-2 py-0.5 rounded bg-amber-100 text-amber-800 text-xs font-semibold">{spVal}</span>
                              ) : (
                                spVal
                              )
                            ) : (
                              <span className="text-slate-400">—</span>
                            )}
                          </td>
                        );
                      })}

                      {rowIdx === 0 && (
                        <td rowSpan={spRows.length} className="border-b border-r border-forest-100 px-2 py-1.5 whitespace-nowrap text-center align-middle">
                          <button onClick={() => setSelectedId(f.id)} className="w-8 h-8 inline-grid place-items-center rounded-md hover:bg-forest-100 text-forest-700" title="Xem & sửa chi tiết">
                            <Eye className="w-4 h-4" />
                          </button>
                          <button onClick={() => handleSoftDelete(f)} className="w-8 h-8 inline-grid place-items-center rounded-md hover:bg-red-50 text-red-600" title="Xóa mềm">
                            <Trash2 className="w-4 h-4" />
                          </button>
                        </td>
                      )}
                    </tr>
                  ));
                })}
                {filtered.length === 0 && (
                  <tr>
                    <td colSpan={displayedCols.length + 2} className="p-8 text-center text-slate-500">
                      Không có cơ sở nuôi nào khớp thẻ lọc hiện tại.
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>

          {/* Mobile Cards */}
          <div className="md:hidden grid gap-3">
            {filtered.map((f) => (
              <article key={f.id} className="bg-white rounded-xl border border-forest-200 p-3.5 space-y-2">
                <div className="flex items-start justify-between gap-2">
                  <button onClick={() => setSelectedId(f.id)} className="font-semibold text-forest-900 text-left">
                    {f.facility_name}
                  </button>
                  <StatusBadge value={f.activity_status} />
                </div>
                <div className="text-xs text-slate-600 space-y-0.5">
                  <div>Mã số: <b>{f.facility_code || f.code_status_label || '—'}</b> · Chủ: {f.owner_name || '—'}</div>
                  <div>Đơn vị: {f.management_unit} · Tổng: <b>{f.total_animals} cá thể</b></div>
                  {f.species_rows.length > 0 && (
                    <div className="text-forest-800">
                      Loài: {f.species_rows.map((s) => `${s.species_vietnamese_name} (${s.species_total})`).join(', ')}
                    </div>
                  )}
                </div>
                <div className="flex gap-2 pt-1">
                  <button onClick={() => setSelectedId(f.id)} className="flex-1 h-9 rounded-lg bg-forest-600 text-white text-xs font-medium">
                    Xem &amp; chỉnh sửa
                  </button>
                  <button onClick={() => handleSoftDelete(f)} className="w-9 h-9 grid place-items-center rounded-lg border border-red-200 text-red-600">
                    <Trash2 className="w-4 h-4" />
                  </button>
                </div>
              </article>
            ))}
          </div>
        </>
      ) : (
        /* Map View */
        <div className="bg-white rounded-xl border border-forest-200 overflow-hidden">
          <div className="px-4 py-2.5 bg-forest-50 border-b border-forest-200 flex flex-wrap items-center justify-between gap-2 text-xs">
            <span className="font-medium text-forest-900">
              Bản đồ Leaflet · Hiển thị {mapFacilities.length}/{filtered.length} cơ sở có tọa độ hợp lệ
            </span>
            <div className="flex flex-wrap items-center gap-2">
              <button
                onClick={() => {
                  exportStandaloneOfflineMapHTML(
                    mapFacilities.map((f) => ({
                      id: f.id,
                      facility_name: f.facility_name,
                      facility_code: f.facility_code,
                      owner_name: f.owner_name,
                      address_full: f.address_full,
                      management_unit: f.management_unit,
                      activity_status: f.activity_status,
                      code_status: f.code_status,
                      lat: Number(f.lat),
                      lng: Number(f.lng),
                      total_animals: f.total_animals
                    }))
                  );
                  showToast('Đã xuất file Bản đồ HTML độc lập!');
                }}
                className="h-8 px-2.5 rounded-lg bg-forest-600 hover:bg-forest-700 text-white font-medium"
              >
                Xuất bản đồ HTML độc lập
              </button>
              <button
                onClick={() => {
                  exportFacilitiesKML(
                    mapFacilities.map((f) => ({
                      id: f.id,
                      facility_name: f.facility_name,
                      facility_code: f.facility_code,
                      owner_name: f.owner_name,
                      address_full: f.address_full,
                      management_unit: f.management_unit,
                      activity_status: f.activity_status,
                      code_status: f.code_status,
                      lat: Number(f.lat),
                      lng: Number(f.lng),
                      total_animals: f.total_animals
                    }))
                  );
                  showToast('Đã xuất file KML cho Google Earth!');
                }}
                className="h-8 px-2.5 rounded-lg border border-forest-300 bg-white hover:bg-forest-50 text-forest-800 font-medium"
              >
                Xuất KML (Google Earth)
              </button>
              <button
                onClick={() => setCoordAuditOpen(true)}
                className={`h-8 px-2.5 rounded-lg border font-medium ${
                  coordIssues.length > 0 ? 'border-amber-300 bg-amber-50 text-amber-900' : 'border-slate-300 bg-white text-slate-600'
                }`}
              >
                Báo cáo tọa độ thiếu/sai ({coordIssues.length})
              </button>
            </div>
          </div>
          <div className="h-[480px] w-full relative">
            <MapContainer center={mapCenter} zoom={11} className="h-full w-full">
              <TileLayer attribution='&copy; OpenStreetMap' url="https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png" />
              <FitBoundsToMarkers points={mapFacilities.map((f) => [Number(f.lat), Number(f.lng)])} />
              {mapFacilities.map((f) => (
                <Marker key={f.id} position={[Number(f.lat), Number(f.lng)]} icon={createPinIcon(f.activity_status, f.code_status)}>
                  <Popup>
                    <div className="space-y-1.5 text-xs min-w-[210px]">
                      <div className="font-semibold text-forest-900 text-sm">{f.facility_name}</div>
                      <div>Mã số: <b>{f.facility_code || 'Chưa cấp mã'}</b></div>
                      <div>Chủ cơ sở: {f.owner_name || '—'}</div>
                      <div>Tổng đàn: <b>{f.total_animals} cá thể</b></div>
                      <div className="pt-1 flex gap-1.5">
                        <button onClick={() => setSelectedId(f.id)} className="flex-1 py-1.5 px-2.5 rounded bg-forest-600 text-white font-medium">
                          Mở hồ sơ
                        </button>
                        <a href={`https://www.google.com/maps/dir/?api=1&destination=${f.lat},${f.lng}`} target="_blank" rel="noopener noreferrer" className="py-1.5 px-2.5 rounded border border-forest-300 text-forest-800 font-medium">
                          Chỉ đường
                        </a>
                      </div>
                    </div>
                  </Popup>
                </Marker>
              ))}
            </MapContainer>
          </div>
        </div>
      )}

      {/* Coordinate Audit Modal */}
      {coordAuditOpen && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center">
          <div className="w-full max-w-2xl bg-white rounded-xl shadow-xl border border-forest-200 overflow-hidden">
            <div className="px-4 py-3 bg-amber-50 border-b border-amber-200 flex items-center justify-between">
              <h3 className="font-semibold text-amber-950 text-sm">Báo cáo cơ sở thiếu / sai định dạng tọa độ ({coordIssues.length})</h3>
              <button onClick={() => setCoordAuditOpen(false)}><X className="w-5 h-5 text-amber-800" /></button>
            </div>
            <div className="p-4 max-h-[65vh] overflow-y-auto">
              {coordIssues.length === 0 ? (
                <div className="p-6 text-center text-sm text-forest-700">Tất cả cơ sở đều có tọa độ hợp lệ!</div>
              ) : (
                <table className="min-w-full text-xs">
                  <thead>
                    <tr className="bg-forest-50 border-b border-forest-200 text-forest-900">
                      <th className="px-3 py-2 font-semibold">Tên cơ sở</th>
                      <th className="px-3 py-2 font-semibold">Đơn vị quản lý</th>
                      <th className="px-3 py-2 font-semibold">Lỗi tọa độ</th>
                      <th className="px-3 py-2 font-semibold">Sửa</th>
                    </tr>
                  </thead>
                  <tbody>
                    {coordIssues.map((item) => (
                      <tr key={item.facility.id} className="border-b border-forest-100">
                        <td className="px-3 py-2 font-medium text-forest-900">{item.facility.facility_name}</td>
                        <td className="px-3 py-2 text-slate-600">{item.facility.management_unit}</td>
                        <td className="px-3 py-2 text-red-700 font-medium">{item.issue}</td>
                        <td className="px-3 py-2 text-center">
                          <button onClick={() => { setCoordAuditOpen(false); setSelectedId(item.facility.id); }} className="h-7 px-2.5 rounded bg-forest-600 text-white font-medium">
                            Mở hồ sơ
                          </button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              )}
            </div>
            <div className="p-3 bg-forest-50 border-t border-forest-200 flex justify-end">
              <button onClick={() => setCoordAuditOpen(false)} className="h-9 px-4 rounded-lg bg-forest-600 text-white text-xs font-medium">Đóng</button>
            </div>
          </div>
        </div>
      )}

      {/* Quick Add New Facility Modal */}
      {addFacModal && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center">
          <form
            onSubmit={async (e) => {
              e.preventDefault();
              if (!addFacModal.facility_name?.trim()) return;
              const rec: Facility = {
                ...createBaseMeta(),
                facility_code: addFacModal.facility_code?.trim() || '',
                code_status: addFacModal.facility_code?.trim() ? 'Hiện hành' : '',
                code_issue_date: '',
                facility_name: addFacModal.facility_name.trim(),
                activity_status: addFacModal.activity_status || 'Đang hoạt động',
                owner_name: addFacModal.owner_name?.trim() || '',
                owner_type: 'Cá nhân',
                owner_phone: addFacModal.owner_phone?.trim() || '',
                owner_cccd: '',
                owner_is_manager: false,
                manager_name: '',
                commune: addFacModal.commune?.trim() || '',
                village: addFacModal.village?.trim() || '',
                province: addFacModal.province?.trim() || '',
                address_full: addFacModal.address_full?.trim() || '',
                lat: null,
                lng: null,
                management_unit: addFacModal.management_unit || '',
                violation_status: 'Chưa xử phạt',
                note: ''
              };
              const dupHits = findDuplicateFacilities(rec, raw.facilities);
              if (dupHits.length > 0) {
                setManualDupPrompt({ pendingRec: rec, hits: dupHits });
                return;
              }
              await db.facilities.put(rec);
              await logAudit('CREATE_FACILITY', 'facilities', rec.id, `Thêm mới cơ sở ${rec.facility_name}`);
              await runDataAudit();
              setAddFacModal(null);
              setSelectedId(rec.id);
              showToast(`Đã tạo cơ sở "${rec.facility_name}". Bạn có thể bổ sung đầy đủ thông tin chi tiết ngay!`);
            }}
            className="w-full max-w-md bg-white rounded-xl shadow-xl border border-forest-200 overflow-hidden"
          >
            <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
              <h3 className="font-semibold text-forest-900 text-sm">Thêm mới cơ sở nuôi</h3>
              <button type="button" onClick={() => setAddFacModal(null)}><X className="w-5 h-5 text-slate-500" /></button>
            </div>
            <div className="p-4 space-y-3 text-xs">
              <div>
                <label className="block text-slate-600 font-medium mb-1">Tên cơ sở nuôi *</label>
                <input required value={addFacModal.facility_name || ''} onChange={(e) => setAddFacModal({ ...addFacModal, facility_name: e.target.value })} placeholder="Nhập tên cơ sở nuôi..." className="w-full h-9 rounded-lg border border-slate-300 px-2.5" />
              </div>
              <div>
                <label className="block text-slate-600 font-medium mb-1">Mã cơ sở (nếu đã cấp)</label>
                <input value={addFacModal.facility_code || ''} onChange={(e) => setAddFacModal({ ...addFacModal, facility_code: e.target.value })} placeholder="Để trống nếu chưa cấp" className="w-full h-9 rounded-lg border border-slate-300 px-2.5" />
              </div>
              <div>
                <label className="block text-slate-600 font-medium mb-1">Họ tên Chủ sở hữu</label>
                <input value={addFacModal.owner_name || ''} onChange={(e) => setAddFacModal({ ...addFacModal, owner_name: e.target.value })} placeholder="Nhập họ tên chủ sở hữu..." className="w-full h-9 rounded-lg border border-slate-300 px-2.5" />
              </div>
              <div>
                <label className="block text-slate-600 font-medium mb-1">Tỉnh / Thành phố (gợi ý từ Cây Địa danh)</label>
                <SmartAutocomplete
                  value={addFacModal.province || ''}
                  onChange={(val) =>
                    setAddFacModal({
                      ...addFacModal,
                      province: val
                    })
                  }
                  options={[
                    ...new Set(
                      raw.locations.map((l) => l.province?.trim()).filter(Boolean) as string[]
                    )
                  ].sort((a, b) => a.localeCompare(b, 'vi'))}
                  placeholder="Gõ để chọn Tỉnh / Thành phố..."
                  clearable
                />
              </div>
              <div>
                <label className="block text-slate-600 font-medium mb-1">Xã / Phường (gợi ý từ Cây Địa danh)</label>
                <SmartAutocomplete
                  value={addFacModal.commune || ''}
                  onChange={(val) => {
                    const matchedUnit = raw.units.find((u) =>
                      (u.area || '')
                        .split(/[,;\n]+/)
                        .map((x) => x.trim().toLowerCase())
                        .includes(val.trim().toLowerCase())
                    );
                    const matchedLoc = !addFacModal.province?.trim()
                      ? raw.locations.find(
                          (l) => l.commune?.trim().toLowerCase() === val.trim().toLowerCase() && l.province?.trim()
                        )
                      : undefined;
                    setAddFacModal({
                      ...addFacModal,
                      commune: val,
                      province: matchedLoc?.province?.trim() || addFacModal.province || '',
                      management_unit: matchedUnit ? matchedUnit.name : addFacModal.management_unit
                    });
                  }}
                  options={(() => {
                    const provNorm = (addFacModal.province || '').trim().toLowerCase();
                    const scoped = provNorm
                      ? raw.locations.filter((l) => (l.province || '').trim().toLowerCase() === provNorm)
                      : raw.locations;
                    const source = scoped.length > 0 ? scoped : raw.locations;
                    return [...new Set(source.map((l) => l.commune?.trim()).filter(Boolean) as string[])].sort((a, b) =>
                      a.localeCompare(b, 'vi')
                    );
                  })()}
                  placeholder="Gõ để chọn Xã / Phường..."
                  clearable
                />
              </div>
              <div>
                <label className="block text-slate-600 font-medium mb-1">Địa chỉ chi tiết của cơ sở (để trống nếu chưa nhập)</label>
                <input value={addFacModal.address_full || ''} onChange={(e) => setAddFacModal({ ...addFacModal, address_full: e.target.value })} placeholder="Số nhà, đường, ngõ ..." className="w-full h-9 rounded-lg border border-slate-300 px-2.5" />
              </div>
            </div>
            <div className="p-3 bg-forest-50 border-t border-forest-200 flex justify-end gap-2">
              <button type="button" onClick={() => setAddFacModal(null)} className="h-9 px-3 rounded-lg border border-slate-300 bg-white text-xs">Hủy</button>
              <button type="submit" className="h-9 px-4 rounded-lg bg-forest-600 text-white text-xs font-medium">Tạo &amp; Mở chi tiết</button>
            </div>
          </form>
        </div>
      )}
      {manualDupPrompt && (
        <div className="fixed inset-0 z-[9500] bg-black/55 p-3 grid place-items-center">
          <div className="w-full max-w-lg bg-white rounded-xl shadow-2xl border-2 border-amber-400 overflow-hidden">
            <div className="px-4 py-3 bg-amber-50 border-b border-amber-200 flex items-center justify-between">
              <h3 className="font-semibold text-amber-950 text-sm">
                Phát hiện cơ sở trùng thông tin đã có ({manualDupPrompt.hits.length})
              </h3>
              <button
                type="button"
                onClick={() => setManualDupPrompt(null)}
                className="text-slate-500 hover:text-slate-700"
              >
                <X className="w-5 h-5" />
              </button>
            </div>
            <div className="p-4 space-y-3 text-xs text-slate-700 max-h-[65vh] overflow-y-auto">
              <p className="font-medium text-slate-900">
                Cơ sở mới <b>&ldquo;{manualDupPrompt.pendingRec.facility_name}&rdquo;</b> trùng thông tin với cơ sở đang hoạt động sau:
              </p>
              <div className="space-y-2">
                {manualDupPrompt.hits.slice(0, 5).map((hit) => (
                  <div key={hit.existing.id} className="p-2.5 rounded-lg border border-amber-200 bg-amber-50/50 space-y-1">
                    <div className="font-semibold text-forest-900">
                      {hit.existing.facility_name}
                      {hit.existing.facility_code ? ` · Mã: ${hit.existing.facility_code}` : ''}
                    </div>
                    <div className="text-[11px] text-slate-600">
                      Chủ cơ sở: <b>{hit.existing.owner_name || '—'}</b> · Địa bàn:{' '}
                      {[hit.existing.village, hit.existing.commune, hit.existing.province].filter(Boolean).join(', ') || '—'}
                    </div>
                    <div className="flex flex-wrap gap-1 pt-0.5">
                      {hit.reasons.map((r, i) => (
                        <span key={i} className="px-2 py-0.5 rounded bg-amber-200/80 text-amber-950 text-[10px] font-semibold">
                          Trùng {r.label}: {r.value}
                        </span>
                      ))}
                    </div>
                    <div className="pt-1">
                      <button
                        type="button"
                        onClick={async () => {
                          const target = hit.existing;
                          const inc = manualDupPrompt.pendingRec;
                          const patch: Partial<Facility> = {
                            updated_at: new Date().toISOString(),
                            version: (target.version || 1) + 1,
                            sync_status: 'pending'
                          };
                          if (!target.facility_code && inc.facility_code) {
                            patch.facility_code = inc.facility_code;
                            patch.code_status = 'Hiện hành';
                          }
                          if (!target.owner_name && inc.owner_name) patch.owner_name = inc.owner_name;
                          if (!target.owner_phone && inc.owner_phone) patch.owner_phone = inc.owner_phone;
                          if (!target.province && inc.province) patch.province = inc.province;
                          if (!target.commune && inc.commune) patch.commune = inc.commune;
                          if (!target.village && inc.village) patch.village = inc.village;
                          if (!target.address_full && inc.address_full) patch.address_full = inc.address_full;
                          if (!target.management_unit && inc.management_unit) patch.management_unit = inc.management_unit;
                          await db.facilities.update(target.id, patch);
                          await logAudit('MERGE_FACILITY_MANUAL', 'facilities', target.id, `Gộp thông tin thêm mới vào cơ sở đã có "${target.facility_name}"`);
                          await runDataAudit();
                          setManualDupPrompt(null);
                          setAddFacModal(null);
                          setSelectedId(target.id);
                          showToast(`Đã gộp & mở cơ sở đã có "${target.facility_name}"!`);
                        }}
                        className="h-8 px-3 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-xs font-semibold"
                      >
                        Gộp vào cơ sở này
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            </div>
            <div className="px-4 py-3 bg-slate-50 border-t border-slate-200 flex flex-wrap justify-end gap-2">
              <button
                type="button"
                onClick={() => setManualDupPrompt(null)}
                className="h-9 px-3 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-xs font-medium text-slate-700"
              >
                Hủy để sửa lại
              </button>
              <button
                type="button"
                onClick={async () => {
                  const rec = manualDupPrompt.pendingRec;
                  await db.facilities.put(rec);
                  await logAudit('CREATE_FACILITY', 'facilities', rec.id, `Thêm mới cơ sở ${rec.facility_name} (xác nhận tách riêng)`);
                  await runDataAudit();
                  setManualDupPrompt(null);
                  setAddFacModal(null);
                  setSelectedId(rec.id);
                  showToast(`Đã tạo cơ sở mới "${rec.facility_name}"!`);
                }}
                className="h-9 px-3.5 rounded-lg bg-amber-600 hover:bg-amber-700 text-white text-xs font-semibold"
              >
                Vẫn thêm mới thành cơ sở riêng
              </button>
            </div>
          </div>
        </div>
      )}

      <ConfirmActionModal state={confirmAction} onCancel={() => setConfirmAction(null)} />
    </div>
  );
};
