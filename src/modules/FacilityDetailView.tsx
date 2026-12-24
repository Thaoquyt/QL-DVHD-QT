import React, { useEffect, useState } from 'react';
import {
  ArrowLeft,
  Save,
  Trash2,
  LocateFixed,
  Navigation,
  Globe,
  PawPrint,
  Gavel,
  History,
  KeyRound,
  FileCheck,
  Camera,
  Eye,
  Pencil,
  Plus,
  ExternalLink,
  Upload,
  FileText,
  Image as ImageIcon,
  ArrowRightLeft,
  X
} from 'lucide-react';
import {
  db,
  createBaseMeta,
  computeInventoryTotal,
  logAudit,
  type Facility,
  type Species,
  type Inventory,
  type ViolationRecord,
  type FacilityOwnerHistory,
  type FacilityCodeHistory,
  type DocumentLink,
  type TransactionRecord,
  type FieldRegistryRecord,
  type ManagementUnitRecord,
  type BreedingPurposeRecord,
  type LocationRecord
} from '../db/database';
import { runDataAudit } from '../db/seed';
import {
  buildFacilityLocalRelPath,
  buildFolderMetaForAttachment,
  ensureDocumentBranchOnDrive,
  ensureQlDvhdTree
} from '../engines/driveSyncEngine';
import {
  ensureDirectoryBranchOnLocalMirror,
  getSavedWindowsMirrorHandle,
  moveLocalFacilityFolder,
  queueBinaryAttachment,
  resolveAttachmentForViewing
} from '../engines/localMirrorEngine';
import { getSessionDriveToken, getStoredDriveFolderId, isWindowsDesktop } from '../utils/offlineGuard';
import { formatDateVN } from '../utils/formatters';
import { DateInputVN } from '../components/DateInputVN';
import { SmartAutocomplete } from '../components/AutocompleteInput';
import { useCoreData } from '../hooks/useCoreData';
import { StatusBadge } from '../types/navigation';

interface Props {
  facility: Facility;
  speciesList: Species[];
  inventories: Inventory[];
  violations: ViolationRecord[];
  ownerHistory: FacilityOwnerHistory[];
  codeHistory: FacilityCodeHistory[];
  documents: DocumentLink[];
  transactions: TransactionRecord[];
  customFacFields: FieldRegistryRecord[];
  docCategories: string[];
  units: ManagementUnitRecord[];
  purposes: BreedingPurposeRecord[];
  locations?: LocationRecord[];
  onBack: () => void;
  onSoftDelete: (fac: Facility) => Promise<void>;
  onDirtyChange?: (dirty: boolean) => void;
  registerSaveHandler?: (fn: (() => Promise<void>) | null) => void;
  showToast: (msg: string) => void;
}

export const FacilityDetailView: React.FC<Props> = ({
  facility,
  speciesList,
  inventories,
  violations,
  ownerHistory,
  codeHistory,
  documents,
  transactions,
  customFacFields,
  docCategories,
  units,
  purposes,
  locations = [],
  onBack,
  onSoftDelete,
  onDirtyChange,
  registerSaveHandler,
  showToast
}) => {
  const core = useCoreData();
  const [form, setForm] = useState<Facility>(facility);
  const [dirty, setDirty] = useState(false);
  const [leaveModalOpen, setLeaveModalOpen] = useState(false);
  const [newSpSearch, setNewSpSearch] = useState('');
  const [editSpOtherInput, setEditSpOtherInput] = useState('');
  const [editSpOldSciInput, setEditSpOldSciInput] = useState('');

  // Location suggestions from 3-level Location Tree — STRICTLY separated per panel!
  const provinceOpts = [...new Set(locations.map((l) => l.province).filter(Boolean))].sort();
  const communeOpts = [
    ...new Set(
      locations
        .filter((l) => !form.province || l.province === form.province)
        .map((l) => l.commune)
        .filter(Boolean)
    )
  ].sort();
  const facilityVillageOpts = [
    ...new Set(
      locations
        .filter((l) => (!form.province || l.province === form.province) && (!form.commune || l.commune === form.commune))
        .map((l) => l.village)
        .filter(Boolean)
    )
  ].sort();

  const ownerCommuneOpts = [
    ...new Set(
      locations
        .filter((l) => !form.owner_province || l.province === form.owner_province)
        .map((l) => l.commune)
        .filter(Boolean)
    )
  ].sort();
  const ownerVillageOpts = [
    ...new Set(
      locations
        .filter(
          (l) =>
            (!form.owner_province || l.province === form.owner_province) &&
            (!form.owner_commune || l.commune === form.owner_commune)
        )
        .map((l) => l.village)
        .filter(Boolean)
    )
  ].sort();

  const managerCommuneOpts = [
    ...new Set(
      locations
        .filter((l) => !form.manager_province || l.province === form.manager_province)
        .map((l) => l.commune)
        .filter(Boolean)
    )
  ].sort();
  const managerVillageOpts = [
    ...new Set(
      locations
        .filter(
          (l) =>
            (!form.manager_province || l.province === form.manager_province) &&
            (!form.manager_commune || l.commune === form.manager_commune)
        )
        .map((l) => l.village)
        .filter(Boolean)
    )
  ].sort();

  // Auto-suggest Management Unit based on facility commune matching units.area
  const suggestedUnit = form.commune
    ? units.find((u) =>
        (u.area || '')
          .split(/[,;\n]+/)
          .map((x) => x.trim().toLowerCase())
          .some((x) => x && x === form.commune?.trim().toLowerCase())
      )
    : undefined;

  // Sync form when switching facility
  useEffect(() => {
    setForm(facility);
    setDirty(false);
  }, [facility.id]);

  // Bubble dirty state up to App for unsaved-changes guard
  useEffect(() => {
    onDirtyChange?.(dirty);
    return () => {
      onDirtyChange?.(false);
    };
  }, [dirty, onDirtyChange]);

  // Modals
  const [switchOwnerModal, setSwitchOwnerModal] = useState<{
    from_period: string;
    to_period: string;
    note: string;
  } | null>(null);

  const [archiveCodeModal, setArchiveCodeModal] = useState<{
    code_type: 'Mã số nuôi trồng' | 'Mã CITES BTĐDSH';
    code_number: string;
    event_type: 'Đã thay thế' | 'Đã thu hồi';
    event_date: string;
    document_ref: string;
    note: string;
  } | null>(null);

  const [editingCodeHist, setEditingCodeHist] = useState<Partial<FacilityCodeHistory> | null>(null);
  const [editingOwnerHist, setEditingOwnerHist] = useState<Partial<FacilityOwnerHistory> | null>(null);
  const [editingViolation, setEditingViolation] = useState<Partial<ViolationRecord> | null>(null);
  const [editingSpecies, setEditingSpecies] = useState<Species | null>(null);
  const [addingSpeciesModal, setAddingSpeciesModal] = useState(false);
  const [newSpId, setNewSpId] = useState('');
  const [newSpPurpose, setNewSpPurpose] = useState('T');

  const [legalDocModal, setLegalDocModal] = useState<Partial<DocumentLink> & { pendingFile?: File } | null>(null);
  const [photoModal, setPhotoModal] = useState<Partial<DocumentLink> & { pendingFile?: File } | null>(null);

  // Unified Document / Attachment Viewer & Uploader Modal
  const [attachmentViewer, setAttachmentViewer] = useState<{
    key: string;
    title: string;
    subtitle: string;
    driveUrl: string;
    driveFolderUrl?: string;
    driveFileId?: string;
    localRelPath?: string;
    fileName: string;
    mimeType?: string;
    previewDataUrl?: string;
    thumbnailDataUrl?: string;
    resolvedUrl?: string | null;
    resolvedPageUrls?: string[];
    resolvedTotalPages?: number;
    resolvedSource?: string;
    pendingFile?: File;
    canSaveToFacility?: boolean;
  } | null>(null);

  const updateField = <K extends keyof Facility>(k: K, val: Facility[K]) => {
    setForm((prev) => ({ ...prev, [k]: val }));
    setDirty(true);
  };

  // Checkbox: "Chủ sở hữu quản lý trực tiếp" (copies/clears ALL owner fields including Tỉnh/TP)
  const handleToggleOwnerIsManager = (checked: boolean) => {
    if (checked) {
      setForm((prev) => ({
        ...prev,
        owner_is_manager: true,
        manager_name: prev.owner_name || '',
        manager_phone: prev.owner_phone || '',
        manager_cccd: prev.owner_cccd || '',
        manager_cccd_issue_date: prev.owner_cccd_issue_date || '',
        manager_province: prev.owner_province || '',
        manager_commune: prev.owner_commune || '',
        manager_village: prev.owner_village || '',
        manager_address_detail: prev.owner_address_detail || ''
      }));
    } else {
      setForm((prev) => ({
        ...prev,
        owner_is_manager: false,
        manager_name: '',
        manager_phone: '',
        manager_cccd: '',
        manager_cccd_issue_date: '',
        manager_province: '',
        manager_commune: '',
        manager_village: '',
        manager_address_detail: ''
      }));
    }
    setDirty(true);
  };

  const handleSaveAllChanges = async () => {
    if (!form.facility_name?.trim()) {
      showToast('Tên cơ sở không được để trống!');
      return;
    }
    const folderMetaChanged =
      (form.management_unit || '').trim() !== (facility.management_unit || '').trim() ||
      (form.facility_name || '').trim() !== (facility.facility_name || '').trim() ||
      (form.owner_name || '').trim() !== (facility.owner_name || '').trim();

    const oldLocalFolderRel =
      facility.local_folder_rel_path ||
      buildFacilityLocalRelPath(
        facility.management_unit || 'Chưa phân đơn vị',
        facility.facility_name,
        facility.owner_name,
        facilitySpeciesNames
      );
    const nextLocalFolderRel = buildFacilityLocalRelPath(
      form.management_unit || 'Chưa phân đơn vị',
      form.facility_name,
      form.owner_name,
      facilitySpeciesNames
    );

    // If Windows local mirror is connected and folder changed, move locally immediately too!
    if (folderMetaChanged && isWindowsDesktop()) {
      const win = await getSavedWindowsMirrorHandle();
      if (win.handle && win.permissionState === 'granted') {
        await moveLocalFacilityFolder(win.handle, oldLocalFolderRel, nextLocalFolderRel);
      }
    }

    // Keep address_full strictly as user-entered (NEVER auto-fill or overwrite from other fields)
    const updated: Facility = {
      ...form,
      address_full: form.address_full || '',
      drive_folder_dirty: folderMetaChanged ? true : form.drive_folder_dirty,
      previous_local_folder_rel_path: folderMetaChanged
        ? facility.previous_local_folder_rel_path || oldLocalFolderRel
        : form.previous_local_folder_rel_path,
      local_folder_rel_path: nextLocalFolderRel,
      updated_at: new Date().toISOString(),
      version: (facility.version || 1) + 1,
      sync_status: 'pending'
    };
    await db.facilities.put(updated);
    await logAudit('UPDATE_FACILITY', 'facilities', updated.id, `Cập nhật chi tiết hồ sơ ${updated.facility_name}`);
    await runDataAudit();
    setDirty(false);
    showToast(
      folderMetaChanged
        ? `Đã lưu hồ sơ "${updated.facility_name}" (thư mục Drive/Windows sẽ tự động đổi tên & di chuyển khi đồng bộ)!`
        : `Đã lưu toàn bộ thay đổi hồ sơ "${updated.facility_name}"!`
    );
  };

  const handleCaptureGPS = () => {
    if (!navigator.geolocation) {
      showToast('Thiết bị không hỗ trợ GPS');
      return;
    }
    if (form.lat !== null && form.lat !== undefined && form.lng !== null && form.lng !== undefined) {
      if (
        !window.confirm(
          `Cơ sở hiện đã có tọa độ GPS (${form.lat}, ${form.lng}). Bạn có muốn ghi đè bằng tọa độ GPS mới không?`
        )
      ) {
        return;
      }
    }
    navigator.geolocation.getCurrentPosition(
      (pos) => {
        const lat = Number(pos.coords.latitude.toFixed(5));
        const lng = Number(pos.coords.longitude.toFixed(5));
        setForm((prev) => ({ ...prev, lat, lng }));
        setDirty(true);
        showToast(`Đã lấy tọa độ GPS: ${lat}, ${lng}. Nhấn "Lưu thay đổi" để ghi nhận.`);
      },
      () => showToast('Không lấy được GPS. Hãy cấp quyền truy cập vị trí.')
    );
  };

  // Register save handler with App for Save-and-Exit navigation prompt
  useEffect(() => {
    registerSaveHandler?.(handleSaveAllChanges);
    return () => registerSaveHandler?.(null);
  });

  const facilitySpeciesNames = inventories
    .map((inv) => speciesList.find((s) => s.id === inv.species_id)?.vietnamese_name || '')
    .filter(Boolean);

  const openFacilityAttachment = async (attachKey: string, title: string) => {
    const existing = form.attachments?.[attachKey];
    const folderMeta = buildFolderMetaForAttachment({
      managementUnit: form.management_unit,
      facilityName: form.facility_name,
      ownerName: form.owner_name,
      speciesNames: facilitySpeciesNames,
      docCategory: attachKey,
      docNumber:
        attachKey === 'owner_cccd'
          ? form.owner_cccd
          : attachKey === 'manager_cccd'
            ? form.manager_cccd
            : attachKey === 'business_reg'
              ? form.business_reg_number
              : attachKey === 'tax_code'
                ? form.owner_tax_code
                : attachKey === 'facility_code'
                  ? form.facility_code
                  : attachKey === 'cites_code'
                    ? form.cites_code
                    : undefined,
      fallbackLabel: title
    });
    const relFolder = `QL_DVHD/HoSo/${folderMeta.management_unit}/${folderMeta.facility_folder}/${folderMeta.doc_category_folder}/${folderMeta.doc_item_folder}`;

    const initialState = {
      key: attachKey,
      title,
      subtitle: relFolder,
      driveUrl: existing?.drive_url || '',
      driveFolderUrl: existing?.drive_folder_url || form.drive_folder_url || '',
      driveFileId: existing?.drive_file_id,
      localRelPath: existing?.local_rel_path,
      fileName: existing?.file_name || '',
      mimeType: existing?.mime_type,
      previewDataUrl: existing?.preview_data_url,
      thumbnailDataUrl: existing?.thumbnail_data_url,
      resolvedUrl: existing?.preview_data_url || existing?.thumbnail_data_url || null,
      resolvedSource: existing?.preview_data_url ? 'legacy_base64' : undefined,
      canSaveToFacility: true
    };
    setAttachmentViewer(initialState);

    // Resolve via priority: (1) Windows Disk -> (2) Offline Cache / Pending -> (3) Google Drive
    const resolved = await resolveAttachmentForViewing({
      drive_file_id: existing?.drive_file_id,
      local_rel_path: existing?.local_rel_path,
      preview_data_url: existing?.preview_data_url,
      thumbnail_data_url: existing?.thumbnail_data_url,
      file_name: existing?.file_name,
      mime_type: existing?.mime_type,
      accessToken: getSessionDriveToken()
    });
    if (resolved.objectUrl) {
      setAttachmentViewer((prev) =>
        prev && prev.key === attachKey
          ? {
              ...prev,
              resolvedUrl: resolved.objectUrl,
              resolvedPageUrls: resolved.pageUrls,
              resolvedTotalPages: resolved.totalPages,
              resolvedSource: resolved.source,
              mimeType: resolved.mimeType
            }
          : prev
      );
    }
  };

  const spMap = new Map(speciesList.map((s) => [s.id, s]));
  const txMap = new Map(transactions.map((t) => [t.id, t]));
  const facLegalDocs = documents.filter((d) => d.doc_type !== 'photo');
  const facPhotos = documents.filter((d) => d.doc_type === 'photo');

  const colSums = inventories.reduce(
    (acc, i) => [
      acc[0] + (i.bm_duc || 0),
      acc[1] + (i.bm_cai || 0),
      acc[2] + (i.k_duc || 0),
      acc[3] + (i.k_cai || 0),
      acc[4] + (i.k_cxd || 0)
    ],
    [0, 0, 0, 0, 0]
  );
  const grandTotal = colSums.reduce((a, b) => a + b, 0);

  const handleUpdateInvCell = async (
    inv: Inventory,
    field: keyof Pick<Inventory, 'bm_duc' | 'bm_cai' | 'k_duc' | 'k_cai' | 'k_cxd'>,
    val: number
  ) => {
    const cleanVal = Math.max(0, Math.floor(val || 0));
    const updated = { ...inv, [field]: cleanVal };
    updated.total = computeInventoryTotal(updated);
    updated.updated_at = new Date().toISOString();
    updated.version = (inv.version || 1) + 1;
    updated.sync_status = 'pending';
    await db.inventory.put(updated);
  };

  const ViewBtn = ({ onClick, label = 'Xem' }: { onClick: () => void; label?: string }) => (
    <button
      type="button"
      onClick={onClick}
      className="h-8 px-2.5 rounded-lg border border-forest-300 bg-forest-50/70 hover:bg-forest-100 text-forest-800 text-xs font-medium inline-flex items-center gap-1 shrink-0"
    >
      <Eye className="w-3.5 h-3.5" /> {label}
    </button>
  );

  return (
    <div className="space-y-4">
      {/* Top Sticky Action Bar */}
      <div className="flex flex-wrap items-center gap-2.5 bg-white rounded-xl border border-forest-200 p-3">
        <button
          onClick={() => {
            if (dirty) {
              setLeaveModalOpen(true);
              return;
            }
            onDirtyChange?.(false);
            onBack();
          }}
          className="h-9 px-3 rounded-lg border border-forest-300 text-forest-800 text-xs font-medium flex items-center gap-1.5 bg-white hover:bg-forest-50"
        >
          <ArrowLeft className="w-4 h-4" /> Danh sách
        </button>
        <h2 className="text-lg font-semibold text-forest-900">{form.facility_name}</h2>
        <StatusBadge value={form.activity_status} />
        <div className="ml-auto flex flex-wrap gap-2">
          <button
            onClick={handleSaveAllChanges}
            className={`h-9 px-4 rounded-lg text-white text-xs font-semibold flex items-center gap-1.5 shadow-sm ${
              dirty ? 'bg-forest-600 hover:bg-forest-700 animate-pulse' : 'bg-forest-600 hover:bg-forest-700'
            }`}
          >
            <Save className="w-4 h-4" /> {dirty ? 'Lưu thay đổi *' : 'Lưu hồ sơ'}
          </button>
          <button
            onClick={() => onSoftDelete(facility)}
            className="h-9 px-3 rounded-lg border border-red-200 text-red-600 hover:bg-red-50 text-xs font-medium flex items-center gap-1.5 bg-white"
          >
            <Trash2 className="w-4 h-4" /> Xóa mềm
          </button>
        </div>
      </div>

      {/* SECTION 1: THÔNG TIN CHUNG, ĐỊA CHỈ & TỌA ĐỘ */}
      <div className="bg-white rounded-xl border border-forest-200 overflow-hidden">
        <div className="px-4 py-2.5 bg-forest-100 border-b border-forest-200 font-semibold text-forest-900 text-sm">
          Thông tin chung cơ sở nuôi, Địa chỉ &amp; Tọa độ
        </div>
        <div className="p-4 grid sm:grid-cols-2 lg:grid-cols-4 gap-3 text-xs">
          <div className="sm:col-span-2">
            <label className="block text-slate-500 mb-1 font-medium">Tên cơ sở nuôi *</label>
            <input value={form.facility_name || ''} onChange={(e) => updateField('facility_name', e.target.value)} className="w-full h-9 rounded-lg border border-slate-300 px-2.5 text-sm font-medium" />
          </div>
          <div>
            <label className="block text-slate-500 mb-1 font-medium">Trạng thái hoạt động</label>
            <select value={form.activity_status || 'Đang hoạt động'} onChange={(e) => updateField('activity_status', e.target.value)} className="w-full h-9 rounded-lg border border-slate-300 px-2 bg-white">
              <option>Đang hoạt động</option>
              <option>Tạm ngừng hoạt động</option>
              <option>Ngừng hoạt động</option>
              <option>Đã dừng hoạt động</option>
            </select>
          </div>
          <div>
            <label className="block text-slate-500 mb-1 font-medium">
              Đơn vị Kiểm lâm quản lý
              {suggestedUnit && form.management_unit !== suggestedUnit.name && (
                <button
                  type="button"
                  onClick={() => updateField('management_unit', suggestedUnit.name)}
                  className="ml-1.5 text-[11px] text-forest-700 underline font-semibold"
                >
                  Đề xuất: {suggestedUnit.name}
                </button>
              )}
            </label>
            <SmartAutocomplete
              value={form.management_unit || ''}
              onChange={(val) => updateField('management_unit', val)}
              options={units.map((u) => u.name)}
              placeholder="Chọn hoặc gõ tên đơn vị quản lý..."
              clearable
            />
          </div>

          <div>
            <label className="block text-slate-500 mb-1 font-medium">Tỉnh / Thành phố</label>
            <SmartAutocomplete
              value={form.province || ''}
              onChange={(val) => updateField('province', val)}
              options={provinceOpts}
              placeholder="Chọn Tỉnh / Thành phố..."
              clearable
            />
          </div>
          <div>
            <label className="block text-slate-500 mb-1 font-medium">Xã / Phường</label>
            <SmartAutocomplete
              value={form.commune || ''}
              onChange={(val) => {
                updateField('commune', val);
                const match = units.find((u) =>
                  (u.area || '')
                    .split(/[,;\n]+/)
                    .map((x) => x.trim().toLowerCase())
                    .includes(val.trim().toLowerCase())
                );
                if (match && !form.management_unit) {
                  updateField('management_unit', match.name);
                }
              }}
              options={communeOpts}
              placeholder="Chọn Xã / Phường..."
              clearable
            />
          </div>
          <div>
            <label className="block text-slate-500 mb-1 font-medium">Thôn / Tổ dân phố</label>
            <SmartAutocomplete
              value={form.village || ''}
              onChange={(val) => updateField('village', val)}
              options={facilityVillageOpts}
              placeholder="Chọn Thôn / TDP..."
              clearable
            />
          </div>
          <div>
            <label className="block text-slate-500 mb-1 font-medium">Địa chỉ chi tiết cơ sở</label>
            <input value={form.address_full || ''} onChange={(e) => updateField('address_full', e.target.value)} className="w-full h-9 rounded-lg border border-slate-300 px-2.5" />
          </div>

          <div>
            <label className="block text-slate-500 mb-1 font-medium">Vĩ độ (Latitude)</label>
            <input type="number" step="any" value={form.lat ?? ''} onChange={(e) => updateField('lat', e.target.value === '' ? null : Number(e.target.value))} className="w-full h-9 rounded-lg border border-slate-300 px-2.5 font-mono" />
          </div>
          <div>
            <label className="block text-slate-500 mb-1 font-medium">Kinh độ (Longitude)</label>
            <input type="number" step="any" value={form.lng ?? ''} onChange={(e) => updateField('lng', e.target.value === '' ? null : Number(e.target.value))} className="w-full h-9 rounded-lg border border-slate-300 px-2.5 font-mono" />
          </div>
          <div className="sm:col-span-2 flex flex-wrap items-end gap-2">
            <button type="button" onClick={handleCaptureGPS} className="h-9 px-3 rounded-lg border border-forest-300 text-forest-800 font-medium inline-flex items-center gap-1.5 hover:bg-forest-50">
              <LocateFixed className="w-4 h-4" /> Lấy GPS
            </button>
            {form.lat !== null && form.lng !== null && (
              <>
                <a href={`https://www.google.com/maps/dir/?api=1&destination=${form.lat},${form.lng}`} target="_blank" rel="noopener noreferrer" className="h-9 px-3 rounded-lg border border-forest-300 text-forest-800 font-medium inline-flex items-center gap-1.5 hover:bg-forest-50">
                  <Navigation className="w-4 h-4" /> Google Maps
                </a>
                <a href={`https://earth.google.com/web/search/${form.lat},${form.lng}`} target="_blank" rel="noopener noreferrer" className="h-9 px-3 rounded-lg border border-forest-300 text-forest-800 font-medium inline-flex items-center gap-1.5 hover:bg-forest-50">
                  <Globe className="w-4 h-4" /> Google Earth
                </a>
              </>
            )}
          </div>

          {customFacFields.map((cf) => (
            <div key={cf.id}>
              <label className="block text-slate-500 mb-1 font-medium">{cf.label}</label>
              <input value={form[cf.key] ?? ''} onChange={(e) => updateField(cf.key, e.target.value)} className="w-full h-9 rounded-lg border border-slate-300 px-2.5" />
            </div>
          ))}
        </div>
      </div>

      {/* SECTION 2: TÁCH RIÊNG MÃ SỐ NUÔI TRỒNG, MÃ CITES BTĐDSH, GIẤY ĐKKD & MÃ SỐ THUẾ */}
      <div className="grid lg:grid-cols-2 gap-4">
        {/* Mã số nuôi trồng & Mã CITES BTĐDSH */}
        <div className="bg-white rounded-xl border border-forest-200 overflow-hidden">
          <div className="px-4 py-2.5 bg-forest-100 border-b border-forest-200 font-semibold text-forest-900 text-sm">
            Mã số nuôi trồng &amp; Mã CITES BTĐDSH
          </div>
          <div className="p-4 space-y-4 text-xs">
            {/* Mã số nuôi trồng */}
            <div className="p-3 rounded-lg bg-forest-50/60 border border-forest-200 space-y-2">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <span className="font-semibold text-forest-900">1. Mã số cơ sở nuôi trồng</span>
                <div className="flex items-center gap-1.5">
                  <ViewBtn onClick={() => openFacilityAttachment('breeding_code_doc', 'Giấy chứng nhận Mã số nuôi trồng')} />
                  <button
                    type="button"
                    onClick={() =>
                      setArchiveCodeModal({
                        code_type: 'Mã số nuôi trồng',
                        code_number: form.facility_code || '',
                        event_type: 'Đã thay thế',
                        event_date: new Date().toISOString().slice(0, 10),
                        document_ref: '',
                        note: ''
                      })
                    }
                    className="h-8 px-2.5 rounded-lg border border-amber-300 bg-amber-50 hover:bg-amber-100 text-amber-900 font-medium inline-flex items-center gap-1"
                  >
                    <ArrowRightLeft className="w-3.5 h-3.5" /> Chuyển mã hiện tại vào lịch sử
                  </button>
                </div>
              </div>
              <div className="grid sm:grid-cols-3 gap-2">
                <div>
                  <label className="block text-slate-500 mb-0.5">Mã số</label>
                  <input value={form.facility_code || ''} onChange={(e) => updateField('facility_code', e.target.value)} className="w-full h-8 rounded border border-slate-300 bg-white px-2 font-mono font-semibold" />
                </div>
                <div>
                  <label className="block text-slate-500 mb-0.5">Ngày cấp (dd/mm/yyyy)</label>
                  <DateInputVN value={form.code_issue_date || ''} onChange={(v) => updateField('code_issue_date', v)} className="w-full h-8 rounded border border-slate-300 bg-white px-2 text-xs" />
                </div>
                <div>
                  <label className="block text-slate-500 mb-0.5">Tình trạng mã</label>
                  <select value={form.code_status || 'Hiện hành'} onChange={(e) => updateField('code_status', e.target.value)} className="w-full h-8 rounded border border-slate-300 bg-white px-2">
                    <option value="">Chưa cấp mã</option>
                    <option value="Hiện hành">Hiện hành</option>
                    <option value="Đã thu hồi">Đã thu hồi</option>
                  </select>
                </div>
              </div>
            </div>

            {/* Mã CITES BTĐDSH */}
            <div className="p-3 rounded-lg bg-forest-50/60 border border-forest-200 space-y-2">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <span className="font-semibold text-forest-900">2. Mã CITES BTĐDSH</span>
                <div className="flex items-center gap-1.5">
                  <ViewBtn onClick={() => openFacilityAttachment('cites_code_doc', 'Giấy chứng nhận Mã CITES BTĐDSH')} />
                  <button
                    type="button"
                    onClick={() =>
                      setArchiveCodeModal({
                        code_type: 'Mã CITES BTĐDSH',
                        code_number: form.cites_code || '',
                        event_type: 'Đã thay thế',
                        event_date: new Date().toISOString().slice(0, 10),
                        document_ref: '',
                        note: ''
                      })
                    }
                    className="h-8 px-2.5 rounded-lg border border-amber-300 bg-amber-50 hover:bg-amber-100 text-amber-900 font-medium inline-flex items-center gap-1"
                  >
                    <ArrowRightLeft className="w-3.5 h-3.5" /> Chuyển mã hiện tại vào lịch sử
                  </button>
                </div>
              </div>
              <div className="grid sm:grid-cols-3 gap-2">
                <div>
                  <label className="block text-slate-500 mb-0.5">Mã CITES</label>
                  <input value={form.cites_code || ''} onChange={(e) => updateField('cites_code', e.target.value)} className="w-full h-8 rounded border border-slate-300 bg-white px-2 font-mono font-semibold" />
                </div>
                <div>
                  <label className="block text-slate-500 mb-0.5">Ngày cấp (dd/mm/yyyy)</label>
                  <DateInputVN value={form.cites_code_issue_date || ''} onChange={(v) => updateField('cites_code_issue_date', v)} className="w-full h-8 rounded border border-slate-300 bg-white px-2 text-xs" />
                </div>
                <div>
                  <label className="block text-slate-500 mb-0.5">Tình trạng mã</label>
                  <select value={form.cites_code_status || ''} onChange={(e) => updateField('cites_code_status', e.target.value)} className="w-full h-8 rounded border border-slate-300 bg-white px-2">
                    <option value="">Chưa cấp</option>
                    <option value="Hiện hành">Hiện hành</option>
                    <option value="Đã thu hồi">Đã thu hồi</option>
                  </select>
                </div>
              </div>
            </div>
          </div>
        </div>

        {/* Tách riêng Giấy đăng ký kinh doanh & Mã số thuế */}
        <div className="bg-white rounded-xl border border-forest-200 overflow-hidden">
          <div className="px-4 py-2.5 bg-forest-100 border-b border-forest-200 font-semibold text-forest-900 text-sm">
            Giấy đăng ký kinh doanh &amp; Mã số thuế (Tách riêng)
          </div>
          <div className="p-4 space-y-4 text-xs">
            <div className="p-3 rounded-lg bg-forest-50/60 border border-forest-200 space-y-2">
              <div className="flex items-center justify-between">
                <span className="font-semibold text-forest-900">1. Giấy đăng ký kinh doanh</span>
                <ViewBtn onClick={() => openFacilityAttachment('business_reg_doc', 'Giấy đăng ký kinh doanh')} />
              </div>
              <div className="grid sm:grid-cols-2 gap-2">
                <div>
                  <label className="block text-slate-500 mb-0.5">Số Giấy ĐKKD</label>
                  <input value={form.business_reg_number || ''} onChange={(e) => updateField('business_reg_number', e.target.value)} className="w-full h-8 rounded border border-slate-300 bg-white px-2" />
                </div>
                <div>
                  <label className="block text-slate-500 mb-0.5">Ngày cấp (dd/mm/yyyy)</label>
                  <DateInputVN value={form.business_reg_issue_date || ''} onChange={(v) => updateField('business_reg_issue_date', v)} className="w-full h-8 rounded border border-slate-300 bg-white px-2 text-xs" />
                </div>
              </div>
            </div>

            <div className="p-3 rounded-lg bg-forest-50/60 border border-forest-200 space-y-2">
              <div className="flex items-center justify-between">
                <span className="font-semibold text-forest-900">2. Mã số thuế</span>
                <ViewBtn onClick={() => openFacilityAttachment('tax_code_doc', 'Giấy chứng nhận Mã số thuế')} />
              </div>
              <div className="grid sm:grid-cols-2 gap-2">
                <div>
                  <label className="block text-slate-500 mb-0.5">Số Mã số thuế</label>
                  <input value={form.owner_tax_code || ''} onChange={(e) => updateField('owner_tax_code', e.target.value)} className="w-full h-8 rounded border border-slate-300 bg-white px-2" />
                </div>
                <div>
                  <label className="block text-slate-500 mb-0.5">Ngày cấp (dd/mm/yyyy)</label>
                  <DateInputVN value={form.tax_code_issue_date || ''} onChange={(v) => updateField('tax_code_issue_date', v)} className="w-full h-8 rounded border border-slate-300 bg-white px-2 text-xs" />
                </div>
              </div>
            </div>
          </div>
        </div>
      </div>

      {/* SECTION 3: TÁCH RIÊNG HOÀN TOÀN BẢNG "CHỦ SỞ HỮU" VÀ "NGƯỜI QUẢN LÝ TRỰC TIẾP" */}
      <div className="grid lg:grid-cols-2 gap-4">
        {/* BẢNG CHỦ SỞ HỮU */}
        <div className="bg-white rounded-xl border border-forest-200 overflow-hidden">
          <div className="px-4 py-2.5 bg-forest-100 border-b border-forest-200 flex flex-wrap items-center justify-between gap-2">
            <span className="font-semibold text-forest-900 text-sm">Bảng Chủ sở hữu</span>
            <label className="inline-flex items-center gap-1.5 text-xs font-medium text-amber-900 bg-amber-50 border border-amber-300 px-2.5 py-1 rounded-lg cursor-pointer">
              <input
                type="checkbox"
                checked={false}
                onChange={(e) => {
                  if (e.target.checked) {
                    setSwitchOwnerModal({
                      from_period: form.code_issue_date?.slice(0, 4) || '',
                      to_period: formatDateVN(new Date().toISOString().slice(0, 10)),
                      note: 'Chuyển đổi sang chủ sở hữu mới'
                    });
                  }
                }}
                className="accent-amber-600 w-3.5 h-3.5"
              />
              Đổi sang chủ sở hữu khác
            </label>
          </div>
          <div className="p-4 grid sm:grid-cols-2 gap-3 text-xs">
            <div>
              <label className="block text-slate-500 mb-1 font-medium">Họ tên Chủ sở hữu</label>
              <input value={form.owner_name || ''} onChange={(e) => updateField('owner_name', e.target.value)} className="w-full h-9 rounded-lg border border-slate-300 px-2.5" />
            </div>
            <div>
              <label className="block text-slate-500 mb-1 font-medium">Loại hình / Điện thoại</label>
              <div className="grid grid-cols-2 gap-1.5">
                <select value={form.owner_type || 'Cá nhân'} onChange={(e) => updateField('owner_type', e.target.value)} className="h-9 rounded-lg border border-slate-300 px-1.5 bg-white">
                  <option>Cá nhân</option>
                  <option>Hộ gia đình</option>
                  <option>Tổ chức</option>
                  <option>Doanh nghiệp</option>
                </select>
                <input value={form.owner_phone || ''} onChange={(e) => updateField('owner_phone', e.target.value)} placeholder="SĐT" className="h-9 rounded-lg border border-slate-300 px-2" />
              </div>
            </div>
            <div>
              <label className="block text-slate-500 mb-1 font-medium">Số CCCD</label>
              <div className="flex gap-1.5">
                <input value={form.owner_cccd || ''} onChange={(e) => updateField('owner_cccd', e.target.value)} className="w-full h-9 rounded-lg border border-slate-300 px-2.5" />
                <ViewBtn onClick={() => openFacilityAttachment('owner_cccd_doc', `CCCD Chủ sở hữu: ${form.owner_name}`)} />
              </div>
            </div>
            <div>
              <label className="block text-slate-500 mb-1 font-medium">Ngày cấp CCCD (dd/mm/yyyy)</label>
              <DateInputVN value={form.owner_cccd_issue_date || ''} onChange={(v) => updateField('owner_cccd_issue_date', v)} />
            </div>
            <div>
              <label className="block text-slate-500 mb-1 font-medium">Tỉnh / Thành phố</label>
              <SmartAutocomplete
                value={form.owner_province || ''}
                onChange={(val) => updateField('owner_province', val)}
                options={provinceOpts}
                placeholder="Chọn Tỉnh / Thành phố..."
                clearable
              />
            </div>
            <div>
              <label className="block text-slate-500 mb-1 font-medium">Xã / Phường</label>
              <SmartAutocomplete
                value={form.owner_commune || ''}
                onChange={(val) => updateField('owner_commune', val)}
                options={ownerCommuneOpts}
                placeholder="Chọn Xã / Phường..."
                clearable
              />
            </div>
            <div>
              <label className="block text-slate-500 mb-1 font-medium">Thôn / TDP</label>
              <SmartAutocomplete
                value={form.owner_village || ''}
                onChange={(val) => updateField('owner_village', val)}
                options={ownerVillageOpts}
                placeholder="Chọn Thôn / TDP..."
                clearable
              />
            </div>
            <div>
              <label className="block text-slate-500 mb-1 font-medium">Địa chỉ chi tiết (Chủ sở hữu)</label>
              <input value={form.owner_address_detail || ''} onChange={(e) => updateField('owner_address_detail', e.target.value)} placeholder="Số nhà, đường, ngõ..." className="w-full h-9 rounded-lg border border-slate-300 px-2.5" />
            </div>
          </div>
        </div>

        {/* BẢNG NGƯỜI QUẢN LÝ TRỰC TIẾP */}
        <div className="bg-white rounded-xl border border-forest-200 overflow-hidden">
          <div className="px-4 py-2.5 bg-forest-100 border-b border-forest-200 flex flex-wrap items-center justify-between gap-2">
            <span className="font-semibold text-forest-900 text-sm">Bảng Người quản lý trực tiếp</span>
            <label className="inline-flex items-center gap-1.5 text-xs font-medium text-forest-900 bg-white border border-forest-300 px-2.5 py-1 rounded-lg cursor-pointer">
              <input
                type="checkbox"
                checked={Boolean(form.owner_is_manager)}
                onChange={(e) => handleToggleOwnerIsManager(e.target.checked)}
                className="accent-[#2f7a47] w-3.5 h-3.5"
              />
              Chủ sở hữu quản lý trực tiếp
            </label>
          </div>
          <div className="p-4 grid sm:grid-cols-2 gap-3 text-xs">
            <div>
              <label className="block text-slate-500 mb-1 font-medium">Họ tên Người quản lý</label>
              <input value={form.manager_name || ''} onChange={(e) => updateField('manager_name', e.target.value)} className="w-full h-9 rounded-lg border border-slate-300 px-2.5" />
            </div>
            <div>
              <label className="block text-slate-500 mb-1 font-medium">Điện thoại</label>
              <input value={form.manager_phone || ''} onChange={(e) => updateField('manager_phone', e.target.value)} className="w-full h-9 rounded-lg border border-slate-300 px-2.5" />
            </div>
            <div>
              <label className="block text-slate-500 mb-1 font-medium">Số CCCD</label>
              <div className="flex gap-1.5">
                <input value={form.manager_cccd || ''} onChange={(e) => updateField('manager_cccd', e.target.value)} className="w-full h-9 rounded-lg border border-slate-300 px-2.5" />
                <ViewBtn onClick={() => openFacilityAttachment('manager_cccd_doc', `CCCD Người quản lý: ${form.manager_name}`)} />
              </div>
            </div>
            <div>
              <label className="block text-slate-500 mb-1 font-medium">Ngày cấp CCCD (dd/mm/yyyy)</label>
              <DateInputVN value={form.manager_cccd_issue_date || ''} onChange={(v) => updateField('manager_cccd_issue_date', v)} />
            </div>
            <div>
              <label className="block text-slate-500 mb-1 font-medium">Tỉnh / Thành phố</label>
              <SmartAutocomplete
                value={form.manager_province || ''}
                onChange={(val) => updateField('manager_province', val)}
                options={provinceOpts}
                placeholder="Chọn Tỉnh / Thành phố..."
                clearable
              />
            </div>
            <div>
              <label className="block text-slate-500 mb-1 font-medium">Xã / Phường</label>
              <SmartAutocomplete
                value={form.manager_commune || ''}
                onChange={(val) => updateField('manager_commune', val)}
                options={managerCommuneOpts}
                placeholder="Chọn Xã / Phường..."
                clearable
              />
            </div>
            <div>
              <label className="block text-slate-500 mb-1 font-medium">Thôn / TDP</label>
              <SmartAutocomplete
                value={form.manager_village || ''}
                onChange={(val) => updateField('manager_village', val)}
                options={managerVillageOpts}
                placeholder="Chọn Thôn / TDP..."
                clearable
              />
            </div>
            <div>
              <label className="block text-slate-500 mb-1 font-medium">Địa chỉ chi tiết (Người quản lý)</label>
              <input value={form.manager_address_detail || ''} onChange={(e) => updateField('manager_address_detail', e.target.value)} placeholder="Số nhà, đường, ngõ..." className="w-full h-9 rounded-lg border border-slate-300 px-2.5" />
            </div>
          </div>
        </div>
      </div>

      {/* SECTION 4: LOÀI ĐANG NUÔI (TÁCH RIÊNG CỘT VIỆT NAM & CITES + CLICK TÊN LOÀI SỬA ĐỒNG BỘ TAB LOÀI) */}
      <div className="bg-white rounded-xl border border-forest-200 overflow-hidden">
        <div className="px-4 py-2.5 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
          <span className="font-semibold text-forest-900 text-sm flex items-center gap-2">
            <PawPrint className="w-4 h-4 text-forest-700" /> Loài đang nuôi &amp; Cơ cấu 5 nhóm tồn kho
          </span>
          <button
            onClick={() => setAddingSpeciesModal(true)}
            className="h-8 px-3 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-xs font-medium flex items-center gap-1"
          >
            <Plus className="w-3.5 h-3.5" /> Thêm loài nuôi
          </button>
        </div>
        <div className="overflow-x-auto scroll-thin">
          <table className="min-w-full text-sm">
            <thead>
              <tr className="bg-forest-50 border-b border-forest-200 text-forest-900">
                <th className="px-3 py-2 font-semibold">Loài nuôi (Bấm để sửa đồng bộ)</th>
                <th className="px-3 py-2 font-semibold">Việt Nam</th>
                <th className="px-3 py-2 font-semibold">CITES</th>
                <th className="px-2 py-2 font-semibold">BM Đực</th>
                <th className="px-2 py-2 font-semibold">BM Cái</th>
                <th className="px-2 py-2 font-semibold">Khác Đực</th>
                <th className="px-2 py-2 font-semibold">Khác Cái</th>
                <th className="px-2 py-2 font-semibold">Chưa XĐ</th>
                <th className="px-3 py-2 font-semibold bg-forest-100/70">Tổng</th>
              </tr>
            </thead>
            <tbody>
              {inventories.map((inv) => {
                const sp = spMap.get(inv.species_id);
                return (
                  <tr key={inv.id} className="border-b border-forest-100 hover:bg-forest-50/40">
                    <td className="px-3 py-2">
                      {sp ? (
                        <button
                          type="button"
                          onClick={() => setEditingSpecies({ ...sp })}
                          className="text-left group"
                          title="Bấm để chỉnh sửa thông tin loài (đồng bộ sang Tab Danh mục loài)"
                        >
                          <div className="font-semibold text-forest-700 group-hover:underline">{sp.vietnamese_name}</div>
                          <div className="text-xs italic text-slate-500">{sp.scientific_name}</div>
                        </button>
                      ) : (
                        <span className="text-slate-400">Chưa xác định</span>
                      )}
                    </td>
                    <td className="px-3 py-2 text-center text-xs">
                      <span className="px-2 py-0.5 rounded bg-forest-100 text-forest-800 font-semibold">
                        {sp?.vn_classification || 'Thông thường'}
                      </span>
                    </td>
                    <td className="px-3 py-2 text-center text-xs">
                      <span className="px-2 py-0.5 rounded bg-amber-100 text-amber-800 font-semibold">
                        {sp?.cites_appendix || 'Không'}
                      </span>
                    </td>
                    {(['bm_duc', 'bm_cai', 'k_duc', 'k_cai', 'k_cxd'] as const).map((gKey) => (
                      <td key={gKey} className="px-2 py-2 text-center">
                        <input
                          type="number"
                          min={0}
                          value={inv[gKey]}
                          onChange={(e) => handleUpdateInvCell(inv, gKey, Number(e.target.value))}
                          className="w-16 h-8 text-center rounded border border-slate-300 focus:border-forest-500 outline-none"
                        />
                      </td>
                    ))}
                    <td className="px-3 py-2 text-center font-bold text-forest-800 bg-forest-50">{inv.total}</td>
                  </tr>
                );
              })}
              {inventories.length === 0 && (
                <tr><td colSpan={9} className="p-5 text-center text-slate-500 text-xs">Cơ sở này chưa khai báo loài nuôi.</td></tr>
              )}
            </tbody>
            {inventories.length > 0 && (
              <tfoot>
                <tr className="bg-forest-50 font-semibold text-forest-900">
                  <td colSpan={3} className="px-3 py-2">Cộng toàn cơ sở</td>
                  {colSums.map((s, idx) => <td key={idx} className="px-2 py-2 text-center">{s}</td>)}
                  <td className="px-3 py-2 text-center text-forest-800 bg-forest-100">{grandTotal}</td>
                </tr>
              </tfoot>
            )}
          </table>
        </div>
      </div>

      {/* SECTION 5: CÁC CHỦ SỞ HỮU CŨ */}
      <div className="bg-white rounded-xl border border-forest-200 overflow-hidden">
        <div className="px-4 py-2.5 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
          <span className="font-semibold text-forest-900 text-sm flex items-center gap-2">
            <History className="w-4 h-4 text-forest-700" /> Các chủ sở hữu cũ ({ownerHistory.length})
          </span>
          <button
            onClick={() => setEditingOwnerHist({ facility_id: facility.id, owner_name: '', from_period: '', to_period: '', note: '' })}
            className="h-8 px-3 rounded-lg bg-forest-600 text-white text-xs font-medium flex items-center gap-1"
          >
            <Plus className="w-3.5 h-3.5" /> Thêm chủ cũ
          </button>
        </div>
        <div className="overflow-x-auto scroll-thin">
          <table className="min-w-full text-sm">
            <thead>
              <tr className="bg-forest-50 border-b border-forest-200 text-forest-900">
                <th className="px-3 py-2 font-semibold">Họ tên chủ sở hữu cũ</th>
                <th className="px-3 py-2 font-semibold">CCCD / Điện thoại</th>
                <th className="px-3 py-2 font-semibold">Địa chỉ</th>
                <th className="px-3 py-2 font-semibold">Từ mốc thời gian</th>
                <th className="px-3 py-2 font-semibold">Đến mốc thời gian</th>
                <th className="px-3 py-2 font-semibold">Ghi chú</th>
                <th className="px-3 py-2 font-semibold w-24">Thao tác</th>
              </tr>
            </thead>
            <tbody>
              {ownerHistory.map((o) => (
                <tr key={o.id} className="border-b border-forest-100 text-xs">
                  <td className="px-3 py-2 font-medium text-forest-900">{o.owner_name}</td>
                  <td className="px-3 py-2 text-slate-600">{[o.owner_cccd, o.owner_phone].filter(Boolean).join(' · ') || '—'}</td>
                  <td className="px-3 py-2 text-slate-600">{o.owner_address || '—'}</td>
                  <td className="px-3 py-2 text-center font-mono">{o.from_period || '—'}</td>
                  <td className="px-3 py-2 text-center font-mono">{o.to_period || '—'}</td>
                  <td className="px-3 py-2 text-slate-600">{o.note || '—'}</td>
                  <td className="px-3 py-2 text-center whitespace-nowrap">
                    <button onClick={() => setEditingOwnerHist(o)} className="w-7 h-7 inline-grid place-items-center rounded hover:bg-forest-100 text-forest-700"><Pencil className="w-3.5 h-3.5" /></button>
                    <button
                      onClick={async () => {
                        await db.facility_owner_history.update(o.id, { is_deleted: true, updated_at: new Date().toISOString() });
                        showToast('Đã xóa chủ sở hữu cũ');
                      }}
                      className="w-7 h-7 inline-grid place-items-center rounded hover:bg-red-50 text-red-600"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  </td>
                </tr>
              ))}
              {ownerHistory.length === 0 && (
                <tr><td colSpan={7} className="p-4 text-center text-xs text-slate-500">Chưa có lịch sử chủ sở hữu cũ.</td></tr>
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* SECTION 6: LỊCH SỬ MÃ SỐ NUÔI TRỒNG & MÃ CITES BTĐDSH (CHO PHÉP SỬA CHI TIẾT TỪNG DÒNG) */}
      <div className="bg-white rounded-xl border border-forest-200 overflow-hidden">
        <div className="px-4 py-2.5 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
          <span className="font-semibold text-forest-900 text-sm flex items-center gap-2">
            <KeyRound className="w-4 h-4 text-forest-700" /> Lịch sử Mã số nuôi trồng &amp; Mã CITES BTĐDSH ({codeHistory.length})
          </span>
          <button
            onClick={() =>
              setEditingCodeHist({
                facility_id: facility.id,
                code_type: 'Mã số nuôi trồng',
                code_number: '',
                event_type: 'Cấp mới',
                event_date: new Date().toISOString().slice(0, 10),
                document_ref: '',
                note: ''
              })
            }
            className="h-8 px-3 rounded-lg bg-forest-600 text-white text-xs font-medium flex items-center gap-1"
          >
            <Plus className="w-3.5 h-3.5" /> Thêm dòng lịch sử
          </button>
        </div>
        <div className="overflow-x-auto scroll-thin">
          <table className="min-w-full text-sm">
            <thead>
              <tr className="bg-forest-50 border-b border-forest-200 text-forest-900">
                <th className="px-3 py-2 font-semibold">Loại mã</th>
                <th className="px-3 py-2 font-semibold">Số hiệu mã</th>
                <th className="px-3 py-2 font-semibold">Trạng thái / Sự kiện</th>
                <th className="px-3 py-2 font-semibold">Ngày thực hiện</th>
                <th className="px-3 py-2 font-semibold">Văn bản căn cứ</th>
                <th className="px-3 py-2 font-semibold">Ghi chú</th>
                <th className="px-3 py-2 font-semibold w-28">Thao tác</th>
              </tr>
            </thead>
            <tbody>
              {codeHistory.map((c) => (
                <tr key={c.id} className="border-b border-forest-100 text-xs">
                  <td className="px-3 py-2 font-medium">{c.code_type}</td>
                  <td className="px-3 py-2 font-mono font-semibold text-forest-900">{c.code_number}</td>
                  <td className="px-3 py-2 text-center"><StatusBadge value={c.event_type} /></td>
                  <td className="px-3 py-2 text-center whitespace-nowrap">{formatDateVN(c.event_date)}</td>
                  <td className="px-3 py-2">{c.document_ref || '—'}</td>
                  <td className="px-3 py-2 text-slate-600">{c.note || '—'}</td>
                  <td className="px-3 py-2 text-center whitespace-nowrap">
                    <button onClick={() => openFacilityAttachment(`code_hist_${c.id}`, `Văn bản mã ${c.code_number}`)} className="w-7 h-7 inline-grid place-items-center rounded hover:bg-forest-100 text-forest-700" title="Xem văn bản"><Eye className="w-3.5 h-3.5" /></button>
                    <button onClick={() => setEditingCodeHist(c)} className="w-7 h-7 inline-grid place-items-center rounded hover:bg-forest-100 text-forest-700" title="Sửa chi tiết"><Pencil className="w-3.5 h-3.5" /></button>
                    <button
                      onClick={async () => {
                        await db.facility_code_history.update(c.id, { is_deleted: true, updated_at: new Date().toISOString() });
                        showToast('Đã xóa dòng lịch sử mã số');
                      }}
                      className="w-7 h-7 inline-grid place-items-center rounded hover:bg-red-50 text-red-600"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  </td>
                </tr>
              ))}
              {codeHistory.length === 0 && (
                <tr><td colSpan={7} className="p-4 text-center text-xs text-slate-500">Chưa có lịch sử mã số.</td></tr>
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* SECTION 7: GIẤY TỜ PHÁP LÝ */}
      <div className="bg-white rounded-xl border border-forest-200 overflow-hidden">
        <div className="px-4 py-2.5 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
          <span className="font-semibold text-forest-900 text-sm flex items-center gap-2">
            <FileCheck className="w-4 h-4 text-forest-700" /> Giấy tờ pháp lý cơ sở ({facLegalDocs.length})
          </span>
          <button
            onClick={() =>
              setLegalDocModal({
                facility_id: facility.id,
                doc_type: 'license',
                doc_category: docCategories[0] || 'CITES',
                doc_number: '',
                issue_date: new Date().toISOString().slice(0, 10),
                authority: 'Chi cục Kiểm lâm Hải Phòng',
                expiry_date: '',
                species_id: '',
                transaction_id: '',
                drive_url: 'https://drive.google.com/drive/my-drive',
                file_name: '',
                note: ''
              })
            }
            className="h-8 px-3 rounded-lg bg-forest-600 text-white text-xs font-medium flex items-center gap-1"
          >
            <Plus className="w-3.5 h-3.5" /> Thêm giấy tờ
          </button>
        </div>
        <div className="overflow-x-auto scroll-thin">
          <table className="min-w-full text-sm">
            <thead>
              <tr className="bg-forest-50 border-b border-forest-200 text-forest-900">
                <th className="px-3 py-2 font-semibold">Loại giấy tờ</th>
                <th className="px-3 py-2 font-semibold">Số hiệu</th>
                <th className="px-3 py-2 font-semibold">Ngày cấp / Hết hạn</th>
                <th className="px-3 py-2 font-semibold">Cơ quan cấp</th>
                <th className="px-3 py-2 font-semibold">Loài &amp; Giao dịch</th>
                <th className="px-3 py-2 font-semibold">File Drive</th>
                <th className="px-3 py-2 font-semibold w-24">Thao tác</th>
              </tr>
            </thead>
            <tbody>
              {facLegalDocs.map((d) => (
                <tr key={d.id} className="border-b border-forest-100 text-xs">
                  <td className="px-3 py-2 text-center"><span className="px-2 py-0.5 rounded bg-forest-100 text-forest-800 font-semibold">{d.doc_category || 'Giấy phép'}</span></td>
                  <td className="px-3 py-2 font-medium">{d.doc_number || d.file_name}</td>
                  <td className="px-3 py-2 text-center whitespace-nowrap">
                    <div>Cấp: {formatDateVN(d.issue_date) || '—'}</div>
                    {d.expiry_date && <div className="text-amber-700">HH: {formatDateVN(d.expiry_date)}</div>}
                  </td>
                  <td className="px-3 py-2">{d.authority || '—'}</td>
                  <td className="px-3 py-2">
                    {d.species_id && <div>Loài: <b>{spMap.get(d.species_id)?.vietnamese_name}</b></div>}
                    {d.transaction_id && <div className="text-slate-500">GD: {txMap.get(d.transaction_id)?.tx_code}</div>}
                    {!d.species_id && !d.transaction_id && '—'}
                  </td>
                  <td className="px-3 py-2 text-center">
                    <ViewBtn
                      onClick={() =>
                        setAttachmentViewer({
                          key: d.id,
                          title: `${d.doc_category}: ${d.doc_number || d.file_name}`,
                          subtitle: `${form.facility_name} · ${d.authority || ''}`,
                          driveUrl: d.drive_url,
                          fileName: d.file_name,
                          previewDataUrl: d.preview_data_url
                        })
                      }
                    />
                  </td>
                  <td className="px-3 py-2 text-center whitespace-nowrap">
                    <button onClick={() => setLegalDocModal(d)} className="w-7 h-7 inline-grid place-items-center rounded hover:bg-forest-100 text-forest-700"><Pencil className="w-3.5 h-3.5" /></button>
                    <button
                      onClick={async () => {
                        await db.documents.update(d.id, {
                          is_deleted: true,
                          updated_at: new Date().toISOString(),
                          version: (d.version || 0) + 1,
                          sync_status: 'pending'
                        });
                        showToast('Đã xóa giấy tờ pháp lý');
                      }}
                      className="w-7 h-7 inline-grid place-items-center rounded hover:bg-red-50 text-red-600"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  </td>
                </tr>
              ))}
              {facLegalDocs.length === 0 && (
                <tr><td colSpan={7} className="p-4 text-center text-xs text-slate-500">Chưa có giấy tờ pháp lý.</td></tr>
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* SECTION 8: HÌNH ẢNH CƠ SỞ */}
      <div className="bg-white rounded-xl border border-forest-200 overflow-hidden">
        <div className="px-4 py-2.5 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
          <span className="font-semibold text-forest-900 text-sm flex items-center gap-2">
            <Camera className="w-4 h-4 text-forest-700" /> Hình ảnh thực địa cơ sở ({facPhotos.length})
          </span>
          <button
            onClick={() =>
              setPhotoModal({
                facility_id: facility.id,
                doc_type: 'photo',
                title: '',
                captured_date: new Date().toISOString().slice(0, 10),
                file_name: '',
                drive_url: 'https://drive.google.com/drive/my-drive',
                note: ''
              })
            }
            className="h-8 px-3 rounded-lg bg-forest-600 text-white text-xs font-medium flex items-center gap-1"
          >
            <Plus className="w-3.5 h-3.5" /> Thêm hình ảnh
          </button>
        </div>
        <div className="overflow-x-auto scroll-thin">
          <table className="min-w-full text-sm">
            <thead>
              <tr className="bg-forest-50 border-b border-forest-200 text-forest-900">
                <th className="px-3 py-2 font-semibold">Tên / Mô tả ảnh</th>
                <th className="px-3 py-2 font-semibold">Ngày chụp</th>
                <th className="px-3 py-2 font-semibold">Ghi chú</th>
                <th className="px-3 py-2 font-semibold">Xem ảnh</th>
                <th className="px-3 py-2 font-semibold w-24">Thao tác</th>
              </tr>
            </thead>
            <tbody>
              {facPhotos.map((p) => (
                <tr key={p.id} className="border-b border-forest-100 text-xs">
                  <td className="px-3 py-2 font-medium text-forest-900">{p.title || p.file_name}</td>
                  <td className="px-3 py-2 text-center whitespace-nowrap">{formatDateVN(p.captured_date) || '—'}</td>
                  <td className="px-3 py-2 text-slate-600">{p.note || '—'}</td>
                  <td className="px-3 py-2 text-center">
                    <ViewBtn
                      onClick={() =>
                        setAttachmentViewer({
                          key: p.id,
                          title: p.title || p.file_name,
                          subtitle: `${form.facility_name} · Ngày chụp: ${formatDateVN(p.captured_date) || '—'}`,
                          driveUrl: p.drive_url,
                          fileName: p.file_name,
                          previewDataUrl: p.preview_data_url
                        })
                      }
                    />
                  </td>
                  <td className="px-3 py-2 text-center whitespace-nowrap">
                    <button onClick={() => setPhotoModal(p)} className="w-7 h-7 inline-grid place-items-center rounded hover:bg-forest-100 text-forest-700"><Pencil className="w-3.5 h-3.5" /></button>
                    <button
                      onClick={async () => {
                        await db.documents.update(p.id, {
                          is_deleted: true,
                          updated_at: new Date().toISOString(),
                          version: (p.version || 0) + 1,
                          sync_status: 'pending'
                        });
                        showToast('Đã xóa hình ảnh');
                      }}
                      className="w-7 h-7 inline-grid place-items-center rounded hover:bg-red-50 text-red-600"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  </td>
                </tr>
              ))}
              {facPhotos.length === 0 && (
                <tr><td colSpan={5} className="p-4 text-center text-xs text-slate-500">Chưa có hình ảnh cơ sở.</td></tr>
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* SECTION 9: LỊCH SỬ XỬ LÝ VI PHẠM (BỔ SUNG ĐỐI TƯỢNG & CĂN CỨ XỬ PHẠT, BỎ CỘT MỨC PHẠT, SỬA TỪNG DÒNG) */}
      <div className="bg-white rounded-xl border border-forest-200 overflow-hidden">
        <div className="px-4 py-2.5 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
          <span className="font-semibold text-forest-900 text-sm flex items-center gap-2">
            <Gavel className="w-4 h-4 text-red-600" /> Lịch sử xử lý vi phạm ({violations.length} quyết định)
          </span>
          <button
            onClick={() =>
              setEditingViolation({
                facility_id: facility.id,
                decision_number: '',
                decision_date: new Date().toISOString().slice(0, 10),
                authority: 'Chi cục Kiểm lâm Hải Phòng',
                subject: form.owner_name || form.facility_name,
                act: '',
                legal_basis: 'Nghị định 35/2019/NĐ-CP',
                status: 'Đang xử lý',
                note: ''
              })
            }
            className="h-8 px-3 rounded-lg bg-forest-600 text-white text-xs font-medium flex items-center gap-1"
          >
            <Plus className="w-3.5 h-3.5" /> Thêm quyết định xử phạt
          </button>
        </div>
        <div className="overflow-x-auto scroll-thin">
          <table className="min-w-full text-sm">
            <thead>
              <tr className="bg-forest-50 border-b border-forest-200 text-forest-900">
                <th className="px-3 py-2 font-semibold">Số quyết định</th>
                <th className="px-3 py-2 font-semibold">Ngày ban hành</th>
                <th className="px-3 py-2 font-semibold">Đối tượng xử phạt</th>
                <th className="px-3 py-2 font-semibold">Cơ quan ban hành</th>
                <th className="px-3 py-2 font-semibold">Hành vi vi phạm</th>
                <th className="px-3 py-2 font-semibold">Căn cứ xử phạt</th>
                <th className="px-3 py-2 font-semibold">Trạng thái</th>
                <th className="px-3 py-2 font-semibold">Hồ sơ</th>
                <th className="px-3 py-2 font-semibold w-24">Sửa</th>
              </tr>
            </thead>
            <tbody>
              {violations.map((v) => (
                <tr key={v.id} className="border-b border-forest-100 text-xs">
                  <td className="px-3 py-2 font-semibold whitespace-nowrap">{v.decision_number}</td>
                  <td className="px-3 py-2 text-center whitespace-nowrap">{formatDateVN(v.decision_date)}</td>
                  <td className="px-3 py-2 font-medium">{v.subject || '—'}</td>
                  <td className="px-3 py-2">{v.authority}</td>
                  <td className="px-3 py-2 min-w-[180px]">{v.act}</td>
                  <td className="px-3 py-2 min-w-[160px] text-slate-600">{v.legal_basis || '—'}</td>
                  <td className="px-3 py-2 text-center"><StatusBadge value={v.status} /></td>
                  <td className="px-3 py-2 text-center">
                    <ViewBtn onClick={() => openFacilityAttachment(`vio_${v.id}`, `Quyết định xử phạt ${v.decision_number}`)} />
                  </td>
                  <td className="px-3 py-2 text-center whitespace-nowrap">
                    <button onClick={() => setEditingViolation(v)} className="w-7 h-7 inline-grid place-items-center rounded hover:bg-forest-100 text-forest-700"><Pencil className="w-3.5 h-3.5" /></button>
                    <button
                      onClick={async () => {
                        await db.violations.update(v.id, {
                          is_deleted: true,
                          updated_at: new Date().toISOString(),
                          version: (v.version || 0) + 1,
                          sync_status: 'pending'
                        });
                        showToast('Đã xóa quyết định xử phạt');
                      }}
                      className="w-7 h-7 inline-grid place-items-center rounded hover:bg-red-50 text-red-600"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  </td>
                </tr>
              ))}
              {violations.length === 0 && (
                <tr><td colSpan={9} className="p-4 text-center text-xs text-slate-500">Chưa có quyết định xử phạt vi phạm.</td></tr>
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* ================= MODALS ================= */}

      {/* Switch Owner Modal */}
      {switchOwnerModal && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center">
          <div className="w-full max-w-md bg-white rounded-xl shadow-xl border border-amber-300 overflow-hidden">
            <div className="px-4 py-3 bg-amber-50 border-b border-amber-200 font-semibold text-amber-950 text-sm">
              Chuyển Chủ sở hữu hiện tại vào "Các chủ sở hữu cũ"
            </div>
            <div className="p-4 space-y-3 text-sm">
              <p className="text-xs text-slate-700">
                Chủ sở hữu hiện tại <b>“{form.owner_name || '(Chưa đặt tên)'}”</b> sẽ được chuyển vào bảng <b>Các chủ sở hữu cũ</b> và xóa trắng form Chủ sở hữu để bạn nhập chủ mới.
              </p>
              <div className="grid grid-cols-2 gap-2">
                <div>
                  <label className="block text-xs text-slate-600 mb-1">Từ (yyyy / mm/yyyy / dd-mm-yyyy)</label>
                  <input value={switchOwnerModal.from_period} onChange={(e) => setSwitchOwnerModal({ ...switchOwnerModal, from_period: e.target.value })} className="w-full h-9 rounded border border-slate-300 px-2 text-xs" />
                </div>
                <div>
                  <label className="block text-xs text-slate-600 mb-1">Đến (yyyy / mm/yyyy / dd-mm-yyyy)</label>
                  <input value={switchOwnerModal.to_period} onChange={(e) => setSwitchOwnerModal({ ...switchOwnerModal, to_period: e.target.value })} className="w-full h-9 rounded border border-slate-300 px-2 text-xs" />
                </div>
              </div>
              <input value={switchOwnerModal.note} onChange={(e) => setSwitchOwnerModal({ ...switchOwnerModal, note: e.target.value })} placeholder="Ghi chú chuyển nhượng..." className="w-full h-9 rounded border border-slate-300 px-2.5 text-xs" />
            </div>
            <div className="p-3 bg-forest-50 border-t border-forest-200 flex justify-end gap-2">
              <button onClick={() => setSwitchOwnerModal(null)} className="h-9 px-3 rounded-lg border border-slate-300 bg-white text-xs">Hủy</button>
              <button
                onClick={async () => {
                  if (form.owner_name?.trim()) {
                    await db.facility_owner_history.put({
                      ...createBaseMeta(),
                      facility_id: facility.id,
                      owner_name: form.owner_name.trim(),
                      owner_cccd: form.owner_cccd || '',
                      owner_phone: form.owner_phone || '',
                      owner_address: [
                        form.owner_address_detail,
                        form.owner_village,
                        form.owner_commune,
                        form.owner_province
                      ]
                        .map((s) => (s || '').trim())
                        .filter(Boolean)
                        .join(', '),
                      from_period: switchOwnerModal.from_period,
                      to_period: switchOwnerModal.to_period,
                      note: switchOwnerModal.note
                    });
                  }
                  setForm((prev) => ({
                    ...prev,
                    owner_name: '',
                    owner_cccd: '',
                    owner_cccd_issue_date: '',
                    owner_phone: '',
                    owner_province: '',
                    owner_commune: '',
                    owner_village: '',
                    owner_address_detail: ''
                  }));
                  setDirty(true);
                  setSwitchOwnerModal(null);
                  showToast('Đã chuyển chủ hiện tại vào bảng Các chủ sở hữu cũ. Hãy nhập chủ mới và bấm Lưu hồ sơ!');
                }}
                className="h-9 px-4 rounded-lg bg-forest-600 text-white text-xs font-medium"
              >
                Xác nhận chuyển chủ cũ
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Archive Current Code to History Modal */}
      {archiveCodeModal && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center">
          <div className="w-full max-w-md bg-white rounded-xl shadow-xl border border-forest-200 overflow-hidden">
            <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 font-semibold text-forest-900 text-sm">
              Chuyển {archiveCodeModal.code_type} vào lịch sử
            </div>
            <div className="p-4 space-y-3 text-sm">
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">Số hiệu mã chuyển vào lịch sử</label>
                <input value={archiveCodeModal.code_number} onChange={(e) => setArchiveCodeModal({ ...archiveCodeModal, code_number: e.target.value })} className="w-full h-9 rounded border border-slate-300 px-2.5 font-mono" />
              </div>
              <div className="grid grid-cols-2 gap-2">
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">Trạng thái mã cũ</label>
                  <select value={archiveCodeModal.event_type} onChange={(e) => setArchiveCodeModal({ ...archiveCodeModal, event_type: e.target.value as any })} className="w-full h-9 rounded border border-slate-300 px-2 bg-white text-xs">
                    <option value="Đã thay thế">Đã thay thế</option>
                    <option value="Đã thu hồi">Đã thu hồi</option>
                  </select>
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">Ngày thu hồi / thay thế (dd/mm/yyyy)</label>
                  <DateInputVN value={archiveCodeModal.event_date} onChange={(v) => setArchiveCodeModal({ ...archiveCodeModal, event_date: v })} />
                </div>
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">Văn bản căn cứ</label>
                <input value={archiveCodeModal.document_ref} onChange={(e) => setArchiveCodeModal({ ...archiveCodeModal, document_ref: e.target.value })} placeholder="Số quyết định / công văn..." className="w-full h-9 rounded border border-slate-300 px-2.5 text-xs" />
              </div>
              <input value={archiveCodeModal.note} onChange={(e) => setArchiveCodeModal({ ...archiveCodeModal, note: e.target.value })} placeholder="Ghi chú..." className="w-full h-9 rounded border border-slate-300 px-2.5 text-xs" />
            </div>
            <div className="p-3 bg-forest-50 border-t border-forest-200 flex justify-end gap-2">
              <button onClick={() => setArchiveCodeModal(null)} className="h-9 px-3 rounded-lg border border-slate-300 bg-white text-xs">Hủy</button>
              <button
                onClick={async () => {
                  if (!archiveCodeModal.code_number.trim()) {
                    showToast('Chưa có số hiệu mã để chuyển vào lịch sử!');
                    return;
                  }
                  await db.facility_code_history.put({
                    ...createBaseMeta(),
                    facility_id: facility.id,
                    code_type: archiveCodeModal.code_type,
                    code_number: archiveCodeModal.code_number.trim(),
                    event_type: archiveCodeModal.event_type,
                    event_date: archiveCodeModal.event_date,
                    document_ref: archiveCodeModal.document_ref,
                    note: archiveCodeModal.note
                  });
                  if (archiveCodeModal.code_type === 'Mã số nuôi trồng') {
                    setForm((prev) => ({
                      ...prev,
                      facility_code: '',
                      code_issue_date: '',
                      code_status: ''
                    }));
                    await db.facilities.update(facility.id, {
                      facility_code: '',
                      code_issue_date: '',
                      code_status: '',
                      updated_at: new Date().toISOString(),
                      version: (facility.version || 1) + 1
                    });
                  } else {
                    setForm((prev) => ({
                      ...prev,
                      cites_code: '',
                      cites_code_issue_date: '',
                      cites_code_status: ''
                    }));
                    await db.facilities.update(facility.id, {
                      cites_code: '',
                      cites_code_issue_date: '',
                      cites_code_status: '',
                      updated_at: new Date().toISOString(),
                      version: (facility.version || 1) + 1
                    });
                  }
                  setArchiveCodeModal(null);
                  showToast(`Đã chuyển ${archiveCodeModal.code_type} vào lịch sử và xóa trắng ô mã hiện tại!`);
                }}
                className="h-9 px-4 rounded-lg bg-forest-600 text-white text-xs font-medium"
              >
                Chuyển vào lịch sử
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Edit / Add Species Modal (Syncs directly to db.species -> Tab Danh mục loài!) */}
      {editingSpecies && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center overflow-y-auto">
          <form
            onSubmit={async (e) => {
              e.preventDefault();
              await db.species.put({
                ...editingSpecies,
                updated_at: new Date().toISOString(),
                version: (editingSpecies.version || 1) + 1,
                sync_status: 'pending'
              });
              await logAudit('UPDATE_SPECIES_FROM_FACILITY', 'species', editingSpecies.id, `Cập nhật loài ${editingSpecies.vietnamese_name} từ chi tiết cơ sở`);
              setEditingSpecies(null);
              showToast(`Đã lưu thông tin loài "${editingSpecies.vietnamese_name}" và đồng bộ về Tab Danh mục loài!`);
            }}
            className="w-full max-w-lg bg-white rounded-xl shadow-xl border border-forest-200 overflow-hidden"
          >
            <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
              <h3 className="font-semibold text-forest-900 text-sm">Chỉnh sửa thông tin loài (Đồng bộ về Tab Danh mục loài)</h3>
              <button type="button" onClick={() => setEditingSpecies(null)}><X className="w-5 h-5 text-slate-500" /></button>
            </div>
            <div className="p-4 grid sm:grid-cols-2 gap-3 text-xs max-h-[75vh] overflow-y-auto">
              <div>
                <label className="block font-medium text-slate-700 mb-1">Tên loài tiếng Việt *</label>
                <input required value={editingSpecies.vietnamese_name} onChange={(e) => setEditingSpecies({ ...editingSpecies, vietnamese_name: e.target.value })} className="w-full h-9 rounded border border-slate-300 px-2.5" />
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Tên khoa học *</label>
                <input required value={editingSpecies.scientific_name} onChange={(e) => setEditingSpecies({ ...editingSpecies, scientific_name: e.target.value })} className="w-full h-9 rounded border border-slate-300 px-2.5 italic" />
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Nhóm loài (Thú / Chim / Bò sát...)</label>
                <input value={editingSpecies.species_group || ''} onChange={(e) => setEditingSpecies({ ...editingSpecies, species_group: e.target.value })} className="w-full h-9 rounded border border-slate-300 px-2.5" />
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Nguồn gốc / Trạng thái</label>
                <input value={editingSpecies.origin_type || editingSpecies.status || ''} onChange={(e) => setEditingSpecies({ ...editingSpecies, origin_type: e.target.value, status: e.target.value })} className="w-full h-9 rounded border border-slate-300 px-2.5" />
              </div>
              <div className="sm:col-span-2">
                <label className="block font-medium text-slate-700 mb-1">Tên khác (nhiều tên)</label>
                <div className="flex flex-wrap gap-1 mb-1">
                  {(editingSpecies.other_names || []).map((n, idx) => (
                    <span key={idx} className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full bg-forest-100 text-forest-800">
                      {n}
                      <button type="button" onClick={() => setEditingSpecies({ ...editingSpecies, other_names: (editingSpecies.other_names || []).filter((_, i) => i !== idx) })}>×</button>
                    </span>
                  ))}
                </div>
                <div className="flex gap-1.5">
                  <input value={editSpOtherInput} onChange={(e) => setEditSpOtherInput(e.target.value)} placeholder="Nhập tên khác..." className="flex-1 h-8 rounded border border-slate-300 px-2" />
                  <button
                    type="button"
                    onClick={() => {
                      const v = editSpOtherInput.trim();
                      if (!v) return;
                      setEditingSpecies({ ...editingSpecies, other_names: [...(editingSpecies.other_names || []), v] });
                      setEditSpOtherInput('');
                    }}
                    className="h-8 px-2.5 rounded bg-forest-600 text-white"
                  >
                    + Thêm
                  </button>
                </div>
              </div>
              <div className="sm:col-span-2">
                <label className="block font-medium text-slate-700 mb-1">Tên khoa học cũ (nhiều tên)</label>
                <div className="flex flex-wrap gap-1 mb-1">
                  {(editingSpecies.old_scientific_names || []).map((n, idx) => (
                    <span key={idx} className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full bg-slate-100 text-slate-700 italic">
                      {n}
                      <button type="button" onClick={() => setEditingSpecies({ ...editingSpecies, old_scientific_names: (editingSpecies.old_scientific_names || []).filter((_, i) => i !== idx) })}>×</button>
                    </span>
                  ))}
                </div>
                <div className="flex gap-1.5">
                  <input value={editSpOldSciInput} onChange={(e) => setEditSpOldSciInput(e.target.value)} placeholder="Nhập tên khoa học cũ..." className="flex-1 h-8 rounded border border-slate-300 px-2 italic" />
                  <button
                    type="button"
                    onClick={() => {
                      const v = editSpOldSciInput.trim();
                      if (!v) return;
                      setEditingSpecies({ ...editingSpecies, old_scientific_names: [...(editingSpecies.old_scientific_names || []), v] });
                      setEditSpOldSciInput('');
                    }}
                    className="h-8 px-2.5 rounded bg-forest-600 text-white"
                  >
                    + Thêm
                  </button>
                </div>
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Phân loại Việt Nam</label>
                <select value={editingSpecies.vn_classification} onChange={(e) => setEditingSpecies({ ...editingSpecies, vn_classification: e.target.value })} className="w-full h-9 rounded border border-slate-300 px-2 bg-white">
                  {(core?.vnGroups || ['IB', 'IIB', 'Thông thường']).map((g) => (
                    <option key={g} value={g}>{g}</option>
                  ))}
                </select>
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Phụ lục CITES</label>
                <select value={editingSpecies.cites_appendix} onChange={(e) => setEditingSpecies({ ...editingSpecies, cites_appendix: e.target.value })} className="w-full h-9 rounded border border-slate-300 px-2 bg-white">
                  {(core?.citesGroups || ['I', 'II', 'III', 'Không']).map((c) => (
                    <option key={c} value={c}>{c}</option>
                  ))}
                </select>
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Văn bản căn cứ</label>
                <input value={editingSpecies.legal_source || ''} onChange={(e) => setEditingSpecies({ ...editingSpecies, legal_source: e.target.value })} className="w-full h-9 rounded border border-slate-300 px-2.5" />
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Ngày hiệu lực (dd/mm/yyyy)</label>
                <DateInputVN value={editingSpecies.effective_date || ''} onChange={(v) => setEditingSpecies({ ...editingSpecies, effective_date: v })} />
              </div>
              <div className="sm:col-span-2">
                <label className="block font-medium text-slate-700 mb-1">Ghi chú loài</label>
                <input value={editingSpecies.notes || ''} onChange={(e) => setEditingSpecies({ ...editingSpecies, notes: e.target.value })} className="w-full h-9 rounded border border-slate-300 px-2.5" />
              </div>
            </div>
            <div className="p-3 bg-forest-50 border-t border-forest-200 flex justify-end gap-2">
              <button type="button" onClick={() => setEditingSpecies(null)} className="h-9 px-3 rounded-lg border border-slate-300 bg-white text-xs">Hủy</button>
              <button type="submit" className="h-9 px-4 rounded-lg bg-forest-600 text-white text-xs font-medium">Lưu &amp; Đồng bộ loài</button>
            </div>
          </form>
        </div>
      )}

      {/* Edit Code History Row Modal */}
      {editingCodeHist && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center">
          <form
            onSubmit={async (e) => {
              e.preventDefault();
              if (!editingCodeHist.code_number?.trim()) return;
              await db.facility_code_history.put({
                ...createBaseMeta({ id: editingCodeHist.id }),
                facility_id: facility.id,
                code_type: editingCodeHist.code_type || 'Mã số nuôi trồng',
                code_number: editingCodeHist.code_number.trim(),
                event_type: editingCodeHist.event_type || 'Cấp mới',
                event_date: editingCodeHist.event_date || new Date().toISOString().slice(0, 10),
                document_ref: editingCodeHist.document_ref || '',
                note: editingCodeHist.note || ''
              });
              setEditingCodeHist(null);
              showToast('Đã lưu dòng lịch sử mã số!');
            }}
            className="w-full max-w-md bg-white rounded-xl shadow-xl border border-forest-200 overflow-hidden"
          >
            <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
              <h3 className="font-semibold text-forest-900 text-sm">Chi tiết dòng Lịch sử mã số</h3>
              <button type="button" onClick={() => setEditingCodeHist(null)}><X className="w-5 h-5 text-slate-500" /></button>
            </div>
            <div className="p-4 space-y-3 text-xs">
              <div className="grid grid-cols-2 gap-2">
                <select value={editingCodeHist.code_type} onChange={(e) => setEditingCodeHist({ ...editingCodeHist, code_type: e.target.value as any })} className="h-9 rounded border border-slate-300 px-2 bg-white">
                  <option value="Mã số nuôi trồng">Mã số nuôi trồng</option>
                  <option value="Mã CITES BTĐDSH">Mã CITES BTĐDSH</option>
                </select>
                <select value={editingCodeHist.event_type} onChange={(e) => setEditingCodeHist({ ...editingCodeHist, event_type: e.target.value as any })} className="h-9 rounded border border-slate-300 px-2 bg-white">
                  <option value="Cấp mới">Cấp mới</option>
                  <option value="Cấp lại">Cấp lại</option>
                  <option value="Tạm ngừng">Tạm ngừng</option>
                  <option value="Đã thay thế">Đã thay thế</option>
                  <option value="Đã thu hồi">Đã thu hồi</option>
                  <option value="Gia hạn">Gia hạn</option>
                </select>
              </div>
              <div className="grid grid-cols-2 gap-2">
                <input required value={editingCodeHist.code_number || ''} onChange={(e) => setEditingCodeHist({ ...editingCodeHist, code_number: e.target.value })} placeholder="Số hiệu mã *" className="h-9 rounded border border-slate-300 px-2.5 font-mono" />
                <DateInputVN value={editingCodeHist.event_date || ''} onChange={(v) => setEditingCodeHist({ ...editingCodeHist, event_date: v })} />
              </div>
              <input value={editingCodeHist.document_ref || ''} onChange={(e) => setEditingCodeHist({ ...editingCodeHist, document_ref: e.target.value })} placeholder="Văn bản căn cứ" className="w-full h-9 rounded border border-slate-300 px-2.5" />
              <input value={editingCodeHist.note || ''} onChange={(e) => setEditingCodeHist({ ...editingCodeHist, note: e.target.value })} placeholder="Ghi chú..." className="w-full h-9 rounded border border-slate-300 px-2.5" />
            </div>
            <div className="p-3 bg-forest-50 border-t border-forest-200 flex justify-end gap-2">
              <button type="button" onClick={() => setEditingCodeHist(null)} className="h-9 px-3 rounded-lg border border-slate-300 bg-white text-xs">Hủy</button>
              <button type="submit" className="h-9 px-4 rounded-lg bg-forest-600 text-white text-xs font-medium">Lưu</button>
            </div>
          </form>
        </div>
      )}

      {/* Edit / Add Violation Modal (with Đối tượng xử phạt & Căn cứ xử phạt, no Mức phạt) */}
      {editingViolation && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center overflow-y-auto">
          <form
            onSubmit={async (e) => {
              e.preventDefault();
              if (!editingViolation.decision_number?.trim()) return;
              await db.violations.put({
                ...createBaseMeta({ id: editingViolation.id }),
                facility_id: facility.id,
                decision_number: editingViolation.decision_number.trim(),
                decision_date: editingViolation.decision_date || '',
                authority: editingViolation.authority || '',
                subject: editingViolation.subject || '',
                act: editingViolation.act || '',
                legal_basis: editingViolation.legal_basis || '',
                fine_amount: editingViolation.fine_amount || 0,
                status: editingViolation.status || 'Đang xử lý',
                note: editingViolation.note || ''
              });
              // Tự động cập nhật trạng thái cơ sở thành "Đã xử phạt" khi thêm/lưu Quyết định xử phạt
              setForm((prev) => ({ ...prev, violation_status: 'Đã xử phạt' }));
              await db.facilities.update(facility.id, {
                violation_status: 'Đã xử phạt',
                updated_at: new Date().toISOString(),
                version: (facility.version || 1) + 1
              });
              setEditingViolation(null);
              showToast('Đã lưu quyết định xử lý vi phạm và tự động cập nhật trạng thái "Đã xử phạt"!');
            }}
            className="w-full max-w-lg bg-white rounded-xl shadow-xl border border-forest-200 overflow-hidden"
          >
            <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
              <h3 className="font-semibold text-forest-900 text-sm">Chi tiết Quyết định xử lý vi phạm</h3>
              <button type="button" onClick={() => setEditingViolation(null)}><X className="w-5 h-5 text-slate-500" /></button>
            </div>
            <div className="p-4 grid sm:grid-cols-2 gap-3 text-xs">
              <div>
                <label className="block font-medium text-slate-700 mb-1">Số quyết định *</label>
                <input required value={editingViolation.decision_number || ''} onChange={(e) => setEditingViolation({ ...editingViolation, decision_number: e.target.value })} className="w-full h-9 rounded border border-slate-300 px-2.5" />
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Ngày ban hành (dd/mm/yyyy)</label>
                <DateInputVN value={editingViolation.decision_date || ''} onChange={(v) => setEditingViolation({ ...editingViolation, decision_date: v })} />
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Đối tượng xử phạt</label>
                <input value={editingViolation.subject || ''} onChange={(e) => setEditingViolation({ ...editingViolation, subject: e.target.value })} className="w-full h-9 rounded border border-slate-300 px-2.5" />
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Cơ quan ban hành</label>
                <input value={editingViolation.authority || ''} onChange={(e) => setEditingViolation({ ...editingViolation, authority: e.target.value })} className="w-full h-9 rounded border border-slate-300 px-2.5" />
              </div>
              <div className="sm:col-span-2">
                <label className="block font-medium text-slate-700 mb-1">Hành vi vi phạm</label>
                <textarea rows={2} value={editingViolation.act || ''} onChange={(e) => setEditingViolation({ ...editingViolation, act: e.target.value })} className="w-full rounded border border-slate-300 p-2" />
              </div>
              <div className="sm:col-span-2">
                <label className="block font-medium text-slate-700 mb-1">Căn cứ xử phạt</label>
                <input value={editingViolation.legal_basis || ''} onChange={(e) => setEditingViolation({ ...editingViolation, legal_basis: e.target.value })} className="w-full h-9 rounded border border-slate-300 px-2.5" />
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Trạng thái xử lý</label>
                <select value={editingViolation.status || 'Đang xử lý'} onChange={(e) => setEditingViolation({ ...editingViolation, status: e.target.value })} className="w-full h-9 rounded border border-slate-300 px-2 bg-white">
                  <option>Đang xử lý</option>
                  <option>Đã xử lý</option>
                </select>
              </div>
            </div>
            <div className="p-3 bg-forest-50 border-t border-forest-200 flex justify-end gap-2">
              <button type="button" onClick={() => setEditingViolation(null)} className="h-9 px-3 rounded-lg border border-slate-300 bg-white text-xs">Hủy</button>
              <button type="submit" className="h-9 px-4 rounded-lg bg-forest-600 text-white text-xs font-medium">Lưu quyết định</button>
            </div>
          </form>
        </div>
      )}

      {/* Owner History Add/Edit Modal */}
      {editingOwnerHist && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center">
          <form
            onSubmit={async (e) => {
              e.preventDefault();
              if (!editingOwnerHist.owner_name?.trim()) return;
              await db.facility_owner_history.put({
                ...createBaseMeta({ id: editingOwnerHist.id }),
                facility_id: facility.id,
                owner_name: editingOwnerHist.owner_name.trim(),
                owner_cccd: editingOwnerHist.owner_cccd || '',
                owner_phone: editingOwnerHist.owner_phone || '',
                owner_address: editingOwnerHist.owner_address || '',
                from_period: editingOwnerHist.from_period || '',
                to_period: editingOwnerHist.to_period || '',
                note: editingOwnerHist.note || ''
              });
              setEditingOwnerHist(null);
              showToast('Đã lưu thông tin chủ sở hữu cũ!');
            }}
            className="w-full max-w-md bg-white rounded-xl shadow-xl border border-forest-200 overflow-hidden"
          >
            <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
              <h3 className="font-semibold text-forest-900 text-sm">Thông tin Chủ sở hữu cũ</h3>
              <button type="button" onClick={() => setEditingOwnerHist(null)}><X className="w-5 h-5 text-slate-500" /></button>
            </div>
            <div className="p-4 space-y-2.5 text-xs">
              <input required value={editingOwnerHist.owner_name || ''} onChange={(e) => setEditingOwnerHist({ ...editingOwnerHist, owner_name: e.target.value })} placeholder="Họ tên chủ sở hữu cũ *" className="w-full h-9 rounded border border-slate-300 px-2.5" />
              <div className="grid grid-cols-2 gap-2">
                <input value={editingOwnerHist.from_period || ''} onChange={(e) => setEditingOwnerHist({ ...editingOwnerHist, from_period: e.target.value })} placeholder="Từ (yyyy / mm/yyyy / dd-mm-yyyy)" className="h-9 rounded border border-slate-300 px-2.5" />
                <input value={editingOwnerHist.to_period || ''} onChange={(e) => setEditingOwnerHist({ ...editingOwnerHist, to_period: e.target.value })} placeholder="Đến (yyyy / mm/yyyy / dd-mm-yyyy)" className="h-9 rounded border border-slate-300 px-2.5" />
              </div>
              <div className="grid grid-cols-2 gap-2">
                <input value={editingOwnerHist.owner_cccd || ''} onChange={(e) => setEditingOwnerHist({ ...editingOwnerHist, owner_cccd: e.target.value })} placeholder="CCCD" className="h-9 rounded border border-slate-300 px-2.5" />
                <input value={editingOwnerHist.owner_phone || ''} onChange={(e) => setEditingOwnerHist({ ...editingOwnerHist, owner_phone: e.target.value })} placeholder="Điện thoại" className="h-9 rounded border border-slate-300 px-2.5" />
              </div>
              <input value={editingOwnerHist.owner_address || ''} onChange={(e) => setEditingOwnerHist({ ...editingOwnerHist, owner_address: e.target.value })} placeholder="Địa chỉ chủ sở hữu cũ..." className="w-full h-9 rounded border border-slate-300 px-2.5" />
              <input value={editingOwnerHist.note || ''} onChange={(e) => setEditingOwnerHist({ ...editingOwnerHist, note: e.target.value })} placeholder="Ghi chú..." className="w-full h-9 rounded border border-slate-300 px-2.5" />
            </div>
            <div className="p-3 bg-forest-50 border-t border-forest-200 flex justify-end gap-2">
              <button type="button" onClick={() => setEditingOwnerHist(null)} className="h-9 px-3 rounded-lg border border-slate-300 bg-white text-xs">Hủy</button>
              <button type="submit" className="h-9 px-4 rounded-lg bg-forest-600 text-white text-xs font-medium">Lưu</button>
            </div>
          </form>
        </div>
      )}

      {/* Add Species to Facility Modal */}
      {addingSpeciesModal && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center">
          <form
            onSubmit={async (e) => {
              e.preventDefault();
              if (!newSpId) return;
              const fsId = crypto.randomUUID();
              await db.transaction('rw', [db.facility_species, db.inventory], async () => {
                await db.facility_species.put({
                  ...createBaseMeta({ id: fsId }),
                  facility_id: facility.id,
                  species_id: newSpId,
                  purpose: newSpPurpose
                });
                await db.inventory.put({
                  ...createBaseMeta(),
                  facility_species_id: fsId,
                  facility_id: facility.id,
                  species_id: newSpId,
                  bm_duc: 0, bm_cai: 0, k_duc: 0, k_cai: 0, k_cxd: 0, total: 0
                });
              });
              setAddingSpeciesModal(false);
              setNewSpId('');
              setNewSpSearch('');
              showToast('Đã thêm loài nuôi vào cơ sở!');
            }}
            className="w-full max-w-md bg-white rounded-xl shadow-xl border border-forest-200 overflow-hidden"
          >
            <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
              <h3 className="font-semibold text-forest-900 text-sm">Thêm loài nuôi vào cơ sở</h3>
              <button type="button" onClick={() => setAddingSpeciesModal(false)}><X className="w-5 h-5 text-slate-500" /></button>
            </div>
            <div className="p-4 space-y-3 text-xs">
              <div>
                <label className="block font-medium text-slate-700 mb-1">Tìm &amp; chọn loài động vật *</label>
                <input
                  value={newSpSearch}
                  onChange={(e) => {
                    setNewSpSearch(e.target.value);
                    setNewSpId('');
                  }}
                  placeholder="Gõ tên tiếng Việt, tên khoa học hoặc tên khác..."
                  className="w-full h-9 rounded border border-slate-300 px-2.5"
                />
                <div className="mt-1.5 max-h-40 overflow-y-auto border border-forest-200 rounded-lg divide-y divide-forest-100">
                  {speciesList
                    .filter((s) => {
                      const q = newSpSearch.trim().toLowerCase();
                      if (!q) return true;
                      return `${s.vietnamese_name} ${s.scientific_name} ${(s.other_names || []).join(' ')}`
                        .toLowerCase()
                        .includes(q);
                    })
                    .slice(0, 30)
                    .map((s) => (
                      <button
                        type="button"
                        key={s.id}
                        onClick={() => {
                          setNewSpId(s.id);
                          setNewSpSearch(`${s.vietnamese_name} (${s.scientific_name})`);
                        }}
                        className={`w-full px-2.5 py-1.5 text-left hover:bg-forest-50 flex items-center justify-between ${
                          newSpId === s.id ? 'bg-forest-100 font-semibold text-forest-900' : ''
                        }`}
                      >
                        <span>
                          {s.vietnamese_name} <i className="text-slate-500">({s.scientific_name})</i>
                        </span>
                        <span className="text-[10px] text-forest-700">
                          {s.vn_classification} · CITES {s.cites_appendix}
                        </span>
                      </button>
                    ))}
                </div>
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Mục đích nuôi</label>
                <select value={newSpPurpose} onChange={(e) => setNewSpPurpose(e.target.value)} className="w-full h-9 rounded border border-slate-300 px-2.5 bg-white">
                  {purposes.map((p) => <option key={p.id} value={p.code}>[{p.code}] {p.name}</option>)}
                </select>
              </div>
            </div>
            <div className="p-3 bg-forest-50 border-t border-forest-200 flex justify-end gap-2">
              <button type="button" onClick={() => setAddingSpeciesModal(false)} className="h-9 px-3 rounded-lg border border-slate-300 bg-white text-xs">Hủy</button>
              <button type="submit" className="h-9 px-4 rounded-lg bg-forest-600 text-white text-xs font-medium">Thêm loài</button>
            </div>
          </form>
        </div>
      )}

      {/* Legal Doc Modal */}
      {legalDocModal && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center overflow-y-auto">
          <form
            onSubmit={async (e) => {
              e.preventDefault();
              if (!legalDocModal.doc_number?.trim()) return;
              const docId = legalDocModal.id || crypto.randomUUID();
              let extraMeta: Partial<DocumentLink> = {};
              if (legalDocModal.pendingFile) {
                const folderMeta = buildFolderMetaForAttachment({
                  managementUnit: form.management_unit,
                  facilityName: form.facility_name,
                  ownerName: form.owner_name,
                  speciesNames: facilitySpeciesNames,
                  docCategory: legalDocModal.doc_category || 'Giấy tờ pháp lý',
                  docNumber: legalDocModal.doc_number.trim(),
                  issueDate: legalDocModal.issue_date
                });
                const queued = await queueBinaryAttachment({
                  file: legalDocModal.pendingFile,
                  entity_type: 'document',
                  entity_id: docId,
                  facility_id: facility.id,
                  folder_meta: folderMeta
                });
                extraMeta = {
                  file_name: queued.fileName,
                  mime_type: queued.mimeType,
                  file_size: queued.fileSize,
                  drive_file_id: `pending:${queued.pendingId}`,
                  local_rel_path: queued.localRelPath,
                  thumbnail_data_url: queued.thumbnailDataUrl,
                  preview_data_url: undefined
                };
              }
              await db.documents.put({
                ...createBaseMeta({ id: docId }),
                facility_id: facility.id,
                doc_type: 'license',
                doc_category: legalDocModal.doc_category || 'CITES',
                doc_number: legalDocModal.doc_number.trim(),
                issue_date: legalDocModal.issue_date || '',
                authority: legalDocModal.authority || '',
                expiry_date: legalDocModal.expiry_date || '',
                species_id: legalDocModal.species_id || '',
                transaction_id: legalDocModal.transaction_id || '',
                file_name: extraMeta.file_name || legalDocModal.file_name || `${legalDocModal.doc_number.trim()}.pdf`,
                mime_type: extraMeta.mime_type || legalDocModal.mime_type || 'application/pdf',
                file_size: extraMeta.file_size || legalDocModal.file_size,
                drive_file_id: extraMeta.drive_file_id || legalDocModal.drive_file_id || '',
                drive_folder_id: legalDocModal.drive_folder_id,
                drive_folder_url: legalDocModal.drive_folder_url,
                local_rel_path: extraMeta.local_rel_path || legalDocModal.local_rel_path,
                thumbnail_data_url: extraMeta.thumbnail_data_url || legalDocModal.thumbnail_data_url,
                drive_url: legalDocModal.drive_url || '',
                drive_folder: 'DOCUMENTS',
                note: legalDocModal.note || ''
              });
              setLegalDocModal(null);
              showToast(
                legalDocModal.pendingFile
                  ? 'Đã lưu giấy tờ & đưa file vào hàng đợi tải lên Google Drive!'
                  : 'Đã lưu giấy tờ pháp lý!'
              );
            }}
            className="w-full max-w-lg bg-white rounded-xl shadow-xl border border-forest-200 overflow-hidden"
          >
            <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
              <h3 className="font-semibold text-forest-900 text-sm">Thông tin Giấy tờ pháp lý</h3>
              <button type="button" onClick={() => setLegalDocModal(null)}><X className="w-5 h-5 text-slate-500" /></button>
            </div>
            <div className="p-4 grid sm:grid-cols-2 gap-3 text-xs">
              <select value={legalDocModal.doc_category || ''} onChange={(e) => setLegalDocModal({ ...legalDocModal, doc_category: e.target.value })} className="h-9 rounded border border-slate-300 px-2 bg-white">
                {docCategories.map((c) => <option key={c} value={c}>{c}</option>)}
              </select>
              <input required value={legalDocModal.doc_number || ''} onChange={(e) => setLegalDocModal({ ...legalDocModal, doc_number: e.target.value })} placeholder="Số hiệu giấy tờ *" className="h-9 rounded border border-slate-300 px-2.5" />
              <DateInputVN value={legalDocModal.issue_date || ''} onChange={(v) => setLegalDocModal({ ...legalDocModal, issue_date: v })} placeholder="Ngày cấp (dd/mm/yyyy)" />
              <DateInputVN value={legalDocModal.expiry_date || ''} onChange={(v) => setLegalDocModal({ ...legalDocModal, expiry_date: v })} placeholder="Ngày hết hạn (dd/mm/yyyy)" />
              <input value={legalDocModal.authority || ''} onChange={(e) => setLegalDocModal({ ...legalDocModal, authority: e.target.value })} placeholder="Cơ quan cấp" className="sm:col-span-2 h-9 rounded border border-slate-300 px-2.5" />
              <div className="sm:col-span-2 flex flex-wrap items-center gap-2">
                <label className="h-9 px-3 rounded-lg bg-forest-600 text-white font-medium inline-flex items-center gap-1.5 cursor-pointer">
                  <Upload className="w-3.5 h-3.5" /> Chọn ảnh / PDF đính kèm
                  <input
                    type="file"
                    accept="image/*,.pdf"
                    className="hidden"
                    onChange={(e) => {
                      const f = e.target.files?.[0];
                      if (!f) return;
                      setLegalDocModal((prev) => (prev ? { ...prev, file_name: f.name, pendingFile: f } : null));
                    }}
                  />
                </label>
                <span className="text-[11px] text-slate-600 truncate">
                  {legalDocModal.pendingFile ? `Đã chọn: ${legalDocModal.pendingFile.name}` : legalDocModal.file_name || 'Chưa chọn file'}
                </span>
              </div>
              <input value={legalDocModal.drive_url || ''} onChange={(e) => setLegalDocModal({ ...legalDocModal, drive_url: e.target.value })} placeholder="Hoặc dán Link Google Drive thủ công..." className="sm:col-span-2 h-9 rounded border border-slate-300 px-2.5" />
            </div>
            <div className="p-3 bg-forest-50 border-t border-forest-200 flex justify-end gap-2">
              <button type="button" onClick={() => setLegalDocModal(null)} className="h-9 px-3 rounded-lg border border-slate-300 bg-white text-xs">Hủy</button>
              <button type="submit" className="h-9 px-4 rounded-lg bg-forest-600 text-white text-xs font-medium">Lưu giấy tờ</button>
            </div>
          </form>
        </div>
      )}

      {/* Photo Modal */}
      {photoModal && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center">
          <form
            onSubmit={async (e) => {
              e.preventDefault();
              if (!photoModal.title?.trim()) return;
              const photoId = photoModal.id || crypto.randomUUID();
              let extraMeta: Partial<DocumentLink> = {};
              if (photoModal.pendingFile) {
                const folderMeta = buildFolderMetaForAttachment({
                  managementUnit: form.management_unit,
                  facilityName: form.facility_name,
                  ownerName: form.owner_name,
                  speciesNames: facilitySpeciesNames,
                  docCategory: 'photo',
                  fallbackLabel: photoModal.title.trim(),
                  issueDate: photoModal.captured_date
                });
                const queued = await queueBinaryAttachment({
                  file: photoModal.pendingFile,
                  entity_type: 'document',
                  entity_id: photoId,
                  facility_id: facility.id,
                  folder_meta: folderMeta
                });
                extraMeta = {
                  file_name: queued.fileName,
                  mime_type: queued.mimeType,
                  file_size: queued.fileSize,
                  drive_file_id: `pending:${queued.pendingId}`,
                  local_rel_path: queued.localRelPath,
                  thumbnail_data_url: queued.thumbnailDataUrl,
                  preview_data_url: undefined
                };
              }
              await db.documents.put({
                ...createBaseMeta({ id: photoId }),
                facility_id: facility.id,
                doc_type: 'photo',
                title: photoModal.title.trim(),
                captured_date: photoModal.captured_date || '',
                file_name: extraMeta.file_name || photoModal.file_name || `${photoModal.title.trim()}.jpg`,
                mime_type: extraMeta.mime_type || 'image/jpeg',
                file_size: extraMeta.file_size || photoModal.file_size,
                drive_file_id: extraMeta.drive_file_id || photoModal.drive_file_id || '',
                drive_folder_id: photoModal.drive_folder_id,
                drive_folder_url: photoModal.drive_folder_url,
                local_rel_path: extraMeta.local_rel_path || photoModal.local_rel_path,
                thumbnail_data_url: extraMeta.thumbnail_data_url || photoModal.thumbnail_data_url,
                drive_url: photoModal.drive_url || '',
                drive_folder: 'PHOTOS',
                note: photoModal.note || ''
              });
              setPhotoModal(null);
              showToast(
                photoModal.pendingFile
                  ? 'Đã nén ảnh (≤2000px) & đưa vào hàng đợi đồng bộ lên Google Drive!'
                  : 'Đã lưu hình ảnh cơ sở!'
              );
            }}
            className="w-full max-w-md bg-white rounded-xl shadow-xl border border-forest-200 overflow-hidden"
          >
            <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
              <h3 className="font-semibold text-forest-900 text-sm">Hình ảnh thực địa cơ sở</h3>
              <button type="button" onClick={() => setPhotoModal(null)}><X className="w-5 h-5 text-slate-500" /></button>
            </div>
            <div className="p-4 space-y-2.5 text-xs">
              <input required value={photoModal.title || ''} onChange={(e) => setPhotoModal({ ...photoModal, title: e.target.value })} placeholder="Tên / Mô tả ảnh *" className="w-full h-9 rounded border border-slate-300 px-2.5" />
              <DateInputVN value={photoModal.captured_date || ''} onChange={(v) => setPhotoModal({ ...photoModal, captured_date: v })} placeholder="Ngày chụp (dd/mm/yyyy)" />
              <input value={photoModal.drive_url || ''} onChange={(e) => setPhotoModal({ ...photoModal, drive_url: e.target.value })} placeholder="Link Google Drive" className="w-full h-9 rounded border border-slate-300 px-2.5" />
              <input
                type="file"
                accept="image/*"
                onChange={(e) => {
                  const file = e.target.files?.[0];
                  if (!file) return;
                  setPhotoModal((prev) => (prev ? { ...prev, file_name: file.name, pendingFile: file } : null));
                }}
              />
              <input value={photoModal.note || ''} onChange={(e) => setPhotoModal({ ...photoModal, note: e.target.value })} placeholder="Ghi chú..." className="w-full h-9 rounded border border-slate-300 px-2.5" />
            </div>
            <div className="p-3 bg-forest-50 border-t border-forest-200 flex justify-end gap-2">
              <button type="button" onClick={() => setPhotoModal(null)} className="h-9 px-3 rounded-lg border border-slate-300 bg-white text-xs">Hủy</button>
              <button type="submit" className="h-9 px-4 rounded-lg bg-forest-600 text-white text-xs font-medium">Lưu hình ảnh</button>
            </div>
          </form>
        </div>
      )}

      {/* Modal đề xuất Lưu thay đổi hay Không lưu khi quay lại danh sách */}
      {leaveModalOpen && (
        <div
          className="fixed inset-0 z-[70] bg-black/50 p-4 grid place-items-center"
          onClick={() => setLeaveModalOpen(false)}
        >
          <div
            className="w-full max-w-md bg-white rounded-xl shadow-2xl border border-amber-300 overflow-hidden"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="px-4 py-3 bg-amber-50 border-b border-amber-200 font-semibold text-amber-900 text-sm">
              Lưu thay đổi hồ sơ cơ sở nuôi?
            </div>
            <div className="p-4 text-sm text-slate-700">
              Bạn đã thay đổi thông tin của cơ sở <b>{form.facility_name}</b> nhưng chưa lưu. Bạn muốn <b>Lưu thay đổi</b> hay <b>Không lưu</b>?
            </div>
            <div className="p-3 bg-slate-50 border-t border-slate-200 flex flex-wrap justify-end gap-2">
              <button
                type="button"
                onClick={() => setLeaveModalOpen(false)}
                className="h-9 px-3 rounded-lg border border-slate-300 bg-white text-slate-700 text-xs font-medium"
              >
                Ở lại sửa tiếp
              </button>
              <button
                type="button"
                onClick={() => {
                  setLeaveModalOpen(false);
                  setDirty(false);
                  onDirtyChange?.(false);
                  onBack();
                }}
                className="h-9 px-3 rounded-lg border border-red-200 bg-red-50 text-red-700 hover:bg-red-100 text-xs font-medium"
              >
                Không lưu
              </button>
              <button
                type="button"
                onClick={async () => {
                  await handleSaveAllChanges();
                  setLeaveModalOpen(false);
                  onDirtyChange?.(false);
                  onBack();
                }}
                className="h-9 px-4 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-xs font-semibold"
              >
                Lưu thay đổi
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Unified Attachment Viewer & Uploader Modal (Supports CCCD, ĐKKD, MST, Codes, Violations, Docs, Photos) */}
      {attachmentViewer && (
        <div className="fixed inset-0 z-[60] bg-black/65 p-4 grid place-items-center" onClick={() => setAttachmentViewer(null)}>
          <div className="w-full max-w-2xl bg-white rounded-xl shadow-2xl overflow-hidden" onClick={(e) => e.stopPropagation()}>
            <div className="flex items-center justify-between p-3.5 border-b border-forest-200">
              <div>
                <div className="font-semibold text-forest-900 text-sm">{attachmentViewer.title}</div>
                <div className="text-xs text-slate-500">{attachmentViewer.subtitle}</div>
              </div>
              <button onClick={() => setAttachmentViewer(null)} className="w-8 h-8 grid place-items-center rounded-lg hover:bg-slate-100"><X className="w-5 h-5" /></button>
            </div>
            <div className="p-4 bg-forest-50 space-y-3">
              {(attachmentViewer.resolvedUrl || attachmentViewer.previewDataUrl) ? (
                <div className="bg-black/90 rounded-lg overflow-hidden grid place-items-center max-h-[55vh] relative">
                  {attachmentViewer.mimeType === 'application/x-pdf-pages' && attachmentViewer.resolvedPageUrls?.length ? (
                    <div className="w-full max-h-[55vh] overflow-y-auto bg-slate-900 p-2 space-y-2">
                      <div className="text-center text-[11px] text-slate-300">
                        Bản PDF nén nhẹ xem Offline ({attachmentViewer.resolvedPageUrls.length}
                        {attachmentViewer.resolvedTotalPages && attachmentViewer.resolvedTotalPages > attachmentViewer.resolvedPageUrls.length
                          ? `/${attachmentViewer.resolvedTotalPages}`
                          : ''}{' '}
                        trang)
                      </div>
                      {attachmentViewer.resolvedPageUrls.map((pUrl, idx) => (
                        <div key={idx} className="space-y-1">
                          <img src={pUrl} alt={`Trang ${idx + 1}`} className="w-full rounded bg-white object-contain" />
                          <div className="text-center text-[10px] text-slate-400">Trang {idx + 1}</div>
                        </div>
                      ))}
                    </div>
                  ) : attachmentViewer.mimeType === 'application/pdf' || attachmentViewer.fileName?.toLowerCase().endsWith('.pdf') ? (
                    <iframe
                      src={attachmentViewer.resolvedUrl || attachmentViewer.previewDataUrl}
                      title={attachmentViewer.title}
                      className="w-full h-[50vh] bg-white"
                    />
                  ) : (
                    <img
                      src={attachmentViewer.resolvedUrl || attachmentViewer.previewDataUrl}
                      alt={attachmentViewer.title}
                      className="max-h-[52vh] object-contain"
                    />
                  )}
                  {attachmentViewer.resolvedSource && (
                    <span className="absolute top-2 right-2 px-2 py-0.5 rounded bg-black/70 text-white text-[10px]">
                      Nguồn:{' '}
                      {attachmentViewer.resolvedSource === 'windows_disk'
                        ? 'Ổ cứng Windows'
                        : attachmentViewer.resolvedSource === 'offline_cache'
                          ? 'Đệm xem Offline'
                          : attachmentViewer.resolvedSource === 'pending_upload'
                            ? 'Chờ đẩy lên Drive'
                            : attachmentViewer.resolvedSource === 'google_drive'
                              ? 'Google Drive'
                              : 'Bản lưu máy'}
                    </span>
                  )}
                </div>
              ) : (
                <div className="h-48 rounded-lg border-2 border-dashed border-forest-300 bg-white grid place-items-center text-center p-4 text-xs text-slate-600">
                  <div>
                    {attachmentViewer.fileName?.endsWith('.pdf') ? (
                      <FileText className="w-9 h-9 mx-auto mb-2 text-forest-500" />
                    ) : (
                      <ImageIcon className="w-9 h-9 mx-auto mb-2 text-forest-500" />
                    )}
                    <p className="font-medium text-forest-900">{attachmentViewer.fileName || 'Chưa tải file đính kèm'}</p>
                    <p className="text-slate-500 mt-1">Chọn ảnh/PDF từ máy để tự động đưa vào hàng đợi đồng bộ lên cây thư mục QL_DVHD/HoSo/...</p>
                  </div>
                </div>
              )}

              {attachmentViewer.canSaveToFacility && (
                <div className="bg-white rounded-lg border border-forest-200 p-3 space-y-2 text-xs">
                  <div className="flex flex-wrap items-center gap-2">
                    <label className="h-8 px-3 rounded-lg bg-forest-600 text-white font-medium inline-flex items-center gap-1.5 cursor-pointer">
                      <Upload className="w-3.5 h-3.5" /> Tải ảnh / PDF từ máy
                      <input
                        type="file"
                        accept="image/*,.pdf"
                        className="hidden"
                        onChange={(e) => {
                          const f = e.target.files?.[0];
                          if (!f) return;
                          const localPreview = URL.createObjectURL(f);
                          setAttachmentViewer((prev) =>
                            prev
                              ? {
                                  ...prev,
                                  fileName: f.name,
                                  mimeType: f.type,
                                  resolvedUrl: localPreview,
                                  resolvedSource: 'pending_upload',
                                  pendingFile: f
                                }
                              : null
                          );
                        }}
                      />
                    </label>
                    <input
                      value={attachmentViewer.driveUrl}
                      onChange={(e) => setAttachmentViewer({ ...attachmentViewer, driveUrl: e.target.value })}
                      placeholder="Hoặc dán đường dẫn Google Drive..."
                      className="flex-1 h-8 rounded border border-slate-300 px-2"
                    />
                  </div>
                </div>
              )}
            </div>
            <div className="p-3 border-t border-forest-200 flex flex-wrap justify-end gap-2">
              <button
                type="button"
                onClick={async () => {
                  const existingAtt = form.attachments?.[attachmentViewer.key];
                  // Reuse existing valid drive_folder_url without creating duplicate folders!
                  if (existingAtt?.drive_folder_id && existingAtt?.drive_folder_url) {
                    window.open(existingAtt.drive_folder_url, '_blank', 'noopener,noreferrer');
                    return;
                  }
                  const token = getSessionDriveToken();
                  const folderMeta = buildFolderMetaForAttachment({
                    managementUnit: form.management_unit,
                    facilityName: form.facility_name,
                    ownerName: form.owner_name,
                    speciesNames: facilitySpeciesNames,
                    docCategory: attachmentViewer.key,
                    fallbackLabel: attachmentViewer.title
                  });
                  const relDir = `QL_DVHD/HoSo/${folderMeta.management_unit}/${folderMeta.facility_folder}/${folderMeta.doc_category_folder}/${folderMeta.doc_item_folder}`;
                  if (isWindowsDesktop()) {
                    const win = await getSavedWindowsMirrorHandle();
                    if (win.handle && win.permissionState === 'granted') {
                      await ensureDirectoryBranchOnLocalMirror(win.handle, relDir);
                    }
                  }
                  if (token && navigator.onLine) {
                    try {
                      const tree = await ensureQlDvhdTree(token, getStoredDriveFolderId());
                      const branch = await ensureDocumentBranchOnDrive(
                        token,
                        tree.hoSoFolderId,
                        folderMeta,
                        form.drive_folder_id
                      );
                      // Persist facility drive_folder_id + drive_unit_folder_id & attachment drive_folder_id immediately!
                      const nextAtt = {
                        ...(existingAtt || {
                          file_name: attachmentViewer.fileName || attachmentViewer.title,
                          drive_url: attachmentViewer.driveUrl || branch.leafFolderUrl
                        }),
                        drive_folder_id: branch.leafFolderId,
                        drive_folder_url: branch.leafFolderUrl
                      };
                      const nextAttachments = {
                        ...(form.attachments || {}),
                        [attachmentViewer.key]: nextAtt
                      };
                      setForm((prev) => ({
                        ...prev,
                        drive_folder_id: branch.facilityFolderId,
                        drive_unit_folder_id: branch.unitFolderId,
                        drive_folder_url: branch.facilityFolderUrl,
                        attachments: nextAttachments
                      }));
                      await db.facilities.update(facility.id, {
                        drive_folder_id: branch.facilityFolderId,
                        drive_unit_folder_id: branch.unitFolderId,
                        drive_folder_url: branch.facilityFolderUrl,
                        local_folder_rel_path: `QL_DVHD/HoSo/${folderMeta.management_unit}/${folderMeta.facility_folder}`,
                        attachments: nextAttachments,
                        updated_at: new Date().toISOString(),
                        version: (facility.version || 1) + 1
                      });
                      setAttachmentViewer((prev) =>
                        prev ? { ...prev, driveFolderUrl: branch.leafFolderUrl } : null
                      );
                      window.open(branch.leafFolderUrl, '_blank', 'noopener,noreferrer');
                      return;
                    } catch {
                      // fallback to stored link
                    }
                  }
                  const targetUrl = attachmentViewer.driveFolderUrl || attachmentViewer.driveUrl || 'https://drive.google.com/drive/my-drive';
                  window.open(targetUrl, '_blank', 'noopener,noreferrer');
                }}
                className="h-9 px-3 rounded-lg border border-forest-300 text-forest-800 text-xs font-medium inline-flex items-center gap-1.5 hover:bg-forest-50"
              >
                <ExternalLink className="w-4 h-4" /> Mở thư mục Drive
              </button>
              {attachmentViewer.canSaveToFacility && (
                <button
                  onClick={async () => {
                    const existing = form.attachments?.[attachmentViewer.key];
                    let nextAtt = {
                      ...(existing || {}),
                      file_name: attachmentViewer.fileName || attachmentViewer.title,
                      drive_url: attachmentViewer.driveUrl || existing?.drive_url || '',
                      drive_folder_url: attachmentViewer.driveFolderUrl || existing?.drive_folder_url
                    };
                    if (attachmentViewer.pendingFile) {
                      const folderMeta = buildFolderMetaForAttachment({
                        managementUnit: form.management_unit,
                        facilityName: form.facility_name,
                        ownerName: form.owner_name,
                        speciesNames: facilitySpeciesNames,
                        docCategory: attachmentViewer.key,
                        fallbackLabel: attachmentViewer.title
                      });
                      const queued = await queueBinaryAttachment({
                        file: attachmentViewer.pendingFile,
                        entity_type: 'facility_attachment',
                        entity_id: facility.id,
                        attachment_key: attachmentViewer.key,
                        facility_id: facility.id,
                        folder_meta: folderMeta
                      });
                      nextAtt = {
                        ...nextAtt,
                        file_name: queued.fileName,
                        mime_type: queued.mimeType,
                        file_size: queued.fileSize,
                        drive_file_id: `pending:${queued.pendingId}`,
                        local_rel_path: queued.localRelPath,
                        thumbnail_data_url: queued.thumbnailDataUrl,
                        preview_data_url: undefined
                      };
                    }
                    const nextAttachments = {
                      ...(form.attachments || {}),
                      [attachmentViewer.key]: nextAtt
                    };
                    setForm((prev) => ({ ...prev, attachments: nextAttachments }));
                    await db.facilities.update(facility.id, {
                      attachments: nextAttachments,
                      updated_at: new Date().toISOString(),
                      version: (facility.version || 1) + 1,
                      sync_status: 'pending'
                    });
                    setAttachmentViewer(null);
                    showToast(
                      attachmentViewer.pendingFile
                        ? `Đã lưu "${nextAtt.file_name}" vào hàng đợi đồng bộ Google Drive (Luồng 2)!`
                        : `Đã lưu tệp đính kèm cho "${attachmentViewer.title}"!`
                    );
                  }}
                  className="h-9 px-4 rounded-lg bg-forest-600 text-white text-xs font-medium"
                >
                  Lưu tệp đính kèm
                </button>
              )}
              <button onClick={() => setAttachmentViewer(null)} className="h-9 px-3 rounded-lg border border-slate-300 text-xs font-medium">Đóng</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
