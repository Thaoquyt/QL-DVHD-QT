import React, { useEffect, useState } from 'react';
import { useConfirm } from '../components/ConfirmProvider';
import { useLiveQuery } from 'dexie-react-hooks';
import {
  Cloud,
  Laptop,
  Database,
  Download,
  Upload,
  HardDrive,
  GitCompareArrows,
  Merge,
  RotateCcw,
  Trash2,
  AlertTriangle,
  Smartphone,
  FileCheck2
} from 'lucide-react';
import {
  resolveConflict,
  savePendingConflictsToDb,
  processAttachment,
  compressImage,
  requestGoogleDriveAccessToken,
  fetchGoogleDriveAccountEmail,
  revokeGoogleDriveAccessToken,
  DriveAuthExpiredError,
  type ConflictItem,
  type PeerDeviceInfo,
  type SyncRecord
} from '../engines/driveSyncEngine';
import {
  clearOfflinePreviewCache,
  disconnectWindowsMirrorDirectory,
  emptySoftDeleteTrashEverywhere,
  getOfflinePreviewCacheStats,
  getSavedWindowsMirrorHandle,
  getWindowsMirrorSyncStatus,
  migrateLegacyBase64ToDrive,
  permanentlyDeleteFacilityEverywhere,
  pickWindowsMirrorDirectory,
  preloadAllOfflinePreviews,
  requestWindowsHandlePermission,
  runFullSyncCycle,
  SYNC_TABLES
} from '../engines/localMirrorEngine';
import { db, createBaseMeta, logAudit } from '../db/database';
import { runDataAudit, type StorageStatus } from '../db/seed';
import {
  buildDeviceSyncFileName,
  clearSessionDriveToken,
  DRIVE_SESSION_EVENT,
  getAutoSyncEnabled,
  getBackupRemindDays,
  getDefaultDeviceNameSuggestion,
  getDeviceIcon,
  getDeviceProfile,
  getEnvGoogleClientId,
  getLastBackupAt,
  getOfflinePreviewCacheEnabled,
  getSBestMeta,
  getSessionDriveEmail,
  getSessionDriveToken,
  getStoredDriveFolderId,
  getStoredGoogleClientId,
  getWindowsAutoMirrorEnabled,
  isUsingDefaultEnvClientId,
  isWindowsDesktop,
  markBackupCompletedNow,
  restoreFromSBest,
  setAutoSyncEnabled,
  setBackupRemindDays,
  setDeviceName,
  setOfflinePreviewCacheEnabled,
  setSessionDriveEmail,
  setSessionDriveToken,
  setStoredDriveFolderId,
  setStoredGoogleClientId,
  setWindowsAutoMirrorEnabled
} from '../utils/offlineGuard';
import { formatDateVN, formatDateTimeVN } from '../utils/formatters';
import { deduplicateFieldRegistry, upsertFieldRegistryByKey } from '../db/seed';
import {
  applyIncomingBrandingRecord,
  buildAppBrandingPayload,
  DEFAULT_APP_NAME,
  DEFAULT_APP_SUBTITLE,
  ensureFacilitiesColTemplatesInDb,
  hydrateFacilitiesColTemplatesFromDb,
  mirrorBrandingToLocalStorage
} from '../utils/uiConfigSync';
import { DateInputVN } from '../components/DateInputVN';
import { ConfirmActionModal, type ConfirmActionState } from '../components/ConfirmActionModal';

interface Props {
  storageStatus: StorageStatus;
  onLoadSample: () => Promise<void>;
  loadingSample: boolean;
  installPromptEvent: any;
  onInstallPWA: () => Promise<void>;
  conflicts: ConflictItem[];
  setConflicts: React.Dispatch<React.SetStateAction<ConflictItem[]>>;
  peerDevices: PeerDeviceInfo[];
  setPeerDevices: React.Dispatch<React.SetStateAction<PeerDeviceInfo[]>>;
  onSafeSyncAndClose: () => Promise<void>;
  showToast: (msg: string) => void;
}

export const SyncBackupModule: React.FC<Props> = ({
  storageStatus,
  onLoadSample,
  loadingSample,
  installPromptEvent,
  onInstallPWA,
  conflicts,
  setConflicts,
  peerDevices,
  setPeerDevices,
  onSafeSyncAndClose,
  showToast
}) => {
  const confirm = useConfirm();
  const [confirmAction, setConfirmAction] = useState<ConfirmActionState | null>(null);
  const [emptyingTrash, setEmptyingTrash] = useState(false);
  // Never store accessToken in IndexedDB business records per PRD VII.10 (sessionStorage only)
  const [googleClientId, setGoogleClientId] = useState<string>(getStoredGoogleClientId);
  const [signingInGoogle, setSigningInGoogle] = useState(false);
  const [accessToken, setAccessToken] = useState<string>(getSessionDriveToken);
  const [connectedEmail, setConnectedEmail] = useState<string>(getSessionDriveEmail);
  const [dongBoFolderId, setDongBoFolderId] = useState<string>(getStoredDriveFolderId);

  useEffect(() => {
    let active = true;
    if (accessToken.trim() && !connectedEmail && navigator.onLine) {
      fetchGoogleDriveAccountEmail(accessToken).then((email) => {
        if (active && email) {
          setConnectedEmail(email);
          setSessionDriveEmail(email);
        }
      });
    }
    return () => {
      active = false;
    };
  }, [accessToken, connectedEmail]);

  React.useEffect(() => {
    const syncTokenState = () => setAccessToken(getSessionDriveToken());
    window.addEventListener(DRIVE_SESSION_EVENT, syncTokenState);
    return () => window.removeEventListener(DRIVE_SESSION_EVENT, syncTokenState);
  }, []);
  const [syncing, setSyncing] = useState(false);
  const [syncProgress, setSyncProgress] = useState('');
  const [migratingBase64, setMigratingBase64] = useState(false);
  const [fieldChoices, setFieldChoices] = useState<Record<string, 'local' | 'drive'>>({});
  const [expandedConflictFields, setExpandedConflictFields] = useState<Record<string, boolean>>({});

  const parseStructuredVal = (v: unknown): { kind: 'array'; data: any[] } | { kind: 'object'; data: Record<string, any> } | null => {
    if (Array.isArray(v)) return { kind: 'array', data: v };
    if (v && typeof v === 'object') return { kind: 'object', data: v as Record<string, any> };
    if (typeof v === 'string') {
      const t = v.trim();
      if ((t.startsWith('[') && t.endsWith(']')) || (t.startsWith('{') && t.endsWith('}'))) {
        try {
          const parsed = JSON.parse(t);
          if (Array.isArray(parsed)) return { kind: 'array', data: parsed };
          if (parsed && typeof parsed === 'object') return { kind: 'object', data: parsed };
        } catch {
          return null;
        }
      }
    }
    return null;
  };

  const describeComplexConflictField = (localVal: unknown, cloudVal: unknown) => {
    const lStruct = parseStructuredVal(localVal);
    const cStruct = parseStructuredVal(cloudVal);
    if (!lStruct && !cStruct) return null;

    if (lStruct?.kind === 'array' || cStruct?.kind === 'array') {
      const lArr = lStruct?.kind === 'array' ? lStruct.data : [];
      const cArr = cStruct?.kind === 'array' ? cStruct.data : [];
      const keyOf = (item: any, idx: number) => {
        if (item && typeof item === 'object') {
          return String(
            item.scientific_name ||
              item.id ||
              item.vietnamese_name_new ||
              item.vietnamese_name_old ||
              item.vietnamese_name ||
              item.code ||
              idx
          )
            .trim()
            .toLowerCase();
        }
        return `${idx}:${String(item)}`;
      };
      const labelOf = (item: any, fallbackKey: string) => {
        if (item && typeof item === 'object') {
          const vn = item.vietnamese_name_new || item.vietnamese_name_old || item.vietnamese_name || item.label || item.name || '';
          const sci = item.scientific_name || '';
          if (vn && sci) return `${vn} (${sci})`;
          return String(vn || sci || item.code || item.id || fallbackKey);
        }
        return String(item ?? fallbackKey);
      };

      const lMap = new Map(lArr.map((it, idx) => [keyOf(it, idx), it]));
      const cMap = new Map(cArr.map((it, idx) => [keyOf(it, idx), it]));
      const diffRows: Array<{ label: string; detail: string }> = [];

      for (const k of new Set([...lMap.keys(), ...cMap.keys()])) {
        const li = lMap.get(k);
        const ci = cMap.get(k);
        if (li === undefined && ci !== undefined) {
          diffRows.push({ label: labelOf(ci, k), detail: 'Chỉ có trên Drive' });
        } else if (ci === undefined && li !== undefined) {
          diffRows.push({ label: labelOf(li, k), detail: 'Chỉ có trên máy này' });
        } else if (li && ci && typeof li === 'object' && typeof ci === 'object') {
          const keys = [...new Set([...Object.keys(li), ...Object.keys(ci)])];
          const changed = keys.filter((fk) => JSON.stringify(li[fk]) !== JSON.stringify(ci[fk]));
          if (changed.length > 0) {
            const parts = changed.slice(0, 4).map((fk) => {
              const lv = typeof li[fk] === 'object' ? JSON.stringify(li[fk]) : String(li[fk] ?? '—');
              const cv = typeof ci[fk] === 'object' ? JSON.stringify(ci[fk]) : String(ci[fk] ?? '—');
              return `${fk}: "${lv.slice(0, 40)}" ↔ "${cv.slice(0, 40)}"`;
            });
            diffRows.push({
              label: labelOf(li || ci, k),
              detail: parts.join(' · ') + (changed.length > 4 ? ` (+${changed.length - 4} trường)` : '')
            });
          }
        } else if (JSON.stringify(li) !== JSON.stringify(ci)) {
          diffRows.push({ label: labelOf(li ?? ci, k), detail: `"${String(li)}" ↔ "${String(ci)}"` });
        }
      }

      return {
        localSummary: `Danh sách ${lArr.length} mục · khác ${diffRows.length} mục`,
        cloudSummary: `Danh sách ${cArr.length} mục · khác ${diffRows.length} mục`,
        diffRows
      };
    }

    const lObj = lStruct?.kind === 'object' ? lStruct.data : {};
    const cObj = cStruct?.kind === 'object' ? cStruct.data : {};
    const allKeys = [...new Set([...Object.keys(lObj), ...Object.keys(cObj)])];
    const diffRows: Array<{ label: string; detail: string }> = [];
    for (const k of allKeys) {
      if (JSON.stringify(lObj[k]) !== JSON.stringify(cObj[k])) {
        const lv = typeof lObj[k] === 'object' ? JSON.stringify(lObj[k]) : String(lObj[k] ?? '—');
        const cv = typeof cObj[k] === 'object' ? JSON.stringify(cObj[k]) : String(cObj[k] ?? '—');
        diffRows.push({ label: k, detail: `"${lv.slice(0, 60)}" ↔ "${cv.slice(0, 60)}"` });
      }
    }
    return {
      localSummary: `Đối tượng ${Object.keys(lObj).length} trường · khác ${diffRows.length} trường`,
      cloudSummary: `Đối tượng ${Object.keys(cObj).length} trường · khác ${diffRows.length} trường`,
      diffRows
    };
  };
  const [attachmentInfo, setAttachmentInfo] = useState<string>('');
  const [brandNameInput, setBrandNameInput] = useState<string>('');
  const [brandInitialized, setBrandInitialized] = useState(false);
  const [remindDays, setRemindDays] = useState<number>(getBackupRemindDays);
  const [deviceProfile, setDeviceProfile] = useState(getDeviceProfile);
  const [deviceNameInput, setDeviceNameInput] = useState<string>(
    () => getDeviceProfile().device_name || ''
  );
  const [autoSyncOn, setAutoSyncOn] = useState<boolean>(getAutoSyncEnabled);
  const [winMirrorOn, setWinMirrorOn] = useState<boolean>(getWindowsAutoMirrorEnabled);
  const [offlineCacheOn, setOfflineCacheOn] = useState<boolean>(getOfflinePreviewCacheEnabled);
  const [winMirrorTick, setWinMirrorTick] = useState(0);
  const [preloadProgress, setPreloadProgress] = useState<{
    running: boolean;
    done: number;
    total: number;
    totalBytes: number;
    currentName: string;
  } | null>(null);
  const preloadAbortRef = React.useRef<AbortController | null>(null);
  const hasEnvClientId = Boolean(getEnvGoogleClientId());
  const usingDefaultEnvClient = isUsingDefaultEnvClientId() && googleClientId.trim() === getEnvGoogleClientId();
  const isWinDesktop = isWindowsDesktop();
  const devId = deviceProfile.devId;
  const activeSyncFileName = buildDeviceSyncFileName(
    deviceProfile.device_name || getDefaultDeviceNameSuggestion(deviceProfile.device_type),
    devId
  );
  const [restorePreview, setRestorePreview] = useState<{
    fileName: string;
    exportedAt: string;
    counts: { facilities: number; species: number; inventory: number; transactions: number; violations: number };
    parsed: Record<string, any>;
  } | null>(null);
  const [wipeModalOpen, setWipeModalOpen] = useState(false);
  const [wipeBackupDone, setWipeBackupDone] = useState(false);
  const [archiveCutoffDate, setArchiveCutoffDate] = useState<string>(() => {
    const d = new Date();
    d.setMonth(d.getMonth() - 6);
    return d.toISOString().slice(0, 10);
  });
  const [archiveInspect, setArchiveInspect] = useState<{
    fileName: string;
    txCount: number;
    logCount: number;
    cutoff: string;
  } | null>(null);

  const data = useLiveQuery(async () => {
    const [syncMeta, deletedFacilities, deletedSpecies, logs, facCount, branding] = await Promise.all([
      db.sync_metadata.get('sync-primary'),
      db.facilities.filter((f) => f.is_deleted).toArray(),
      db.species.filter((s) => s.is_deleted).toArray(),
      db.audit_logs.orderBy('created_at').reverse().limit(15).toArray(),
      db.facilities.count(),
      db.app_settings.get('branding')
    ]);
    if (!brandInitialized && branding?.app_name) {
      setBrandNameInput(branding.app_name);
      setBrandInitialized(true);
    }
    return { syncMeta, deletedFacilities, deletedSpecies, logs, facCount, branding };
  }, [brandInitialized]);

  const handleSaveBrandName = async (e: React.FormEvent) => {
    e.preventDefault();
    const cleanName = brandNameInput.trim() || DEFAULT_APP_NAME;
    const cur = await db.app_settings.get('branding');
    const nextRec = {
      ...createBaseMeta({
        id: 'branding',
        created_at: cur?.created_at,
        version: Math.max(2, (cur?.version || 0) + 1),
        sync_status: 'pending'
      }),
      key: 'branding',
      app_name: cleanName,
      app_subtitle: cur?.app_subtitle || DEFAULT_APP_SUBTITLE,
      logo_base64: cur?.logo_base64 ?? null,
      is_customized: true
    };
    await db.app_settings.put(nextRec);
    mirrorBrandingToLocalStorage(nextRec);
    showToast(`Đã cập nhật tên phần mềm thành "${cleanName}" (sẽ tự đồng bộ sang các thiết bị khác)`);
  };

  const handleUploadLogo = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const blob = await compressImage(file, 256, 0.85);
      const reader = new FileReader();
      reader.onload = async () => {
        const b64 = String(reader.result || '');
        const cur = await db.app_settings.get('branding');
        const nextRec = {
          ...createBaseMeta({
            id: 'branding',
            created_at: cur?.created_at,
            version: Math.max(2, (cur?.version || 0) + 1),
            sync_status: 'pending'
          }),
          key: 'branding',
          app_name: cur?.app_name || DEFAULT_APP_NAME,
          app_subtitle: cur?.app_subtitle || DEFAULT_APP_SUBTITLE,
          logo_base64: b64,
          is_customized: true
        };
        await db.app_settings.put(nextRec);
        mirrorBrandingToLocalStorage(nextRec);
        showToast('Đã nén nhẹ Logo (≤256px) và lưu vào IndexedDB (sẽ tự đồng bộ sang mọi thiết bị)!');
      };
      reader.readAsDataURL(blob);
    } catch {
      showToast('Không thể nén và tải ảnh logo!');
    }
  };

  const handleResetLogo = async () => {
    const ok = await confirm({
      title: 'Khôi phục logo mặc định',
      message: 'Bạn có chắc muốn gỡ logo tùy chỉnh hiện tại và khôi phục về logo mặc định của phần mềm?',
      tone: 'warning',
      confirmLabel: 'Xác nhận khôi phục'
    });
    if (!ok) return;
    const cur = await db.app_settings.get('branding');
    const nextRec = {
      ...createBaseMeta({
        id: 'branding',
        created_at: cur?.created_at,
        version: Math.max(2, (cur?.version || 0) + 1),
        sync_status: 'pending'
      }),
      key: 'branding',
      app_name: cur?.app_name || DEFAULT_APP_NAME,
      app_subtitle: cur?.app_subtitle || DEFAULT_APP_SUBTITLE,
      logo_base64: null,
      is_customized: true
    };
    await db.app_settings.put(nextRec);
    mirrorBrandingToLocalStorage(nextRec);
    showToast('Đã khôi phục logo mặc định!');
  };

  const exportFullBackupJson = async (filenamePrefix = 'wildlife_backup') => {
    await ensureFacilitiesColTemplatesInDb();
    const curBranding = await db.app_settings.get('branding');
    const payload: Record<string, any> = {
      __schema_version: 6,
      meta: {
        schema_version: '6',
        app_version: typeof __APP_VERSION__ !== 'undefined' ? __APP_VERSION__ : '1.0.0',
        exported_at: new Date().toISOString(),
        app: 'Quản lý cơ sở nuôi động vật hoang dã VN'
      },
      app_branding: buildAppBrandingPayload(curBranding)
    };
    const tablesToExport = [...new Set([...SYNC_TABLES, 'field_registry', 'reports', 'report_templates', 'app_settings'])];
    for (const t of tablesToExport) {
      if ((db as any)[t]) {
        payload[t] = await (db as any)[t].toArray();
      }
    }
    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${filenamePrefix}_${formatDateVN(new Date().toISOString().slice(0, 10))}.json`;
    a.click();
    URL.revokeObjectURL(url);
    markBackupCompletedNow();
  };

  // Step 1 of JSON Restore: Parse & open Preview Modal (Requirement #3)
  const handleRestoreJson = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const parsed = JSON.parse(await file.text());
      if (typeof parsed !== 'object' || (!Array.isArray(parsed.facilities) && !Array.isArray(parsed.species))) {
        showToast('Cấu trúc file JSON không hợp lệ! Đã hủy khôi phục để bảo vệ dữ liệu.');
        return;
      }
      setRestorePreview({
        fileName: file.name,
        exportedAt: parsed.meta?.exported_at || parsed.meta?.generated_at || '',
        counts: {
          facilities: Array.isArray(parsed.facilities) ? parsed.facilities.length : 0,
          species: Array.isArray(parsed.species) ? parsed.species.length : 0,
          inventory: Array.isArray(parsed.inventory) ? parsed.inventory.length : 0,
          transactions: Array.isArray(parsed.transactions) ? parsed.transactions.length : 0,
          violations: Array.isArray(parsed.violations) ? parsed.violations.length : 0
        },
        parsed
      });
    } catch {
      showToast('Lỗi đọc file JSON sao lưu!');
    }
    e.target.value = '';
  };

  const handleConfirmRestoreJson = async () => {
    if (!restorePreview) return;
    if ((data?.facCount || 0) > 0) {
      await exportFullBackupJson('pre_restore_safety_backup');
    }
    const tablesToRestore = [...new Set([...SYNC_TABLES, 'reports', 'report_templates', 'app_settings'])];
    for (const t of tablesToRestore) {
      if (Array.isArray(restorePreview.parsed[t]) && (db as any)[t]) {
        if (t === 'field_registry') {
          await upsertFieldRegistryByKey(restorePreview.parsed[t]);
        } else if (t === 'app_settings') {
          for (const rec of restorePreview.parsed[t]) {
            if (rec?.id === 'branding') {
              await applyIncomingBrandingRecord(rec, 'synced');
            } else {
              await db.app_settings.put(rec);
            }
          }
        } else {
          await (db as any)[t].bulkPut(restorePreview.parsed[t]);
        }
      }
    }
    if (restorePreview.parsed.app_branding && typeof restorePreview.parsed.app_branding === 'object') {
      await applyIncomingBrandingRecord(restorePreview.parsed.app_branding, 'synced');
    }
    const latestBranding = await db.app_settings.get('branding');
    if (latestBranding?.app_name) {
      setBrandNameInput(latestBranding.app_name);
      mirrorBrandingToLocalStorage(latestBranding);
    }
    await deduplicateFieldRegistry();
    await hydrateFacilitiesColTemplatesFromDb();
    await logAudit('RESTORE_BACKUP_JSON', 'system', restorePreview.fileName, `Khôi phục dữ liệu từ file ${restorePreview.fileName}`);
    await runDataAudit();
    setRestorePreview(null);
    showToast('Đã khôi phục dữ liệu, Logo, Tên app và mẫu cột từ bản sao lưu JSON thành công!');
  };

  const liveStream2 = useLiveQuery(async () => {
    const [pendingUploads, cacheStats, winHandle] = await Promise.all([
      db.pending_uploads.count(),
      getOfflinePreviewCacheStats(),
      isWinDesktop ? getSavedWindowsMirrorHandle() : Promise.resolve(null)
    ]);
    return { pendingUploads, cacheStats, winHandle };
  }, [winMirrorTick]);

  const handleSaveDeviceName = () => {
    const clean = deviceNameInput.trim();
    if (!clean) {
      showToast('Vui lòng nhập Tên thiết bị (VD: MayTinh_CoQuan, DienThoai_ThucDia)!');
      return;
    }
    setDeviceName(clean);
    setDeviceProfile(getDeviceProfile());
    showToast(`Đã lưu tên thiết bị "${clean}" -> file đồng bộ: ${buildDeviceSyncFileName(clean, devId)}`);
  };

  const handleGoogleSignIn = async (promptMode: '' | 'consent' | 'select_account' = 'select_account') => {
    const cleanClientId = googleClientId.trim();
    if (!cleanClientId) {
      showToast('Vui lòng nhập Google Client ID (OAuth 2.0 Web Client) rồi bấm Đăng nhập Google Drive!');
      return;
    }
    setStoredGoogleClientId(cleanClientId);

    const effectiveDevName = (deviceNameInput.trim() || deviceProfile.device_name || '').trim();
    if (!effectiveDevName) {
      showToast('Vui lòng đặt "Tên thiết bị này" trước khi kết nối Google Drive!');
      return;
    }
    if (effectiveDevName !== deviceProfile.device_name) {
      setDeviceName(effectiveDevName);
      setDeviceProfile(getDeviceProfile());
    }

    setSigningInGoogle(true);
    try {
      const tokenResp = await requestGoogleDriveAccessToken(cleanClientId, promptMode);
      setAccessToken(tokenResp.access_token);
      setSessionDriveToken(tokenResp.access_token, tokenResp.expires_in);
      const email = await fetchGoogleDriveAccountEmail(tokenResp.access_token);
      setConnectedEmail(email);
      setSessionDriveEmail(email);
      showToast(
        email
          ? `Đăng nhập Google Drive thành công (${email})! Bạn có thể bấm "Đồng bộ ngay".`
          : 'Đăng nhập Google Drive thành công! Bạn có thể bấm "Đồng bộ ngay".'
      );
    } catch (err: any) {
      showToast(err?.message || 'Đăng nhập Google Drive thất bại.');
    } finally {
      setSigningInGoogle(false);
    }
  };

  const handleGoogleSignOut = async () => {
    const tokenToRevoke = accessToken.trim() || getSessionDriveToken();
    await revokeGoogleDriveAccessToken(tokenToRevoke);
    clearSessionDriveToken();
    setAccessToken('');
    setConnectedEmail('');
    showToast('Đã thu hồi phiên và đăng xuất tài khoản Google Drive khỏi trình duyệt này.');
  };

  const handleDriveSync = async () => {
    const effectiveDevName = (deviceNameInput.trim() || deviceProfile.device_name || '').trim();
    if (!effectiveDevName) {
      showToast('Vui lòng đặt "Tên thiết bị này" trước khi kết nối Google Drive để phân biệt giữa các máy!');
      return;
    }
    if (effectiveDevName !== deviceProfile.device_name) {
      setDeviceName(effectiveDevName);
      setDeviceProfile(getDeviceProfile());
    }

    const folderId = dongBoFolderId.trim() || data?.syncMeta?.drive_folder_id || '';
    if (!accessToken.trim()) {
      showToast('Vui lòng nhập OAuth2 Access Token (scope drive.file)!');
      return;
    }
    setSessionDriveToken(accessToken.trim());
    if (folderId) setStoredDriveFolderId(folderId);

    setSyncing(true);
    setSyncProgress('Đang kết nối Google Drive...');
    try {
      const res = await runFullSyncCycle({
        accessToken: accessToken.trim(),
        configuredFolderId: folderId || undefined,
        onStatus: setSyncProgress,
        onConfirmFreshHydration: async (info) => {
          return confirm({
            title: 'Nạp dữ liệu lần đầu từ Google Drive',
            message: `Phát hiện dữ liệu trên Google Drive (${info.facilitiesCount} cơ sở · cập nhật lúc ${formatDateTimeVN(info.latestSyncedAt)} từ ${info.sourceDeviceName}). Bạn có muốn nạp toàn bộ dữ liệu từ Drive về máy này?`,
            detail:
              'Thiết bị hiện tại chưa có dữ liệu người dùng. Nạp trực tiếp từ Drive sẽ thay thế dữ liệu khởi tạo mặc định bằng bản chuẩn trên Drive (0 xung đột) và không ảnh hưởng dữ liệu trên các máy khác.',
            confirmLabel: 'Nạp toàn bộ từ Drive',
            cancelLabel: 'Để sau',
            tone: 'primary'
          });
        }
      });

      if (res.hydrationCancelled) {
        showToast('Đã hủy nạp dữ liệu lần đầu từ Google Drive.');
        return;
      }

      setPeerDevices(res.peerDevices);
      setConflicts(res.conflicts);
      setFieldChoices({});
      setWinMirrorTick((t) => t + 1);
      showToast(
        res.hydratedFromDrive
          ? `Đã nạp toàn bộ dữ liệu từ Google Drive về máy này (${res.deviceFileName}) · 0 xung đột!`
          : res.conflicts.length > 0
            ? `Đã quét ${res.scannedFiles} thiết bị, phát hiện ${res.conflicts.length} xung đột cần duyệt!`
            : `Đồng bộ thành công (${res.deviceFileName}) · Đẩy ${res.uploadedPendingCount} file · Tải Windows ${res.mirroredToWindowsCount} file${res.usbSkippedCount ? ` (nhận diện sẵn ${res.usbSkippedCount} file USB)` : ''}!`
      );
    } catch (err: any) {
      if (err instanceof DriveAuthExpiredError || err?.code === 'DRIVE_AUTH_EXPIRED') {
        showToast('Phiên Google Drive đã hết hạn — Hãy bấm "Đăng nhập Google Drive" để kết nối lại!');
      } else {
        showToast(`Lỗi đồng bộ Google Drive: ${err?.message || 'Kiểm tra Token & kết nối mạng'}`);
      }
    } finally {
      setSyncing(false);
      setSyncProgress('');
    }
  };

  const handleMigrateLegacyBase64 = async () => {
    if (!accessToken.trim()) {
      showToast('Vui lòng nhập OAuth2 Access Token trước khi đẩy ảnh cũ lên Google Drive!');
      return;
    }
    setMigratingBase64(true);
    setSyncProgress('Đang quét ảnh/tài liệu base64 cũ trong IndexedDB...');
    try {
      const res = await migrateLegacyBase64ToDrive(
        accessToken.trim(),
        dongBoFolderId.trim() || data?.syncMeta?.drive_folder_id || undefined,
        setSyncProgress
      );
      setWinMirrorTick((t) => t + 1);
      showToast(
        res.migratedCount > 0
          ? `Đã đẩy ${res.migratedCount} ảnh/tài liệu cũ lên Google Drive & giải phóng ${(res.freedBytes / 1024).toFixed(0)} KB bộ nhớ máy!`
          : 'Không còn ảnh/tài liệu base64 cũ nào cần di chuyển!'
      );
    } catch (err: any) {
      if (err instanceof DriveAuthExpiredError || err?.code === 'DRIVE_AUTH_EXPIRED') {
        showToast('Phiên Google Drive đã hết hạn — Hãy bấm "Đăng nhập Google Drive" để kết nối lại!');
      } else {
        showToast(`Lỗi đẩy ảnh cũ lên Drive: ${err?.message || 'Thử lại sau'}`);
      }
    } finally {
      setMigratingBase64(false);
      setSyncProgress('');
    }
  };

  // Demo conflict generator matching docs/ui_wireframe.html so user can verify AC06 anytime
  const handleSimulateConflict = async () => {
    const firstFac = await db.facilities.filter((f) => !f.is_deleted).first();
    const localRec: SyncRecord = firstFac || {
      id: 'demo-conflict-01',
      facility_name: 'Trại nai Đồ Sơn',
      facility_code: 'HP-0012',
      owner_name: 'Nguyễn Văn Hòa',
      manager_name: 'Nguyễn Văn Hòa',
      commune: 'P. Đồ Sơn',
      lat: 20.7109,
      lng: 106.7886,
      activity_status: 'Đang hoạt động',
      code_status: 'Hiện hành',
      updated_at: new Date().toISOString(),
      version: 8,
      is_deleted: false
    };
    const cloudRec: SyncRecord = {
      ...localRec,
      owner_name: `${localRec.owner_name || 'Nguyễn Văn Hòa'} (Bản sửa trên Điện thoại)`,
      manager_name: 'Nguyễn Minh Khôi',
      lat: Number(((Number(localRec.lat) || 20.8051) + 0.0005).toFixed(4)),
      lng: Number(((Number(localRec.lng) || 106.6214) + 0.0005).toFixed(4)),
      note: 'Cập nhật kiểm tra thực địa từ thiết bị di động qua Google Drive',
      updated_at: new Date(Date.now() - 3600_000).toISOString(),
      version: 8
    };

    setConflicts([
      {
        table: 'facilities',
        id: localRec.id,
        local: localRec,
        cloud: cloudRec,
        diffFields: ['owner_name', 'manager_name', 'lat', 'lng', 'note'],
        suggestedAction: 'manual'
      }
    ]);
    setFieldChoices({});
    showToast('Đã tạo tình huống xung đột đồng bộ giữa Máy này và Google Drive để kiểm thử!');
  };

  const activeConflict = conflicts[0];

  const handleApplyConflictResolution = async (mode: 'keep_local' | 'keep_cloud' | 'manual') => {
    if (!activeConflict) return;
    const manualPatch: Record<string, any> = {};
    if (mode === 'manual') {
      for (const f of activeConflict.diffFields) {
        const side = fieldChoices[f];
        if (!side) {
          showToast('Vui lòng chọn giá trị Máy hoặc Drive cho tất cả các trường bị xung đột!');
          return;
        }
        manualPatch[f] = side === 'local' ? activeConflict.local[f] : activeConflict.cloud[f];
      }
    }

    const resolved = resolveConflict(activeConflict, mode, manualPatch);
    if ((db as any)[activeConflict.table]) {
      await (db as any)[activeConflict.table].put({
        ...resolved,
        created_at: activeConflict.local.created_at || new Date().toISOString(),
        sync_status: 'pending'
      });
    }
    await logAudit(
      'RESOLVE_CONFLICT',
      activeConflict.table,
      activeConflict.id,
      `Giải quyết xung đột phiên bản (${mode}) -> nâng lên v${resolved.version}`
    );
    const remaining = conflicts.slice(1);
    setConflicts(remaining);
    await savePendingConflictsToDb(remaining);
    setFieldChoices({});
    showToast(`Đã lưu quyết định xử lý xung đột (phiên bản v${resolved.version})!`);
  };

  const handleResolveAllConflicts = async (mode: 'keep_local' | 'keep_cloud') => {
    if (conflicts.length === 0) return;
    const total = conflicts.length;
    const modeLabel = mode === 'keep_cloud' ? 'bản Google Drive' : 'bản trên máy này';
    const tableCounts = new Map<string, number>();
    for (const c of conflicts) {
      tableCounts.set(c.table, (tableCounts.get(c.table) || 0) + 1);
    }
    const tableSummary = [...tableCounts.entries()]
      .map(([t, n]) => `${t} (${n})`)
      .join(', ');

    const ok = await confirm({
      title:
        mode === 'keep_cloud'
          ? `Xác nhận giữ tất cả bản Drive (${total} bản ghi)`
          : `Xác nhận giữ tất cả bản máy (${total} bản ghi)`,
      message: `Bạn có chắc muốn áp dụng "${modeLabel}" cho toàn bộ ${total} bản ghi đang xung đột?`,
      detail: `Các bảng bị tác động: ${tableSummary}. Quyết định sẽ được lưu vào IndexedDB và đồng bộ ở lần sync kế tiếp.`,
      confirmLabel: mode === 'keep_cloud' ? `Giữ tất cả bản Drive (${total})` : `Giữ tất cả bản máy (${total})`,
      cancelLabel: 'Hủy',
      tone: 'warning'
    });
    if (!ok) return;

    const nowIso = new Date().toISOString();
    const byTable = new Map<string, SyncRecord[]>();
    for (const c of conflicts) {
      const resolved = resolveConflict(c, mode);
      const list = byTable.get(c.table) || [];
      list.push({
        ...resolved,
        created_at: c.local.created_at || c.cloud.created_at || nowIso,
        sync_status: 'pending'
      });
      byTable.set(c.table, list);
    }

    for (const [table, recs] of byTable.entries()) {
      if ((db as any)[table]) {
        await (db as any)[table].bulkPut(recs);
      }
    }

    await logAudit(
      'RESOLVE_CONFLICT_BATCH',
      'sync_metadata',
      mode,
      `Giải quyết hàng loạt ${total} xung đột theo chế độ ${mode} (${tableSummary})`
    );
    setConflicts([]);
    await savePendingConflictsToDb([]);
    setFieldChoices({});
    setExpandedConflictFields({});
    showToast(`Đã áp dụng ${modeLabel} cho toàn bộ ${total} bản ghi xung đột!`);
  };

  const handleTestAttachmentRule = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const result = await processAttachment(file);
      if (result.kind === 'image') {
        setAttachmentInfo(
          `Ảnh "${result.name}": Đã nén Canvas chuẩn <= 2.000px (${(result.blob.size / 1024).toFixed(1)} KB) sẵn sàng tải lên Drive/PHOTOS.`
        );
      } else if (result.kind === 'pdf_pages') {
        setAttachmentInfo(
          `PDF "${file.name}" (${result.pageCount} trang <= 5 trang): Chuyển sang chế độ xuất từng trang ảnh nén tối đa ${result.hook.maxWidth}px theo đúng PRD I.3.`
        );
      } else {
        setAttachmentInfo(`Tài liệu "${file.name}": ${result.reason} -> Lưu nguyên bản vào Drive/DOCUMENTS.`);
      }
    } catch (err: any) {
      setAttachmentInfo(`Lỗi kiểm tra tài liệu: ${err?.message}`);
    }
  };

  const handleArchiveOldLogs = async () => {
    const oldTxs = await db.transactions.filter((t) => (t.tx_date || '') < archiveCutoffDate).toArray();
    const oldLogs = await db.audit_logs.filter((l) => (l.created_at || '').slice(0, 10) < archiveCutoffDate).toArray();
    if (oldTxs.length === 0 && oldLogs.length === 0) {
      showToast(`Không có giao dịch hay nhật ký thao tác nào cũ hơn ngày ${formatDateVN(archiveCutoffDate)}!`);
      return;
    }
    const payload = {
      archive_type: 'wildlife_logs_archive',
      archived_at: new Date().toISOString(),
      cutoff_date: archiveCutoffDate,
      transactions: oldTxs,
      audit_logs: oldLogs
    };
    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `luu_tru_nhat_ky_truoc_${formatDateVN(archiveCutoffDate)}.json`;
    a.click();
    URL.revokeObjectURL(url);

    if (
      await confirm({
        title: 'Dọn bản ghi cũ sau khi lưu trữ',
        message: `Đã tải file lưu trữ gồm ${oldTxs.length} giao dịch và ${oldLogs.length} dòng nhật ký thao tác cũ hơn ${formatDateVN(
          archiveCutoffDate
        )}. Bạn có muốn dọn các bản ghi cũ này khỏi IndexedDB để app hoạt động nhanh hơn không?`,
        detail: 'Tồn kho hiện tại không bị ảnh hưởng.',
        tone: 'warning',
        confirmLabel: 'Xác nhận dọn dẹp'
      })
    ) {
      await db.transaction('rw', [db.transactions, db.audit_logs], async () => {
        if (oldTxs.length) await db.transactions.bulkDelete(oldTxs.map((t) => t.id));
        if (oldLogs.length) await db.audit_logs.bulkDelete(oldLogs.map((l) => l.id));
      });
      await logAudit(
        'ARCHIVE_LOGS',
        'audit_logs',
        'archive',
        `Lưu trữ & dọn ${oldTxs.length} giao dịch, ${oldLogs.length} nhật ký cũ hơn ${formatDateVN(archiveCutoffDate)}`
      );
      showToast(`Đã lưu trữ & giải phóng ${oldTxs.length} giao dịch, ${oldLogs.length} nhật ký thao tác!`);
    }
  };

  const handleInspectArchiveFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const parsed = JSON.parse(await file.text());
      setArchiveInspect({
        fileName: file.name,
        txCount: Array.isArray(parsed.transactions) ? parsed.transactions.length : 0,
        logCount: Array.isArray(parsed.audit_logs) ? parsed.audit_logs.length : 0,
        cutoff: parsed.cutoff_date || ''
      });
    } catch {
      showToast('File lưu trữ không hợp lệ!');
    }
    e.target.value = '';
  };

  const handleConfirmFullWipe = async () => {
    if (!wipeBackupDone) {
      showToast('Bạn phải hoàn tất bước 1 (Tải bản sao lưu JSON đầy đủ) trước khi xóa toàn bộ dữ liệu!');
      return;
    }
    await db.transaction(
      'rw',
      [
        db.facilities,
        db.facility_owner_history,
        db.facility_code_history,
        db.species,
        db.facility_species,
        db.inventory,
        db.transactions,
        db.violations,
        db.documents,
        db.data_warnings,
        db.audit_logs
      ],
      async () => {
        await db.facilities.clear();
        await db.facility_owner_history.clear();
        await db.facility_code_history.clear();
        await db.species.clear();
        await db.facility_species.clear();
        await db.inventory.clear();
        await db.transactions.clear();
        await db.violations.clear();
        await db.documents.clear();
        await db.data_warnings.clear();
        await db.audit_logs.clear();
      }
    );
    setWipeModalOpen(false);
    setWipeBackupDone(false);
    showToast('Đã xóa toàn bộ dữ liệu nghiệp vụ! Bây giờ bạn cũng có thể xóa các trường dữ liệu lõi không dùng.');
  };

  const usedMB = (storageStatus.usageBytes / (1024 * 1024)).toFixed(2);
  const quotaMB = storageStatus.quotaBytes
    ? (storageStatus.quotaBytes / (1024 * 1024)).toFixed(0)
    : 'Không giới hạn';

  return (
    <div className="space-y-4">
      {/* App Branding Customization (Requirement #1) */}
      <div className="bg-white rounded-xl border border-forest-200 p-4 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div>
            <h2 className="font-semibold text-forest-900">Tùy chỉnh nhận diện phần mềm (Tên & Logo)</h2>
            <p className="text-xs text-slate-500">
              Đổi tên hiển thị trên thanh tiêu đề và tải ảnh Logo riêng của đơn vị (tự động nén nhỏ lưu dạng base64 trong IndexedDB).
            </p>
          </div>
        </div>
        <div className="grid lg:grid-cols-2 gap-4 items-center pt-1">
          <form onSubmit={handleSaveBrandName} className="flex gap-2">
            <input
              value={brandNameInput}
              onChange={(e) => setBrandNameInput(e.target.value)}
              placeholder="Tên phần mềm hiển thị trên tiêu đề..."
              className="flex-1 h-10 rounded-lg border border-slate-300 px-3 text-sm"
            />
            <button
              type="submit"
              className="h-10 px-4 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-sm font-medium shrink-0"
            >
              Lưu tên
            </button>
          </form>

          <div className="flex flex-wrap items-center gap-3">
            {data?.branding?.logo_base64 ? (
              <img
                src={data.branding.logo_base64}
                alt="Logo phần mềm"
                className="w-11 h-11 rounded-lg object-cover border border-forest-200 bg-white shrink-0"
              />
            ) : (
              <div className="w-11 h-11 rounded-lg bg-forest-100 text-forest-700 grid place-items-center text-xs font-semibold shrink-0">
                Mặc định
              </div>
            )}
            <label className="h-9 px-3 rounded-lg border border-forest-300 bg-white hover:bg-forest-50 text-forest-800 text-xs font-medium inline-flex items-center gap-1.5 cursor-pointer">
              <Upload className="w-4 h-4" /> Tải ảnh đổi Logo
              <input type="file" accept="image/*" onChange={handleUploadLogo} className="hidden" />
            </label>
            {data?.branding?.logo_base64 && (
              <button
                type="button"
                onClick={handleResetLogo}
                className="h-9 px-3 rounded-lg border border-slate-300 text-slate-700 hover:bg-slate-50 text-xs font-medium inline-flex items-center gap-1"
              >
                <RotateCcw className="w-3.5 h-3.5" /> Khôi phục logo mặc định
              </button>
            )}
          </div>
        </div>
      </div>

      {/* PWA Storage Protection & Data Wipe Card */}
      <div className="bg-white rounded-xl border border-forest-200 p-4 space-y-3">
        <div className="flex items-start gap-3">
          <div className="w-10 h-10 rounded-lg bg-forest-100 text-forest-700 grid place-items-center shrink-0">
            <HardDrive className="w-5 h-5" />
          </div>
          <div className="flex-1">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <h2 className="font-semibold text-forest-900">Cài đặt PWA Offline &amp; Bảo vệ bộ nhớ IndexedDB</h2>
              <button
                type="button"
                onClick={() => {
                  setWipeBackupDone(false);
                  setWipeModalOpen(true);
                }}
                className="h-9 px-3 rounded-lg border border-red-200 text-red-600 hover:bg-red-50 text-xs font-medium shrink-0"
              >
                Xóa toàn bộ dữ liệu (Yêu cầu Backup trước)
              </button>
            </div>
            <p className="text-xs text-slate-600 mt-0.5">
              Trạng thái <code>navigator.storage.persist()</code>:{' '}
              <b className={storageStatus.persisted ? 'text-forest-700' : 'text-amber-700'}>
                {storageStatus.persisted
                  ? 'Đã kích hoạt bảo vệ chống trình duyệt tự xóa'
                  : 'Đã gửi yêu cầu bảo vệ bộ nhớ cục bộ'}
              </b>
            </p>
            <div className="text-xs text-slate-500 mt-1">
              Dung lượng IndexedDB đang dùng: <b>{usedMB} MB</b> / {quotaMB} MB
              {storageStatus.quotaBytes > 0 && (
                <span> ({Math.round((storageStatus.usageBytes / storageStatus.quotaBytes) * 100)}%)</span>
              )}
            </div>
            {storageStatus.quotaBytes > 0 && (
              <div className="w-full h-2 bg-forest-100 rounded-full overflow-hidden mt-1.5">
                <div
                  className={`h-full ${
                    storageStatus.usageBytes / storageStatus.quotaBytes > 0.7 ? 'bg-red-500' : 'bg-forest-600'
                  }`}
                  style={{ width: `${Math.min(100, Math.max(2, Math.round((storageStatus.usageBytes / storageStatus.quotaBytes) * 100)))}%` }}
                />
              </div>
            )}
            <div className="flex flex-wrap items-center gap-2 mt-2 text-xs">
              <label className="text-slate-600">Nhắc sao lưu sau mỗi:</label>
              <input
                type="number"
                min={1}
                max={90}
                value={remindDays}
                onChange={(e) => {
                  const v = Math.max(1, Number(e.target.value) || 7);
                  setRemindDays(v);
                  setBackupRemindDays(v);
                }}
                className="w-16 h-7 rounded border border-slate-300 px-2 text-center font-semibold"
              />
              <span className="text-slate-600">ngày · Sao lưu gần nhất: <b>{getLastBackupAt() ? formatDateTimeVN(getLastBackupAt()) : 'Chưa có'}</b></span>
            </div>
            {getSBestMeta() && (
              <div className="mt-2 pt-2 border-t border-forest-100 flex flex-wrap items-center justify-between gap-2 text-xs">
                <span className="text-forest-800">
                  Bản dự phòng tốt nhất (<b>S_best</b>): <b>{getSBestMeta()?.facilitiesCount}</b> cơ sở ({formatDateTimeVN(getSBestMeta()?.savedAt)})
                </span>
                <button
                  type="button"
                  onClick={async () => {
                    if (!(await confirm({ title: 'Khôi phục S_best', message: 'Khôi phục dữ liệu từ bản dự phòng tự động S_best?', tone: 'warning', confirmLabel: 'Xác nhận khôi phục' }))) return;
                    const n = await restoreFromSBest();
                    await runDataAudit();
                    showToast(`Đã khôi phục ${n} cơ sở từ bản dự phòng S_best!`);
                  }}
                  className="text-forest-700 hover:underline font-semibold"
                >
                  Khôi phục S_best
                </button>
              </div>
            )}
          </div>
        </div>
        <div className="flex flex-wrap items-center gap-2 pt-1">
          {installPromptEvent ? (
            <button
              onClick={onInstallPWA}
              className="h-9 px-3.5 rounded-lg bg-forest-600 text-white text-xs font-medium flex items-center gap-1.5"
            >
              <Smartphone className="w-4 h-4" /> Cài đặt ứng dụng PWA lên thiết bị
            </button>
          ) : (
            <span className="text-xs bg-forest-50 border border-forest-200 text-forest-800 px-3 py-1.5 rounded-lg">
              Hỗ trợ cài đặt PWA qua biểu tượng “Cài đặt ứng dụng” trên thanh địa chỉ Edge / Chrome / Safari
            </span>
          )}
        </div>
      </div>

      {/* Conflict Resolution UI (matching docs/ui_wireframe.html) */}
      {activeConflict && (
        <div className="space-y-3">
          <div className="bg-amber-50 rounded-xl border border-amber-300 p-4 flex flex-wrap items-center gap-3">
            <div className="w-10 h-10 rounded-lg bg-amber-100 text-amber-700 grid place-items-center">
              <GitCompareArrows className="w-5 h-5" />
            </div>
            <div className="flex-1 min-w-[220px]">
              <h3 className="font-semibold text-amber-950">Xử lý xung đột đồng bộ Google Drive</h3>
              <p className="text-xs text-amber-900">
                Bản ghi <b>“{activeConflict.local.facility_name || activeConflict.id}”</b> được sửa đồng thời trên máy này và trên Drive. Chưa có dữ liệu nào bị tự động ghi đè.
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-2">
              <span className="text-xs font-semibold bg-amber-200 text-amber-900 rounded-full px-3 py-1">
                Xung đột 1/{conflicts.length}
              </span>
              {conflicts.length > 0 && (
                <>
                  <button
                    type="button"
                    onClick={() => void handleResolveAllConflicts('keep_cloud')}
                    className="h-8 px-3 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-xs font-semibold inline-flex items-center gap-1.5 shadow-sm"
                  >
                    <Cloud className="w-3.5 h-3.5" /> Giữ tất cả bản Drive ({conflicts.length})
                  </button>
                  <button
                    type="button"
                    onClick={() => void handleResolveAllConflicts('keep_local')}
                    className="h-8 px-3 rounded-lg border border-amber-500 bg-white hover:bg-amber-100 text-amber-950 text-xs font-semibold inline-flex items-center gap-1.5"
                  >
                    <Laptop className="w-3.5 h-3.5" /> Giữ tất cả bản máy ({conflicts.length})
                  </button>
                </>
              )}
            </div>
          </div>

          <div className="bg-white rounded-xl border border-forest-200 overflow-hidden">
            <div className="hidden md:grid grid-cols-[190px_1fr_1fr] bg-forest-100 border-b border-forest-200 text-sm">
              <div className="p-3 font-semibold text-forest-900">Trường dữ liệu</div>
              <div className="p-3 border-l border-forest-200 font-semibold text-forest-900 flex flex-col">
                <span className="flex items-center gap-1.5">
                  <span>{getDeviceIcon(deviceProfile.device_type)}</span>
                  {deviceProfile.device_name || devId} (v{activeConflict.local.version})
                </span>
                <span className="text-[11px] font-normal text-slate-500">
                  Cập nhật: {formatDateTimeVN(String(activeConflict.local.updated_at || ''))}
                </span>
              </div>
              <div className="p-3 border-l border-forest-200 font-semibold text-forest-900 flex flex-col">
                <span className="flex items-center gap-1.5">
                  <span>{getDeviceIcon(activeConflict.cloudDeviceType)}</span>
                  {activeConflict.cloudDeviceName || 'Thiết bị khác trên Drive'} (v{activeConflict.cloud.version})
                </span>
                <span className="text-[11px] font-normal text-slate-500">
                  Cập nhật: {formatDateTimeVN(String(activeConflict.cloud.updated_at || ''))}
                </span>
              </div>
            </div>

            {activeConflict.diffFields.map((field) => {
              const complexInfo = describeComplexConflictField(
                activeConflict.local[field],
                activeConflict.cloud[field]
              );
              const isExpanded = Boolean(expandedConflictFields[field]);
              return (
              <div
                key={field}
                className="border-b border-forest-100 bg-amber-50/50 border-l-4 border-l-amber-400 text-sm"
              >
                <div className="grid md:grid-cols-[190px_1fr_1fr]">
                  <div className="p-3 font-semibold text-amber-900 flex flex-col gap-1">
                    <span className="flex items-center gap-1.5">
                      <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0" />
                      <span className="break-all">{field}</span>
                    </span>
                    {complexInfo && (
                      <button
                        type="button"
                        onClick={() =>
                          setExpandedConflictFields((prev) => ({ ...prev, [field]: !prev[field] }))
                        }
                        className="self-start text-[11px] font-medium text-forest-700 hover:text-forest-900 underline"
                      >
                        {isExpanded ? 'Ẩn chi tiết' : `Xem chi tiết (${complexInfo.diffRows.length} dòng lệch)`}
                      </button>
                    )}
                  </div>
                  <label className="p-3 md:border-l border-forest-200 flex items-start gap-2 cursor-pointer hover:bg-forest-50">
                    <input
                      type="radio"
                      name={`cf-${field}`}
                      checked={fieldChoices[field] === 'local'}
                      onChange={() => setFieldChoices({ ...fieldChoices, [field]: 'local' })}
                      className="mt-1 accent-[#2f7a47] w-4 h-4 shrink-0"
                    />
                    <div className="min-w-0">
                      <span className="md:hidden block text-xs text-slate-500">Bản trên máy</span>
                      <span className="font-medium break-words">
                        {complexInfo ? complexInfo.localSummary : String(activeConflict.local[field] ?? '—')}
                      </span>
                    </div>
                  </label>
                  <label className="p-3 md:border-l border-forest-200 flex items-start gap-2 cursor-pointer hover:bg-forest-50">
                    <input
                      type="radio"
                      name={`cf-${field}`}
                      checked={fieldChoices[field] === 'drive'}
                      onChange={() => setFieldChoices({ ...fieldChoices, [field]: 'drive' })}
                      className="mt-1 accent-[#2f7a47] w-4 h-4 shrink-0"
                    />
                    <div className="min-w-0">
                      <span className="md:hidden block text-xs text-slate-500">Bản trên Drive</span>
                      <span className="font-medium break-words">
                        {complexInfo ? complexInfo.cloudSummary : String(activeConflict.cloud[field] ?? '—')}
                      </span>
                    </div>
                  </label>
                </div>
                {complexInfo && isExpanded && (
                  <div className="px-4 py-2.5 bg-white/90 border-t border-amber-200 text-xs space-y-1.5 max-h-60 overflow-y-auto scroll-thin">
                    {complexInfo.diffRows.length === 0 ? (
                      <div className="text-slate-500 italic">Không có phần tử khác biệt về nội dung.</div>
                    ) : (
                      complexInfo.diffRows.slice(0, 50).map((row, idx) => (
                        <div key={idx} className="flex flex-wrap gap-x-2 gap-y-0.5 py-1 border-b border-slate-100 last:border-b-0">
                          <span className="font-semibold text-forest-900">{idx + 1}. {row.label}:</span>
                          <span className="text-slate-700 break-words">{row.detail}</span>
                        </div>
                      ))
                    )}
                    {complexInfo.diffRows.length > 50 && (
                      <div className="text-[11px] text-slate-500 italic">
                        ...và {complexInfo.diffRows.length - 50} mục khác biệt nữa.
                      </div>
                    )}
                  </div>
                )}
              </div>
              );
            })}

            <div className="p-3.5 bg-forest-50 border-t border-forest-200 flex flex-col md:flex-row md:items-center justify-between gap-3">
              <div className="text-xs text-slate-600">
                Đã chọn {Object.keys(fieldChoices).length}/{activeConflict.diffFields.length} trường khác biệt
              </div>
              <div className="grid grid-cols-1 sm:grid-cols-3 gap-2">
                <button
                  onClick={() => handleApplyConflictResolution('keep_local')}
                  className="h-10 px-3.5 rounded-lg border border-forest-400 bg-white text-forest-800 font-medium text-xs flex items-center justify-center gap-1.5 hover:bg-forest-50"
                >
                  <Laptop className="w-4 h-4" /> Giữ bản máy
                </button>
                <button
                  onClick={() => handleApplyConflictResolution('keep_cloud')}
                  className="h-10 px-3.5 rounded-lg border border-forest-400 bg-white text-forest-800 font-medium text-xs flex items-center justify-center gap-1.5 hover:bg-forest-50"
                >
                  <Cloud className="w-4 h-4" /> Giữ bản Drive
                </button>
                <button
                  onClick={() => handleApplyConflictResolution('manual')}
                  className="h-10 px-3.5 rounded-lg bg-forest-600 text-white font-medium text-xs flex items-center justify-center gap-1.5 hover:bg-forest-700"
                >
                  <Merge className="w-4 h-4" /> Gộp từng trường
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Google Drive Sync (2-Stream + Device Identity) & Offline Mirror / Cache */}
      <div className="grid lg:grid-cols-2 gap-4">
        <div className="bg-white rounded-xl border border-forest-200 p-4 space-y-3">
          <div className="flex items-center justify-between gap-2">
            <h3 className="font-semibold text-forest-900 text-sm flex items-center gap-1.5">
              <Cloud className="w-4 h-4 text-forest-600" /> Đồng bộ 2 luồng Google Drive API v3
            </h3>
            <button
              onClick={handleSimulateConflict}
              className="text-xs text-amber-700 hover:underline font-medium"
            >
              Mô phỏng xung đột 2 thiết bị
            </button>
          </div>

          {/* Device Identity Box (Requirement #2) */}
          <div className="p-3 rounded-lg bg-forest-50/80 border border-forest-200 space-y-2 text-xs">
            <div className="flex flex-wrap items-center justify-between gap-1">
              <span className="font-semibold text-forest-900">
                {getDeviceIcon(deviceProfile.device_type)} Định danh thiết bị hiện tại ({deviceProfile.device_type})
              </span>
              <span className="font-mono text-[11px] px-1.5 py-0.5 rounded bg-white border border-forest-200 text-forest-800">
                Mã máy: {deviceProfile.shortDevId}
              </span>
            </div>
            <div className="flex flex-wrap items-center gap-2">
              <input
                value={deviceNameInput}
                onChange={(e) => setDeviceNameInput(e.target.value)}
                placeholder={`Đặt tên máy (VD: ${getDefaultDeviceNameSuggestion(deviceProfile.device_type)})...`}
                className={`flex-1 min-w-[180px] h-8 rounded-lg border px-2.5 bg-white ${
                  !deviceProfile.device_name ? 'border-amber-400 ring-1 ring-amber-300' : 'border-slate-300'
                }`}
              />
              <button
                type="button"
                onClick={handleSaveDeviceName}
                className="h-8 px-3 rounded-lg bg-forest-600 hover:bg-forest-700 text-white font-medium"
              >
                Lưu tên máy
              </button>
            </div>
            <div className="text-[11px] text-slate-600">
              File đồng bộ JSON nhẹ trên Drive:{' '}
              <code className="bg-white px-1.5 py-0.5 rounded border border-forest-200 text-forest-900">
                QL_DVHD/DongBo/{activeSyncFileName}
              </code>
            </div>
          </div>

          <div className="space-y-2.5 text-xs">
            {/* Google Client ID + One-Click GIS OAuth2 Login */}
            <div className="p-3 rounded-lg bg-slate-50 border border-slate-200 space-y-2">
              <div className="flex flex-wrap items-center justify-between gap-1">
                <label className="font-semibold text-slate-800">
                  Google Drive OAuth 2.0 (GIS · scope <code className="font-mono text-[11px]">drive.file</code>)
                </label>
                {accessToken.trim() ? (
                  <span className="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full bg-emerald-100 text-emerald-800 font-semibold text-[11px]">
                    ✓ {connectedEmail ? `Đang kết nối: ${connectedEmail}` : 'Đã đăng nhập Google Drive'}
                  </span>
                ) : (
                  <span className="text-[11px] text-slate-500">Chưa đăng nhập phiên hiện tại</span>
                )}
              </div>

              {usingDefaultEnvClient ? (
                <div className="space-y-2">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <span className="inline-flex items-center gap-1 text-emerald-800 font-medium text-[11px]">
                      ✓ Đã cấu hình sẵn Client ID mặc định
                    </span>
                    <div className="flex flex-wrap items-center gap-1.5">
                      <button
                        type="button"
                        disabled={signingInGoogle}
                        onClick={() => handleGoogleSignIn('select_account')}
                        className="h-9 px-3.5 rounded-lg bg-blue-600 hover:bg-blue-700 disabled:bg-slate-400 text-white font-semibold inline-flex items-center gap-1.5"
                      >
                        <Cloud className="w-4 h-4" />
                        {signingInGoogle
                          ? 'Đang mở đăng nhập Google...'
                          : accessToken.trim()
                            ? 'Đổi tài khoản'
                            : 'Đăng nhập Google Drive'}
                      </button>
                      {accessToken.trim() && (
                        <button
                          type="button"
                          onClick={handleGoogleSignOut}
                          className="h-9 px-2.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-slate-700 font-medium"
                        >
                          Đăng xuất
                        </button>
                      )}
                    </div>
                  </div>
                  <details>
                    <summary className="cursor-pointer text-[11px] text-slate-500 hover:text-forest-800 select-none">
                      Thay đổi Google Client ID thủ công (nếu cần)
                    </summary>
                    <div className="mt-1.5 flex items-center gap-2">
                      <input
                        value={googleClientId}
                        onChange={(e) => {
                          setGoogleClientId(e.target.value);
                          setStoredGoogleClientId(e.target.value);
                        }}
                        placeholder="Nhập Google Client ID khác..."
                        className="flex-1 h-8 rounded-lg border border-slate-300 bg-white px-2.5 text-xs"
                      />
                    </div>
                  </details>
                </div>
              ) : (
                <div className="flex flex-wrap items-center gap-2">
                  <input
                    value={googleClientId}
                    onChange={(e) => {
                      setGoogleClientId(e.target.value);
                      setStoredGoogleClientId(e.target.value);
                    }}
                    placeholder="Dán Google Client ID (xxxx.apps.googleusercontent.com) hoặc cấu hình VITE_GOOGLE_CLIENT_ID..."
                    className="flex-1 min-w-[200px] h-9 rounded-lg border border-slate-300 bg-white px-3"
                  />
                  <button
                    type="button"
                    disabled={signingInGoogle}
                    onClick={() => handleGoogleSignIn('select_account')}
                    className="h-9 px-3.5 rounded-lg bg-blue-600 hover:bg-blue-700 disabled:bg-slate-400 text-white font-semibold inline-flex items-center gap-1.5"
                  >
                    <Cloud className="w-4 h-4" />
                    {signingInGoogle
                      ? 'Đang mở đăng nhập Google...'
                      : accessToken.trim()
                        ? 'Đổi tài khoản'
                        : 'Đăng nhập Google Drive'}
                  </button>
                  {hasEnvClientId && (
                    <button
                      type="button"
                      onClick={() => {
                        setStoredGoogleClientId('');
                        setGoogleClientId(getEnvGoogleClientId());
                        showToast('Đã khôi phục Google Client ID mặc định từ .env!');
                      }}
                      className="h-9 px-2.5 rounded-lg border border-slate-300 bg-white text-slate-700 font-medium"
                    >
                      Dùng mặc định
                    </button>
                  )}
                  {accessToken.trim() && (
                    <button
                      type="button"
                      onClick={handleGoogleSignOut}
                      className="h-9 px-2.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-slate-700 font-medium"
                    >
                      Đăng xuất
                    </button>
                  )}
                </div>
              )}

              {/* Hidden/Collapsible Manual Access Token fallback for testing */}
              <details className="pt-1">
                <summary className="cursor-pointer text-[11px] text-slate-500 hover:text-forest-800 select-none">
                  Tùy chọn nâng cao (Kiểm thử): Dán Access Token thủ công
                </summary>
                <div className="mt-1.5">
                  <input
                    type="password"
                    value={accessToken}
                    onChange={(e) => {
                      setAccessToken(e.target.value);
                      setSessionDriveToken(e.target.value);
                    }}
                    placeholder="Dán thủ công Google OAuth 2.0 Access Token (nếu dùng để kiểm thử)..."
                    className="w-full h-8 rounded-lg border border-slate-300 bg-white px-2.5 text-xs"
                  />
                </div>
              </details>
            </div>

            <input
              value={dongBoFolderId}
              onChange={(e) => {
                setDongBoFolderId(e.target.value);
                setStoredDriveFolderId(e.target.value);
              }}
              placeholder={data?.syncMeta?.drive_folder_id || 'Để trống để tự tạo QL_DVHD/DongBo & HoSo trên Drive (hoặc dán Folder ID)...'}
              className="w-full h-9 rounded-lg border border-slate-300 px-3"
            />

            <label className="flex items-center gap-2 pt-0.5 cursor-pointer text-slate-700">
              <input
                type="checkbox"
                checked={autoSyncOn}
                onChange={(e) => {
                  setAutoSyncOn(e.target.checked);
                  setAutoSyncEnabled(e.target.checked);
                  showToast(e.target.checked ? 'Đã BẬT Tự động đồng bộ khi có Internet!' : 'Đã TẮT Tự động đồng bộ.');
                }}
                className="accent-[#2f7a47] w-4 h-4"
              />
              <span className="font-medium">Tự động đồng bộ khi có Internet (mở app, có mạng lại, sau sửa 8s, mỗi 5 phút)</span>
            </label>

            <div className="flex flex-wrap items-center justify-between gap-2 pt-1">
              <div className="text-slate-600 space-y-0.5">
                <div>
                  Đồng bộ gần nhất:{' '}
                  <b>
                    {data?.syncMeta?.last_synced_at
                      ? formatDateTimeVN(data.syncMeta.last_synced_at)
                      : 'Chưa đồng bộ'}
                  </b>
                </div>
                {(liveStream2?.pendingUploads || 0) > 0 && (
                  <div className="text-amber-700 font-semibold">
                    Đang chờ tải lên Drive: {liveStream2?.pendingUploads} ảnh/tài liệu
                  </div>
                )}
              </div>
              <div className="flex flex-wrap gap-1.5">
                <button
                  onClick={handleDriveSync}
                  disabled={syncing}
                  className="h-9 px-3.5 rounded-lg bg-forest-600 hover:bg-forest-700 text-white font-medium"
                >
                  {syncing ? 'Đang đồng bộ...' : 'Đồng bộ ngay'}
                </button>
                <button
                  type="button"
                  onClick={onSafeSyncAndClose}
                  className="h-9 px-3.5 rounded-lg bg-emerald-700 hover:bg-emerald-800 text-white font-medium"
                >
                  Đồng bộ &amp; Đóng an toàn
                </button>
              </div>
            </div>

            {syncProgress && (
              <div className="p-2 rounded bg-sky-50 border border-sky-200 text-sky-900 font-medium">
                {syncProgress}
              </div>
            )}
          </div>

          {/* Peer Devices List discovered in DongBo/ */}
          {peerDevices.length > 0 && (
            <div className="pt-2 border-t border-forest-100 space-y-1.5 text-xs">
              <div className="font-semibold text-forest-900">
                Các thiết bị đã đồng bộ trong thư mục DongBo ({peerDevices.length}):
              </div>
              <div className="space-y-1 max-h-32 overflow-y-auto">
                {peerDevices.map((p) => (
                  <div
                    key={p.file_id || p.devId}
                    className={`flex items-center justify-between gap-2 px-2.5 py-1.5 rounded border ${
                      p.is_current ? 'bg-forest-50 border-forest-300' : 'bg-slate-50 border-slate-200'
                    }`}
                  >
                    <span className="font-medium text-slate-800">
                      {getDeviceIcon(p.device_type)} {p.device_name}{' '}
                      {p.is_current && <span className="text-[10px] text-forest-700 font-bold">(Máy này)</span>}
                    </span>
                    <span className="text-[11px] text-slate-500">
                      {formatDateTimeVN(p.synced_at)}
                    </span>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* Windows Hard Drive Mirror (ONLY shown on Windows Desktop!) OR Lightweight Offline Preview Cache */}
          <div className="pt-2.5 border-t border-forest-100 space-y-2.5 text-xs">
            {isWinDesktop && (
              <div className="p-3 rounded-lg bg-sky-50/70 border border-sky-200 space-y-2">
                <div className="font-semibold text-sky-950 flex items-center justify-between gap-2">
                  <span>💻 Thư mục lưu trữ Offline trên ổ cứng Windows</span>
                  {liveStream2?.winHandle?.folderName && (
                    <span className="text-[11px] font-mono bg-white px-2 py-0.5 rounded border border-sky-200">
                      {liveStream2.winHandle.folderName}
                    </span>
                  )}
                </div>
                <p className="text-[11px] text-slate-600">
                  Đồng bộ 2 chiều theo đúng cây thư mục <code>QL_DVHD/HoSo/...</code>. Tự nhận diện file đã copy sẵn qua USB để không tải lại từ Drive.
                </p>
                <div className="flex flex-wrap items-center gap-2">
                  <button
                    type="button"
                    onClick={async () => {
                      try {
                        const res = await pickWindowsMirrorDirectory();
                        setWinMirrorTick((t) => t + 1);
                        showToast(`Đã liên kết thư mục ổ cứng Windows: "${res.folderName}"!`);
                      } catch (err: any) {
                        if (err?.name !== 'AbortError') showToast(err?.message || 'Không thể chọn thư mục');
                      }
                    }}
                    className="h-8 px-3 rounded-lg bg-sky-600 hover:bg-sky-700 text-white font-medium"
                  >
                    {liveStream2?.winHandle?.handle ? 'Đổi thư mục ổ cứng' : 'Chọn thư mục trên ổ cứng'}
                  </button>
                  {liveStream2?.winHandle?.handle && liveStream2.winHandle.permissionState !== 'granted' && (
                    <button
                      type="button"
                      onClick={async () => {
                        const ok = await requestWindowsHandlePermission(liveStream2.winHandle?.handle);
                        setWinMirrorTick((t) => t + 1);
                        showToast(ok ? 'Đã cấp lại quyền truy cập thư mục Windows!' : 'Chưa được cấp quyền thư mục.');
                      }}
                      className="h-8 px-3 rounded-lg bg-amber-500 hover:bg-amber-600 text-white font-medium"
                    >
                      Cấp lại quyền (1 chạm)
                    </button>
                  )}
                  {liveStream2?.winHandle?.handle && (
                    <button
                      type="button"
                      onClick={async () => {
                        await disconnectWindowsMirrorDirectory();
                        setWinMirrorTick((t) => t + 1);
                        showToast('Đã ngắt liên kết thư mục ổ cứng Windows.');
                      }}
                      className="h-8 px-2.5 rounded-lg border border-slate-300 bg-white text-slate-600"
                    >
                      Ngắt liên kết
                    </button>
                  )}
                </div>
                {liveStream2?.winHandle?.handle && (
                  <>
                    <label className="flex items-center gap-2 cursor-pointer text-slate-700">
                      <input
                        type="checkbox"
                        checked={winMirrorOn}
                        onChange={(e) => {
                          setWinMirrorOn(e.target.checked);
                          setWindowsAutoMirrorEnabled(e.target.checked);
                        }}
                        className="accent-[#0284c7] w-4 h-4"
                      />
                      <span>Tự động tải ảnh &amp; tài liệu về ổ cứng khi có mạng</span>
                    </label>
                    {(() => {
                      const winStatus = getWindowsMirrorSyncStatus();
                      if (liveStream2.winHandle.permissionState !== 'granted') {
                        return (
                          <div className="p-2 rounded bg-red-50 border border-red-300 text-red-800 text-[11px] font-semibold">
                            ⚠ Trình duyệt chưa được cấp lại quyền ghi thư mục "{liveStream2.winHandle.folderName}". Bấm "Cấp lại quyền (1 chạm)" để đồng bộ 2 chiều ổ cứng Windows!
                          </div>
                        );
                      }
                      if (winStatus?.permissionWarning) {
                        return (
                          <div className="p-2 rounded bg-red-50 border border-red-300 text-red-800 text-[11px] font-semibold">
                            ⚠ {winStatus.permissionWarning}
                          </div>
                        );
                      }
                      if (winStatus?.syncedAt) {
                        return (
                          <div className="p-2 rounded bg-white border border-sky-200 text-sky-900 text-[11px] font-medium">
                            Ổ cứng Windows: Đã đồng bộ <b>{winStatus.syncedFiles}</b> tệp · Đã chuyển{' '}
                            <b>{winStatus.movedFolders}</b> thư mục
                            {winStatus.cleanedOrphans > 0 ? ` · Đã dọn ${winStatus.cleanedOrphans} thư mục cũ` : ''} · Lúc{' '}
                            <b>{formatDateTimeVN(winStatus.syncedAt)}</b>
                          </div>
                        );
                      }
                      return null;
                    })()}
                  </>
                )}
              </div>
            )}

            {/* Lightweight Offline Preview Cache (For Mobile, Tablet, and Secondary Windows PCs) */}
            <div className="p-3 rounded-lg bg-forest-50/60 border border-forest-200 space-y-2">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <label className="flex items-center gap-2 cursor-pointer font-semibold text-forest-900">
                  <input
                    type="checkbox"
                    checked={offlineCacheOn}
                    onChange={(e) => {
                      setOfflineCacheOn(e.target.checked);
                      setOfflinePreviewCacheEnabled(e.target.checked);
                    }}
                    className="accent-[#2f7a47] w-4 h-4"
                  />
                  <span>Lưu bản nén nhẹ (~900px) để xem giấy tờ/ảnh khi Offline</span>
                </label>
                <button
                  type="button"
                  onClick={async () => {
                    const n = await clearOfflinePreviewCache();
                    setWinMirrorTick((t) => t + 1);
                    showToast(`Đã dọn sạch ${n} bản ảnh đệm xem Offline!`);
                  }}
                  className="h-7 px-2.5 rounded border border-forest-300 bg-white hover:bg-forest-100 text-forest-800 font-medium"
                >
                  Dọn bộ nhớ đệm
                </button>
              </div>
              <div className="text-[11px] text-slate-600">
                Đang lưu đệm: <b>{liveStream2?.cacheStats?.count || 0}</b> tệp (
                <b>{((liveStream2?.cacheStats?.totalBytes || 0) / (1024 * 1024)).toFixed(2)} MB</b>) · Hỗ trợ cả Ảnh (~900px) &amp; PDF (≤ 2 MB giữ PDF gốc, &gt; 2 MB tự chuyển trang ảnh nén tối đa 20 trang).
              </div>

              <div className="flex flex-wrap items-center gap-2 pt-1">
                {!preloadProgress?.running ? (
                  <button
                    type="button"
                    onClick={async () => {
                      if (!navigator.onLine) {
                        showToast('Cần có Internet để tải sẵn ảnh & PDF nén nhẹ từ Google Drive!');
                        return;
                      }
                      const controller = new AbortController();
                      preloadAbortRef.current = controller;
                      setPreloadProgress({ running: true, done: 0, total: 0, totalBytes: 0, currentName: 'Đang quét danh sách tệp...' });
                      try {
                        const res = await preloadAllOfflinePreviews({
                          accessToken: accessToken.trim() || undefined,
                          signal: controller.signal,
                          onProgress: (info) =>
                            setPreloadProgress({
                              running: true,
                              done: info.done,
                              total: info.total,
                              totalBytes: info.totalBytes,
                              currentName: info.currentName
                            })
                        });
                        setWinMirrorTick((t) => t + 1);
                        if (res.total === 0) {
                          showToast('Tất cả ảnh & PDF có trên Google Drive đều đã được lưu đệm Offline!');
                        } else if (res.aborted) {
                          showToast(`Đã tạm dừng tải đệm (${res.downloaded}/${res.total} tệp · ${(res.totalBytes / (1024 * 1024)).toFixed(2)} MB).`);
                        } else {
                          showToast(`Đã tải sẵn ${res.downloaded}/${res.total} ảnh & PDF nén nhẹ (${(res.totalBytes / (1024 * 1024)).toFixed(2)} MB) để xem Offline!`);
                        }
                      } catch (err: any) {
                        if (err instanceof DriveAuthExpiredError || err?.code === 'DRIVE_AUTH_EXPIRED') {
                          showToast('Phiên Google Drive đã hết hạn — Hãy bấm "Đăng nhập Google Drive" trước khi tải đệm!');
                        } else {
                          showToast(`Lỗi tải đệm Offline: ${err?.message || 'Thử lại sau'}`);
                        }
                      } finally {
                        preloadAbortRef.current = null;
                        setPreloadProgress(null);
                      }
                    }}
                    className="h-8 px-3 rounded-lg bg-forest-600 hover:bg-forest-700 text-white font-medium inline-flex items-center gap-1.5"
                  >
                    <Download className="w-3.5 h-3.5" /> Tải sẵn toàn bộ ảnh &amp; PDF nén nhẹ về máy (để xem Offline)
                  </button>
                ) : (
                  <div className="w-full space-y-1.5 bg-white border border-forest-200 rounded-lg p-2.5">
                    <div className="flex items-center justify-between gap-2 text-[11px]">
                      <span className="font-semibold text-forest-900">
                        Đang tải đệm {preloadProgress.done}/{preloadProgress.total} tệp ·{' '}
                        {(preloadProgress.totalBytes / (1024 * 1024)).toFixed(2)} MB
                      </span>
                      <button
                        type="button"
                        onClick={() => preloadAbortRef.current?.abort()}
                        className="h-7 px-2.5 rounded bg-red-50 hover:bg-red-100 border border-red-300 text-red-700 font-semibold"
                      >
                        Tạm dừng / Hủy
                      </button>
                    </div>
                    <div className="w-full h-2 rounded-full bg-forest-100 overflow-hidden">
                      <div
                        className="h-full bg-forest-600 transition-all"
                        style={{
                          width: preloadProgress.total > 0 ? `${Math.round((preloadProgress.done / preloadProgress.total) * 100)}%` : '10%'
                        }}
                      />
                    </div>
                    {preloadProgress.currentName && (
                      <div className="text-[10px] text-slate-500 truncate">Tệp hiện tại: {preloadProgress.currentName}</div>
                    )}
                  </div>
                )}
              </div>
            </div>

            {/* Migrate Legacy Base64 Images to Drive (Requirement #6) */}
            <div className="flex flex-wrap items-center justify-between gap-2 pt-1">
              <button
                type="button"
                disabled={migratingBase64}
                onClick={handleMigrateLegacyBase64}
                className="h-9 px-3.5 rounded-lg border border-amber-400 bg-amber-50 hover:bg-amber-100 text-amber-950 font-semibold"
              >
                {migratingBase64
                  ? 'Đang đẩy ảnh cũ lên Drive...'
                  : 'Đẩy ảnh/tài liệu base64 cũ lên Google Drive & giải phóng bộ nhớ máy'}
              </button>
            </div>
          </div>

          <div className="pt-2 border-t border-forest-100 space-y-1.5">
            <div className="text-xs font-medium text-forest-900 flex items-center gap-1.5">
              <FileCheck2 className="w-4 h-4 text-forest-600" /> Kiểm thử bộ nén tài liệu đính kèm Drive (1–5 trang → Ảnh &le; 2000px; &gt;5 trang → PDF)
            </div>
            <input type="file" accept="image/*,.pdf" onChange={handleTestAttachmentRule} className="text-xs" />
            {attachmentInfo && (
              <div className="text-xs bg-forest-50 text-forest-900 p-2 rounded border border-forest-200">
                {attachmentInfo}
              </div>
            )}
          </div>
        </div>

        <div className="bg-white rounded-xl border border-forest-200 p-4 space-y-3">
          <h3 className="font-semibold text-forest-900 text-sm">Sao lưu & Khôi phục JSON ngoại tuyến</h3>
          <p className="text-xs text-slate-500">
            Xuất toàn bộ cơ sở dữ liệu IndexedDB ra file JSON chuẩn để lưu trữ độc lập trên máy tính/điện thoại hoặc chuyển sang thiết bị khác mà không cần Internet.
          </p>
          <div className="flex flex-wrap gap-2">
            <button
              onClick={() => {
                exportFullBackupJson();
                showToast('Đã tải xuống file sao lưu JSON toàn hệ thống!');
              }}
              className="h-10 px-4 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-xs font-medium flex items-center gap-1.5"
            >
              <Download className="w-4 h-4" /> Tải bản sao lưu JSON đầy đủ
            </button>

            <label className="h-10 px-4 rounded-lg border border-forest-300 bg-white hover:bg-forest-50 text-forest-800 text-xs font-medium flex items-center gap-1.5 cursor-pointer">
              <Upload className="w-4 h-4" /> Khôi phục từ file JSON
              <input type="file" accept=".json" onChange={handleRestoreJson} className="hidden" />
            </label>
          </div>

          {/* Chế độ lưu trữ (Archive) Nhật ký biến động & thao tác */}
          <div className="pt-3 border-t border-forest-100 space-y-2">
            <div className="text-xs font-semibold text-forest-900">
              Lưu trữ (Archive) Nhật ký giao dịch &amp; Nhật ký thao tác
            </div>
            <p className="text-[11px] text-slate-500">
              Xuất và dọn các giao dịch / nhật ký cũ hơn mốc ngày chọn để giữ ứng dụng luôn mượt mà theo thời gian (không ảnh hưởng tồn kho hiện tại).
            </p>
            <div className="flex flex-wrap items-center gap-2 text-xs">
              <label className="text-slate-600">Lưu trữ dữ liệu trước ngày:</label>
              <div className="w-36">
                <DateInputVN value={archiveCutoffDate} onChange={setArchiveCutoffDate} className="w-full h-8 rounded border border-slate-300 px-2 text-xs bg-white" />
              </div>
              <button
                type="button"
                onClick={handleArchiveOldLogs}
                className="h-8 px-3 rounded-lg bg-forest-600 hover:bg-forest-700 text-white font-medium"
              >
                Xuất lưu trữ &amp; Dọn nhật ký cũ
              </button>
              <label className="h-8 px-3 rounded-lg border border-forest-300 bg-white hover:bg-forest-50 text-forest-800 font-medium inline-flex items-center cursor-pointer">
                Kiểm tra file lưu trữ
                <input type="file" accept=".json" onChange={handleInspectArchiveFile} className="hidden" />
              </label>
            </div>
            {archiveInspect && (
              <div className="text-xs bg-forest-50 border border-forest-200 rounded p-2 text-forest-900">
                File <b>{archiveInspect.fileName}</b> (mốc {formatDateVN(archiveInspect.cutoff)}):{' '}
                <b>{archiveInspect.txCount}</b> giao dịch &amp; <b>{archiveInspect.logCount}</b> dòng nhật ký thao tác.
              </div>
            )}
          </div>

          {/* Trash Recovery (AC17 Soft Delete) */}
          {(() => {
            const trashFacCount = data?.deletedFacilities.length || 0;
            const trashSpCount = data?.deletedSpecies.length || 0;
            const trashTotalCount = trashFacCount + trashSpCount;
            return (
          <div className="pt-3 border-t border-forest-100 space-y-2">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="text-xs font-semibold text-forest-900 flex items-center gap-1.5">
                <Trash2 className="w-4 h-4 text-slate-500" /> Thùng rác xóa mềm ({trashTotalCount} bản ghi)
              </div>
              {trashTotalCount > 0 && (
                <button
                  type="button"
                  disabled={emptyingTrash}
                  onClick={() =>
                    setConfirmAction({
                      title: `Xác nhận xóa vĩnh viễn toàn bộ Thùng rác (${trashTotalCount} mục)`,
                      message: `Xóa vĩnh viễn tất cả ${trashFacCount} cơ sở nuôi và ${trashSpCount} loài trong Thùng rác?`,
                      detail:
                        'Hành động này KHÔNG THỂ HOÀN TÁC. Toàn bộ bản ghi trong IndexedDB, thư mục tương ứng trên Google Drive (nếu đang kết nối) và trên ổ cứng Windows (nếu đang cấp quyền) sẽ bị xóa vĩnh viễn theo lô.',
                      confirmLabel: 'Xác nhận xóa tất cả',
                      cancelLabel: 'Hủy',
                      tone: 'danger',
                      onConfirm: async () => {
                        setEmptyingTrash(true);
                        try {
                          const res = await emptySoftDeleteTrashEverywhere(accessToken.trim() || undefined);
                          await runDataAudit();
                          showToast(
                            `Đã xóa vĩnh viễn toàn bộ thùng rác (${res.deletedFacilitiesCount} cơ sở, ${res.deletedSpeciesCount} loài)${
                              res.driveTrashedCount > 0 ? ` · Dọn ${res.driveTrashedCount} thư mục Drive` : ''
                            }${res.windowsDeletedCount > 0 ? ` · Dọn ${res.windowsDeletedCount} thư mục Windows` : ''}${
                              res.syncedDrive ? ' · Đã đồng bộ Google Drive!' : '!'
                            }`
                          );
                        } finally {
                          setEmptyingTrash(false);
                        }
                      }
                    })
                  }
                  className="h-7 px-2.5 rounded-lg bg-red-600 hover:bg-red-700 disabled:opacity-50 text-white text-xs font-semibold inline-flex items-center gap-1 shadow-sm"
                >
                  <Trash2 className="w-3.5 h-3.5" /> {emptyingTrash ? 'Đang xóa...' : `Xóa tất cả (${trashTotalCount})`}
                </button>
              )}
            </div>
            <div className="max-h-36 overflow-auto divide-y divide-forest-100 text-xs">
              {data?.deletedFacilities.map((f) => (
                <div key={f.id} className="py-1.5 flex items-center justify-between gap-2">
                  <span className="truncate">Cơ sở: <b>{f.facility_name}</b></span>
                  <div className="flex items-center gap-2 shrink-0">
                    <button
                      onClick={async () => {
                        const ok = await confirm({
                          title: 'Xác nhận khôi phục cơ sở nuôi',
                          message: `Khôi phục cơ sở "${f.facility_name}" từ Thùng rác về danh sách đang hoạt động?`,
                          tone: 'primary',
                          confirmLabel: 'Xác nhận khôi phục'
                        });
                        if (!ok) return;
                        await db.facilities.update(f.id, {
                          is_deleted: false,
                          updated_at: new Date().toISOString(),
                          version: (f.version || 1) + 1,
                          sync_status: 'pending'
                        });
                        await runDataAudit();
                        showToast(`Đã khôi phục cơ sở "${f.facility_name}"`);
                      }}
                      className="text-forest-700 hover:underline font-medium inline-flex items-center gap-1"
                    >
                      <RotateCcw className="w-3 h-3" /> Khôi phục
                    </button>
                    <button
                      disabled={emptyingTrash}
                      onClick={() =>
                        setConfirmAction({
                          title: 'Xác nhận xóa vĩnh viễn cơ sở nuôi',
                          message: `Xóa vĩnh viễn cơ sở "${f.facility_name}" khỏi Thùng rác?`,
                          detail:
                            'Hành động này không thể hoàn tác và sẽ xóa luôn hồ sơ liên quan, thư mục tương ứng trên Google Drive (nếu đang kết nối) và ổ cứng Windows (nếu đang cấp quyền).',
                          confirmLabel: 'Xác nhận xóa',
                          cancelLabel: 'Hủy',
                          tone: 'danger',
                          onConfirm: async () => {
                            setEmptyingTrash(true);
                            try {
                              const res = await permanentlyDeleteFacilityEverywhere(f.id, accessToken.trim() || undefined);
                              await runDataAudit();
                              showToast(
                                `Đã xóa vĩnh viễn cơ sở "${f.facility_name}"${res.driveTrashed ? ' · Đã xóa thư mục trên Drive' : ''}${res.windowsDeleted ? ' · Đã xóa thư mục trên ổ cứng Windows' : ''}!`
                              );
                            } finally {
                              setEmptyingTrash(false);
                            }
                          }
                        })
                      }
                      className="text-red-600 hover:underline font-medium inline-flex items-center gap-1 disabled:opacity-40"
                    >
                      <Trash2 className="w-3 h-3" /> Xóa vĩnh viễn
                    </button>
                  </div>
                </div>
              ))}
              {data?.deletedSpecies.map((s) => (
                <div key={s.id} className="py-1.5 flex items-center justify-between gap-2">
                  <span className="truncate">Loài: <b>{s.vietnamese_name}</b></span>
                  <div className="flex items-center gap-2 shrink-0">
                    <button
                      onClick={async () => {
                        const ok = await confirm({
                          title: 'Xác nhận khôi phục loài',
                          message: `Khôi phục loài "${s.vietnamese_name}" từ Thùng rác về danh mục loài?`,
                          tone: 'primary',
                          confirmLabel: 'Xác nhận khôi phục'
                        });
                        if (!ok) return;
                        await db.species.update(s.id, {
                          is_deleted: false,
                          updated_at: new Date().toISOString(),
                          version: (s.version || 1) + 1,
                          sync_status: 'pending'
                        });
                        showToast(`Đã khôi phục loài "${s.vietnamese_name}"`);
                      }}
                      className="text-forest-700 hover:underline font-medium inline-flex items-center gap-1"
                    >
                      <RotateCcw className="w-3 h-3" /> Khôi phục
                    </button>
                    <button
                      disabled={emptyingTrash}
                      onClick={() =>
                        setConfirmAction({
                          title: 'Xác nhận xóa vĩnh viễn loài',
                          message: `Xóa vĩnh viễn loài "${s.vietnamese_name}" khỏi IndexedDB?`,
                          detail: 'Hành động này không thể hoàn tác.',
                          confirmLabel: 'Xác nhận xóa',
                          cancelLabel: 'Hủy',
                          tone: 'danger',
                          onConfirm: async () => {
                            await db.species.delete(s.id);
                            await logAudit('PERMANENT_DELETE_SPECIES', 'species', s.id, `Xóa vĩnh viễn loài "${s.vietnamese_name}"`);
                            await runDataAudit();
                            showToast(`Đã xóa vĩnh viễn loài "${s.vietnamese_name}"!`);
                          }
                        })
                      }
                      className="text-red-600 hover:underline font-medium inline-flex items-center gap-1 disabled:opacity-40"
                    >
                      <Trash2 className="w-3 h-3" /> Xóa vĩnh viễn
                    </button>
                  </div>
                </div>
              ))}
              {!data?.deletedFacilities.length && !data?.deletedSpecies.length && (
                <div className="text-slate-400 py-1">Thùng rác hiện đang trống.</div>
              )}
            </div>
          </div>
            );
          })()}
        </div>
      </div>
      {/* Safe 2-step Full Wipe Modal (Requires Full Backup First) */}
      {wipeModalOpen && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center">
          <div className="w-full max-w-md bg-white rounded-xl shadow-2xl border border-red-300 overflow-hidden">
            <div className="px-4 py-3 bg-red-50 border-b border-red-200 font-semibold text-red-900 text-sm flex items-center gap-2">
              <AlertTriangle className="w-4 h-4 text-red-600" /> Xóa toàn bộ dữ liệu (Bắt buộc Backup trước)
            </div>
            <div className="p-4 space-y-3 text-xs text-slate-700">
              <p>
                Thao tác này sẽ xóa sạch toàn bộ dữ liệu cơ sở nuôi, loài, tồn kho, giao dịch, vi phạm, giấy tờ và nhật ký thao tác để bạn làm mới hoặc xóa các trường dữ liệu lõi không dùng.
              </p>
              <div className="p-3 rounded-lg bg-forest-50 border border-forest-200 space-y-2">
                <div className="font-semibold text-forest-900">
                  Bước 1 (Bắt buộc): Tải bản sao lưu JSON hoàn chỉnh
                </div>
                <button
                  type="button"
                  onClick={async () => {
                    await exportFullBackupJson();
                    setWipeBackupDone(true);
                    showToast('Đã hoàn tất tải bản sao lưu JSON! Đã mở khóa Bước 2.');
                  }}
                  className="h-9 px-3 rounded-lg bg-forest-600 hover:bg-forest-700 text-white font-medium inline-flex items-center gap-1.5"
                >
                  <Download className="w-4 h-4" /> {wipeBackupDone ? 'Đã sao lưu hoàn chỉnh ✓' : 'Tải bản sao lưu đầy đủ (.json)'}
                </button>
              </div>
              <div className={`p-3 rounded-lg border space-y-2 ${wipeBackupDone ? 'bg-red-50 border-red-200' : 'bg-slate-50 border-slate-200 opacity-60'}`}>
                <div className="font-semibold text-red-900">
                  Bước 2: Xác nhận xóa sạch toàn bộ dữ liệu nghiệp vụ
                </div>
                <button
                  type="button"
                  disabled={!wipeBackupDone}
                  onClick={handleConfirmFullWipe}
                  className="h-9 px-3 rounded-lg bg-red-600 hover:bg-red-700 disabled:bg-slate-400 text-white font-semibold"
                >
                  Xác nhận xóa toàn bộ dữ liệu
                </button>
              </div>
            </div>
            <div className="p-3 bg-slate-50 border-t flex justify-end">
              <button
                type="button"
                onClick={() => setWipeModalOpen(false)}
                className="h-8 px-3 rounded border border-slate-300 bg-white text-xs"
              >
                Đóng
              </button>
            </div>
          </div>
        </div>
      )}

      {/* JSON Restore Preview Modal (Requirement #3) */}
      {restorePreview && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center">
          <div className="w-full max-w-md bg-white rounded-xl shadow-2xl border border-forest-200 overflow-hidden">
            <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 font-semibold text-forest-900 text-sm">
              Xem trước bản sao lưu trước khi khôi phục
            </div>
            <div className="p-4 space-y-3 text-xs">
              <div className="text-slate-600">
                Tên file: <b className="text-forest-900">{restorePreview.fileName}</b>
              </div>
              <table className="min-w-full border border-forest-200 rounded-lg overflow-hidden">
                <thead>
                  <tr className="bg-forest-50 border-b border-forest-200 text-forest-900">
                    <th className="px-3 py-2 font-semibold">Hạng mục kiểm tra</th>
                    <th className="px-3 py-2 font-semibold">Giá trị trong file</th>
                  </tr>
                </thead>
                <tbody>
                  <tr className="border-b border-forest-100">
                    <td className="px-3 py-2 text-slate-600">Ngày tạo bản sao lưu</td>
                    <td className="px-3 py-2 text-right font-semibold">{restorePreview.exportedAt ? formatDateTimeVN(restorePreview.exportedAt) : 'Không rõ'}</td>
                  </tr>
                  <tr className="border-b border-forest-100">
                    <td className="px-3 py-2 text-slate-600">Số cơ sở nuôi</td>
                    <td className="px-3 py-2 text-right font-bold text-forest-800">{restorePreview.counts.facilities}</td>
                  </tr>
                  <tr className="border-b border-forest-100">
                    <td className="px-3 py-2 text-slate-600">Số loài động vật</td>
                    <td className="px-3 py-2 text-right font-bold text-forest-800">{restorePreview.counts.species}</td>
                  </tr>
                  <tr className="border-b border-forest-100">
                    <td className="px-3 py-2 text-slate-600">Số giao dịch biến động</td>
                    <td className="px-3 py-2 text-right font-bold text-forest-800">{restorePreview.counts.transactions}</td>
                  </tr>
                  <tr>
                    <td className="px-3 py-2 text-slate-600">Số quyết định vi phạm</td>
                    <td className="px-3 py-2 text-right font-bold text-red-700">{restorePreview.counts.violations}</td>
                  </tr>
                </tbody>
              </table>
              <p className="text-amber-800 bg-amber-50 border border-amber-200 rounded p-2">
                Hệ thống sẽ tự động tải về 1 bản sao lưu an toàn của dữ liệu hiện tại trước khi ghi đè dữ liệu mới.
              </p>
            </div>
            <div className="p-3 bg-forest-50 border-t border-forest-200 flex justify-end gap-2">
              <button onClick={() => setRestorePreview(null)} className="h-9 px-3 rounded-lg border border-slate-300 bg-white text-xs">
                Hủy
              </button>
              <button onClick={handleConfirmRestoreJson} className="h-9 px-4 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-xs font-semibold">
                Xác nhận khôi phục
              </button>
            </div>
          </div>
        </div>
      )}
      <ConfirmActionModal state={confirmAction} onCancel={() => setConfirmAction(null)} />
    </div>
  );
};
