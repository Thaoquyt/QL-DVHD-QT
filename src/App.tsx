import React, { Suspense, lazy, useCallback, useEffect, useRef, useState } from 'react';
import { useConfirm } from './components/ConfirmProvider';
import { useLiveQuery } from 'dexie-react-hooks';
import {
  Trees,
  Wifi,
  WifiOff,
  ShieldCheck,
  PanelLeftClose,
  PanelLeftOpen,
  Grid2X2,
  HelpCircle,
  Bell,
  AlertOctagon,
  RefreshCw,
  RotateCcw,
  ExternalLink,
  X
} from 'lucide-react';
import { db } from './db/database';
import {
  initStoragePersistence,
  seedDefaultReferenceData,
  loadSampleTestingData,
  type StorageStatus
} from './db/seed';
import {
  initMultiTabBroadcast,
  updateSBestSnapshotIfBetter,
  getSBestMeta,
  restoreFromSBest,
  computeAppNotifications,
  dismissNotificationIds,
  DRIVE_SESSION_EVENT,
  getAutoSyncEnabled,
  getSessionDriveToken,
  getStoredDriveFolderId,
  getStoredGoogleClientId,
  isDriveSessionExpired,
  isWindowsDesktop,
  setSessionDriveToken
} from './utils/offlineGuard';
import { formatDateTimeVN } from './utils/formatters';
import {
  DriveAuthExpiredError,
  loadPendingConflictsFromDb,
  requestGoogleDriveAccessToken,
  SYNC_TABLES,
  type ConflictItem,
  type PeerDeviceInfo
} from './engines/driveSyncEngine';
import {
  getSavedWindowsMirrorHandle,
  isFullSyncRunning,
  requestWindowsHandlePermission,
  runFullSyncCycle
} from './engines/localMirrorEngine';
import {
  checkLegalRegistryUpdates,
  dismissLegalProposalAndDoc,
  getLegalBannerAlerts,
  LEGAL_ALERTS_EVENT,
  reconcileLegalStatesInDb,
  shouldRunScheduledLegalCheck
} from './engines/legalUpdateEngine';
import { ensureCitesIndexCached } from './engines/citesIndexEngine';
import {
  AUDIT_LOG_AUTO_EXPORTED_EVENT,
  checkAndRotateAuditLogs
} from './engines/auditLogRotation';
import {
  DEFAULT_APP_NAME,
  DEFAULT_APP_SUBTITLE,
  readCachedBrandingFromLocalStorage
} from './utils/uiConfigSync';
import { MODULES, type ModuleId } from './types/navigation';
import { DashboardModule } from './modules/DashboardModule';
import { FacilitiesModule } from './modules/FacilitiesModule';
import { InventoryModule } from './modules/InventoryModule';
import { SpeciesModule } from './modules/SpeciesModule';
import { InfoModule } from './modules/InfoModule';

// P2-1: Code-splitting các Tab nặng (Tab 5, 6, 7, 8) để giảm kích thước bundle khởi động
const ReportsModule = lazy(() =>
  import('./modules/ReportsModule').then((m) => ({ default: m.ReportsModule }))
);
const ExcelModule = lazy(() =>
  import('./modules/ExcelModule').then((m) => ({ default: m.ExcelModule }))
);
const AuditRegistryModule = lazy(() =>
  import('./modules/AuditRegistryModule').then((m) => ({ default: m.AuditRegistryModule }))
);
const SyncBackupModule = lazy(() =>
  import('./modules/SyncBackupModule').then((m) => ({ default: m.SyncBackupModule }))
);

export const App: React.FC = () => {
  const confirm = useConfirm();
  const [activeModule, setActiveModule] = useState<ModuleId>('dashboard');
  const [sidebarCollapsed, setSidebarCollapsed] = useState(false);
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);
  const [helpOpen, setHelpOpen] = useState(false);
  const [notifOpen, setNotifOpen] = useState(false);
  const [notifTick, setNotifTick] = useState(0);
  const [otherTabSaved, setOtherTabSaved] = useState<{ table: string; at: string } | null>(null);
  const [hasUnsavedChanges, setHasUnsavedChanges] = useState(false);
  const [pendingNavAction, setPendingNavAction] = useState<(() => void) | null>(null);
  const [savingBeforeLeave, setSavingBeforeLeave] = useState(false);
  const activeSaveHandlerRef = useRef<(() => Promise<void>) | null>(null);
  const [restoringSBest, setRestoringSBest] = useState(false);
  const [isOnline, setIsOnline] = useState<boolean>(() => navigator.onLine);
  const [storageStatus, setStorageStatus] = useState<StorageStatus>({
    persisted: false,
    usageBytes: 0,
    quotaBytes: 0
  });
  const [bootstrapping, setBootstrapping] = useState(true);
  const [loadingSample, setLoadingSample] = useState(false);
  const [toastMsg, setToastMsg] = useState<string | null>(null);
  const [facilityPreset, setFacilityPreset] = useState<Record<string, string> | null>(null);
  const [focusFacilityId, setFocusFacilityId] = useState<string | null>(null);
  const [conflicts, setConflicts] = useState<ConflictItem[]>([]);
  const [peerDevices, setPeerDevices] = useState<PeerDeviceInfo[]>([]);
  const [installPromptEvent, setInstallPromptEvent] = useState<any>(null);
  const [isSyncingNow, setIsSyncingNow] = useState(false);
  const [driveSessionExpired, setDriveSessionExpired] = useState<boolean>(isDriveSessionExpired);
  const [reconnectingDrive, setReconnectingDrive] = useState(false);
  const [auditInitialSubTab, setAuditInitialSubTab] = useState<'warnings' | 'registry' | 'logs' | 'legal' | undefined>(undefined);
  const [legalBannerDismissed, setLegalBannerDismissed] = useState(false);
  const [legalAlertTick, setLegalAlertTick] = useState(0);
  const [safeCloseModal, setSafeCloseModal] = useState<{
    stage: 'syncing' | 'done' | 'error';
    message: string;
  } | null>(null);
  const [winPermTick, setWinPermTick] = useState(0);

  const showToast = useCallback((msg: string) => {
    setToastMsg(msg);
  }, []);

  useEffect(() => {
    if (!toastMsg) return;
    const timer = window.setTimeout(() => setToastMsg(null), 3200);
    return () => window.clearTimeout(timer);
  }, [toastMsg]);

  useEffect(() => {
    const onOnline = () => setIsOnline(true);
    const onOffline = () => setIsOnline(false);
    const onBeforeInstallPrompt = (e: Event) => {
      e.preventDefault();
      setInstallPromptEvent(e);
    };
    window.addEventListener('online', onOnline);
    window.addEventListener('offline', onOffline);
    window.addEventListener('beforeinstallprompt', onBeforeInstallPrompt);
    return () => {
      window.removeEventListener('online', onOnline);
      window.removeEventListener('offline', onOffline);
      window.removeEventListener('beforeinstallprompt', onBeforeInstallPrompt);
    };
  }, []);

  // Multi-tab overwrite guard via BroadcastChannel
  useEffect(() => {
    return initMultiTabBroadcast((info) => {
      setOtherTabSaved(info);
    });
  }, []);

  // Restore unresolved sync conflicts persisted in IndexedDB across app restarts
  useEffect(() => {
    loadPendingConflictsFromDb().then((saved) => {
      if (saved.length > 0) setConflicts(saved);
    });
  }, []);

  // Warn before closing/reloading tab if a form has unsaved dirty changes
  useEffect(() => {
    if (!hasUnsavedChanges) return;
    const onBeforeUnload = (e: BeforeUnloadEvent) => {
      e.preventDefault();
      e.returnValue = '';
    };
    window.addEventListener('beforeunload', onBeforeUnload);
    return () => window.removeEventListener('beforeunload', onBeforeUnload);
  }, [hasUnsavedChanges]);

  useEffect(() => {
    let cancelled = false;
    (async () => {
      try {
        const [persistInfo, seeded] = await Promise.all([
          initStoragePersistence(),
          seedDefaultReferenceData()
        ]);
        if (!cancelled) {
          setStorageStatus(persistInfo);
          if (seeded.registrySeeded > 0 || seeded.refsSeeded > 0) {
            setToastMsg(
              `Đã tự động khởi tạo ${seeded.registrySeeded || 63} trường Field Registry & ${
                seeded.refsSeeded || 951
              } loài pháp lý vào IndexedDB`
            );
          }
        }
      } catch (err) {
        console.error('Lỗi khởi tạo dữ liệu mặc định:', err);
      } finally {
        if (!cancelled) setBootstrapping(false);
      }
    })();
    return () => {
      cancelled = true;
    };
  }, []);

  const liveBadges = useLiveQuery(async () => {
    const [
      openWarnings,
      syncMeta,
      branding,
      legalBatches,
      activeVnLegalDocs,
      firstVnRef,
      facCount,
      mergePreviewSnap,
      pendingUploadsCount,
      winHandle,
      ...pendingPerTable
    ] = await Promise.all([
      db.data_warnings.filter((w) => !w.is_deleted && w.status === 'open').count(),
      db.sync_metadata.get('sync-primary'),
      db.app_settings.get('branding'),
      db.legal_update_batches.filter((b) => !b.is_deleted && b.scope === 'VN' && b.status === 'completed').toArray(),
      db.legal_documents.filter((d) => !d.is_deleted && d.domain === 'VN_APPENDIX' && d.status === 'ACTIVE').toArray(),
      db.classification_refs
        .filter((r) => !r.is_deleted && Boolean(r.vn_document_ref) && !String(r.vn_document_ref).toUpperCase().startsWith('CITES'))
        .first(),
      db.facilities.filter((f) => !f.is_deleted).count(),
      db.import_snapshots.get('merge_preview_snapshot'),
      db.pending_uploads.count(),
      isWindowsDesktop() ? getSavedWindowsMirrorHandle() : Promise.resolve(null),
      ...SYNC_TABLES.map((t) =>
        (db as any)[t]
          .filter((r: any) => r.sync_status === 'pending')
          .count()
      )
    ]);
    const pendingRecordsCount = (pendingPerTable as number[]).reduce((sum, n) => sum + (n || 0), 0);
    const today = new Date().toISOString().slice(0, 10);
    const activeVnDoc = [...activeVnLegalDocs].sort((a, b) =>
      (b.effective_date || '').localeCompare(a.effective_date || '')
    )[0];
    const activeBatch = [...legalBatches]
      .filter((b) => b.effective_date <= today && !String(b.document_name || '').toUpperCase().startsWith('CITES'))
      .sort((a, b) => b.effective_date.localeCompare(a.effective_date))[0];
    const activeCircular =
      activeVnDoc?.code || activeBatch?.document_name || firstVnRef?.vn_document_ref || '85/2025/TT-BNNMT';
    const cachedBrand = readCachedBrandingFromLocalStorage();
    return {
      openWarnings,
      lastSyncedAt: syncMeta?.last_synced_at || '',
      driveFolderId: syncMeta?.drive_folder_id || '',
      appName: branding?.app_name || cachedBrand?.app_name || DEFAULT_APP_NAME,
      appSubtitle: branding?.app_subtitle || cachedBrand?.app_subtitle || DEFAULT_APP_SUBTITLE,
      logoBase64: branding?.logo_base64 ?? cachedBrand?.app_logo_data_url ?? null,
      activeCircular,
      facCount,
      mergePreviewSnap,
      pendingUploadsCount,
      pendingRecordsCount,
      winHandle
    };
  }, [winPermTick]);

  // Keep browser tab title synced live with customized app_name
  useEffect(() => {
    const title = liveBadges?.appName || readCachedBrandingFromLocalStorage()?.app_name || DEFAULT_APP_NAME;
    if (title) document.title = title;
  }, [liveBadges?.appName]);

  // Listen for Drive OAuth2 session expiry/reconnection events
  useEffect(() => {
    const onDriveSessionChanged = () => setDriveSessionExpired(isDriveSessionExpired());
    window.addEventListener(DRIVE_SESSION_EVENT, onDriveSessionChanged);
    return () => window.removeEventListener(DRIVE_SESSION_EVENT, onDriveSessionChanged);
  }, []);

  const runBackgroundAutoSync = useCallback(async () => {
    if (!navigator.onLine || !getAutoSyncEnabled() || isFullSyncRunning() || isDriveSessionExpired()) return;
    const token = getSessionDriveToken();
    if (!token) return;
    setIsSyncingNow(true);
    try {
      const res = await runFullSyncCycle({
        accessToken: token,
        configuredFolderId: getStoredDriveFolderId() || liveBadges?.driveFolderId || undefined
      });
      setPeerDevices(res.peerDevices);
      if (res.conflicts.length > 0) setConflicts(res.conflicts);
    } catch (err: any) {
      if (err instanceof DriveAuthExpiredError || err?.code === 'DRIVE_AUTH_EXPIRED') {
        setDriveSessionExpired(true);
      }
      // pause silently until user reconnects via banner
    } finally {
      setIsSyncingNow(false);
    }
  }, [liveBadges?.driveFolderId]);

  // 1-tap reconnect handler from top expired-session banner -> opens GIS popup -> auto-resumes sync!
  const handleReconnectGoogleDrive = async () => {
    const clientId = getStoredGoogleClientId();
    if (!clientId) {
      handleNavigate('sync');
      showToast('Vui lòng nhập Google Client ID trong Tab Đồng bộ & Sao lưu để kết nối lại!');
      return;
    }
    setReconnectingDrive(true);
    try {
      const resp = await requestGoogleDriveAccessToken(clientId, '');
      setSessionDriveToken(resp.access_token, resp.expires_in);
      setDriveSessionExpired(false);
      showToast('Đã kết nối lại Google Drive — Đang tự động chạy tiếp đồng bộ...');
      setIsSyncingNow(true);
      try {
        const res = await runFullSyncCycle({
          accessToken: resp.access_token,
          configuredFolderId: getStoredDriveFolderId() || liveBadges?.driveFolderId || undefined,
          onConfirmFreshHydration: async (info) =>
            confirm({
              title: 'Nạp dữ liệu lần đầu từ Google Drive',
              message: `Phát hiện dữ liệu trên Google Drive (${info.facilitiesCount} cơ sở · cập nhật lúc ${formatDateTimeVN(info.latestSyncedAt)} từ ${info.sourceDeviceName}). Bạn có muốn nạp toàn bộ dữ liệu từ Drive về máy này?`,
              detail:
                'Thiết bị hiện tại chưa có dữ liệu người dùng. Nạp trực tiếp từ Drive sẽ thay thế dữ liệu khởi tạo mặc định bằng bản chuẩn trên Drive (0 xung đột).',
              confirmLabel: 'Nạp toàn bộ từ Drive',
              cancelLabel: 'Để sau',
              tone: 'primary'
            })
        });
        if (res.hydrationCancelled) {
          showToast('Đã hủy nạp dữ liệu lần đầu từ Google Drive.');
          return;
        }
        setPeerDevices(res.peerDevices);
        if (res.conflicts.length > 0) setConflicts(res.conflicts);
        showToast(
          res.hydratedFromDrive
            ? `Đã nạp toàn bộ dữ liệu từ Google Drive (${res.deviceFileName}) · 0 xung đột!`
            : `Đồng bộ tiếp thành công (${res.deviceFileName})!`
        );
      } finally {
        setIsSyncingNow(false);
      }
    } catch (err: any) {
      showToast(err?.message || 'Chưa kết nối lại được Google Drive.');
    } finally {
      setReconnectingDrive(false);
    }
  };

  // Reconcile due legal docs & already-ACTIVE 0-diff proposals safely outside useLiveQuery
  useEffect(() => {
    if (bootstrapping) return;
    void reconcileLegalStatesInDb();
  }, [bootstrapping]);

  // Listen for auto-exported 100-row Audit Log batches & rotate legacy >100 logs once after startup
  useEffect(() => {
    const onAutoExported = (e: Event) => {
      const detail = (e as CustomEvent<{ count: number; fileName: string }>).detail;
      if (detail?.count) {
        showToast(
          `Đã tự động xuất ${detail.count} nhật ký thao tác ra file Excel (${detail.fileName}) và giữ lại 100 bản ghi gần nhất!`
        );
      }
    };
    window.addEventListener(AUDIT_LOG_AUTO_EXPORTED_EVENT, onAutoExported);
    return () => window.removeEventListener(AUDIT_LOG_AUTO_EXPORTED_EVENT, onAutoExported);
  }, [showToast]);

  useEffect(() => {
    if (bootstrapping) return;
    const t = window.setTimeout(() => void checkAndRotateAuditLogs(), 2500);
    return () => window.clearTimeout(t);
  }, [bootstrapping]);

  // Auto-sync triggers: (1) app open online, (2) back online, (3) 8s debounce after edits, (4) every 5 minutes
  useEffect(() => {
    if (bootstrapping || !isOnline) return;
    const t = window.setTimeout(() => void runBackgroundAutoSync(), 1500);
    return () => window.clearTimeout(t);
  }, [bootstrapping, isOnline, runBackgroundAutoSync]);

  useEffect(() => {
    if (bootstrapping || !isOnline) return;
    const pendingTotal = (liveBadges?.pendingUploadsCount || 0) + (liveBadges?.pendingRecordsCount || 0);
    if (pendingTotal === 0) return;
    const debounce = window.setTimeout(() => void runBackgroundAutoSync(), 8000);
    return () => window.clearTimeout(debounce);
  }, [bootstrapping, isOnline, liveBadges?.pendingUploadsCount, liveBadges?.pendingRecordsCount, runBackgroundAutoSync]);

  useEffect(() => {
    if (bootstrapping) return;
    const interval = window.setInterval(() => {
      if (navigator.onLine) void runBackgroundAutoSync();
    }, 5 * 60 * 1000);
    return () => window.clearInterval(interval);
  }, [bootstrapping, runBackgroundAutoSync]);

  // Safe Close Guard (beforeunload): warn when unsaved form, syncing, pending uploads, or ANY pending synced table edits exist
  useEffect(() => {
    const shouldBlock =
      hasUnsavedChanges ||
      isSyncingNow ||
      (liveBadges?.pendingUploadsCount || 0) > 0 ||
      ((liveBadges?.pendingRecordsCount || 0) > 0 && Boolean(getSessionDriveToken()));
    if (!shouldBlock) return;
    const onBeforeUnload = (e: BeforeUnloadEvent) => {
      e.preventDefault();
      e.returnValue = '';
    };
    window.addEventListener('beforeunload', onBeforeUnload);
    return () => window.removeEventListener('beforeunload', onBeforeUnload);
  }, [hasUnsavedChanges, isSyncingNow, liveBadges?.pendingUploadsCount, liveBadges?.pendingRecordsCount]);

  // "Đồng bộ & Đóng an toàn" workflow (Requirement #5)
  const handleSafeSyncAndClose = async () => {
    const token = getSessionDriveToken();
    setSafeCloseModal({
      stage: 'syncing',
      message: 'Đang đồng bộ dữ liệu & tài liệu lên Google Drive — Vui lòng chưa tắt máy...'
    });
    try {
      if (hasUnsavedChanges && activeSaveHandlerRef.current) {
        await activeSaveHandlerRef.current();
      }
      if (token && navigator.onLine) {
        setIsSyncingNow(true);
        const res = await runFullSyncCycle({
          accessToken: token,
          configuredFolderId: getStoredDriveFolderId() || liveBadges?.driveFolderId || undefined,
          onStatus: (msg) => setSafeCloseModal({ stage: 'syncing', message: msg })
        });
        setPeerDevices(res.peerDevices);
        if (res.conflicts.length > 0) setConflicts(res.conflicts);
      }
      setSafeCloseModal({
        stage: 'done',
        message: token && navigator.onLine
          ? 'Đã đồng bộ hoàn tất 100% lên Google Drive & ổ cứng — Bạn có thể đóng ứng dụng và tắt máy an toàn!'
          : 'Dữ liệu đã được lưu an toàn trong IndexedDB trên máy (chưa kết nối Google Drive/Internet) — Bạn có thể đóng ứng dụng an toàn!'
      });
      // Attempt to auto-close installed PWA window
      window.setTimeout(() => {
        try {
          window.close();
        } catch {
          // browsers block window.close() on normal tabs; green confirmation remains visible
        }
      }, 900);
    } catch (err: any) {
      setSafeCloseModal({
        stage: 'error',
        message: `Chưa thể hoàn tất đồng bộ: ${err?.message || 'Kiểm tra kết nối Internet / Token Drive'}. Vui lòng thử lại trước khi tắt máy.`
      });
    } finally {
      setIsSyncingNow(false);
    }
  };

  const handleConfirmTestMerge = async () => {
    await db.import_snapshots.delete('merge_preview_snapshot');
    showToast('Đã xác nhận giữ kết quả gộp trường dữ liệu lõi!');
  };

  const handleRollbackTestMerge = async () => {
    const snap = await db.import_snapshots.get('merge_preview_snapshot');
    if (!snap) return;
    const ok = await confirm({
      title: 'Xác nhận hoàn tác / phục hồi nguyên trạng',
      message: 'Phục hồi toàn bộ dữ liệu về nguyên trạng 100% trước khi Thử gộp trường dữ liệu lõi?',
      tone: 'warning',
      confirmLabel: 'Xác nhận phục hồi'
    });
    if (!ok) return;
    const parsed = JSON.parse(snap.snapshot_json);
    await db.transaction(
      'rw',
      [db.field_registry, db.facilities, db.species, db.management_units, db.documents, db.import_snapshots],
      async () => {
        if (parsed.field_registry) {
          await db.field_registry.clear();
          await db.field_registry.bulkPut(parsed.field_registry);
        }
        if (parsed.facilities) {
          await db.facilities.clear();
          await db.facilities.bulkPut(parsed.facilities);
        }
        if (parsed.species) {
          await db.species.clear();
          await db.species.bulkPut(parsed.species);
        }
        if (parsed.management_units) {
          await db.management_units.clear();
          await db.management_units.bulkPut(parsed.management_units);
        }
        if (parsed.documents) {
          await db.documents.clear();
          await db.documents.bulkPut(parsed.documents);
        }
        await db.import_snapshots.delete('merge_preview_snapshot');
      }
    );
    showToast('Đã phục hồi nguyên trạng 100% trước khi Thử gộp!');
  };

  // Auto-maintain S_best snapshot whenever operational data grows or stays healthy
  useEffect(() => {
    if (bootstrapping) return;
    if ((liveBadges?.facCount || 0) > 0) {
      void updateSBestSnapshotIfBetter();
    }
  }, [bootstrapping, liveBadges?.facCount]);

  // Cache compact CITES index (public/data/cites_index_compact.json) into IndexedDB once (only updates when updated_at changes)
  useEffect(() => {
    if (bootstrapping) return;
    void ensureCitesIndexCached();
  }, [bootstrapping]);

  // Auto-check legal_registry.json once per 24h when opening app online
  useEffect(() => {
    if (bootstrapping || !isOnline || !shouldRunScheduledLegalCheck()) return;
    const t = window.setTimeout(() => {
      void checkLegalRegistryUpdates().catch(() => {
        // silent offline/network fallback
      });
    }, 3000);
    return () => window.clearTimeout(t);
  }, [bootstrapping, isOnline]);

  // Listen for legal alert updates (detected_alerts from GitHub Actions or dismissals)
  useEffect(() => {
    const onLegalAlertsChanged = () => {
      setLegalAlertTick((t) => t + 1);
      setLegalBannerDismissed(false);
    };
    window.addEventListener(LEGAL_ALERTS_EVENT, onLegalAlertsChanged);
    return () => window.removeEventListener(LEGAL_ALERTS_EVENT, onLegalAlertsChanged);
  }, []);

  // Proactive Legal Alerts (detected_alerts + PENDING_REVIEW proposals + PENDING_EFFECTIVE within 30 days)
  const legalBannerAlerts = useLiveQuery(async () => {
    if (bootstrapping) return [];
    return getLegalBannerAlerts();
  }, [bootstrapping, liveBadges?.facCount, legalAlertTick]) || [];

  // Live Notification Center (5 automatic triggers)
  const notifications = useLiveQuery(
    async () => {
      if (bootstrapping) return [];
      return computeAppNotifications(storageStatus.usageBytes, storageStatus.quotaBytes);
    },
    [bootstrapping, storageStatus.usageBytes, storageStatus.quotaBytes, notifTick, liveBadges?.openWarnings, liveBadges?.facCount]
  ) || [];

  const sBestMeta = getSBestMeta();
  const showSBestRecovery =
    !bootstrapping &&
    liveBadges !== undefined &&
    liveBadges.facCount === 0 &&
    Boolean(sBestMeta && sBestMeta.facilitiesCount > 0);

  const handleRestoreFromSBest = async () => {
    if (
      !(await confirm({
        title: 'Khôi phục bản dự phòng S_best',
        message: `Khôi phục dữ liệu từ bản dự phòng S_best (${sBestMeta?.facilitiesCount || 0} cơ sở, lưu lúc ${formatDateTimeVN(
          sBestMeta?.savedAt
        )})?`,
        tone: 'warning',
        confirmLabel: 'Xác nhận khôi phục'
      }))
    ) {
      return;
    }
    setRestoringSBest(true);
    try {
      const restored = await restoreFromSBest();
      showToast(`Đã khôi phục thành công ${restored} cơ sở từ bản dự phòng S_best!`);
    } catch (err: any) {
      showToast(err?.message || 'Lỗi khôi phục từ S_best');
    } finally {
      setRestoringSBest(false);
    }
  };

  useEffect(() => {
    if (liveBadges?.appName) {
      document.title = liveBadges.appName;
    }
  }, [liveBadges?.appName]);

  const registerSaveHandler = useCallback((fn: (() => Promise<void>) | null) => {
    activeSaveHandlerRef.current = fn;
  }, []);

  const handleNavigate = useCallback(
    (mod: ModuleId, preset?: Record<string, string>) => {
      const go = () => {
        setHasUnsavedChanges(false);
        if (preset) setFacilityPreset(preset);
        setActiveModule(mod);
        setMobileMenuOpen(false);
        window.scrollTo({ top: 0, behavior: 'smooth' });
      };
      if (hasUnsavedChanges) {
        setPendingNavAction(() => go);
        return;
      }
      go();
    },
    [hasUnsavedChanges]
  );

  const handleOpenFacility = useCallback(
    (facilityId: string) => {
      const go = () => {
        setHasUnsavedChanges(false);
        setFocusFacilityId(facilityId);
        setActiveModule('facilities');
        setMobileMenuOpen(false);
      };
      if (hasUnsavedChanges) {
        setPendingNavAction(() => go);
        return;
      }
      go();
    },
    [hasUnsavedChanges]
  );

  const handleLoadSample = useCallback(async () => {
    setLoadingSample(true);
    try {
      const counts = await loadSampleTestingData();
      const updatedStorage = await initStoragePersistence();
      setStorageStatus(updatedStorage);
      showToast(
        `Đã nạp dữ liệu mẫu: ${counts.facilities} cơ sở, ${counts.species} loài, ${counts.transactions} giao dịch, ${counts.violations} vi phạm!`
      );
    } catch (err: any) {
      showToast(err?.message || 'Không thể nạp dữ liệu mẫu kiểm thử');
    } finally {
      setLoadingSample(false);
    }
  }, [showToast]);

  const handleInstallPWA = useCallback(async () => {
    if (!installPromptEvent) return;
    installPromptEvent.prompt();
    await installPromptEvent.userChoice;
    setInstallPromptEvent(null);
  }, [installPromptEvent]);

  const dynamicModules = MODULES.map((m) =>
    m.id === 'species'
      ? { ...m, subtitle: `Phân loại ${liveBadges?.activeCircular || 'TT 85/2025'} & CITES` }
      : m
  );
  const currentModMeta = dynamicModules.find((m) => m.id === activeModule) || dynamicModules[0];
  const mobileQuickIds: ModuleId[] = ['dashboard', 'facilities', 'inventory', 'sync'];

  return (
    <div className="min-h-screen flex flex-col md:flex-row bg-[#f6faf6] text-slate-800 pb-16 md:pb-0">
      {/* Desktop & Tablet Responsive Sidebar */}
      <aside
        className={`hidden md:flex flex-col shrink-0 bg-white border-r border-forest-200 sticky top-0 h-screen transition-all duration-200 ${
          sidebarCollapsed ? 'w-20' : 'w-64'
        }`}
      >
        <div
          className={`border-b border-forest-200 bg-gradient-to-br from-forest-50 via-white to-emerald-50/70 flex items-center gap-3 ${
            sidebarCollapsed ? 'justify-center px-2 py-3' : 'px-3.5 py-3.5'
          }`}
        >
          {liveBadges?.logoBase64 ? (
            <img
              src={liveBadges.logoBase64}
              alt="Logo"
              className={`${
                sidebarCollapsed ? 'w-11 h-11' : 'w-[54px] h-[54px]'
              } rounded-xl object-cover border border-forest-200 ring-2 ring-forest-100 shrink-0 bg-white shadow-sm`}
            />
          ) : (
            <div
              className={`${
                sidebarCollapsed ? 'w-11 h-11' : 'w-[54px] h-[54px]'
              } rounded-xl bg-gradient-to-br from-forest-700 to-emerald-600 text-white grid place-items-center shrink-0 ring-2 ring-forest-100 shadow-sm`}
            >
              <Trees className={sidebarCollapsed ? 'w-6 h-6' : 'w-7 h-7'} />
            </div>
          )}
          {!sidebarCollapsed && (
            <div className="min-w-0 flex-1 space-y-1">
              <div className="font-bold text-forest-950 text-[13.5px] leading-snug break-words">
                {liveBadges?.appName || 'QL Cơ sở nuôi ĐVHD'}
              </div>
              <div className="inline-flex items-center px-1.5 py-0.5 rounded bg-forest-100/80 border border-forest-200/70 text-[10.5px] font-medium text-forest-800 leading-tight max-w-full">
                <span className="truncate">{liveBadges?.appSubtitle || 'Kiểm lâm Việt Nam'}</span>
              </div>
            </div>
          )}
        </div>

        <nav className="flex-1 overflow-y-auto p-2.5 space-y-1 scroll-thin">
          {dynamicModules.map((m) => {
            const Icon = m.icon;
            const isActive = m.id === activeModule;
            const badge =
              m.id === 'audit' && (liveBadges?.openWarnings || 0) > 0
                ? liveBadges?.openWarnings
                : m.id === 'sync' && conflicts.length > 0
                  ? conflicts.length
                  : 0;

            return (
              <button
                key={m.id}
                onClick={() => handleNavigate(m.id)}
                title={sidebarCollapsed ? m.label : undefined}
                className={`w-full flex items-center gap-2.5 px-3 py-2.5 rounded-xl text-left transition relative ${
                  isActive
                    ? 'bg-forest-600 text-white shadow-sm'
                    : 'text-slate-700 hover:bg-forest-50 hover:text-forest-900'
                }`}
              >
                <Icon className={`w-5 h-5 shrink-0 ${isActive ? 'text-white' : 'text-forest-600'}`} />
                {!sidebarCollapsed && (
                  <div className="min-w-0 flex-1">
                    <div className="text-sm font-medium leading-tight truncate">{m.label}</div>
                    <div
                      className={`text-[11px] leading-tight truncate mt-0.5 ${
                        isActive ? 'text-forest-100' : 'text-slate-400'
                      }`}
                    >
                      {m.subtitle}
                    </div>
                  </div>
                )}
                {badge ? (
                  <span
                    className={`text-[11px] font-semibold rounded-full px-1.5 py-0.5 ${
                      sidebarCollapsed ? 'absolute top-1 right-1' : ''
                    } ${
                      m.id === 'sync'
                        ? 'bg-amber-500 text-white'
                        : isActive
                          ? 'bg-white text-forest-800'
                          : 'bg-amber-100 text-amber-800'
                    }`}
                  >
                    {badge}
                  </span>
                ) : null}
              </button>
            );
          })}
        </nav>

        <div className="p-2.5 border-t border-forest-200 flex items-center justify-between text-xs text-slate-500">
          {!sidebarCollapsed && (
            <span className="inline-flex items-center gap-1 text-forest-700 font-medium">
              <ShieldCheck className="w-4 h-4" />
              {storageStatus.persisted ? 'IndexedDB được bảo vệ' : 'Lưu trữ cục bộ'}
            </span>
          )}
          <button
            onClick={() => setSidebarCollapsed(!sidebarCollapsed)}
            className="w-8 h-8 grid place-items-center rounded-lg hover:bg-forest-50 text-forest-800 ml-auto"
            title={sidebarCollapsed ? 'Mở rộng thanh bên' : 'Thu gọn thanh bên'}
          >
            {sidebarCollapsed ? <PanelLeftOpen className="w-4 h-4" /> : <PanelLeftClose className="w-4 h-4" />}
          </button>
        </div>
      </aside>

      {/* Main Content Area */}
      <div className="flex-1 min-w-0 flex flex-col">
        {/* Sticky Top Header */}
        <header className="sticky top-0 z-30 bg-white/95 backdrop-blur border-b border-forest-200">
          <div className="max-w-[1440px] mx-auto px-3 md:px-6 h-14 flex items-center gap-3">
            {liveBadges?.logoBase64 ? (
              <img
                src={liveBadges.logoBase64}
                alt="Logo"
                className="md:hidden w-9 h-9 rounded-lg object-cover border border-forest-200 shrink-0 bg-white"
              />
            ) : (
              <div className="md:hidden w-9 h-9 rounded-lg bg-forest-600 text-white grid place-items-center shrink-0">
                <Trees className="w-5 h-5" />
              </div>
            )}
            <div className="min-w-0">
              <div className="font-semibold text-forest-900 leading-tight truncate text-sm sm:text-base">
                {currentModMeta.label}
              </div>
              <div className="text-xs text-slate-500 leading-tight truncate hidden sm:block">
                {liveBadges?.appName || 'Quản lý cơ sở nuôi động vật hoang dã'} · {currentModMeta.subtitle}
              </div>
            </div>

            <div className="ml-auto flex items-center gap-1.5 sm:gap-2">
              {/* Live Sync Status Pill */}
              <button
                type="button"
                onClick={() => handleNavigate('sync')}
                className={`hidden md:inline-flex items-center gap-1.5 text-xs font-medium px-2.5 py-1.5 rounded-full border transition ${
                  isSyncingNow
                    ? 'bg-sky-50 text-sky-800 border-sky-300'
                    : (liveBadges?.pendingUploadsCount || 0) > 0
                      ? 'bg-amber-50 text-amber-800 border-amber-300'
                      : isOnline
                        ? 'bg-forest-50 text-forest-800 border-forest-200'
                        : 'bg-slate-100 text-slate-700 border-slate-300'
                }`}
                title="Mở trang Đồng bộ & Sao lưu"
              >
                {isSyncingNow ? (
                  <>
                    <RefreshCw className="w-3.5 h-3.5 animate-spin" /> Đang đồng bộ...
                  </>
                ) : (liveBadges?.pendingUploadsCount || 0) > 0 ? (
                  <>Chờ đồng bộ ({liveBadges?.pendingUploadsCount} file)</>
                ) : !isOnline ? (
                  <>
                    <WifiOff className="w-3.5 h-3.5" /> Đang Offline
                  </>
                ) : liveBadges?.lastSyncedAt ? (
                  <>
                    <Wifi className="w-3.5 h-3.5" /> Đã đồng bộ lúc {formatDateTimeVN(liveBadges.lastSyncedAt).slice(-5)}
                  </>
                ) : (
                  <>
                    <Wifi className="w-3.5 h-3.5" /> Online
                  </>
                )}
              </button>

              {/* Nút nổi bật "Đồng bộ & Đóng an toàn" */}
              <button
                type="button"
                onClick={handleSafeSyncAndClose}
                className="h-9 px-2.5 sm:px-3 rounded-full bg-emerald-700 hover:bg-emerald-800 text-white text-xs font-semibold inline-flex items-center gap-1.5 shadow-sm"
                title="Đồng bộ toàn bộ dữ liệu & tài liệu lên Drive rồi đóng ứng dụng an toàn"
              >
                <ShieldCheck className="w-4 h-4" />
                <span className="hidden lg:inline">Đồng bộ &amp; Đóng an toàn</span>
              </button>

              {/* Trung tâm Thông báo 🔔 */}
              <button
                onClick={() => setNotifOpen(true)}
                className={`relative h-9 px-2.5 rounded-full border flex items-center gap-1.5 text-xs font-semibold transition ${
                  notifications.length > 0
                    ? 'bg-amber-50 border-amber-300 text-amber-800 hover:bg-amber-100'
                    : 'bg-white border-forest-200 text-forest-700 hover:bg-forest-50'
                }`}
                title="Trung tâm Thông báo"
                aria-label="Trung tâm Thông báo"
              >
                <Bell className={`w-4 h-4 ${notifications.length > 0 ? 'text-amber-600' : ''}`} />
                <span className="hidden sm:inline">Thông báo</span>
                {notifications.length > 0 && (
                  <span className="min-w-[20px] h-5 px-1.5 rounded-full bg-red-600 text-white text-[11px] font-bold grid place-items-center">
                    {notifications.length}
                  </span>
                )}
              </button>

              <button
                onClick={() => setHelpOpen(true)}
                className="w-9 h-9 grid place-items-center rounded-full border border-forest-200 text-forest-700 hover:bg-forest-50 transition"
                title="Hướng dẫn sử dụng"
                aria-label="Hướng dẫn sử dụng"
              >
                <HelpCircle className="w-5 h-5" />
              </button>
            </div>
          </div>
        </header>

        <main className="flex-1 max-w-[1440px] w-full mx-auto px-3 md:px-6 py-4 md:py-5">
          {/* Banner 1 chạm kết nối lại khi phiên Google Drive OAuth2 hết hạn (thay cho lỗi thô Drive API 401) */}
          {driveSessionExpired && (
            <div className="mb-4 p-3 rounded-xl bg-amber-50 border border-amber-400 flex flex-wrap items-center justify-between gap-2 text-xs text-amber-950 shadow-sm">
              <span className="font-semibold flex items-center gap-1.5">
                <AlertOctagon className="w-4 h-4 text-amber-600 shrink-0" />
                Phiên Google Drive đã hết hạn — Bấm để kết nối lại (đồng bộ tự động sẽ tiếp tục ngay sau khi đăng nhập)
              </span>
              <button
                type="button"
                disabled={reconnectingDrive}
                onClick={handleReconnectGoogleDrive}
                className="h-8 px-3.5 rounded-lg bg-blue-600 hover:bg-blue-700 disabled:bg-slate-400 text-white font-semibold"
              >
                {reconnectingDrive ? 'Đang mở Google...' : 'Kết nối lại Google Drive'}
              </button>
            </div>
          )}

          {/* Banner 2 cấp độ: Cấp ưu tiên cao (cam/đỏ, tự bật lại khi đến ngày hiệu lực) & Cấp thông tin (xanh dương, ẩn tạm được) */}
          {(() => {
            const urgentAlerts = legalBannerAlerts.filter((a) => a.level === 'urgent' || a.isUrgent);
            const infoAlerts = legalBannerAlerts.filter((a) => a.level !== 'urgent' && !a.isUrgent);

            if (urgentAlerts.length > 0) {
              return (
                <div className="mb-4 p-3 rounded-xl bg-orange-50 border border-orange-400 flex flex-wrap items-center justify-between gap-2 text-xs text-orange-950 shadow-sm">
                  <div className="space-y-0.5 flex-1 min-w-[220px]">
                    <div className="font-bold text-red-800">
                      🚨 Văn bản pháp lý ĐÃ ĐẾN NGÀY HIỆU LỰC — Sẵn sàng áp dụng ({urgentAlerts.length}):
                    </div>
                    <div className="text-orange-950 font-medium">{urgentAlerts[0].message}</div>
                  </div>
                  <div className="flex items-center gap-1.5">
                    <button
                      type="button"
                      onClick={() => {
                        setAuditInitialSubTab('legal');
                        handleNavigate('audit');
                      }}
                      className="h-8 px-3.5 rounded-lg bg-red-600 hover:bg-red-700 text-white font-semibold"
                    >
                      Duyệt &amp; Áp dụng ngay
                    </button>
                  </div>
                </div>
              );
            }

            if (!legalBannerDismissed && infoAlerts.length > 0) {
              const firstInfo = infoAlerts[0];
              return (
                <div className="mb-4 p-3 rounded-xl bg-sky-50 border border-sky-300 flex flex-wrap items-center justify-between gap-2 text-xs text-sky-950 shadow-sm">
                  <div className="space-y-0.5 flex-1 min-w-[220px]">
                    <div className="font-semibold text-sky-900">
                      ⚖️ Thông báo cập nhật Pháp lý mới ({infoAlerts.length}):
                    </div>
                    <div className="text-sky-900">{firstInfo.message}</div>
                  </div>
                  <div className="flex flex-wrap items-center gap-1.5">
                    <button
                      type="button"
                      onClick={() => {
                        setAuditInitialSubTab('legal');
                        handleNavigate('audit');
                      }}
                      className="h-8 px-3 rounded-lg bg-sky-700 hover:bg-sky-800 text-white font-semibold"
                    >
                      Xem chi tiết
                    </button>
                    {(firstInfo.proposalId || firstInfo.docId) && (
                      <button
                        type="button"
                        onClick={async () => {
                          const ok = await confirm({
                            title: 'Đánh dấu đã xem / Bỏ qua gói pháp lý',
                            message: `Bạn có chắc muốn đánh dấu đã xem / bỏ qua thông báo cho gói "${firstInfo.docCode}"? Trạng thái này sẽ được lưu và đồng bộ lên Google Drive để các máy khác không bị nhắc lại.`,
                            confirmLabel: 'Xác nhận bỏ qua',
                            cancelLabel: 'Hủy',
                            tone: 'warning'
                          });
                          if (!ok) return;
                          await dismissLegalProposalAndDoc({
                            proposalId: firstInfo.proposalId,
                            docId: firstInfo.docId,
                            docCode: firstInfo.docCode
                          });
                          showToast(`Đã đánh dấu đã xem / bỏ qua "${firstInfo.docCode}" (sẽ đồng bộ lên Google Drive).`);
                        }}
                        className="h-8 px-3 rounded-lg bg-white hover:bg-sky-100 text-sky-800 border border-sky-300 font-semibold"
                        title="Đánh dấu đã xem / bỏ qua gói này và đồng bộ sang các máy khác"
                      >
                        Đánh dấu đã xem / Bỏ qua
                      </button>
                    )}
                    <button
                      type="button"
                      onClick={() => setLegalBannerDismissed(true)}
                      className="w-8 h-8 grid place-items-center rounded-lg hover:bg-sky-100 text-sky-700"
                      title="Ẩn tạm thời trong phiên này"
                    >
                      <X className="w-4 h-4" />
                    </button>
                  </div>
                </div>
              );
            }

            return null;
          })()}

          {/* Banner 1 chạm cấp lại quyền thư mục ổ cứng Windows sau khi khởi động lại trình duyệt */}
          {liveBadges?.winHandle?.handle && liveBadges.winHandle.permissionState === 'prompt' && (
            <div className="mb-4 p-3 rounded-xl bg-sky-50 border border-sky-300 flex flex-wrap items-center justify-between gap-2 text-xs text-sky-950">
              <span>
                💻 Thư mục ổ cứng Windows <b>{liveBadges.winHandle.folderName}</b> cần cấp lại quyền truy cập sau khi khởi động lại trình duyệt để tiếp tục đồng bộ ảnh &amp; tài liệu Offline.
              </span>
              <button
                type="button"
                onClick={async () => {
                  const ok = await requestWindowsHandlePermission(liveBadges.winHandle?.handle);
                  setWinPermTick((t) => t + 1);
                  showToast(ok ? 'Đã cấp lại quyền thư mục ổ cứng Windows!' : 'Chưa được cấp quyền thư mục.');
                }}
                className="h-8 px-3 rounded-lg bg-sky-600 hover:bg-sky-700 text-white font-semibold"
              >
                Cấp lại quyền (1 chạm)
              </button>
            </div>
          )}

          {/* Cảnh báo đỏ khi mở 2 tab cùng lúc và tab khác vừa lưu */}
          {otherTabSaved && (
            <div className="mb-4 p-3.5 rounded-xl bg-red-600 text-white shadow-md flex flex-wrap items-center justify-between gap-3">
              <div className="flex items-center gap-2.5 text-sm">
                <AlertOctagon className="w-5 h-5 shrink-0" />
                <div>
                  <div className="font-semibold">
                    Cảnh báo ghi đè dữ liệu (Mở nhiều tab cùng lúc)!
                  </div>
                  <div className="text-xs text-red-100">
                    Một tab trình duyệt khác vừa lưu thay đổi vào bảng <b>{otherTabSaved.table}</b> lúc{' '}
                    {formatDateTimeVN(otherTabSaved.at)}. Hãy tải lại trang để lấy dữ liệu mới nhất trước khi chỉnh sửa.
                  </div>
                </div>
              </div>
              <button
                onClick={() => window.location.reload()}
                className="h-9 px-3.5 rounded-lg bg-white text-red-700 hover:bg-red-50 text-xs font-semibold flex items-center gap-1.5 shrink-0"
              >
                <RefreshCw className="w-4 h-4" /> Tải lại dữ liệu mới
              </button>
            </div>
          )}

          {/* Thanh trạng thái nổi bật khi đang ở chế độ Thử gộp (Test Merge) */}
          {liveBadges?.mergePreviewSnap && (
            <div className="mb-4 p-3.5 rounded-xl bg-blue-50 border-2 border-blue-400 text-blue-950 shadow-sm flex flex-wrap items-center justify-between gap-3">
              <div className="text-xs sm:text-sm">
                <div className="font-semibold">
                  Đang ở chế độ Thử gộp trường dữ liệu lõi ({liveBadges.mergePreviewSnap.file_name})
                </div>
                <div className="text-xs text-blue-800">
                  Hãy kiểm tra thực tế trên bảng Cơ sở nuôi, Bộ lọc và Báo cáo. Bạn có thể giữ kết quả gộp hoặc phục hồi nguyên trạng 100% về như cũ.
                </div>
              </div>
              <div className="flex flex-wrap gap-2 shrink-0">
                <button
                  onClick={handleRollbackTestMerge}
                  className="h-9 px-3.5 rounded-lg border border-red-300 bg-white hover:bg-red-50 text-red-700 text-xs font-semibold flex items-center gap-1.5"
                >
                  <RotateCcw className="w-4 h-4" /> Phục hồi về như cũ
                </button>
                <button
                  onClick={handleConfirmTestMerge}
                  className="h-9 px-4 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-xs font-semibold"
                >
                  Xác nhận giữ kết quả gộp
                </button>
              </div>
            </div>
          )}

          {/* Cảnh báo kho dữ liệu chính trống bất thường -> Khôi phục S_best */}
          {showSBestRecovery && (
            <div className="mb-4 p-3.5 rounded-xl bg-amber-50 border-2 border-amber-400 text-amber-950 shadow-sm flex flex-wrap items-center justify-between gap-3">
              <div className="flex items-center gap-2.5 text-sm">
                <RotateCcw className="w-5 h-5 text-amber-700 shrink-0" />
                <div>
                  <div className="font-semibold">
                    Phát hiện kho dữ liệu chính đang trống bất thường!
                  </div>
                  <div className="text-xs text-amber-800">
                    Hệ thống tìm thấy bản dự phòng tốt nhất (<b>S_best</b>) gồm <b>{sBestMeta?.facilitiesCount}</b> cơ sở
                    &amp; <b>{sBestMeta?.speciesCount}</b> loài (lưu lúc {formatDateTimeVN(sBestMeta?.savedAt)}).
                  </div>
                </div>
              </div>
              <button
                onClick={handleRestoreFromSBest}
                disabled={restoringSBest}
                className="h-9 px-4 rounded-lg bg-amber-600 hover:bg-amber-700 text-white text-xs font-semibold flex items-center gap-1.5 shrink-0"
              >
                <RotateCcw className="w-4 h-4" /> {restoringSBest ? 'Đang khôi phục...' : 'Khôi phục ngay từ S_best'}
              </button>
            </div>
          )}

          {bootstrapping ? (
            <div className="bg-white rounded-xl border border-forest-200 p-8 text-center text-sm text-slate-600">
              Đang khởi tạo IndexedDB và nạp cấu hình Field Registry + Danh mục loài pháp lý...
            </div>
          ) : (
            <>
              {activeModule === 'dashboard' && (
                <DashboardModule
                  onNavigate={handleNavigate}
                  onLoadSample={handleLoadSample}
                  loadingSample={loadingSample}
                />
              )}
              {activeModule === 'facilities' && (
                <FacilitiesModule
                  presetFilter={facilityPreset}
                  focusFacilityId={focusFacilityId}
                  onClearPreset={() => {
                    setFacilityPreset(null);
                    setFocusFacilityId(null);
                  }}
                  onDirtyChange={setHasUnsavedChanges}
                  registerSaveHandler={registerSaveHandler}
                  showToast={showToast}
                />
              )}
              {activeModule === 'inventory' && <InventoryModule showToast={showToast} />}
              {activeModule === 'species' && (
                <SpeciesModule
                  onOpenLegalUpdates={() => {
                    setAuditInitialSubTab('legal');
                    handleNavigate('audit');
                  }}
                  showToast={showToast}
                />
              )}
              <Suspense fallback={<div className="p-6 text-sm text-slate-500">Đang tải phân hệ...</div>}>
                {activeModule === 'reports' && (
                  <ReportsModule onOpenFacility={handleOpenFacility} showToast={showToast} />
                )}
                {activeModule === 'excel' && <ExcelModule showToast={showToast} />}
                {activeModule === 'audit' && (
                  <AuditRegistryModule
                    onOpenFacility={handleOpenFacility}
                    onNavigate={handleNavigate}
                    initialSubTab={auditInitialSubTab}
                    showToast={showToast}
                  />
                )}
                {activeModule === 'sync' && (
                  <SyncBackupModule
                    storageStatus={storageStatus}
                    onLoadSample={handleLoadSample}
                    loadingSample={loadingSample}
                    installPromptEvent={installPromptEvent}
                    onInstallPWA={handleInstallPWA}
                    conflicts={conflicts}
                    setConflicts={setConflicts}
                    peerDevices={peerDevices}
                    setPeerDevices={setPeerDevices}
                    onSafeSyncAndClose={handleSafeSyncAndClose}
                    showToast={showToast}
                  />
                )}
              </Suspense>
              {activeModule === 'info' && (
                <InfoModule
                  appName={liveBadges?.appName || 'QL Cơ sở nuôi ĐVHD'}
                  appSubtitle={liveBadges?.appSubtitle || 'Kiểm lâm Việt Nam'}
                  logoBase64={liveBadges?.logoBase64 || undefined}
                  activeCircular={liveBadges?.activeCircular}
                  facCount={liveBadges?.facCount}
                />
              )}
            </>
          )}
        </main>
      </div>

      {/* Mobile Bottom Navigation Bar */}
      <nav className="md:hidden fixed bottom-0 inset-x-0 z-40 bg-white border-t border-forest-200 grid grid-cols-5">
        {mobileQuickIds.map((id) => {
          const item = MODULES.find((m) => m.id === id)!;
          const Icon = item.icon;
          const active = activeModule === id && !mobileMenuOpen;
          return (
            <button
              key={id}
              onClick={() => handleNavigate(id)}
              className={`py-2 flex flex-col items-center justify-center gap-0.5 text-[11px] font-medium relative ${
                active ? 'text-forest-700 bg-forest-50' : 'text-slate-500'
              }`}
            >
              <Icon className="w-5 h-5" />
              <span className="truncate max-w-[68px]">{item.shortLabel}</span>
              {id === 'sync' && conflicts.length > 0 && (
                <span className="absolute top-1 right-3 text-[10px] bg-amber-500 text-white rounded-full px-1.5">
                  {conflicts.length}
                </span>
              )}
            </button>
          );
        })}

        <button
          onClick={() => setMobileMenuOpen(!mobileMenuOpen)}
          className={`py-2 flex flex-col items-center justify-center gap-0.5 text-[11px] font-medium relative ${
            mobileMenuOpen || !mobileQuickIds.includes(activeModule)
              ? 'text-forest-700 bg-forest-50'
              : 'text-slate-500'
          }`}
        >
          <Grid2X2 className="w-5 h-5" />
          <span>8 Phân hệ</span>
          {(liveBadges?.openWarnings || 0) > 0 && (
            <span className="absolute top-1 right-2.5 w-2 h-2 rounded-full bg-amber-500" />
          )}
        </button>
      </nav>

      {/* Mobile All-8-Subsystems Bottom Sheet */}
      {mobileMenuOpen && (
        <div
          className="md:hidden fixed inset-0 z-50 bg-black/40 flex flex-col justify-end"
          onClick={() => setMobileMenuOpen(false)}
        >
          <div
            className="bg-white rounded-t-2xl border-t border-forest-200 p-4 pb-6 space-y-3"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="flex items-center justify-between border-b border-forest-100 pb-2">
              <span className="font-semibold text-forest-900 text-sm">Chọn phân hệ nghiệp vụ (8 phân hệ)</span>
              <button
                onClick={() => setMobileMenuOpen(false)}
                className="w-8 h-8 grid place-items-center rounded-lg hover:bg-slate-100"
              >
                <X className="w-5 h-5" />
              </button>
            </div>
            <div className="grid grid-cols-2 gap-2">
              {dynamicModules.map((m) => {
                const Icon = m.icon;
                const isActive = m.id === activeModule;
                return (
                  <button
                    key={m.id}
                    onClick={() => handleNavigate(m.id)}
                    className={`p-3 rounded-xl border text-left flex items-start gap-2.5 ${
                      isActive
                        ? 'bg-forest-600 text-white border-forest-600'
                        : 'bg-forest-50/50 border-forest-200 text-forest-900'
                    }`}
                  >
                    <Icon className="w-5 h-5 shrink-0 mt-0.5" />
                    <div className="min-w-0">
                      <div className="text-xs font-semibold leading-tight">{m.label}</div>
                      <div
                        className={`text-[10px] leading-tight mt-0.5 truncate ${
                          isActive ? 'text-forest-100' : 'text-slate-500'
                        }`}
                      >
                        {m.subtitle}
                      </div>
                    </div>
                  </button>
                );
              })}
            </div>
          </div>
        </div>
      )}

      {/* Trung tâm Thông báo Modal */}
      {notifOpen && (
        <div
          className="fixed inset-0 z-50 bg-black/45 p-3 md:p-6 flex items-start justify-end overflow-y-auto"
          onClick={() => setNotifOpen(false)}
        >
          <div
            className="w-full max-w-lg bg-white rounded-xl shadow-2xl border border-forest-200 overflow-hidden mt-12"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex items-center justify-between gap-2">
              <div className="font-semibold text-forest-900 flex items-center gap-2 text-sm">
                <Bell className="w-5 h-5 text-forest-700" />
                Trung tâm Thông báo ({notifications.length})
              </div>
              <div className="flex items-center gap-1.5">
                {notifications.length > 0 && (
                  <button
                    onClick={() => {
                      dismissNotificationIds(notifications.map((n) => n.id));
                      setNotifTick((t) => t + 1);
                      showToast('Đã bỏ qua tất cả thông báo hiện tại!');
                    }}
                    className="h-7 px-2.5 rounded-md border border-forest-300 bg-white hover:bg-forest-50 text-forest-800 text-xs font-medium"
                  >
                    Bỏ qua tất cả thông báo
                  </button>
                )}
                <button
                  onClick={() => setNotifOpen(false)}
                  className="w-8 h-8 grid place-items-center rounded-lg hover:bg-forest-200/60"
                >
                  <X className="w-5 h-5" />
                </button>
              </div>
            </div>

            <div className="max-h-[70vh] overflow-y-auto divide-y divide-forest-100">
              {notifications.length === 0 ? (
                <div className="p-8 text-center text-sm text-slate-500">
                  Hiện không có thông báo nào cần xử lý. Hệ thống tự động theo dõi hạn báo cáo định kỳ (trước 1 ngày), giấy tờ sắp hết hạn, văn bản VN/CITES đến hiệu lực, lỗi nghiêm trọng, lịch sao lưu và dung lượng IndexedDB.
                </div>
              ) : (
                notifications.map((n) => (
                  <div
                    key={n.id}
                    className={`p-3.5 space-y-2 ${
                      n.severity === 'critical'
                        ? 'bg-red-50/60'
                        : n.severity === 'warning'
                          ? 'bg-amber-50/50'
                          : 'bg-white'
                    }`}
                  >
                    <div className="flex items-start justify-between gap-2">
                      <div className="space-y-0.5">
                        <div className="flex items-center gap-1.5">
                          <span
                            className={`text-[10px] font-bold uppercase px-1.5 py-0.5 rounded ${
                              n.severity === 'critical'
                                ? 'bg-red-600 text-white'
                                : n.severity === 'warning'
                                  ? 'bg-amber-500 text-white'
                                  : 'bg-sky-600 text-white'
                            }`}
                          >
                            {n.severity === 'critical' ? 'Nghiêm trọng' : n.severity === 'warning' ? 'Cảnh báo' : 'Nhắc việc'}
                          </span>
                          <span className="font-semibold text-slate-900 text-sm">{n.title}</span>
                        </div>
                        <p className="text-xs text-slate-600">{n.message}</p>
                      </div>
                    </div>
                    <div className="flex items-center justify-end gap-2">
                      <button
                        onClick={() => {
                          setNotifOpen(false);
                          if (n.targetFacilityId) {
                            handleOpenFacility(n.targetFacilityId);
                          } else {
                            handleNavigate(n.targetModule);
                          }
                        }}
                        className="h-7 px-2.5 rounded-md bg-forest-600 hover:bg-forest-700 text-white text-xs font-medium inline-flex items-center gap-1"
                      >
                        <ExternalLink className="w-3.5 h-3.5" /> Mở hồ sơ / mục liên quan
                      </button>
                      <button
                        onClick={() => {
                          dismissNotificationIds([n.id]);
                          setNotifTick((t) => t + 1);
                        }}
                        className="h-7 px-2.5 rounded-md border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 text-xs font-medium"
                      >
                        Bỏ qua
                      </button>
                    </div>
                  </div>
                ))
              )}
            </div>
          </div>
        </div>
      )}

      {/* Help / Hướng dẫn Modal (triggered by ? icon in top bar) */}
      {helpOpen && (
        <div
          className="fixed inset-0 z-50 bg-black/50 p-3 md:p-6 grid place-items-center overflow-y-auto"
          onClick={() => setHelpOpen(false)}
        >
          <div
            className="w-full max-w-3xl bg-white rounded-xl shadow-2xl border border-forest-200 overflow-hidden"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
              <div className="font-semibold text-forest-900 flex items-center gap-2">
                <HelpCircle className="w-5 h-5 text-forest-700" /> Hướng dẫn sử dụng ứng dụng
              </div>
              <button
                onClick={() => setHelpOpen(false)}
                className="w-8 h-8 grid place-items-center rounded-lg hover:bg-forest-200/60"
              >
                <X className="w-5 h-5" />
              </button>
            </div>
            <div className="p-4 space-y-3 text-sm text-slate-700 max-h-[76vh] overflow-y-auto">
              <div className="p-3 rounded-lg bg-forest-50 border border-forest-200">
                <div className="font-semibold text-forest-900 mb-1">1. Cài đặt PWA đa thiết bị &amp; Bảo vệ dữ liệu Offline</div>
                <ul className="text-xs text-slate-600 list-disc pl-4 space-y-1">
                  <li>Mở ứng dụng trên Chrome/Edge (Windows, Android) hoặc Safari (iOS) rồi chọn <b>Cài đặt ứng dụng / Thêm vào màn hình chính</b> để chạy hoàn toàn Offline.</li>
                  <li>Dữ liệu lưu trong IndexedDB với <code>navigator.storage.persist()</code>, tự chụp bản dự phòng tốt nhất <b>S_best</b>, cảnh báo đỏ khi mở 2 tab cùng lúc và nhắc khi rời khỏi hồ sơ chưa lưu.</li>
                  <li>Ngày tháng thống nhất chuẩn <code>dd-mm-yyyy</code>; chuông <b>Thông báo 🔔</b> trên thanh tiêu đề tự nhắc hạn báo cáo định kỳ trước 1 ngày, giấy tờ sắp hết hạn, văn bản VN/CITES đến hiệu lực, lỗi nghiêm trọng và lịch sao lưu.</li>
                </ul>
              </div>

              <div className="p-3 rounded-lg bg-white border border-forest-200">
                <div className="font-semibold text-forest-900 mb-1">2. Tổng quan (Dashboard) &amp; Biểu đồ tùy chỉnh</div>
                <p className="text-xs text-slate-600">
                  Theo dõi KPI <b>Đã cấp mã / Tổng số</b> (cơ sở nuôi loài CITES hoặc Phụ lục Việt Nam), 2 biểu đồ tách riêng <b>Phân loại Việt Nam</b> &amp; <b>Phân loại CITES</b>, thống kê <b>Đơn vị quản lý</b> (kèm số xã/phường) và <b>Mục đích nuôi</b>. Bấm nút <b>Chỉnh sửa</b> trên từng biểu đồ để đổi tên và tích chọn nhóm dữ liệu hiển thị.
                </p>
              </div>

              <div className="p-3 rounded-lg bg-white border border-forest-200">
                <div className="font-semibold text-forest-900 mb-1">3. Cơ sở nuôi, Bộ lọc thẻ chip, 5 mẫu cột &amp; Bản đồ độc lập</div>
                <ul className="text-xs text-slate-600 list-disc pl-4 space-y-1">
                  <li>Thanh tìm kiếm tự gợi ý chi tiết mọi trường lõi tạo thành <b>thẻ lọc (filter chips)</b> dùng chung cho cả Bảng và Bản đồ.</li>
                  <li>Cơ sở nuôi nhiều loài hiển thị mỗi loài 1 dòng và <b>gộp ô (rowSpan)</b> thông tin chung của cơ sở. Hỗ trợ <b>5 mẫu cột</b>, kéo-thả / mũi tên <code>← →</code> / <b>sửa số thứ tự nhóm cột</b>, thêm nhanh từ <b>Các cột đang ẩn</b>, và nút <b>Xuất Excel</b> tự tạo sẵn <b>Dropdown chọn giá trị</b>.</li>
                  <li>Trong Hồ sơ chi tiết: chọn nhiều <b>Mục đích nuôi của cơ sở</b>, khai báo <b>Hình thức nuôi</b> theo từng loài (tự tổng hợp cho cơ sở), quản lý <b>Lịch sử Giấy ĐKKD</b> (kèm ảnh/PDF), tách riêng <b>Chủ sở hữu</b> &amp; <b>Người quản lý trực tiếp</b>, <b>Chuyển mã vào lịch sử</b>, xem/thay đổi mọi ảnh &amp; PDF đính kèm.</li>
                  <li>Chế độ Bản đồ tự động căn tỷ lệ hiển thị toàn bộ cơ sở nuôi, hỗ trợ <b>Xuất bản đồ HTML độc lập</b> (mở offline), <b>Xuất KML (Google Earth)</b> và danh sách cơ sở thiếu/sai tọa độ.</li>
                </ul>
              </div>

              <div className="p-3 rounded-lg bg-white border border-forest-200">
                <div className="font-semibold text-forest-900 mb-1">4. Tồn kho &amp; Biến động đàn (4 góc nhìn)</div>
                <p className="text-xs text-slate-600">
                  Bấm <b>Ghi giao dịch mới</b> với 1 bảng gộp duy nhất gồm 5 loại biến động (<i>Mua bán, Vận chuyển nội bộ, Giao cứu hộ, Sinh sản, Chết</i>), ô tìm gợi ý Cơ sở tăng/giảm, số lượng 5 nhóm tồn kho và đính kèm bảng kê. Hỗ trợ sửa/xóa giao dịch (cảnh báo tồn kho âm) và 4 góc nhìn: <b>Danh sách giao dịch</b>, <b>Thống kê kỳ</b>, <b>Sổ biến động</b> và <b>Biểu đồ</b>.
                </p>
              </div>

              <div className="p-3 rounded-lg bg-white border border-forest-200">
                <div className="font-semibold text-forest-900 mb-1">5. Danh mục loài &amp; Rà soát loài nuôi</div>
                <p className="text-xs text-slate-600">
                  Tự động cập nhật số hiệu Thông tư Việt Nam đang có hiệu lực, tách cột <b>Phân loại VN</b> &amp; <b>CITES</b>, hỗ trợ nhập nhiều <b>Tên khác</b> &amp; <b>Tên khoa học cũ</b>. Bấm <b>Rà soát loài nuôi</b> để đối chiếu sai lệch và duyệt hàng loạt (<i>Chấp nhận tất cả / Xóa tất cả / Bỏ qua tất cả</i>); hệ thống tự khóa xóa nếu loài đang có giao dịch hoặc giấy tờ liên quan.
                </p>
              </div>

              <div className="p-3 rounded-lg bg-white border border-forest-200">
                <div className="font-semibold text-forest-900 mb-1">6. Xuất/Nhập Excel, Phân loại VN/CITES &amp; Cây địa danh</div>
                <ul className="text-xs text-slate-600 list-disc pl-4 space-y-1">
                  <li>Mục <b>Thông tin cơ sở nuôi</b>: hỗ trợ <b>Tùy chỉnh cột mẫu trống</b> (kéo-thả, mũi tên, sửa số thứ tự nhóm, đồng bộ 1-1 theo Tab 2) và tự gắn <b>Dropdown chọn sẵn</b> trong file Excel mẫu trống; khi nhập Excel có cột mới sẽ đề xuất <b>Thêm mới</b> hoặc <b>Gộp vào trường sẵn có</b>, kèm <b>Hoàn tác lần nhập gần nhất</b>.</li>
                  <li>Mục <b>Phân loại</b> (tách riêng Việt Nam &amp; CITES — hiện hành: <code>{liveBadges?.activeCircular || '85/2025/TT-BNNMT'}</code>): có đủ 3 chức năng <i>Xuất biểu mẫu chuẩn</i>, <i>Xem và chỉnh sửa danh sách</i>, và <i>Nhập biểu mẫu</i>.</li>
                  <li><b>Cây địa danh 3 cấp</b> cho phép thêm/sửa/xóa đủ cả cấp Tỉnh/TP, Xã/Phường và Thôn/TDP (mọi thao tác Xóa đều yêu cầu xác nhận lại).</li>
                </ul>
              </div>

              <div className="p-3 rounded-lg bg-white border border-forest-200">
                <div className="font-semibold text-forest-900 mb-1">7. Báo cáo định kỳ (Mẫu 40, Mẫu 41 &amp; Báo cáo tùy chỉnh)</div>
                <p className="text-xs text-slate-600">
                  Hỗ trợ đầy đủ <b>Báo cáo Mẫu số 40</b> và <b>Báo cáo Mẫu số 41</b> (Thông tư 65/2026/TT-BNNMT) cùng các thẻ báo cáo tùy chỉnh theo <b>Đơn vị quản lý</b> hoặc từng cơ sở riêng. Mọi báo cáo đều tổng hợp 100% từ dữ liệu thật, cho phép <b>xem trước &amp; chỉnh sửa trực tiếp</b> không ảnh hưởng dữ liệu gốc, sau đó xuất <b>Excel (.xlsx)</b> (tự đo cỡ chữ căn sát nội dung), <b>Word (.docx)</b> hoặc <b>PDF (.pdf)</b> chuẩn A4.
                </p>
              </div>

              <div className="p-3 rounded-lg bg-white border border-forest-200 space-y-2">
                <div className="font-semibold text-forest-900">8. Định danh Thiết bị, Cây thư mục Drive &amp; Chế độ Offline 2 luồng</div>
                <ul className="text-xs text-slate-600 list-disc pl-4 space-y-1.5">
                  <li>
                    <b>Đặt tên thiết bị phân biệt các máy:</b> Vào <b>8. Đồng bộ &amp; Sao lưu</b> đặt tên dễ nhớ cho từng máy (VD: <code>MayTinh_CoQuan</code>, <code>Laptop_CaNhan</code>, <code>DienThoai_ThucDia</code>). Mỗi máy tự lưu file đồng bộ nhẹ riêng <code>QL_DVHD/DongBo/DongBo_&lt;TenThietBi&gt;_&lt;devId&gt;.json</code> và hiển thị rõ tên + biểu tượng (💻/📟/📱) khi so sánh xung đột 2 cột.
                  </li>
                  <li>
                    <b>Cây thư mục tự động trên Google Drive &amp; Ổ cứng Windows:</b> Ảnh (nén ≤ 2000px) và PDF được đẩy nhị phân riêng theo đúng phân cấp <code>QL_DVHD/HoSo/&lt;Đơn vị quản lý&gt;/&lt;Tên cơ sở - Loài nuôi&gt;/&lt;Loại giấy tờ&gt;/&lt;Số giấy tờ&gt;/</code>. Khi cơ sở <b>đổi Đơn vị quản lý hoặc đổi tên/loài</b>, ứng dụng tự động di chuyển nguyên vẹn thư mục cơ sở sang nhánh mới.
                  </li>
                  <li>
                    <b>Hai chế độ làm việc Offline:</b>
                    <br />• <i>Máy tính Windows chính:</i> Chọn <b>Thư mục lưu trữ Offline trên ổ cứng Windows</b> để đồng bộ ngầm 2 chiều toàn bộ ảnh/PDF về máy — xem tức thì không cần mạng.
                    <br />• <i>Máy tính phụ, Điện thoại, Máy tính bảng:</i> Bật <b>Lưu bản nén nhẹ (~900px)</b> để xem nhanh giấy tờ/ảnh khi Offline mà không tốn dung lượng (có nút <i>Dọn bộ nhớ đệm</i>).
                  </li>
                  <li>
                    <b>Nguyên tắc chuyển qua lại nhiều máy tính &amp; &ldquo;Đồng bộ &amp; Đóng an toàn&rdquo;:</b> Luôn bật <i>Tự động đồng bộ khi có Internet</i>. Trước khi nghỉ làm hoặc tắt máy, bấm nút xanh <b>Đồng bộ &amp; Đóng an toàn</b> trên thanh tiêu đề và chờ màn hình xác nhận xanh <b>100%</b> mới tắt máy (ứng dụng cũng tự chặn đóng tab nếu còn file đang tải dở).
                  </li>
                  <li>
                    <b>2 cách chuyển toàn bộ dữ liệu sang máy tính mới:</b>
                    <br />• <i>Cách 1 (Tự động qua Google Drive):</i> Mở app trên máy mới, đặt tên thiết bị mới, kết nối Google Drive và chọn thư mục ổ cứng Windows → toàn bộ dữ liệu và hồ sơ ảnh/PDF sẽ tự đồng bộ về.
                    <br />• <i>Cách 2 (Nhanh qua USB):</i> Copy cả thư mục <code>QL_DVHD</code> từ ổ cứng máy cũ + file sao lưu <code>.json</code> sang máy mới → Khôi phục <code>.json</code> và chọn đúng thư mục <code>QL_DVHD</code> trên máy mới (ứng dụng tự nhận diện file đã có sẵn, <b>không cần tải lại từ Drive</b>).
                  </li>
                </ul>
              </div>
              <div className="p-3 rounded-lg bg-white border border-forest-200 space-y-1.5">
                <div className="font-semibold text-forest-900">9. Tự động rà soát &amp; Cập nhật Phụ lục Việt Nam / Phụ lục CITES</div>
                <ul className="text-xs text-slate-600 list-disc pl-4 space-y-1">
                  <li>
                    <b>Theo dõi chuỗi văn bản pháp lý:</b> Vào <b>7. Rà soát &amp; Cấu hình → Cập nhật Pháp lý (VN &amp; CITES)</b> (hoặc bấm nút mở nhanh từ <b>4. Danh mục loài</b>) để xem sơ đồ chuỗi văn bản từ bản cũ → <i>Đang áp dụng</i> (<code>85/2025/TT-BNNMT</code>, <code>CITES-CoP20</code>) → <i>Chờ hiệu lực</i> (<code>66/2026/TT-BNNMT</code>, <code>CITES-CoP20-2027</code>).
                  </li>
                  <li>
                    <b>Kiểm tra tự động (0 đồng) &amp; Nhập thủ công Offline:</b> Khi mở app có mạng, hệ thống tự kiểm tra nguồn <code>legal_registry.json</code> (tối đa 1 lần/24 giờ) hoặc bấm <b>Kiểm tra cập nhật ngay</b>. Khi làm việc Offline, bấm <b>Tải file mẫu nhập Phụ lục mới</b> rồi nạp file Excel/JSON thủ công.
                  </li>
                  <li>
                    <b>Đối chiếu tác động &amp; Tự sao lưu trước khi áp dụng:</b> Bảng so sánh 2 cột tự phân loại <i>Nâng bậc / Hạ bậc / Loài mới / Đổi tên / Đưa ra khỏi phụ lục</i> và quét ngay các cơ sở đang có tồn kho &gt; 0 bị ảnh hưởng (cho phép xuất Excel danh sách cơ sở bị ảnh hưởng). Khi bấm <b>Áp dụng cập nhật</b>, hệ thống <b>bắt buộc tự tải xuống 1 file sao lưu JSON đầy đủ</b> trước khi ghi vào Danh mục loài và tự đồng bộ lên Google Drive.
                  </li>
                </ul>
              </div>
            </div>
            <div className="p-3 bg-forest-50 border-t border-forest-200 flex justify-end">
              <button
                onClick={() => setHelpOpen(false)}
                className="h-9 px-4 rounded-lg bg-forest-600 text-white text-sm font-medium"
              >
                Đã hiểu
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal đề xuất Lưu chỉnh sửa và Thoát khi chuyển tab lúc đang nhập liệu */}
      {pendingNavAction && (
        <div
          className="fixed inset-0 z-[70] bg-black/50 p-4 grid place-items-center"
          onClick={() => setPendingNavAction(null)}
        >
          <div
            className="w-full max-w-md bg-white rounded-xl shadow-2xl border border-amber-300 overflow-hidden"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="px-4 py-3 bg-amber-50 border-b border-amber-200 font-semibold text-amber-900 text-sm">
              Bạn có thay đổi chưa được lưu
            </div>
            <div className="p-4 text-sm text-slate-700 space-y-2">
              <p>
                Hồ sơ đang được chỉnh sửa nhưng chưa lưu. Bạn muốn <b>Lưu chỉnh sửa và Thoát</b> hay rời đi mà không lưu?
              </p>
            </div>
            <div className="p-3 bg-slate-50 border-t border-slate-200 flex flex-wrap justify-end gap-2">
              <button
                onClick={() => setPendingNavAction(null)}
                className="h-9 px-3 rounded-lg border border-slate-300 bg-white text-slate-700 text-xs font-medium"
              >
                Ở lại sửa tiếp
              </button>
              <button
                onClick={() => {
                  const act = pendingNavAction;
                  setPendingNavAction(null);
                  act();
                }}
                className="h-9 px-3 rounded-lg border border-red-200 bg-red-50 text-red-700 hover:bg-red-100 text-xs font-medium"
              >
                Thoát không lưu
              </button>
              <button
                disabled={savingBeforeLeave}
                onClick={async () => {
                  setSavingBeforeLeave(true);
                  try {
                    if (activeSaveHandlerRef.current) {
                      await activeSaveHandlerRef.current();
                    }
                    const act = pendingNavAction;
                    setPendingNavAction(null);
                    act();
                  } finally {
                    setSavingBeforeLeave(false);
                  }
                }}
                className="h-9 px-4 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-xs font-semibold"
              >
                {savingBeforeLeave ? 'Đang lưu...' : 'Lưu chỉnh sửa và Thoát'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal "Đồng bộ & Đóng an toàn" (Requirement #5) */}
      {safeCloseModal && (
        <div className="fixed inset-0 z-[80] bg-black/65 p-4 grid place-items-center">
          <div className="w-full max-w-md bg-white rounded-2xl shadow-2xl border border-forest-200 overflow-hidden text-center">
            <div
              className={`px-5 py-4 font-semibold text-base flex items-center justify-center gap-2 ${
                safeCloseModal.stage === 'done'
                  ? 'bg-emerald-600 text-white'
                  : safeCloseModal.stage === 'error'
                    ? 'bg-red-600 text-white'
                    : 'bg-forest-700 text-white'
              }`}
            >
              {safeCloseModal.stage === 'syncing' && <RefreshCw className="w-5 h-5 animate-spin" />}
              {safeCloseModal.stage === 'done' && <ShieldCheck className="w-6 h-6" />}
              {safeCloseModal.stage === 'error' && <AlertOctagon className="w-5 h-5" />}
              <span>
                {safeCloseModal.stage === 'syncing'
                  ? 'Đang đồng bộ & bảo vệ dữ liệu...'
                  : safeCloseModal.stage === 'done'
                    ? 'Đã đồng bộ hoàn tất 100%!'
                    : 'Đồng bộ chưa hoàn tất'}
              </span>
            </div>
            <div className="p-5 space-y-4 text-sm text-slate-700">
              <p className="leading-relaxed font-medium">{safeCloseModal.message}</p>
              {safeCloseModal.stage !== 'syncing' && (
                <div className="flex justify-center gap-2">
                  {safeCloseModal.stage === 'error' && (
                    <button
                      type="button"
                      onClick={handleSafeSyncAndClose}
                      className="h-9 px-4 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-xs font-semibold"
                    >
                      Thử đồng bộ lại
                    </button>
                  )}
                  <button
                    type="button"
                    onClick={() => setSafeCloseModal(null)}
                    className="h-9 px-4 rounded-lg border border-slate-300 bg-white text-slate-700 text-xs font-medium"
                  >
                    Đóng thông báo
                  </button>
                </div>
              )}
            </div>
          </div>
        </div>
      )}

      {/* Toast Notification */}
      {toastMsg && (
        <div className="fixed z-[60] left-1/2 -translate-x-1/2 bottom-20 md:bottom-6 bg-forest-900 text-white text-sm rounded-lg px-4 py-2.5 shadow-lg max-w-[92vw] text-center">
          {toastMsg}
        </div>
      )}
    </div>
  );
};
