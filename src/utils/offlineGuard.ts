import { db, createBaseMeta } from '../db/database';
import { formatDateVN, formatDateTimeVN } from './formatters';
import type { ModuleId } from '../types/navigation';

export const TAB_ID = `tab-${Math.random().toString(36).slice(2, 10)}`;
const CHANNEL_NAME = 'wildlife_db_sync_channel';

export type DeviceType = 'Máy tính Windows' | 'Máy tính bảng' | 'Điện thoại';

export interface DeviceProfile {
  devId: string;
  shortDevId: string;
  device_name: string;
  device_type: DeviceType;
}

export function detectDeviceType(): DeviceType {
  const ua = navigator.userAgent || '';
  const isTouch = navigator.maxTouchPoints > 1;
  if (/iPad|Tablet|PlayBook|Silk/i.test(ua) || (/Android/i.test(ua) && !/Mobile/i.test(ua))) {
    return 'Máy tính bảng';
  }
  if (/Macintosh/i.test(ua) && isTouch) {
    return 'Máy tính bảng';
  }
  if (/Mobi|Android|iPhone|iPod|BlackBerry|IEMobile|Opera Mini/i.test(ua)) {
    return 'Điện thoại';
  }
  return 'Máy tính Windows';
}

export function isWindowsDesktop(): boolean {
  const ua = navigator.userAgent || '';
  const isWin = /Windows/i.test(ua) && !/Phone|Mobile|Tablet/i.test(ua);
  return isWin && typeof (window as any).showDirectoryPicker === 'function';
}

export function getDeviceIcon(type?: string): string {
  if (type === 'Điện thoại') return '📱';
  if (type === 'Máy tính bảng') return '📟';
  return '💻';
}

export function getDefaultDeviceNameSuggestion(type?: DeviceType): string {
  const t = type || detectDeviceType();
  if (t === 'Điện thoại') return 'DienThoai_ThucDia';
  if (t === 'Máy tính bảng') return 'MayTinhBang_ThucDia';
  return 'MayTinh_CoQuan';
}

export function getOrCreateDeviceId(): string {
  let id = localStorage.getItem('wf_device_id');
  if (!id) {
    const rand = Math.random().toString(36).slice(2, 8).toUpperCase();
    id = `DEV-${rand}`;
    localStorage.setItem('wf_device_id', id);
  }
  return id;
}

export function getShortDeviceId(devId?: string): string {
  const raw = (devId || getOrCreateDeviceId()).replace(/^DEV-/i, '').replace(/[^A-Za-z0-9]/g, '');
  return raw.slice(0, 6).toUpperCase() || '001';
}

export function getDeviceName(): string {
  return (localStorage.getItem('wf_device_name') || '').trim();
}

export function setDeviceName(name: string): string {
  const clean = name.trim();
  localStorage.setItem('wf_device_name', clean);
  return clean;
}

export function getDeviceProfile(): DeviceProfile {
  const devId = getOrCreateDeviceId();
  const device_type = detectDeviceType();
  const device_name = getDeviceName();
  return {
    devId,
    shortDevId: getShortDeviceId(devId),
    device_name,
    device_type
  };
}

export function toAsciiDeviceSlug(name: string): string {
  return (
    name
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/[đĐ]/g, (m) => (m === 'đ' ? 'd' : 'D'))
      .replace(/[^A-Za-z0-9_-]+/g, '_')
      .replace(/_+/g, '_')
      .replace(/^_|_$/g, '')
      .slice(0, 32) || 'ThietBi'
  );
}

export function buildDeviceSyncFileName(deviceName: string, devId?: string): string {
  const slug = toAsciiDeviceSlug(deviceName || getDefaultDeviceNameSuggestion());
  const shortId = getShortDeviceId(devId);
  return `DongBo_${slug}_${shortId}.json`;
}

export function getAutoSyncEnabled(): boolean {
  const v = localStorage.getItem('wf_auto_sync_enabled');
  return v === null ? true : v === 'true';
}

export function setAutoSyncEnabled(enabled: boolean): void {
  localStorage.setItem('wf_auto_sync_enabled', String(enabled));
}

export function getWindowsAutoMirrorEnabled(): boolean {
  const v = localStorage.getItem('wf_win_auto_mirror');
  return v === null ? true : v === 'true';
}

export function setWindowsAutoMirrorEnabled(enabled: boolean): void {
  localStorage.setItem('wf_win_auto_mirror', String(enabled));
}

export function getOfflinePreviewCacheEnabled(): boolean {
  const v = localStorage.getItem('wf_offline_preview_cache');
  return v === null ? true : v === 'true';
}

export function setOfflinePreviewCacheEnabled(enabled: boolean): void {
  localStorage.setItem('wf_offline_preview_cache', String(enabled));
}

export const DRIVE_SESSION_EVENT = 'wf:drive-session-changed';

function emitDriveSessionChanged(): void {
  try {
    window.dispatchEvent(new CustomEvent(DRIVE_SESSION_EVENT));
  } catch {
    // ignore
  }
}

export function getSessionDriveToken(): string {
  try {
    return sessionStorage.getItem('wf_drive_token') || '';
  } catch {
    return '';
  }
}

export function getSessionDriveTokenExpiry(): number {
  try {
    return Number(sessionStorage.getItem('wf_drive_token_exp') || '0') || 0;
  } catch {
    return 0;
  }
}

export function setSessionDriveToken(token: string, expiresInSec?: number): void {
  try {
    if (token.trim()) {
      sessionStorage.setItem('wf_drive_token', token.trim());
      sessionStorage.removeItem('wf_drive_session_expired');
      if (expiresInSec && expiresInSec > 0) {
        // Subtract 120s safety margin before actual OAuth2 expiry
        const expiresAt = Date.now() + Math.max(60, expiresInSec - 120) * 1000;
        sessionStorage.setItem('wf_drive_token_exp', String(expiresAt));
      }
    } else {
      sessionStorage.removeItem('wf_drive_token');
      sessionStorage.removeItem('wf_drive_token_exp');
    }
  } catch {
    // ignore
  }
  emitDriveSessionChanged();
}

export function markDriveSessionExpired(expired: boolean): void {
  try {
    if (expired) {
      sessionStorage.removeItem('wf_drive_token');
      sessionStorage.removeItem('wf_drive_token_exp');
      sessionStorage.setItem('wf_drive_session_expired', 'true');
    } else {
      sessionStorage.removeItem('wf_drive_session_expired');
    }
  } catch {
    // ignore
  }
  emitDriveSessionChanged();
}

export function isDriveSessionExpired(): boolean {
  try {
    if (sessionStorage.getItem('wf_drive_session_expired') === 'true') return true;
    const token = sessionStorage.getItem('wf_drive_token');
    const exp = Number(sessionStorage.getItem('wf_drive_token_exp') || '0');
    if (token && exp > 0 && Date.now() >= exp) return true;
    return false;
  } catch {
    return false;
  }
}

export function getSessionDriveEmail(): string {
  try {
    return sessionStorage.getItem('wf_drive_email') || '';
  } catch {
    return '';
  }
}

export function setSessionDriveEmail(email: string): void {
  try {
    if (email.trim()) {
      sessionStorage.setItem('wf_drive_email', email.trim());
    } else {
      sessionStorage.removeItem('wf_drive_email');
    }
  } catch {
    // ignore
  }
}

export function clearSessionDriveToken(): void {
  try {
    sessionStorage.removeItem('wf_drive_token');
    sessionStorage.removeItem('wf_drive_token_exp');
    sessionStorage.removeItem('wf_drive_session_expired');
    sessionStorage.removeItem('wf_drive_email');
  } catch {
    // ignore
  }
  emitDriveSessionChanged();
}

export function getEnvGoogleClientId(): string {
  return ((import.meta as any).env?.VITE_GOOGLE_CLIENT_ID || '').trim();
}

export function isUsingDefaultEnvClientId(): boolean {
  const envId = getEnvGoogleClientId();
  if (!envId) return false;
  const saved = (localStorage.getItem('wf_google_client_id') || '').trim();
  return !saved || saved === envId;
}

export function getStoredGoogleClientId(): string {
  const saved = (localStorage.getItem('wf_google_client_id') || '').trim();
  if (saved) return saved;
  return getEnvGoogleClientId();
}

export function setStoredGoogleClientId(clientId: string): void {
  const clean = clientId.trim();
  if (clean) localStorage.setItem('wf_google_client_id', clean);
  else localStorage.removeItem('wf_google_client_id');
}

export function getStoredDriveFolderId(): string {
  return (localStorage.getItem('wf_drive_dongbo_folder_id') || '').trim();
}

export function setStoredDriveFolderId(folderId: string): void {
  localStorage.setItem('wf_drive_dongbo_folder_id', folderId.trim());
}

export function getBackupRemindDays(): number {
  const v = Number(localStorage.getItem('wf_backup_remind_days') || '7');
  return Number.isFinite(v) && v >= 1 ? Math.floor(v) : 7;
}

export function setBackupRemindDays(days: number): void {
  localStorage.setItem('wf_backup_remind_days', String(Math.max(1, Math.floor(days || 7))));
}

export function markBackupCompletedNow(): void {
  localStorage.setItem('wf_last_backup_at', new Date().toISOString());
}

export function getLastBackupAt(): string | null {
  return localStorage.getItem('wf_last_backup_at');
}

/**
 * Multi-tab BroadcastChannel to detect concurrent writes in another browser tab
 */
let channelInstance: BroadcastChannel | null = null;
let hooksRegistered = false;

export function initMultiTabBroadcast(onOtherTabSaved: (info: { table: string; at: string }) => void): () => void {
  if (typeof BroadcastChannel === 'undefined') return () => {};

  if (!channelInstance) {
    channelInstance = new BroadcastChannel(CHANNEL_NAME);
  }

  const handler = (ev: MessageEvent) => {
    const data = ev.data;
    if (data && data.type === 'DB_MUTATED' && data.tabId !== TAB_ID) {
      onOtherTabSaved({ table: data.table || 'database', at: data.at || new Date().toISOString() });
    }
  };
  channelInstance.addEventListener('message', handler);

  if (!hooksRegistered) {
    hooksRegistered = true;
    const notify = (tableName: string) => {
      try {
        channelInstance?.postMessage({
          type: 'DB_MUTATED',
          tabId: TAB_ID,
          table: tableName,
          at: new Date().toISOString()
        });
      } catch {
        // ignore
      }
    };

    const watchedTables = [
      'facilities',
      'species',
      'facility_species',
      'inventory',
      'transactions',
      'violations',
      'documents',
      'field_registry'
    ] as const;

    for (const t of watchedTables) {
      const tbl = (db as any)[t];
      if (tbl?.hook) {
        tbl.hook('creating', () => notify(t));
        tbl.hook('updating', () => notify(t));
        tbl.hook('deleting', () => notify(t));
      }
    }
  }

  return () => {
    channelInstance?.removeEventListener('message', handler);
  };
}

/**
 * S_best Auto-Backup Guard: keeps the largest/best operational snapshot in IndexedDB
 */
const S_BEST_ID = 'S_best';
const S_BEST_META_KEY = 'wf_s_best_meta';

export interface SBestMeta {
  facilitiesCount: number;
  speciesCount: number;
  savedAt: string;
}

export function getSBestMeta(): SBestMeta | null {
  try {
    const raw = localStorage.getItem(S_BEST_META_KEY);
    return raw ? JSON.parse(raw) : null;
  } catch {
    return null;
  }
}

export async function updateSBestSnapshotIfBetter(): Promise<void> {
  const [facilities, species] = await Promise.all([
    db.facilities.filter((f) => !f.is_deleted).toArray(),
    db.species.filter((s) => !s.is_deleted).toArray()
  ]);

  if (facilities.length === 0) return;

  const prev = getSBestMeta();
  if (!prev || facilities.length >= prev.facilitiesCount) {
    const payload = {
      facilities: await db.facilities.toArray(),
      species: await db.species.toArray(),
      facility_species: await db.facility_species.toArray(),
      inventory: await db.inventory.toArray(),
      transactions: await db.transactions.toArray(),
      violations: await db.violations.toArray(),
      documents: await db.documents.toArray(),
      facility_owner_history: await db.facility_owner_history.toArray(),
      facility_code_history: await db.facility_code_history.toArray()
    };
    const now = new Date().toISOString();
    await db.import_snapshots.put({
      ...createBaseMeta({ id: S_BEST_ID, updated_at: now }),
      file_name: 'S_best_auto_backup.json',
      imported_rows: facilities.length,
      snapshot_json: JSON.stringify(payload)
    });
    localStorage.setItem(
      S_BEST_META_KEY,
      JSON.stringify({ facilitiesCount: facilities.length, speciesCount: species.length, savedAt: now })
    );
  }
}

export async function restoreFromSBest(): Promise<number> {
  const snap = await db.import_snapshots.get(S_BEST_ID);
  if (!snap) throw new Error('Không tìm thấy bản dự phòng S_best trong IndexedDB!');
  const data = JSON.parse(snap.snapshot_json);
  await db.transaction(
    'rw',
    [
      db.facilities,
      db.species,
      db.facility_species,
      db.inventory,
      db.transactions,
      db.violations,
      db.documents,
      db.facility_owner_history,
      db.facility_code_history
    ],
    async () => {
      if (data.facilities?.length) await db.facilities.bulkPut(data.facilities);
      if (data.species?.length) await db.species.bulkPut(data.species);
      if (data.facility_species?.length) await db.facility_species.bulkPut(data.facility_species);
      if (data.inventory?.length) await db.inventory.bulkPut(data.inventory);
      if (data.transactions?.length) await db.transactions.bulkPut(data.transactions);
      if (data.violations?.length) await db.violations.bulkPut(data.violations);
      if (data.documents?.length) await db.documents.bulkPut(data.documents);
      if (data.facility_owner_history?.length) await db.facility_owner_history.bulkPut(data.facility_owner_history);
      if (data.facility_code_history?.length) await db.facility_code_history.bulkPut(data.facility_code_history);
    }
  );
  return data.facilities?.length || 0;
}

/**
 * Notification Center Engine (5 automatic triggers)
 */
export interface AppNotification {
  id: string;
  severity: 'critical' | 'warning' | 'info';
  title: string;
  message: string;
  targetModule: ModuleId;
  targetFacilityId?: string;
}

export function getDismissedNotificationIds(): Set<string> {
  try {
    const raw = localStorage.getItem('wf_dismissed_notifs');
    return new Set(raw ? JSON.parse(raw) : []);
  } catch {
    return new Set();
  }
}

export function dismissNotificationIds(ids: string[]): void {
  const set = getDismissedNotificationIds();
  ids.forEach((id) => set.add(id));
  localStorage.setItem('wf_dismissed_notifs', JSON.stringify([...set]));
}

const BUILTIN_REPORT_DUE_KEY = 'wf_builtin_report_due_dates_v1';

export interface BuiltinReportDueDates {
  mau40?: string; // yyyy-mm-dd
  mau41?: string; // yyyy-mm-dd
}

export function getBuiltinReportDueDates(): BuiltinReportDueDates {
  try {
    const raw = localStorage.getItem(BUILTIN_REPORT_DUE_KEY);
    return raw ? JSON.parse(raw) : {};
  } catch {
    return {};
  }
}

export function setBuiltinReportDueDate(key: 'mau40' | 'mau41', isoDate: string): void {
  const cur = getBuiltinReportDueDates();
  if (isoDate && isoDate.trim()) {
    cur[key] = isoDate.trim();
  } else {
    delete cur[key];
  }
  localStorage.setItem(BUILTIN_REPORT_DUE_KEY, JSON.stringify(cur));
}

export async function computeAppNotifications(usageBytes: number, quotaBytes: number): Promise<AppNotification[]> {
  const dismissed = getDismissedNotificationIds();
  const list: AppNotification[] = [];
  const today = new Date();
  const todayMidnight = new Date(today.getFullYear(), today.getMonth(), today.getDate());
  const todayISO = today.toISOString().slice(0, 10);

  const [templates, documents, facilities, legalBatches, criticalWarnings] = await Promise.all([
    db.report_templates.filter((t) => !t.is_deleted).toArray(),
    db.documents.filter((d) => !d.is_deleted && d.doc_type !== 'photo' && Boolean(d.expiry_date)).toArray(),
    db.facilities.filter((f) => !f.is_deleted).toArray(),
    db.legal_update_batches.filter((b) => !b.is_deleted && b.status !== 'completed').toArray(),
    db.data_warnings.filter((w) => !w.is_deleted && w.status === 'open' && w.severity === 'critical').toArray()
  ]);

  const facMap = new Map(facilities.map((f) => [f.id, f.facility_name]));

  const pushDueNotifIfWithin2Days = (idKey: string, name: string, targetDate: Date, scheduleLabel?: string) => {
    const targetMid = new Date(targetDate.getFullYear(), targetDate.getMonth(), targetDate.getDate());
    const diffDays = Math.round((targetMid.getTime() - todayMidnight.getTime()) / 86400_000);
    if (diffDays >= 0 && diffDays <= 2) {
      const targetISO = `${targetMid.getFullYear()}-${String(targetMid.getMonth() + 1).padStart(2, '0')}-${String(targetMid.getDate()).padStart(2, '0')}`;
      const whenText =
        diffDays === 0 ? 'HÔM NAY' : diffDays === 1 ? 'ngày mai (còn 1 ngày)' : 'còn 2 ngày nữa';
      list.push({
        id: `notif-report-due-${idKey}-${targetISO}`,
        severity: diffDays === 0 ? 'critical' : 'warning',
        title: `Sắp đến hạn nộp: ${name}`,
        message: `Hạn nộp ${whenText} (${formatDateVN(targetISO)})${scheduleLabel ? ` · Lịch: "${scheduleLabel}"` : ''}.`,
        targetModule: 'reports'
      });
    }
  };

  // 1a. Hạn nộp hàng năm Báo cáo Mẫu số 40 & Mẫu số 41 (tự nhắc hàng năm trước hạn 2 ngày)
  const builtinDues = getBuiltinReportDueDates();
  const builtinEntries: Array<{ key: 'mau40' | 'mau41'; label: string }> = [
    { key: 'mau40', label: 'Báo cáo Mẫu số 40 (TT 65/2026)' },
    { key: 'mau41', label: 'Báo cáo Mẫu số 41 (TT 65/2026)' }
  ];
  for (const b of builtinEntries) {
    const raw = (builtinDues[b.key] || '').trim();
    if (!raw) continue;
    if (/^\d{4}-\d{2}-\d{2}$/.test(raw)) {
      // Legacy yyyy-mm-dd -> treat its day/month as recurring annually
      const [, m, d] = raw.split('-').map(Number);
      for (const yr of [today.getFullYear(), today.getFullYear() + 1]) {
        pushDueNotifIfWithin2Days(b.key, b.label, new Date(yr, m - 1, d), `Hàng năm ngày ${String(d).padStart(2, '0')}/${String(m).padStart(2, '0')}`);
      }
      continue;
    }
    const dmMatches = [...raw.matchAll(/(\d{1,2})\/(\d{1,2})/g)];
    for (const m of dmMatches) {
      const d = Number(m[1]);
      const mo = Number(m[2]);
      if (d >= 1 && d <= 31 && mo >= 1 && mo <= 12) {
        for (const yr of [today.getFullYear(), today.getFullYear() + 1]) {
          pushDueNotifIfWithin2Days(b.key, b.label, new Date(yr, mo - 1, d), `Hàng năm (${raw})`);
        }
      }
    }
  }

  // 1b. Sắp đến hạn nộp các Báo cáo định kỳ khác (thông báo trước khi đến hạn 2 ngày)
  for (const tpl of templates) {
    const note = tpl.due_day_note || '';
    const fullDateMatches = [...note.matchAll(/(\d{1,2})\/(\d{1,2})\/(\d{4})/g)];
    if (fullDateMatches.length > 0) {
      for (const m of fullDateMatches) {
        pushDueNotifIfWithin2Days(tpl.id, tpl.name, new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1])), note);
      }
      continue;
    }
    const isoMatches = [...note.matchAll(/(\d{4})-(\d{2})-(\d{2})/g)];
    if (isoMatches.length > 0) {
      for (const m of isoMatches) {
        pushDueNotifIfWithin2Days(tpl.id, tpl.name, new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])), note);
      }
      continue;
    }
    const dayMonthMatches = [...note.matchAll(/(\d{1,2})\/(\d{1,2})/g)];
    if (dayMonthMatches.length > 0) {
      for (const m of dayMonthMatches) {
        const d = Number(m[1]);
        const mo = Number(m[2]);
        for (const yr of [today.getFullYear(), today.getFullYear() + 1]) {
          pushDueNotifIfWithin2Days(tpl.id, tpl.name, new Date(yr, mo - 1, d), note);
        }
      }
    } else {
      const dayOnly = note.match(/ngày\s+(\d{1,2})/i);
      if (dayOnly) {
        const dueDay = Number(dayOnly[1]);
        for (const moOffset of [0, 1]) {
          pushDueNotifIfWithin2Days(tpl.id, tpl.name, new Date(today.getFullYear(), today.getMonth() + moOffset, dueDay), note);
        }
      }
    }
  }

  // 2. Giấy tờ pháp lý sắp hết hạn (trong vòng 30 ngày tới hoặc đã hết hạn)
  const in30Days = new Date(today.getTime() + 30 * 86400_000).toISOString().slice(0, 10);
  for (const doc of documents) {
    if (doc.expiry_date && doc.expiry_date <= in30Days) {
      const isExpired = doc.expiry_date < todayISO;
      list.push({
        id: `notif-doc-exp-${doc.id}`,
        severity: isExpired ? 'critical' : 'warning',
        title: isExpired ? `Giấy tờ đã hết hạn: ${doc.doc_number || doc.file_name}` : `Giấy tờ sắp hết hạn: ${doc.doc_number || doc.file_name}`,
        message: `Cơ sở "${facMap.get(doc.facility_id) || '—'}" · Hết hạn ngày ${formatDateVN(doc.expiry_date)}.`,
        targetModule: 'facilities',
        targetFacilityId: doc.facility_id
      });
    }
  }

  // 3. Văn bản phân loại VN/CITES lưu chờ đến ngày hiệu lực
  for (const b of legalBatches) {
    if (b.effective_date <= todayISO) {
      list.push({
        id: `notif-legal-due-${b.id}`,
        severity: 'warning',
        title: `Văn bản ${b.document_name} (${b.scope}) đã đến ngày hiệu lực`,
        message: `Hiệu lực từ ${formatDateVN(b.effective_date)} · Có ${b.items.filter((i) => i.decision === 'pending').length} loài chờ duyệt đối chiếu.`,
        targetModule: 'excel'
      });
    }
  }

  // 4. Lỗi dữ liệu nghiêm trọng
  for (const w of criticalWarnings.slice(0, 8)) {
    list.push({
      id: `notif-crit-${w.id}`,
      severity: 'critical',
      title: `Lỗi nghiêm trọng [${w.rule_code}]: ${w.entity_label}`,
      message: w.message,
      targetModule: w.entity_table === 'facilities' ? 'facilities' : 'audit',
      targetFacilityId: w.entity_table === 'facilities' ? w.entity_id : undefined
    });
  }

  // 5a. Quá số ngày chưa sao lưu
  const remindDays = getBackupRemindDays();
  const lastBackup = getLastBackupAt();
  if (facilities.length > 0) {
    if (!lastBackup) {
      list.push({
        id: `notif-backup-never-${todayISO}`,
        severity: 'info',
        title: 'Chưa tạo bản sao lưu JSON dự phòng',
        message: `Bạn đang có ${facilities.length} cơ sở nuôi. Hãy tải bản sao lưu JSON định kỳ (lịch nhắc ${remindDays} ngày/lần).`,
        targetModule: 'sync'
      });
    } else {
      const diffDays = Math.floor((Date.now() - Date.parse(lastBackup)) / 86400_000);
      if (diffDays >= remindDays) {
        list.push({
          id: `notif-backup-overdue-${todayISO}`,
          severity: 'warning',
          title: `Quá ${diffDays} ngày chưa sao lưu dữ liệu`,
          message: `Bản sao lưu gần nhất lúc ${formatDateTimeVN(lastBackup)} (vượt ngưỡng nhắc ${remindDays} ngày).`,
          targetModule: 'sync'
        });
      }
    }
  }

  // 5b. Dung lượng lưu trữ IndexedDB vượt 70%
  if (quotaBytes > 0 && usageBytes / quotaBytes > 0.7) {
    const pct = Math.round((usageBytes / quotaBytes) * 100);
    list.push({
      id: `notif-storage-70-${todayISO}`,
      severity: 'critical',
      title: `Dung lượng lưu trữ IndexedDB đã dùng ${pct}% (>70%)`,
      message: 'Hãy sao lưu JSON và dọn bớt bản chụp tạm hoặc tài liệu không cần thiết.',
      targetModule: 'sync'
    });
  }

  return list.filter((n) => !dismissed.has(n.id));
}
