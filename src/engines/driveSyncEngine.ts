import { db, createBaseMeta, isDeprecatedSeedReportTemplate, type PendingUploadFolderMeta } from '../db/database';
import {
  buildDeviceSyncFileName,
  detectDeviceType,
  getDefaultDeviceNameSuggestion,
  getSessionDriveToken,
  getSessionDriveTokenExpiry,
  getShortDeviceId,
  getStoredGoogleClientId,
  markDriveSessionExpired,
  setSessionDriveToken,
  type DeviceType
} from '../utils/offlineGuard';
import { formatDateVN } from '../utils/formatters';
import {
  buildAppBrandingPayload,
  DEFAULT_APP_EPOCH,
  DEFAULT_APP_NAME,
  DEFAULT_APP_SUBTITLE,
  isCustomizedBranding
} from '../utils/uiConfigSync';

export const SYNC_SCHEMA_VERSION = 6;

export const SYNC_TABLES = [
  'facilities',
  'facility_owner_history',
  'facility_code_history',
  'species',
  'facility_species',
  'inventory',
  'transactions',
  'violations',
  'documents',
  'locations',
  'management_units',
  'breeding_purposes',
  'field_registry',
  'report_templates',
  'legal_documents',
  'legal_update_proposals',
  'custom_species_overrides',
  'app_settings'
] as const;

export interface SyncRecord {
  id: string;
  updated_at: string | number;
  version: number;
  is_deleted: boolean;
  resolved_against?: number;
  [k: string]: any;
}

export interface PeerDeviceInfo {
  devId: string;
  shortDevId: string;
  device_name: string;
  device_type: DeviceType;
  file_id: string;
  file_name: string;
  synced_at: string;
  is_current?: boolean;
}

export interface ConflictItem {
  table: string;
  id: string;
  local: SyncRecord;
  cloud: SyncRecord;
  diffFields: string[];
  suggestedAction: 'keep_local' | 'keep_cloud' | 'manual';
  cloudDeviceName?: string;
  cloudDeviceType?: DeviceType;
}

export interface FreshDriveHydrationInfo {
  facilitiesCount: number;
  totalRecordsCount: number;
  latestSyncedAt: string;
  sourceDeviceName: string;
  peerDevicesCount: number;
}

export interface SyncResult {
  merged: Record<string, SyncRecord[]>;
  conflicts: ConflictItem[];
  uploaded: boolean;
  modifiedTime: string;
  hydratedFromDrive?: boolean;
  hydrationCancelled?: boolean;
  pendingFreshHydration?: FreshDriveHydrationInfo;
}

export interface PdfHook {
  lib: 'pdfjs-dist';
  maxWidth: number;
  quality: number;
  steps: string[];
}

export type AttachmentResult =
  | { kind: 'image'; blob: Blob; name: string }
  | { kind: 'pdf_pages'; file: File; pageCount: number; hook: PdfHook }
  | { kind: 'original'; file: File; reason: string };

const API = 'https://www.googleapis.com/drive/v3/files/';
const API_LIST = 'https://www.googleapis.com/drive/v3/files';
const UP = 'https://www.googleapis.com/upload/drive/v3/files/';
const UP_CREATE = 'https://www.googleapis.com/upload/drive/v3/files';
const SKIP = new Set([
  'created_at',
  'updated_at',
  'version',
  'resolved_against',
  'sync_status',
  'device_id',
  'devId',
  'sync_version',
  'last_synced_at',
  'last_modified_time'
]);
const GIS_SCRIPT_URL = 'https://accounts.google.com/gsi/client';
export const GOOGLE_DRIVE_SCOPE = 'https://www.googleapis.com/auth/drive.file';

let gisLoadPromise: Promise<void> | null = null;

/**
 * Dynamically loads Google Identity Services (GIS) client script once.
 */
export function loadGoogleIdentityScript(): Promise<void> {
  if (typeof window === 'undefined') {
    return Promise.reject(new Error('Trình duyệt không khả dụng'));
  }
  if ((window as any).google?.accounts?.oauth2) {
    return Promise.resolve();
  }
  if (gisLoadPromise) return gisLoadPromise;

  gisLoadPromise = new Promise<void>((resolve, reject) => {
    const existing = document.querySelector(`script[src="${GIS_SCRIPT_URL}"]`) as HTMLScriptElement | null;
    if (existing) {
      existing.addEventListener('load', () => resolve(), { once: true });
      existing.addEventListener('error', () => {
        gisLoadPromise = null;
        reject(new Error('Không tải được thư viện Google Identity Services (kiểm tra kết nối Internet)'));
      }, { once: true });
      return;
    }

    const script = document.createElement('script');
    script.src = GIS_SCRIPT_URL;
    script.async = true;
    script.defer = true;
    script.onload = () => {
      if ((window as any).google?.accounts?.oauth2) {
        resolve();
      } else {
        gisLoadPromise = null;
        reject(new Error('Thư viện Google Identity Services chưa sẵn sàng'));
      }
    };
    script.onerror = () => {
      gisLoadPromise = null;
      reject(new Error('Không tải được https://accounts.google.com/gsi/client (kiểm tra kết nối mạng)'));
    };
    document.head.appendChild(script);
  });

  return gisLoadPromise;
}

/**
 * Opens Google Identity Services OAuth2 popup to obtain a Drive API v3 Access Token
 * with scope https://www.googleapis.com/auth/drive.file.
 */
export async function requestGoogleDriveAccessToken(
  clientId: string,
  prompt: '' | 'consent' | 'select_account' = ''
): Promise<{ access_token: string; expires_in: number }> {
  const cleanId = clientId.trim();
  if (!cleanId) {
    throw new Error('Vui lòng nhập Google Client ID trước khi đăng nhập Google Drive!');
  }
  if (!navigator.onLine) {
    throw new Error('Thiết bị đang Offline — cần có Internet để đăng nhập Google Drive.');
  }

  await loadGoogleIdentityScript();
  const oauth2 = (window as any).google?.accounts?.oauth2;
  if (!oauth2?.initTokenClient) {
    throw new Error('Không khởi tạo được Google OAuth2 Token Client.');
  }

  return new Promise((resolve, reject) => {
    const tokenClient = oauth2.initTokenClient({
      client_id: cleanId,
      scope: GOOGLE_DRIVE_SCOPE,
      callback: (resp: any) => {
        if (resp?.error) {
          reject(new Error(resp.error_description || resp.error || 'Đăng nhập Google bị hủy hoặc thất bại'));
          return;
        }
        if (!resp?.access_token) {
          reject(new Error('Không nhận được Access Token từ Google'));
          return;
        }
        resolve({
          access_token: String(resp.access_token),
          expires_in: Number(resp.expires_in || 3600)
        });
      },
      error_callback: (err: any) => {
        if (err?.type === 'popup_closed') {
          reject(new Error('Bạn đã đóng cửa sổ đăng nhập Google trước khi hoàn tất.'));
        } else if (err?.type === 'popup_failed_to_open') {
          reject(new Error('Trình duyệt đã chặn popup đăng nhập Google. Vui lòng cho phép popup cho trang này!'));
        } else {
          reject(new Error(err?.message || 'Lỗi xác thực Google Identity Services'));
        }
      }
    });

    tokenClient.requestAccessToken({ prompt });
  });
}

/**
 * Lấy địa chỉ Gmail đang kết nối Google Drive (dùng sẵn scope drive.file qua Drive v3 about endpoint).
 */
export async function fetchGoogleDriveAccountEmail(accessToken: string): Promise<string> {
  const token = (accessToken || '').trim();
  if (!token || !navigator.onLine) return '';
  try {
    const res = await fetch('https://www.googleapis.com/drive/v3/about?fields=user(emailAddress,displayName)', {
      headers: { Authorization: `Bearer ${token}` }
    });
    if (!res.ok) return '';
    const json = await res.json();
    return String(json?.user?.emailAddress || '').trim();
  } catch {
    return '';
  }
}

/**
 * Thu hồi Access Token qua Google Identity Services `google.accounts.oauth2.revoke(token)` khi Đăng xuất.
 */
export async function revokeGoogleDriveAccessToken(token: string): Promise<void> {
  const clean = (token || '').trim();
  if (!clean) return;
  try {
    const oauth2 = (window as any).google?.accounts?.oauth2;
    if (typeof oauth2?.revoke === 'function') {
      await new Promise<void>((resolve) => {
        let settled = false;
        const done = () => {
          if (!settled) {
            settled = true;
            resolve();
          }
        };
        window.setTimeout(done, 1500);
        try {
          oauth2.revoke(clean, done);
        } catch {
          done();
        }
      });
    }
  } catch {
    // non-fatal when offline or GIS not loaded
  }
}

export class DriveAuthExpiredError extends Error {
  readonly code = 'DRIVE_AUTH_EXPIRED';
  constructor(message = 'Phiên Google Drive đã hết hạn — Bấm để kết nối lại.') {
    super(message);
    this.name = 'DriveAuthExpiredError';
  }
}

let inFlightSilentRefresh: Promise<string> | null = null;

/**
 * Ensures a valid, non-expired Google Drive Access Token before any API call.
 * - If missing/expired (or forceRefresh after HTTP 401): clears old token, marks session expired,
 *   and attempts ONE silent refresh via GIS `requestAccessToken({ prompt: '' })`.
 * - If browser requires user interaction, throws DriveAuthExpiredError cleanly (never raw 401).
 */
export async function ensureValidDriveToken(
  explicitToken?: string,
  forceRefresh = false
): Promise<string> {
  const current = (explicitToken || getSessionDriveToken()).trim();
  const exp = getSessionDriveTokenExpiry();
  const isFresh = Boolean(current) && (exp === 0 || Date.now() < exp);

  if (!forceRefresh && isFresh) {
    return current;
  }

  // Deduplicate concurrent silent refresh attempts (try strictly once)
  if (inFlightSilentRefresh) return inFlightSilentRefresh;

  inFlightSilentRefresh = (async () => {
    markDriveSessionExpired(true);
    const clientId = getStoredGoogleClientId();
    if (!clientId || !navigator.onLine) {
      throw new DriveAuthExpiredError();
    }
    try {
      const refreshed = await requestGoogleDriveAccessToken(clientId, '');
      setSessionDriveToken(refreshed.access_token, refreshed.expires_in);
      return refreshed.access_token;
    } catch {
      markDriveSessionExpired(true);
      throw new DriveAuthExpiredError();
    }
  })();

  try {
    return await inFlightSilentRefresh;
  } finally {
    inFlightSilentRefresh = null;
  }
}

const req = async (
  t: string,
  url: string,
  init: RequestInit = {},
  hasRetried401 = false
): Promise<Response> => {
  const activeToken = hasRetried401 ? t : await ensureValidDriveToken(t, false);
  const r = await fetch(url, {
    ...init,
    headers: { Authorization: `Bearer ${activeToken}`, ...(init.headers as Record<string, string>) }
  });

  if (r.status === 401) {
    if (!hasRetried401) {
      // Clear expired token & attempt ONE silent GIS refresh before retrying
      const freshToken = await ensureValidDriveToken(undefined, true);
      return req(freshToken, url, init, true);
    }
    markDriveSessionExpired(true);
    throw new DriveAuthExpiredError();
  }

  if (!r.ok) {
    let detail = '';
    try {
      const errJson = await r.json();
      detail = errJson?.error?.message ? `: ${errJson.error.message}` : '';
    } catch {
      // ignore
    }
    throw new Error(`Drive API ${r.status}${detail}`);
  }
  return r;
};

const tm = (x: string | number): number => (typeof x === 'number' ? x : Date.parse(x)) || 0;

/**
 * Chuẩn hóa giá trị JSON (sắp xếp thứ tự key đệ quy, tự parse chuỗi JSON mảng/object như `changes_json`)
 * để bỏ qua các khác biệt vô nghĩa do thứ tự key JSON khác nhau khi so sánh xung đột.
 */
export function canonicalJsonValue(val: unknown): unknown {
  if (typeof val === 'string') {
    const trimmed = val.trim();
    if (
      (trimmed.startsWith('{') && trimmed.endsWith('}')) ||
      (trimmed.startsWith('[') && trimmed.endsWith(']'))
    ) {
      try {
        return canonicalJsonValue(JSON.parse(trimmed));
      } catch {
        return val;
      }
    }
    return val;
  }
  if (Array.isArray(val)) {
    return val.map((item) => canonicalJsonValue(item));
  }
  if (val && typeof val === 'object') {
    const sorted: Record<string, unknown> = {};
    for (const k of Object.keys(val as Record<string, unknown>).sort()) {
      const v = (val as Record<string, unknown>)[k];
      if (v !== undefined) sorted[k] = canonicalJsonValue(v);
    }
    return sorted;
  }
  return val;
}

const eq = (a: unknown, b: unknown): boolean =>
  JSON.stringify(canonicalJsonValue(a)) === JSON.stringify(canonicalJsonValue(b));

const diff = (a: SyncRecord, b: SyncRecord): string[] =>
  [...new Set([...Object.keys(a), ...Object.keys(b)])].filter((k) => !SKIP.has(k) && !eq(a[k], b[k]));

/**
 * So sánh 2 bản ghi theo ngữ nghĩa nghiệp vụ (Semantic Diff):
 * bỏ qua thứ tự key JSON và toàn bộ trường metadata kỹ thuật trong SKIP
 * (created_at, updated_at, version, sync_status, device_id, sync_version...).
 */
export const semanticRecordEq = (a: SyncRecord, b: SyncRecord): boolean => diff(a, b).length === 0;

/**
 * Các bảng chứa dữ liệu nghiệp vụ do người dùng nhập/sửa (không phải dữ liệu seed mặc định).
 */
const USER_DATA_TABLES = [
  'facilities',
  'facility_owner_history',
  'facility_code_history',
  'species',
  'facility_species',
  'inventory',
  'transactions',
  'violations',
  'documents',
  'custom_species_overrides'
] as const;

/**
 * Xác định thiết bị đang ở trạng thái máy mới hoàn toàn (Fresh Device):
 * - Chưa có baseline đồng bộ trước đó (`base` rỗng và `lastSyncedAt` rỗng)
 * - Chưa có bất kỳ bản ghi nghiệp vụ nào do người dùng nhập (0 cơ sở nuôi, 0 tồn kho, 0 giao dịch, 0 loài nuôi...)
 * - Chưa tùy chỉnh branding (tên app / logo).
 */
export function isFreshDeviceForHydration(
  localData: Record<string, SyncRecord[]>,
  base: Record<string, number>,
  lastSyncedAt?: string
): boolean {
  if (Object.keys(base || {}).length > 0) return false;
  if (String(lastSyncedAt || '').trim()) return false;

  for (const t of USER_DATA_TABLES) {
    const activeCount = (localData[t] || []).filter((r) => !r.is_deleted).length;
    if (activeCount > 0) return false;
  }

  const brandingRec = (localData.app_settings || []).find((r) => r.id === 'branding');
  if (brandingRec && isCustomizedBranding(brandingRec as any)) return false;

  return true;
}

/**
 * Nạp sạch toàn bộ dữ liệu từ cloudCombined cho thiết bị mới (0 xung đột).
 */
export function hydrateMergedFromCloudCombined(
  cloudCombined: Record<string, Map<string, { rec: SyncRecord; deviceName: string; deviceType: DeviceType }>>
): {
  merged: Record<string, SyncRecord[]>;
  conflicts: ConflictItem[];
  conflictKeys: Set<string>;
} {
  const merged: Record<string, SyncRecord[]> = {};
  for (const [table, map] of Object.entries(cloudCombined)) {
    merged[table] = [...map.values()].map((entry) => entry.rec);
  }
  return {
    merged,
    conflicts: [],
    conflictKeys: new Set<string>()
  };
}

const suggest = (l: SyncRecord, c: SyncRecord): ConflictItem['suggestedAction'] => {
  if (l.is_deleted !== c.is_deleted) return 'manual';
  const a = tm(l.updated_at);
  const b = tm(c.updated_at);
  return a === b ? 'manual' : a > b ? 'keep_local' : 'keep_cloud';
};

const baseKey = (fileId: string): string => `sync_base:${fileId}`;
const loadBase = (fileId: string): Record<string, number> => {
  try {
    return JSON.parse(localStorage.getItem(baseKey(fileId)) ?? '{}');
  } catch {
    return {};
  }
};

// ============================================================================
// 1. Vietnamese-safe Windows & Google Drive Folder Naming Rules (Requirement #3)
// ============================================================================

/**
 * Keeps Vietnamese diacritics intact, replaces Windows-forbidden chars (\ / : * ? " < > |)
 * with "-", collapses duplicate spaces, and removes trailing dots/spaces.
 */
export function sanitizeFolderName(text: string, maxLen = 80): string {
  const clean = String(text || '')
    .replace(/[\\/:*?"<>|]+/g, '-')
    .replace(/\s+/g, ' ')
    .replace(/-{2,}/g, '-')
    .trim()
    .replace(/[. ]+$/g, '');
  if (!clean) return 'Khong_Ten';
  return clean.length > maxLen ? clean.slice(0, maxLen).trim().replace(/[. -]+$/g, '') : clean;
}

export function buildFacilityFolderName(
  facilityName: string,
  ownerName: string,
  speciesVnNames: string[] = []
): string {
  const baseName = (facilityName || '').trim() || (ownerName || '').trim() || 'Cơ sở chưa đặt tên';
  // Deduplicate & sort strictly by Vietnamese alphabetical order so the same species set ALWAYS
  // generates the exact same folder name on both Google Drive and Windows hard drive!
  const uniqueSp = [...new Set(speciesVnNames.map((s) => s.trim()).filter(Boolean))].sort((a, b) =>
    a.localeCompare(b, 'vi')
  );
  let suffix = '';
  if (uniqueSp.length === 1) {
    suffix = ` - ${uniqueSp[0]}`;
  } else if (uniqueSp.length === 2) {
    suffix = ` - ${uniqueSp[0]}, ${uniqueSp[1]}`;
  } else if (uniqueSp.length > 2) {
    suffix = ` - ${uniqueSp[0]}, ${uniqueSp[1]} (+${uniqueSp.length - 2} loài)`;
  }
  return sanitizeFolderName(`${baseName}${suffix}`, 60);
}

/**
 * Single centralized canonical mapping from attachment_key / doc_type to folder name.
 * Prevents duplicate look-alike folders (e.g. "CCCD" vs "CCCD Chủ sở hữu").
 */
export const DOC_TYPE_FOLDER_MAP: Record<string, string> = {
  owner_cccd: 'CCCD Chủ sở hữu',
  owner_cccd_doc: 'CCCD Chủ sở hữu',
  manager_cccd: 'CCCD Người quản lý',
  manager_cccd_doc: 'CCCD Người quản lý',
  dkkd: 'Giấy ĐKKD',
  business_reg: 'Giấy ĐKKD',
  business_reg_doc: 'Giấy ĐKKD',
  mst: 'Mã số thuế',
  tax_code: 'Mã số thuế',
  tax_code_doc: 'Mã số thuế',
  farming_code: 'Mã số nuôi trồng',
  facility_code: 'Mã số nuôi trồng',
  breeding_code_doc: 'Mã số nuôi trồng',
  cites_code: 'Mã CITES BTĐDSH',
  cites_code_doc: 'Mã CITES BTĐDSH',
  cites_secretariat_doc: 'Mã số Ban Thư ký CITES',
  violation_decision: 'Quyết định xử phạt',
  violation: 'Quyết định xử phạt',
  cites_permit: 'Giấy phép CITES',
  cites: 'Giấy phép CITES',
  transaction_doc: 'Bảng kê giao dịch',
  transaction: 'Bảng kê giao dịch',
  facility_photos: 'Hình ảnh cơ sở',
  photo: 'Hình ảnh cơ sở'
};

export function buildDocCategoryFolderName(keyOrCategory: string): string {
  const raw = (keyOrCategory || '').trim();
  const low = raw.toLowerCase();
  if (DOC_TYPE_FOLDER_MAP[low]) return DOC_TYPE_FOLDER_MAP[low];

  if (low.startsWith('manager_cccd') || (low.includes('người quản lý') && low.includes('cccd'))) {
    return DOC_TYPE_FOLDER_MAP.manager_cccd;
  }
  if (low.startsWith('owner_cccd') || low.includes('cccd')) return DOC_TYPE_FOLDER_MAP.owner_cccd;
  if (low.startsWith('business_reg') || low.includes('đkkd') || low.includes('dkkd') || low.includes('kinh doanh')) {
    return DOC_TYPE_FOLDER_MAP.dkkd;
  }
  if (
    low.startsWith('tax_code') ||
    low.includes('thuế') ||
    low.includes('mã số doanh nghiệp') ||
    low === 'mst' ||
    low === 'msdn'
  ) {
    return DOC_TYPE_FOLDER_MAP.mst;
  }
  if (
    low.startsWith('breeding_code') ||
    low.startsWith('code_hist_') ||
    low.includes('nuôi trồng') ||
    low.includes('mã cơ sở')
  ) {
    return DOC_TYPE_FOLDER_MAP.farming_code;
  }
  if (low.startsWith('cites_code') || low.includes('btđdsh') || low.includes('mã cites')) {
    return DOC_TYPE_FOLDER_MAP.cites_code;
  }
  if (low.startsWith('vio_') || low.startsWith('violation') || low.includes('xử phạt') || low.includes('vi phạm')) {
    return DOC_TYPE_FOLDER_MAP.violation_decision;
  }
  if (low.includes('giấy phép cites') || low === 'cites') return DOC_TYPE_FOLDER_MAP.cites_permit;
  if (low.includes('bảng kê') || low.includes('giao dịch') || low.includes('chứng từ')) {
    return DOC_TYPE_FOLDER_MAP.transaction_doc;
  }
  if (low.includes('hình ảnh') || low.includes('ảnh cơ sở')) return DOC_TYPE_FOLDER_MAP.facility_photos;

  return sanitizeFolderName(raw || 'Tài liệu khác', 50);
}

export function buildDocItemFolderName(
  docNumber?: string,
  fallbackLabel?: string,
  issueDate?: string
): string {
  if (docNumber && docNumber.trim()) return sanitizeFolderName(docNumber.trim(), 50);
  if (fallbackLabel && fallbackLabel.trim()) return sanitizeFolderName(fallbackLabel.trim(), 50);
  if (issueDate && issueDate.trim()) {
    const vnDate = formatDateVN(issueDate).replace(/\//g, '-');
    if (vnDate) return sanitizeFolderName(vnDate, 30);
  }
  return 'Tài liệu chung';
}

export function buildFolderMetaForAttachment(params: {
  managementUnit?: string;
  facilityName?: string;
  ownerName?: string;
  speciesNames?: string[];
  docCategory: string;
  docNumber?: string;
  fallbackLabel?: string;
  issueDate?: string;
}): PendingUploadFolderMeta {
  return {
    management_unit: sanitizeFolderName(params.managementUnit?.trim() || 'Chưa phân đơn vị', 60),
    facility_folder: buildFacilityFolderName(
      params.facilityName || '',
      params.ownerName || '',
      params.speciesNames || []
    ),
    doc_category_folder: buildDocCategoryFolderName(params.docCategory),
    doc_item_folder: buildDocItemFolderName(params.docNumber, params.fallbackLabel, params.issueDate)
  };
}

export function buildLocalRelPath(meta: PendingUploadFolderMeta, fileName: string): string {
  const safeFile = sanitizeFolderName(fileName || 'tep_dinh_kem.jpg', 90);
  return [
    'QL_DVHD',
    'HoSo',
    meta.management_unit,
    meta.facility_folder,
    meta.doc_category_folder,
    meta.doc_item_folder,
    safeFile
  ].join('/');
}

export function buildFacilityLocalRelPath(
  managementUnit: string,
  facilityName: string,
  ownerName: string,
  speciesNames: string[] = []
): string {
  return [
    'QL_DVHD',
    'HoSo',
    sanitizeFolderName(managementUnit?.trim() || 'Chưa phân đơn vị', 60),
    buildFacilityFolderName(facilityName, ownerName, speciesNames)
  ].join('/');
}

// ============================================================================
// 2. Stream 1 Payload Sanitizer (Strips ALL large base64 preview_data_url!)
// ============================================================================

export function stripLargeBase64ForSync(
  localData: Record<string, SyncRecord[]>
): Record<string, SyncRecord[]> {
  const cleaned: Record<string, SyncRecord[]> = {};
  for (const [table, recs] of Object.entries(localData)) {
    cleaned[table] = (recs || []).map((rec) => {
      if (table === 'facilities' && rec.attachments && typeof rec.attachments === 'object') {
        const nextAtt: Record<string, any> = {};
        for (const [k, att] of Object.entries(rec.attachments)) {
          if (!att || typeof att !== 'object') continue;
          const copy = { ...(att as any) };
          delete copy.preview_data_url;
          if (typeof copy.thumbnail_data_url === 'string' && copy.thumbnail_data_url.length > 22000) {
            delete copy.thumbnail_data_url;
          }
          nextAtt[k] = copy;
        }
        return { ...rec, attachments: nextAtt };
      }
      if (table === 'documents') {
        const copy = { ...rec };
        delete copy.preview_data_url;
        if (typeof copy.thumbnail_data_url === 'string' && copy.thumbnail_data_url.length > 22000) {
          delete copy.thumbnail_data_url;
        }
        return copy;
      }
      if (table === 'transactions' && rec.attachment && typeof rec.attachment === 'object') {
        const attCopy = { ...rec.attachment };
        delete attCopy.preview_data_url;
        if (typeof attCopy.thumbnail_data_url === 'string' && attCopy.thumbnail_data_url.length > 22000) {
          delete attCopy.thumbnail_data_url;
        }
        return { ...rec, attachment: attCopy };
      }
      return rec;
    });
  }
  return cleaned;
}

// ============================================================================
// 3. Google Drive API v3 Folder Tree & Binary Multipart Upload/Download
// ============================================================================

const escapeDriveQuery = (s: string) => s.replace(/\\/g, '\\\\').replace(/'/g, "\\'");

/**
 * Concurrency lock keyed by `${parentId || 'root'}::${normalizedName}` so parallel calls
 * NEVER create duplicate folders with the same name on Google Drive.
 */
const inFlightFolderLocks = new Map<string, Promise<{ id: string; url: string }>>();

export async function findOrCreateFolder(
  accessToken: string,
  parentId: string | undefined,
  folderName: string
): Promise<{ id: string; url: string }> {
  const cleanName = sanitizeFolderName(folderName, 80);
  const lockKey = `${parentId || 'root'}::${cleanName.toLowerCase()}`;
  const existingPromise = inFlightFolderLocks.get(lockKey);
  if (existingPromise) return existingPromise;

  const task = (async () => {
    const parentRef = parentId ? `'${escapeDriveQuery(parentId)}'` : `'root'`;
    const q = encodeURIComponent(
      `name = '${escapeDriveQuery(cleanName)}' and ${parentRef} in parents and mimeType = 'application/vnd.google-apps.folder' and trashed = false`
    );
    const listRes = await (
      await req(accessToken, `${API_LIST}?q=${q}&fields=files(id,name,webViewLink)&pageSize=5`)
    ).json();

    if (Array.isArray(listRes.files) && listRes.files.length > 0) {
      const f = listRes.files[0];
      return {
        id: f.id,
        url: f.webViewLink || `https://drive.google.com/drive/folders/${f.id}`
      };
    }

    const body: Record<string, any> = {
      name: cleanName,
      mimeType: 'application/vnd.google-apps.folder'
    };
    if (parentId) body.parents = [parentId];

    const created = await (
      await req(accessToken, `${API_LIST}?fields=id,webViewLink`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(body)
      })
    ).json();

    return {
      id: created.id,
      url: created.webViewLink || `https://drive.google.com/drive/folders/${created.id}`
    };
  })();

  inFlightFolderLocks.set(lockKey, task);
  try {
    return await task;
  } finally {
    inFlightFolderLocks.delete(lockKey);
  }
}

export async function ensureDriveFolder(
  accessToken: string,
  folderName: string,
  parentId?: string
): Promise<{ id: string; url: string }> {
  return findOrCreateFolder(accessToken, parentId, folderName);
}

/**
 * Ensures the canonical QL_DVHD/ -> { DongBo/, HoSo/ } structure on Google Drive.
 * Accepts either a pre-configured DongBo folder ID or empty string (auto-creates under My Drive/QL_DVHD).
 */
export async function ensureQlDvhdTree(
  accessToken: string,
  configuredFolderId?: string
): Promise<{
  rootFolderId: string;
  dongBoFolderId: string;
  hoSoFolderId: string;
}> {
  if (configuredFolderId && configuredFolderId.trim()) {
    const id = configuredFolderId.trim();
    try {
      const meta = await (await req(accessToken, `${API}${id}?fields=id,name,parents`)).json();
      const nameLow = String(meta.name || '').toLowerCase();
      if (nameLow === 'dongbo') {
        const parentId = Array.isArray(meta.parents) && meta.parents[0] ? meta.parents[0] : undefined;
        const hoSo = await ensureDriveFolder(accessToken, 'HoSo', parentId);
        return { rootFolderId: parentId || id, dongBoFolderId: id, hoSoFolderId: hoSo.id };
      }
      // Treated as QL_DVHD root folder
      const [dongBo, hoSo] = await Promise.all([
        ensureDriveFolder(accessToken, 'DongBo', id),
        ensureDriveFolder(accessToken, 'HoSo', id)
      ]);
      return { rootFolderId: id, dongBoFolderId: dongBo.id, hoSoFolderId: hoSo.id };
    } catch {
      // Fallback to auto-creating QL_DVHD in root
    }
  }

  const root = await ensureDriveFolder(accessToken, 'QL_DVHD');
  const [dongBo, hoSo] = await Promise.all([
    ensureDriveFolder(accessToken, 'DongBo', root.id),
    ensureDriveFolder(accessToken, 'HoSo', root.id)
  ]);
  return { rootFolderId: root.id, dongBoFolderId: dongBo.id, hoSoFolderId: hoSo.id };
}

/**
 * Creates/returns: QL_DVHD/HoSo/<DonViQuanLy>/<TenCoSo_va_LoaiNuoi>/<TenLoaiGiayTo>/<SoGiayTo_hoac_ThongtinGiayTo>/
 */
export async function ensureDocumentBranchOnDrive(
  accessToken: string,
  hoSoFolderId: string,
  meta: PendingUploadFolderMeta,
  existingFacilityFolderId?: string
): Promise<{
  unitFolderId: string;
  facilityFolderId: string;
  facilityFolderUrl: string;
  categoryFolderId: string;
  leafFolderId: string;
  leafFolderUrl: string;
}> {
  const unitFolder = await ensureDriveFolder(accessToken, meta.management_unit, hoSoFolderId);
  let facilityFolder = existingFacilityFolderId
    ? {
        id: existingFacilityFolderId,
        url: `https://drive.google.com/drive/folders/${existingFacilityFolderId}`
      }
    : await ensureDriveFolder(accessToken, meta.facility_folder, unitFolder.id);

  // Verify existingFacilityFolderId still exists
  if (existingFacilityFolderId) {
    try {
      const check = await (await req(accessToken, `${API}${existingFacilityFolderId}?fields=id,trashed,webViewLink`)).json();
      if (check.trashed) {
        facilityFolder = await ensureDriveFolder(accessToken, meta.facility_folder, unitFolder.id);
      } else if (check.webViewLink) {
        facilityFolder.url = check.webViewLink;
      }
    } catch {
      facilityFolder = await ensureDriveFolder(accessToken, meta.facility_folder, unitFolder.id);
    }
  }

  const categoryFolder = await ensureDriveFolder(accessToken, meta.doc_category_folder, facilityFolder.id);
  const leafFolder = await ensureDriveFolder(accessToken, meta.doc_item_folder, categoryFolder.id);

  return {
    unitFolderId: unitFolder.id,
    facilityFolderId: facilityFolder.id,
    facilityFolderUrl: facilityFolder.url,
    categoryFolderId: categoryFolder.id,
    leafFolderId: leafFolder.id,
    leafFolderUrl: leafFolder.url
  };
}

/**
 * Moves a facility's Drive folder INTACT into a new <DonViQuanLy> parent and/or renames it.
 * - Fetches exact current parents via GET /drive/v3/files/{id}?fields=id,name,parents,trashed
 * - Uses PATCH addParents & removeParents so NO duplicate folder is left in the old unit and NO files are lost
 * - If a duplicate folder with the exact same name already exists in the target unit, merges all children
 *   into that folder and trashes the redundant folder so each facility has STRICTLY 1 folder.
 */
export async function moveOrRenameFacilityFolderOnDrive(
  accessToken: string,
  hoSoFolderId: string,
  facilityFolderId: string,
  newUnitName: string,
  newFacilityFolderName: string
): Promise<{ id: string; url: string; unitFolderId: string }> {
  const cleanNewName = sanitizeFolderName(newFacilityFolderName, 60);
  const targetUnitFolder = await findOrCreateFolder(
    accessToken,
    hoSoFolderId,
    newUnitName || 'Chưa phân đơn vị'
  );

  // 1. Fetch exact current parents & trashed status of facilityFolderId
  const curMeta = await (
    await req(accessToken, `${API}${facilityFolderId}?fields=id,name,parents,trashed,webViewLink`)
  ).json();

  if (curMeta.trashed) {
    const recreated = await findOrCreateFolder(accessToken, targetUnitFolder.id, cleanNewName);
    return { id: recreated.id, url: recreated.url, unitFolderId: targetUnitFolder.id };
  }

  // 2. Check if another folder with the same name already exists in targetUnitFolder (edge case)
  const dupQ = encodeURIComponent(
    `name = '${escapeDriveQuery(cleanNewName)}' and '${escapeDriveQuery(targetUnitFolder.id)}' in parents and mimeType = 'application/vnd.google-apps.folder' and trashed = false`
  );
  const dupRes = await (
    await req(accessToken, `${API_LIST}?q=${dupQ}&fields=files(id,name,webViewLink)&pageSize=5`)
  ).json();
  const collision = (dupRes.files || []).find((f: any) => f.id !== facilityFolderId);

  if (collision) {
    // Merge all children from old facilityFolderId into collision folder, then trash old folder
    const childQ = encodeURIComponent(`'${escapeDriveQuery(facilityFolderId)}' in parents and trashed = false`);
    const childrenRes = await (
      await req(accessToken, `${API_LIST}?q=${childQ}&fields=files(id,name,parents)&pageSize=200`)
    ).json();
    for (const child of childrenRes.files || []) {
      const childParents: string[] = Array.isArray(child.parents) ? child.parents : [facilityFolderId];
      const qsChild = new URLSearchParams({
        addParents: collision.id,
        removeParents: childParents.join(',')
      });
      await req(accessToken, `${API}${child.id}?${qsChild.toString()}`, {
        method: 'PATCH',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({})
      });
    }
    // Trash redundant source folder
    await req(accessToken, `${API}${facilityFolderId}`, {
      method: 'PATCH',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ trashed: true })
    });
    return {
      id: collision.id,
      url: collision.webViewLink || `https://drive.google.com/drive/folders/${collision.id}`,
      unitFolderId: targetUnitFolder.id
    };
  }

  // 3. Normal intact move/rename via PATCH addParents & removeParents
  const currentParents: string[] = Array.isArray(curMeta.parents) ? curMeta.parents : [];
  const removeParents = currentParents.filter((p) => p !== targetUnitFolder.id).join(',');
  const addParents = currentParents.includes(targetUnitFolder.id) ? '' : targetUnitFolder.id;

  const qs = new URLSearchParams({ fields: 'id,webViewLink' });
  if (addParents) qs.set('addParents', addParents);
  if (removeParents) qs.set('removeParents', removeParents);

  const updated = await (
    await req(accessToken, `${API}${facilityFolderId}?${qs.toString()}`, {
      method: 'PATCH',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ name: cleanNewName })
    })
  ).json();

  return {
    id: updated.id || facilityFolderId,
    url: updated.webViewLink || curMeta.webViewLink || `https://drive.google.com/drive/folders/${facilityFolderId}`,
    unitFolderId: targetUnitFolder.id
  };
}

/**
 * Multipart binary upload to Google Drive API v3 (Stream 2: compressed JPEG / PDF).
 */
export async function uploadBinaryToDrive(
  accessToken: string,
  parentFolderId: string,
  fileName: string,
  blob: Blob,
  mimeType?: string
): Promise<{
  drive_file_id: string;
  drive_url: string;
  file_size: number;
  modified_time: string;
}> {
  const cleanName = sanitizeFolderName(fileName || 'file.jpg', 90);
  const type = mimeType || blob.type || 'application/octet-stream';
  const boundary = `wf_multipart_${Date.now()}_${Math.random().toString(36).slice(2)}`;
  const metadata = JSON.stringify({
    name: cleanName,
    parents: [parentFolderId]
  });

  const body = new Blob(
    [
      `--${boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n${metadata}\r\n`,
      `--${boundary}\r\nContent-Type: ${type}\r\n\r\n`,
      blob,
      `\r\n--${boundary}--`
    ],
    { type: `multipart/related; boundary=${boundary}` }
  );

  const res = await (
    await req(
      accessToken,
      `${UP_CREATE}?uploadType=multipart&fields=id,name,size,modifiedTime,webViewLink`,
      {
        method: 'POST',
        headers: { 'Content-Type': `multipart/related; boundary=${boundary}` },
        body
      }
    )
  ).json();

  return {
    drive_file_id: res.id,
    drive_url: res.webViewLink || `https://drive.google.com/file/d/${res.id}/view`,
    file_size: Number(res.size || blob.size || 0),
    modified_time: res.modifiedTime || new Date().toISOString()
  };
}

export async function downloadBinaryFromDrive(accessToken: string, driveFileId: string): Promise<Blob> {
  const res = await req(accessToken, `${API}${driveFileId}?alt=media`);
  return res.blob();
}

/**
 * Moves a Google Drive file or folder to Google Drive Trash (`trashed: true`).
 */
export async function trashDriveFileOrFolder(accessToken: string, fileOrFolderId: string): Promise<void> {
  if (!fileOrFolderId || fileOrFolderId.startsWith('pending:')) return;
  await req(accessToken, `${API}${fileOrFolderId}`, {
    method: 'PATCH',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ trashed: true })
  });
}

/**
 * Safely renames and/or moves an existing document leaf folder on Google Drive in-place
 * (preventing duplicate parallel folders when doc_number, doc_category, or CCCD number is edited).
 */
export async function renameOrMoveDocumentLeafFolderOnDrive(
  accessToken: string,
  hoSoFolderId: string,
  leafFolderId: string,
  newMeta: PendingUploadFolderMeta,
  existingFacilityFolderId?: string
): Promise<{
  unitFolderId: string;
  facilityFolderId: string;
  facilityFolderUrl: string;
  leafFolderId: string;
  leafFolderUrl: string;
}> {
  const unitFolder = await findOrCreateFolder(accessToken, hoSoFolderId, newMeta.management_unit);
  const unitFolderId = unitFolder.id;
  let facilityFolderId = existingFacilityFolderId || '';
  if (facilityFolderId) {
    try {
      const checkRes = await req(accessToken, `${API}${encodeURIComponent(facilityFolderId)}?fields=id,trashed`);
      const check = await checkRes.json();
      if (!check?.id || check.trashed) facilityFolderId = '';
    } catch {
      facilityFolderId = '';
    }
  }
  if (!facilityFolderId) {
    const facFolder = await findOrCreateFolder(accessToken, unitFolderId, newMeta.facility_folder);
    facilityFolderId = facFolder.id;
  }
  const normalizedCategory = buildDocCategoryFolderName(newMeta.doc_category_folder);
  const targetCategoryFolder = await findOrCreateFolder(accessToken, facilityFolderId, normalizedCategory);
  const targetCategoryFolderId = targetCategoryFolder.id;
  const newLeafName = sanitizeFolderName(newMeta.doc_item_folder, 60);

  if (leafFolderId) {
    try {
      const leafRes = await req(
        accessToken,
        `${API}${encodeURIComponent(leafFolderId)}?fields=id,name,parents,trashed`
      );
      const leafInfo = await leafRes.json();
      if (leafInfo?.id && !leafInfo.trashed) {
        const prevParents: string[] = Array.isArray(leafInfo.parents) ? leafInfo.parents : [];
        const needMoveParent = !prevParents.includes(targetCategoryFolderId);
        const needRename = leafInfo.name !== newLeafName;

        if (needMoveParent || needRename) {
          const qs = new URLSearchParams();
          if (needMoveParent) {
            qs.set('addParents', targetCategoryFolderId);
            if (prevParents.length > 0) qs.set('removeParents', prevParents.join(','));
          }
          const url = `${API}${encodeURIComponent(leafFolderId)}${qs.toString() ? `?${qs.toString()}` : ''}`;
          await req(accessToken, url, {
            method: 'PATCH',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ name: newLeafName })
          });
        }
        return {
          unitFolderId,
          facilityFolderId,
          facilityFolderUrl: `https://drive.google.com/drive/folders/${facilityFolderId}`,
          leafFolderId,
          leafFolderUrl: `https://drive.google.com/drive/folders/${leafFolderId}`
        };
      }
    } catch {
      // Fall through if leaf folder no longer exists
    }
  }

  const ensuredLeaf = await findOrCreateFolder(accessToken, targetCategoryFolderId, newLeafName);
  return {
    unitFolderId,
    facilityFolderId,
    facilityFolderUrl: `https://drive.google.com/drive/folders/${facilityFolderId}`,
    leafFolderId: ensuredLeaf.id,
    leafFolderUrl: ensuredLeaf.url
  };
}

// ============================================================================
// 4. Conflict Resolution & Multi-Device Sync (DongBo_<TenThietBi>_<devId>.json)
// ============================================================================

export function resolveConflict(
  c: ConflictItem,
  action: ConflictItem['suggestedAction'],
  manual?: Partial<SyncRecord>
): SyncRecord {
  const src = action === 'keep_cloud' ? c.cloud : c.local;
  return {
    ...src,
    ...(action === 'manual' ? manual : {}),
    id: c.id,
    version: Math.max(c.local.version, c.cloud.version) + 1,
    updated_at: new Date().toISOString(),
    resolved_against: c.cloud.version
  };
}

function parseDeviceInfoFromFileName(fileName: string, fileId: string, modifiedTime: string): PeerDeviceInfo {
  const clean = fileName.replace(/\.json$/i, '');
  const parts = clean.split('_');
  if (parts.length >= 3 && parts[0] === 'DongBo') {
    const shortDevId = parts[parts.length - 1];
    const device_name = parts.slice(1, -1).join('_');
    return {
      devId: `DEV-${shortDevId}`,
      shortDevId,
      device_name,
      device_type: device_name.toLowerCase().includes('dienthoai')
        ? 'Điện thoại'
        : device_name.toLowerCase().includes('bang') || device_name.toLowerCase().includes('tablet')
          ? 'Máy tính bảng'
          : 'Máy tính Windows',
      file_id: fileId,
      file_name: fileName,
      synced_at: modifiedTime
    };
  }
  const legacyId = parts.slice(1).join('_') || fileId.slice(0, 6);
  return {
    devId: legacyId,
    shortDevId: getShortDeviceId(legacyId),
    device_name: legacyId,
    device_type: 'Máy tính Windows',
    file_id: fileId,
    file_name: fileName,
    synced_at: modifiedTime
  };
}

/**
 * So sánh bản ghi giữa các peer theo thứ tự ưu tiên nghiêm ngặt:
 * 0) Riêng bản ghi `branding`: bản đã tùy chỉnh (`is_customized: true`) LUÔN thắng bản mặc định.
 * 1) So `version` trước (version cao hơn LUÔN thắng, bất kể đồng hồ lệch).
 * 2) Chỉ so `updated_at` khi `version` bằng nhau.
 */
export function shouldPeerRecordWin(candidate: SyncRecord, current: SyncRecord): boolean {
  if (candidate?.id === 'branding' || current?.id === 'branding') {
    const cCustom = isCustomizedBranding(candidate as any);
    const pCustom = isCustomizedBranding(current as any);
    if (cCustom !== pCustom) return cCustom;
  }
  const cVer = Number(candidate?.version || 0);
  const pVer = Number(current?.version || 0);
  if (cVer !== pVer) return cVer > pVer;
  return tm(candidate?.updated_at) > tm(current?.updated_at);
}

/**
 * Adapter đọc tương thích ngược cho `DongBo_*.json` và file backup cũ chưa có `__schema_version`.
 */
export function parseSyncPayload(raw: unknown): {
  schemaVersion: number;
  deviceMeta?: Record<string, any>;
  tables: Record<string, SyncRecord[]>;
} {
  let obj: any = raw;
  if (typeof raw === 'string') {
    const trimmed = raw.trim();
    if (!trimmed) return { schemaVersion: 1, tables: {} };
    obj = JSON.parse(trimmed);
  }
  if (!obj || typeof obj !== 'object') {
    return { schemaVersion: 1, tables: {} };
  }

  const schemaVersion = Number(obj.__schema_version) || 1;
  const deviceMeta =
    obj.__device_meta && typeof obj.__device_meta === 'object' ? obj.__device_meta : undefined;

  // Hỗ trợ cả định dạng phẳng ({ facilities: [...] }) lẫn định dạng backup lồng ({ tables: { facilities: [...] } })
  const sourceTables: Record<string, unknown> =
    obj.tables && typeof obj.tables === 'object' && !Array.isArray(obj.tables) ? obj.tables : obj;

  const tables: Record<string, SyncRecord[]> = {};
  for (const [table, recs] of Object.entries(sourceTables)) {
    if (table.startsWith('__') || !Array.isArray(recs)) continue;
    tables[table] = recs
      .filter((r: any) => r && typeof r === 'object' && typeof r.id === 'string' && r.id.trim() !== '')
      .map((r: any) => {
        const isDefaultBranding = r.id === 'branding' && !isCustomizedBranding(r);
        const isDeprecatedTpl = table === 'report_templates' && isDeprecatedSeedReportTemplate(r);
        return {
          ...r,
          version: isDefaultBranding
            ? 0
            : isDeprecatedTpl
              ? Math.max(10, Number(r.version) || 1)
              : (Number(r.version) || 1),
          is_deleted: isDeprecatedTpl ? true : Boolean(r.is_deleted),
          updated_at: isDefaultBranding ? DEFAULT_APP_EPOCH : (r.updated_at || new Date(0).toISOString())
        };
      });
  }

  // Tương thích cả payload mới có `app_branding` ở cấp gốc lẫn file cũ chỉ có `app_settings`
  if (obj.app_branding && typeof obj.app_branding === 'object') {
    const ab = obj.app_branding;
    const isCustom = isCustomizedBranding(ab);
    const brandingRec: SyncRecord = {
      id: 'branding',
      key: 'branding',
      app_name: String(ab.app_name || '').trim() || DEFAULT_APP_NAME,
      app_subtitle: String(ab.app_subtitle || '').trim() || DEFAULT_APP_SUBTITLE,
      logo_base64: ab.app_logo_data_url ?? ab.logo_base64 ?? null,
      is_customized: isCustom,
      version: isCustom ? Math.max(1, Number(ab.version || 1)) : 0,
      updated_at: isCustom ? String(ab.updated_at || new Date().toISOString()) : DEFAULT_APP_EPOCH,
      created_at: isCustom ? String(ab.updated_at || new Date().toISOString()) : DEFAULT_APP_EPOCH,
      is_deleted: false
    };
    tables.app_settings = tables.app_settings || [];
    const idx = tables.app_settings.findIndex((x) => x.id === 'branding');
    if (idx < 0) {
      tables.app_settings.push(brandingRec);
    } else if (shouldPeerRecordWin(brandingRec, tables.app_settings[idx])) {
      tables.app_settings[idx] = brandingRec;
    }
  }

  return { schemaVersion, deviceMeta, tables };
}

/**
 * Gộp 1 bảng giữa dữ liệu local và cloudCombined:
 * - Khi có xung đột thực sự (`lc && cc` và khác trường): GIỮ NGUYÊN bản local trong `out`
 *   (tuyệt đối không tạm ghi đè bản cloud làm mất sửa đổi cục bộ khi đóng app).
 */
export function mergeTableRecords(
  table: string,
  localRecords: SyncRecord[],
  cloudMap: Map<string, { rec: SyncRecord; deviceName: string; deviceType: DeviceType }>,
  base: Record<string, number>,
  options?: { isFreshDevice?: boolean }
): { out: SyncRecord[]; conflicts: ConflictItem[]; conflictKeys: string[] } {
  const L = new Map((localRecords ?? []).map((r) => [r.id, r]));
  const C = cloudMap ?? new Map();
  const out: SyncRecord[] = [];
  const conflicts: ConflictItem[] = [];
  const conflictKeys: string[] = [];
  const isFreshDevice = Boolean(options?.isFreshDevice);

  for (const id of new Set([...L.keys(), ...C.keys()])) {
    const l = L.get(id);
    const cEntry = C.get(id);
    const c = cEntry?.rec;
    // Chặn tuyệt đối 3 mẫu báo cáo seed cũ (BC-QUY-01, BC-6TH-CITES, BC-NAM-TH) tự hồi sinh từ Drive
    if (table === 'report_templates' && isDeprecatedSeedReportTemplate(l || c || { id })) {
      const baseRec = c || l!;
      out.push({
        ...baseRec,
        is_deleted: true,
        version: Math.max(10, Number(l?.version || 1), Number(c?.version || 1))
      });
      continue;
    }
    if (l && !c) out.push(l);
    else if (c && !l) out.push(c);
    else if (l && c) {
      // Quy tắc chống ghi đè ngược cho app_branding: bản đã tùy chỉnh LUÔN thắng bản mặc định
      if (table === 'app_settings' && id === 'branding') {
        const lCustom = isCustomizedBranding(l as any);
        const cCustom = isCustomizedBranding(c as any);
        if (lCustom !== cCustom) {
          out.push(lCustom ? l : c);
          continue;
        }
      }
      // Máy mới mở lần đầu (0 cơ sở nuôi): ưu tiên giữ bản Drive cho các bản ghi pháp lý seed mặc định (ldoc-* / lprop-*)
      // thay vì tạo xung đột giả trên created_at hoặc mảng rà soát tạm.
      if (
        isFreshDevice &&
        (table === 'legal_documents' ||
          table === 'legal_update_proposals' ||
          id.startsWith('ldoc-') ||
          id.startsWith('lprop-'))
      ) {
        out.push(c);
        continue;
      }
      if (semanticRecordEq(l, c)) {
        out.push(
          shouldPeerRecordWin(c, l)
            ? { ...c, version: Math.max(l.version || 1, c.version || 1) }
            : { ...l, version: Math.max(l.version || 1, c.version || 1) }
        );
      } else if (l.resolved_against === c.version) out.push(l);
      else {
        const b = base[`${table}:${id}`] ?? 0;
        const lc = l.version > b;
        const cc = c.version > b;
        if (lc && cc) {
          const d = diff(l, c);
          if (!d.length) {
            out.push({ ...(tm(l.updated_at) >= tm(c.updated_at) ? l : c), version: Math.max(l.version, c.version) });
          } else {
            conflicts.push({
              table,
              id,
              local: l,
              cloud: c,
              diffFields: d,
              suggestedAction: suggest(l, c),
              cloudDeviceName: cEntry?.deviceName,
              cloudDeviceType: cEntry?.deviceType
            });
            conflictKeys.push(`${table}:${id}`);
            // Giữ nguyên bản local trong out cho tới khi người dùng chủ động duyệt xung đột
            out.push(l);
          }
        } else if (lc) {
          out.push(l);
        } else if (cc) {
          out.push(c);
        } else {
          const localWins =
            (l.version || 0) > (c.version || 0) ||
            ((l.version || 0) === (c.version || 0) && tm(l.updated_at) >= tm(c.updated_at));
          out.push(localWins ? l : c);
        }
      }
    }
  }

  return { out, conflicts, conflictKeys };
}

const PENDING_CONFLICTS_META_ID = 'sync-meta-pending-conflicts';
const PENDING_CONFLICTS_META_KEY = 'pending_conflicts';

/**
 * Lưu snapshot xung đột chưa giải quyết vào IndexedDB (`sync_metadata`)
 * để khi người dùng đóng và mở lại app, các xung đột vẫn còn nguyên chờ duyệt.
 */
export async function savePendingConflictsToDb(conflicts: ConflictItem[]): Promise<void> {
  try {
    if (!db?.sync_metadata) return;
    const now = new Date().toISOString();
    const existing = await db.sync_metadata.get(PENDING_CONFLICTS_META_ID);
    await db.sync_metadata.put({
      ...createBaseMeta({
        id: PENDING_CONFLICTS_META_ID,
        created_at: existing?.created_at || now,
        updated_at: now,
        version: (existing?.version || 0) + 1,
        sync_status: 'synced'
      }),
      key: PENDING_CONFLICTS_META_KEY,
      drive_file_id: existing?.drive_file_id || '',
      drive_folder_id: existing?.drive_folder_id || '',
      last_synced_at: now,
      last_modified_time: now,
      device_name: existing?.device_name || '',
      auto_sync: existing?.auto_sync ?? true,
      pending_conflicts_json: JSON.stringify(conflicts || [])
    });
  } catch {
    // Non-fatal in non-browser/test environments
  }
}

/**
 * Đọc lại các xung đột chưa giải quyết đã lưu trong IndexedDB.
 */
export async function loadPendingConflictsFromDb(): Promise<ConflictItem[]> {
  try {
    if (!db?.sync_metadata) return [];
    const rec = await db.sync_metadata.get(PENDING_CONFLICTS_META_ID);
    if (!rec?.pending_conflicts_json) return [];
    const parsed = JSON.parse(rec.pending_conflicts_json);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
}

/**
 * Multi-device safe sync storing per-device lightweight JSON:
 * QL_DVHD/DongBo/DongBo_<TenThietBi_KhongDau>_<devIdNgan>.json
 * - Backward-compatible with legacy DongBo_<devId>.json files
 * - Auto-renames own Drive file if user renamed their device
 * - Strips ALL large base64 preview_data_url from payload
 * - Returns peerDevices[] with device_name, device_type, synced_at for UI & conflict resolution
 */
export async function syncDeviceFileWithDrive(
  accessToken: string,
  dongBoFolderId: string,
  devId: string,
  localData: Record<string, SyncRecord[]>,
  deviceMeta?: { device_name: string; device_type?: DeviceType },
  options?: {
    lastSyncedAt?: string;
    onConfirmFreshHydration?: (info: FreshDriveHydrationInfo) => Promise<boolean>;
    forceHydrateFromDrive?: boolean;
  }
): Promise<
  SyncResult & {
    deviceFileName: string;
    scannedFiles: number;
    peerDevices: PeerDeviceInfo[];
  }
> {
  const shortId = getShortDeviceId(devId);
  const deviceName = (deviceMeta?.device_name || '').trim() || getDefaultDeviceNameSuggestion();
  const deviceType: DeviceType = deviceMeta?.device_type || detectDeviceType();
  const deviceFileName = buildDeviceSyncFileName(deviceName, devId);
  const legacyOwnName = `DongBo_${devId}.json`;

  const q = encodeURIComponent(`'${dongBoFolderId}' in parents and name contains 'DongBo_' and trashed = false`);
  const listRes = await (
    await req(accessToken, `${API_LIST}?q=${q}&fields=files(id,name,modifiedTime)`)
  ).json();
  const files: Array<{ id: string; name: string; modifiedTime: string }> = listRes.files || [];

  const cloudCombined: Record<string, Map<string, { rec: SyncRecord; deviceName: string; deviceType: DeviceType }>> = {};
  const peerDevices: PeerDeviceInfo[] = [];
  let ownFileId = '';
  let ownOldFileName = '';

  for (const f of files) {
    const isOwn =
      f.name === deviceFileName ||
      f.name === legacyOwnName ||
      f.name.endsWith(`_${shortId}.json`);
    if (isOwn && !ownFileId) {
      ownFileId = f.id;
      ownOldFileName = f.name;
    }

    const fallbackPeer = parseDeviceInfoFromFileName(f.name, f.id, f.modifiedTime);
    let peerInfo: PeerDeviceInfo = { ...fallbackPeer, is_current: isOwn };

    const text = (await (await req(accessToken, `${API}${f.id}?alt=media`)).text()).trim();
    if (text) {
      try {
        const parsedPayload = parseSyncPayload(text);
        if (parsedPayload.deviceMeta) {
          peerInfo = {
            devId: parsedPayload.deviceMeta.devId || fallbackPeer.devId,
            shortDevId: parsedPayload.deviceMeta.shortDevId || fallbackPeer.shortDevId,
            device_name: parsedPayload.deviceMeta.device_name || fallbackPeer.device_name,
            device_type: parsedPayload.deviceMeta.device_type || fallbackPeer.device_type,
            file_id: f.id,
            file_name: f.name,
            synced_at: parsedPayload.deviceMeta.synced_at || f.modifiedTime,
            is_current: isOwn
          };
        }

        for (const [table, recs] of Object.entries(parsedPayload.tables)) {
          cloudCombined[table] ||= new Map();
          for (const r of recs) {
            const prev = cloudCombined[table].get(r.id);
            if (!prev || shouldPeerRecordWin(r, prev.rec)) {
              cloudCombined[table].set(r.id, {
                rec: r,
                deviceName: peerInfo.device_name,
                deviceType: peerInfo.device_type
              });
            }
          }
        }
      } catch {
        // skip malformed peer file
      }
    }
    peerDevices.push(peerInfo);
  }

  // Strip large base64 strings from local payload before comparing & uploading
  const cleanLocalData = stripLargeBase64ForSync(localData);
  const base = loadBase(`dev:${dongBoFolderId}:${shortId}`);
  const isFreshDevice = isFreshDeviceForHydration(cleanLocalData, base, options?.lastSyncedAt);
  const hasCloudData = Object.values(cloudCombined).some((m) => m.size > 0);
  const merged: Record<string, SyncRecord[]> = {};
  const conflicts: ConflictItem[] = [];
  const conflictKeys = new Set<string>();
  let hydratedFromDrive = false;

  if (isFreshDevice && hasCloudData) {
    const cloudFacilitiesCount = [...(cloudCombined.facilities?.values() || [])].filter(
      (entry) => !entry.rec.is_deleted
    ).length;
    const totalRecordsCount = Object.values(cloudCombined).reduce((sum, m) => sum + m.size, 0);
    const remotePeers = peerDevices
      .filter((p) => !p.is_current)
      .sort((a, b) => tm(b.synced_at) - tm(a.synced_at));
    const latestPeer = remotePeers[0] || peerDevices[0];
    const hydrationInfo: FreshDriveHydrationInfo = {
      facilitiesCount: cloudFacilitiesCount,
      totalRecordsCount,
      latestSyncedAt: latestPeer?.synced_at || new Date().toISOString(),
      sourceDeviceName: latestPeer?.device_name || 'Google Drive',
      peerDevicesCount: remotePeers.length || peerDevices.length
    };

    if (options?.onConfirmFreshHydration) {
      const confirmed = await options.onConfirmFreshHydration(hydrationInfo);
      if (!confirmed) {
        return {
          merged: {},
          conflicts: [],
          uploaded: false,
          modifiedTime: '',
          deviceFileName,
          scannedFiles: files.length,
          peerDevices,
          hydratedFromDrive: false,
          hydrationCancelled: true
        };
      }
    } else if (!options?.forceHydrateFromDrive) {
      // Auto-sync ngầm trên máy mới chưa xác nhận nạp lần đầu: không tạo xung đột giả, chờ người dùng xác nhận
      return {
        merged: {},
        conflicts: [],
        uploaded: false,
        modifiedTime: '',
        deviceFileName,
        scannedFiles: files.length,
        peerDevices,
        hydratedFromDrive: false,
        pendingFreshHydration: hydrationInfo
      };
    }

    const hydrated = hydrateMergedFromCloudCombined(cloudCombined);
    Object.assign(merged, hydrated.merged);
    hydratedFromDrive = true;
  } else {
    const isZeroFacilityLocal = (cleanLocalData.facilities || []).filter((f) => !f.is_deleted).length === 0;
    for (const table of new Set([...Object.keys(cleanLocalData), ...Object.keys(cloudCombined)])) {
      const res = mergeTableRecords(
        table,
        cleanLocalData[table] ?? [],
        cloudCombined[table] ?? new Map(),
        base,
        { isFreshDevice: isZeroFacilityLocal }
      );
      merged[table] = res.out;
      conflicts.push(...res.conflicts);
      for (const ck of res.conflictKeys) conflictKeys.add(ck);
    }
  }

  // Persist unresolved conflict snapshots in IndexedDB so closing the app never loses them
  await savePendingConflictsToDb(conflicts);

  // Create own DongBo_<TenThietBi>_<devIdNgan>.json if missing, OR auto-rename if device_name changed
  if (!ownFileId) {
    const createRes = await (
      await req(accessToken, `${API_LIST}?fields=id`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ name: deviceFileName, parents: [dongBoFolderId], mimeType: 'application/json' })
      })
    ).json();
    ownFileId = createRes.id;
  } else if (ownOldFileName && ownOldFileName !== deviceFileName) {
    await req(accessToken, `${API}${ownFileId}?fields=id,name`, {
      method: 'PATCH',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ name: deviceFileName })
    });
  }

  const nowIso = new Date().toISOString();
  const mergedBranding = (merged.app_settings || []).find((x) => x.id === 'branding');
  const uploadBody = {
    __schema_version: SYNC_SCHEMA_VERSION,
    __device_meta: {
      devId,
      shortDevId: shortId,
      device_name: deviceName,
      device_type: deviceType,
      synced_at: nowIso
    },
    app_branding: buildAppBrandingPayload(mergedBranding as any),
    ...stripLargeBase64ForSync(merged)
  };

  const upRes = await (
    await req(accessToken, `${UP}${ownFileId}?uploadType=media&fields=modifiedTime`, {
      method: 'PATCH',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(uploadBody)
    })
  ).json();

  const nb = { ...base };
  for (const [t, rs] of Object.entries(merged)) {
    for (const r of rs) {
      if (!conflictKeys.has(`${t}:${r.id}`)) nb[`${t}:${r.id}`] = r.version;
    }
  }
  localStorage.setItem(baseKey(`dev:${dongBoFolderId}:${shortId}`), JSON.stringify(nb));

  // Ensure current device appears up-to-date in peerDevices list
  const finalPeers = peerDevices.filter((p) => !p.is_current);
  finalPeers.unshift({
    devId,
    shortDevId: shortId,
    device_name: deviceName,
    device_type: deviceType,
    file_id: ownFileId,
    file_name: deviceFileName,
    synced_at: upRes.modifiedTime || nowIso,
    is_current: true
  });

  return {
    merged,
    conflicts,
    uploaded: true,
    modifiedTime: upRes.modifiedTime || nowIso,
    hydratedFromDrive,
    deviceFileName,
    scannedFiles: Math.max(1, files.length),
    peerDevices: finalPeers
  };
}

// ============================================================================
// 5. Image Compression (2000px Archive / 900px Offline Preview / 160px <= 15KB Thumbnail)
// ============================================================================

export async function compressImage(file: Blob, maxSize = 2000, quality = 0.8): Promise<Blob> {
  const bmp = await createImageBitmap(file);
  const s = Math.min(1, maxSize / Math.max(bmp.width, bmp.height));
  const cv = document.createElement('canvas');
  cv.width = Math.max(1, Math.round(bmp.width * s));
  cv.height = Math.max(1, Math.round(bmp.height * s));
  const ctx = cv.getContext('2d');
  if (!ctx) throw new Error('Canvas không khả dụng');
  ctx.fillStyle = '#fff';
  ctx.fillRect(0, 0, cv.width, cv.height);
  ctx.drawImage(bmp, 0, 0, cv.width, cv.height);
  bmp.close();
  return new Promise((res, rej) =>
    cv.toBlob((b) => (b ? res(b) : rej(new Error('Nén ảnh thất bại'))), 'image/jpeg', quality)
  );
}

/**
 * Generates an ultra-lightweight <= 15KB thumbnail Data URL for Stream 1 metadata.
 */
export async function createUltraLightThumbnail(fileOrBlob: Blob): Promise<string> {
  const thumbBlob = await compressImage(fileOrBlob, 160, 0.55);
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result || ''));
    reader.onerror = () => reject(new Error('Không thể tạo thumbnail'));
    reader.readAsDataURL(thumbBlob);
  });
}

/**
 * Generates a readable ~900px JPEG preview Blob (quality 0.7) for offline_preview_cache.
 */
export async function createOfflinePreviewBlob(fileOrBlob: Blob): Promise<Blob> {
  if (!fileOrBlob.type.startsWith('image/')) return fileOrBlob;
  return compressImage(fileOrBlob, 900, 0.7);
}

export function dataUrlToBlob(dataUrl: string): Blob {
  const [header, base64] = dataUrl.split(',');
  const mimeMatch = header.match(/data:([^;]+);/);
  const mime = mimeMatch ? mimeMatch[1] : 'image/jpeg';
  const binary = atob(base64 || '');
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return new Blob([bytes], { type: mime });
}

const countPdfPages = async (f: File): Promise<number> => {
  const t = new TextDecoder('latin1').decode(await f.arrayBuffer());
  const p = (t.match(/\/Type\s*\/Page(?![a-zA-Z])/g) ?? []).length;
  if (p) return p;
  const c = [...t.matchAll(/\/Count\s+(\d+)/g)].map((m) => +m[1]);
  return c.length ? Math.max(...c) : 0;
};

export async function processAttachment(file: File): Promise<AttachmentResult> {
  if (file.type.startsWith('image/')) {
    return {
      kind: 'image',
      blob: await compressImage(file, 2000, 0.8),
      name: file.name.replace(/\.[^.]+$/, '') + '.jpg'
    };
  }
  if (file.type === 'application/pdf' || /\.pdf$/i.test(file.name)) {
    if (file.size > 30 * 1024 * 1024) return { kind: 'original', file, reason: 'PDF quá lớn, giữ nguyên' };
    const pageCount = await countPdfPages(file);
    if (pageCount > 0 && pageCount <= 5) {
      return {
        kind: 'pdf_pages',
        file,
        pageCount,
        hook: {
          lib: 'pdfjs-dist',
          maxWidth: 2000,
          quality: 0.8,
          steps: [
            'Dynamic import pdfjs-dist và đặt GlobalWorkerOptions.workerSrc',
            'getDocument({ data: await file.arrayBuffer() }) rồi lặp page 1..pageCount',
            'page.getViewport({ scale }) với scale = min(2, maxWidth / viewport.width), render vào canvas',
            'canvas.toBlob(image/jpeg, quality) hoặc đưa vào compressImage; lưu từng ảnh thay cho PDF'
          ]
        }
      };
    }
    return {
      kind: 'original',
      file,
      reason: pageCount > 5 ? 'PDF > 5 trang, giữ nguyên' : 'Không đọc được số trang, giữ nguyên'
    };
  }
  return { kind: 'original', file, reason: 'Định dạng không nén' };
}
