import { createBaseMeta, db, type AppSettingsRecord } from '../db/database';

export const FACILITIES_COL_TEMPLATES_STORAGE_KEY = 'wf_col_templates_v2';
export const FACILITIES_COL_TEMPLATES_SETTING_ID = 'facilities_col_templates';
export const FACILITIES_COL_TEMPLATES_EVENT = 'wf-col-templates-updated';

export const APP_BRANDING_STORAGE_KEY = 'wf_app_branding_cache';
export const APP_BRANDING_EVENT = 'wf-app-branding-updated';
export const DEFAULT_APP_NAME = 'Quản lý cơ sở nuôi động vật hoang dã';
export const DEFAULT_APP_SUBTITLE = 'Kiểm lâm Việt Nam';
export const DEFAULT_APP_EPOCH = '1970-01-01T00:00:00.000Z';

export interface AppBrandingPayload {
  app_name: string;
  app_subtitle?: string;
  app_logo_data_url: string | null;
  is_customized: boolean;
  version: number;
  updated_at: string;
}

/**
 * Xác định bản ghi branding có phải là bản đã được người dùng tùy chỉnh hay không.
 * Hỗ trợ tương thích ngược với bản ghi cũ chưa có cờ `is_customized`.
 */
export function isCustomizedBranding(rec?: Partial<AppSettingsRecord> & { app_logo_data_url?: string | null } | null): boolean {
  if (!rec) return false;
  if (rec.is_customized === true) return true;
  if (rec.is_customized === false) return false;
  const logo = rec.logo_base64 ?? rec.app_logo_data_url ?? null;
  if (logo && String(logo).trim() !== '') return true;
  const name = String(rec.app_name || '').trim();
  if (name && name !== DEFAULT_APP_NAME) return true;
  return false;
}

export function buildAppBrandingPayload(rec?: Partial<AppSettingsRecord> | null): AppBrandingPayload {
  const customized = isCustomizedBranding(rec);
  return {
    app_name: rec?.app_name?.trim() || DEFAULT_APP_NAME,
    app_subtitle: rec?.app_subtitle?.trim() || DEFAULT_APP_SUBTITLE,
    app_logo_data_url: rec?.logo_base64 ?? null,
    is_customized: customized,
    version: customized ? Math.max(1, Number(rec?.version || 1)) : 0,
    updated_at: customized ? String(rec?.updated_at || new Date().toISOString()) : DEFAULT_APP_EPOCH
  };
}

/**
 * Đồng bộ gương branding ra `localStorage`, cập nhật ngay `document.title` và phát sự kiện
 * để Header/Sidebar cập nhật tức thì không cần tải lại trang.
 */
export function mirrorBrandingToLocalStorage(rec?: Partial<AppSettingsRecord> | null): void {
  if (!rec) return;
  const payload = buildAppBrandingPayload(rec);
  try {
    localStorage.setItem(APP_BRANDING_STORAGE_KEY, JSON.stringify(payload));
  } catch {
    // ignore quota errors
  }
  if (typeof document !== 'undefined' && payload.app_name) {
    document.title = payload.app_name;
  }
  if (typeof window !== 'undefined') {
    window.dispatchEvent(new CustomEvent(APP_BRANDING_EVENT, { detail: payload }));
  }
}

export function readCachedBrandingFromLocalStorage(): AppBrandingPayload | null {
  try {
    const raw = localStorage.getItem(APP_BRANDING_STORAGE_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw);
    if (parsed && typeof parsed === 'object' && typeof parsed.app_name === 'string') {
      return parsed as AppBrandingPayload;
    }
    return null;
  } catch {
    return null;
  }
}

/**
 * Áp dụng bản ghi `app_branding` từ Google Drive hoặc Khôi phục JSON vào IndexedDB
 * theo quy tắc chống ghi đè ngược:
 * - Bản `is_customized: true` LUÔN thắng bản mặc định (`is_customized: false`).
 * - Nếu cả 2 đều tùy chỉnh: so `version` trước, rồi mới so `updated_at`.
 */
export async function applyIncomingBrandingRecord(
  incoming?: (Partial<AppSettingsRecord> & { app_logo_data_url?: string | null }) | null,
  syncStatus: 'synced' | 'pending' = 'synced'
): Promise<boolean> {
  if (!incoming) return false;
  const cur = await db.app_settings.get('branding');
  const incCustom = isCustomizedBranding(incoming);
  const curCustom = isCustomizedBranding(cur);

  // Không bao giờ để bản mặc định ghi đè bản đã tùy chỉnh
  if (curCustom && !incCustom) {
    mirrorBrandingToLocalStorage(cur);
    return false;
  }

  if (cur && curCustom === incCustom) {
    const incVer = Number(incoming.version || 0);
    const curVer = Number(cur.version || 0);
    if (incVer < curVer) {
      mirrorBrandingToLocalStorage(cur);
      return false;
    }
    if (incVer === curVer) {
      const incTm = Date.parse(String(incoming.updated_at || '')) || 0;
      const curTm = Date.parse(String(cur.updated_at || '')) || 0;
      if (incTm < curTm) {
        mirrorBrandingToLocalStorage(cur);
        return false;
      }
    }
  }

  const logo = incoming.logo_base64 !== undefined ? incoming.logo_base64 : (incoming.app_logo_data_url ?? null);
  const updatedAt = incCustom ? String(incoming.updated_at || new Date().toISOString()) : DEFAULT_APP_EPOCH;
  const nextRec: AppSettingsRecord = {
    ...createBaseMeta({
      id: 'branding',
      created_at: cur?.created_at || updatedAt,
      updated_at: updatedAt,
      version: incCustom ? Math.max(1, Number(incoming.version || 1)) : 0,
      sync_status: syncStatus
    }),
    key: 'branding',
    app_name: String(incoming.app_name || '').trim() || DEFAULT_APP_NAME,
    app_subtitle: String(incoming.app_subtitle || '').trim() || DEFAULT_APP_SUBTITLE,
    logo_base64: logo,
    is_customized: incCustom
  };
  await db.app_settings.put(nextRec);
  mirrorBrandingToLocalStorage(nextRec);
  return true;
}

/**
 * Lưu cấu hình mẫu cột & thứ tự sắp xếp cột của Bảng dữ liệu Cơ sở nuôi
 * vào cả `localStorage` lẫn `db.app_settings` để tự động đồng bộ qua Google Drive (`DongBo_*.json`)
 * và Sao lưu/Khôi phục JSON khi chuyển sang thiết bị mới.
 */
export async function saveFacilitiesColTemplatesToDb(templates: unknown[]): Promise<void> {
  if (!Array.isArray(templates)) return;
  const serialized = JSON.stringify(templates);
  try {
    localStorage.setItem(FACILITIES_COL_TEMPLATES_STORAGE_KEY, serialized);
  } catch {
    // ignore storage quota errors
  }
  try {
    const existing = await db.app_settings.get(FACILITIES_COL_TEMPLATES_SETTING_ID);
    const now = new Date().toISOString();
    await db.app_settings.put({
      ...createBaseMeta({
        id: FACILITIES_COL_TEMPLATES_SETTING_ID,
        created_at: existing?.created_at || now,
        updated_at: now,
        version: (existing?.version || 0) + 1,
        sync_status: 'pending'
      }),
      key: FACILITIES_COL_TEMPLATES_SETTING_ID,
      app_name: 'facilities_col_templates',
      app_subtitle: serialized,
      logo_base64: null
    });
  } catch {
    // non-fatal
  }
}

/**
 * Nếu thiết bị đã có `wf_col_templates_v2` trong `localStorage` nhưng chưa lưu vào `db.app_settings`,
 * tự động đẩy 1 lần vào IndexedDB trước khi đồng bộ/sao lưu để thiết bị mới nhận đủ cấu hình.
 */
export async function ensureFacilitiesColTemplatesInDb(): Promise<void> {
  try {
    const existing = await db.app_settings.get(FACILITIES_COL_TEMPLATES_SETTING_ID);
    if (existing && !existing.is_deleted && existing.app_subtitle) return;
    const raw = localStorage.getItem(FACILITIES_COL_TEMPLATES_STORAGE_KEY);
    if (!raw) return;
    const parsed = JSON.parse(raw);
    if (Array.isArray(parsed) && parsed.length > 0) {
      await saveFacilitiesColTemplatesToDb(parsed);
    }
  } catch {
    // ignore
  }
}

/**
 * Đọc cấu hình mẫu cột từ `db.app_settings` (sau khi đồng bộ Drive hoặc khôi phục JSON),
 * ghi vào `localStorage` và phát sự kiện để Tab 2 cập nhật giao diện ngay lập tức.
 */
export async function hydrateFacilitiesColTemplatesFromDb(): Promise<boolean> {
  try {
    const rec = await db.app_settings.get(FACILITIES_COL_TEMPLATES_SETTING_ID);
    if (!rec || rec.is_deleted || !rec.app_subtitle) return false;
    const parsed = JSON.parse(rec.app_subtitle);
    if (!Array.isArray(parsed) || parsed.length === 0) return false;
    localStorage.setItem(FACILITIES_COL_TEMPLATES_STORAGE_KEY, rec.app_subtitle);
    if (typeof window !== 'undefined') {
      window.dispatchEvent(new CustomEvent(FACILITIES_COL_TEMPLATES_EVENT, { detail: parsed }));
    }
    return true;
  } catch {
    return false;
  }
}
