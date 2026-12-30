import { createBaseMeta, db } from '../db/database';

export const FACILITIES_COL_TEMPLATES_STORAGE_KEY = 'wf_col_templates_v2';
export const FACILITIES_COL_TEMPLATES_SETTING_ID = 'facilities_col_templates';
export const FACILITIES_COL_TEMPLATES_EVENT = 'wf-col-templates-updated';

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
