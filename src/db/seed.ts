import {
  db,
  createBaseMeta,
  computeInventoryTotal,
  logAudit,
  type BaseEntity,
  type Facility,
  type Species,
  type FacilitySpecies,
  type Inventory,
  type TransactionRecord,
  type ViolationRecord,
  type FieldRegistryRecord,
  type FieldEntityType,
  type ClassificationRef,
  type DataWarningRecord,
  type LocationRecord,
  type ManagementUnitRecord,
  type BreedingPurposeRecord
} from './database';
import { resolvePublicUrl } from '../utils/publicUrl';
import { findDuplicateFacilities } from '../engines/excelEngine';
import {
  DEFAULT_APP_EPOCH,
  DEFAULT_APP_NAME,
  DEFAULT_APP_SUBTITLE,
  FACILITIES_COL_TEMPLATES_STORAGE_KEY,
  isCustomizedBranding,
  mirrorBrandingToLocalStorage,
  saveFacilitiesColTemplatesToDb
} from '../utils/uiConfigSync';

export interface StorageStatus {
  persisted: boolean;
  usageBytes: number;
  quotaBytes: number;
}

export async function initStoragePersistence(): Promise<StorageStatus> {
  let persisted = false;
  let usageBytes = 0;
  let quotaBytes = 0;

  try {
    if (navigator.storage && navigator.storage.persisted) {
      persisted = await navigator.storage.persisted();
      if (!persisted && navigator.storage.persist) {
        persisted = await navigator.storage.persist();
      }
    }
    if (navigator.storage && navigator.storage.estimate) {
      const est = await navigator.storage.estimate();
      usageBytes = est.usage ?? 0;
      quotaBytes = est.quota ?? 0;
    }
  } catch (err) {
    console.warn('Không thể kiểm tra navigator.storage.persist():', err);
  }

  return { persisted, usageBytes, quotaBytes };
}

const VIOLATION_DETAIL_KEYS = new Set([
  'violation_subject',
  'violation_decision_date',
  'violation_decision_number',
  'violation_authority',
  'violation_act',
  'violation_legal_basis'
]);

const EXTRA_ENTITY_FIELDS: Array<{
  entity_type: FieldEntityType;
  key: string;
  label: string;
  group_l1?: string | null;
  group_l2?: string | null;
  data_type: string;
  required?: boolean;
  options?: string[];
  aliases?: string[];
  is_system_locked?: boolean;
}> = [
  // 2. Danh mục loài
  { entity_type: 'species', key: 'species_code', label: 'Mã định danh loài', data_type: 'text', required: true },
  { entity_type: 'species', key: 'vietnamese_name', label: 'Tên loài tiếng Việt', data_type: 'text', required: true, aliases: ['Tên Việt Nam'] },
  { entity_type: 'species', key: 'scientific_name', label: 'Tên khoa học', data_type: 'text', required: true },
  { entity_type: 'species', key: 'other_names', label: 'Tên gọi khác / Đồng nghĩa', data_type: 'text' },
  { entity_type: 'species', key: 'vn_classification', label: 'Phân loại pháp lý Việt Nam', data_type: 'select', required: true, options: ['IB', 'IIB', 'Thông thường', 'Ưu tiên bảo vệ'] },
  { entity_type: 'species', key: 'cites_appendix', label: 'Phụ lục CITES', data_type: 'select', required: true, options: ['I', 'II', 'III', 'Không'] },
  { entity_type: 'species', key: 'legal_source', label: 'Nguồn văn bản pháp luật', data_type: 'text' },
  { entity_type: 'species', key: 'effective_date', label: 'Ngày hiệu lực', data_type: 'date' },
  { entity_type: 'species', key: 'status', label: 'Trạng thái áp dụng', data_type: 'select', options: ['Đang áp dụng', 'Hết hiệu lực', 'Dự kiến hiệu lực'] },

  // 3. Đơn vị quản lý
  { entity_type: 'management_unit', key: 'name', label: 'Tên đơn vị quản lý', data_type: 'text', required: true, aliases: ['Đơn vị kiểm lâm'] },
  { entity_type: 'management_unit', key: 'area', label: 'Địa bàn phụ trách', data_type: 'text' },
  { entity_type: 'management_unit', key: 'address', label: 'Địa chỉ trụ sở', data_type: 'text' },
  { entity_type: 'management_unit', key: 'phone', label: 'Số điện thoại liên hệ', data_type: 'text' },
  { entity_type: 'management_unit', key: 'leader_name', label: 'Người phụ trách', data_type: 'text' },
  { entity_type: 'management_unit', key: 'lat', label: 'Vĩ độ (Latitude)', data_type: 'coordinate' },
  { entity_type: 'management_unit', key: 'lng', label: 'Kinh độ (Longitude)', data_type: 'coordinate' },

  // 4. Giấy tờ cơ sở
  { entity_type: 'document', key: 'doc_category', label: 'Loại giấy tờ', data_type: 'select', required: true, options: ['CITES', 'Vận chuyển', 'Nguồn gốc', 'Giấy phép nuôi', 'Khác'] },
  { entity_type: 'document', key: 'doc_number', label: 'Số hiệu giấy tờ', data_type: 'text', required: true },
  { entity_type: 'document', key: 'issue_date', label: 'Ngày cấp', data_type: 'date' },
  { entity_type: 'document', key: 'authority', label: 'Cơ quan cấp', data_type: 'text' },
  { entity_type: 'document', key: 'expiry_date', label: 'Ngày hết hạn', data_type: 'date' },
  { entity_type: 'document', key: 'species_id', label: 'Loài liên kết', data_type: 'entity_ref' },
  { entity_type: 'document', key: 'transaction_id', label: 'Giao dịch liên kết', data_type: 'entity_ref' },
  { entity_type: 'document', key: 'drive_url', label: 'Liên kết file Google Drive', data_type: 'text' },
  { entity_type: 'document', key: 'note', label: 'Ghi chú giấy tờ', data_type: 'multiline' },

  // 5. Phân loại Việt Nam
  { entity_type: 'vn_classification', key: 'vietnamese_name', label: 'Tên loài tiếng Việt', data_type: 'text', required: true },
  { entity_type: 'vn_classification', key: 'scientific_name', label: 'Tên khoa học', data_type: 'text', required: true },
  { entity_type: 'vn_classification', key: 'vn_group', label: 'Nhóm pháp lý VN', data_type: 'select', required: true, options: ['IB', 'IIB', 'Thông thường', 'Ưu tiên bảo vệ'] },
  { entity_type: 'vn_classification', key: 'vn_priority', label: 'Loài ưu tiên bảo vệ', data_type: 'select', options: ['Có', 'Không'] },
  { entity_type: 'vn_classification', key: 'vn_document_ref', label: 'Văn bản căn cứ', data_type: 'text' },

  // 6. Phân loại CITES
  { entity_type: 'cites_classification', key: 'scientific_name', label: 'Tên khoa học (CITES)', data_type: 'text', required: true },
  { entity_type: 'cites_classification', key: 'vietnamese_name', label: 'Tên tiếng Việt', data_type: 'text' },
  { entity_type: 'cites_classification', key: 'cites_appendix', label: 'Phụ lục CITES', data_type: 'select', required: true, options: ['I', 'II', 'III', 'Không'] },
  { entity_type: 'cites_classification', key: 'cites_note', label: 'Chú thích / Hạn ngạch CITES', data_type: 'multiline' }
];

export const DEFAULT_BREEDING_PURPOSES: Array<{ code: string; name: string; description: string }> = [
  { code: 'T', name: 'Thương mại', description: 'Nuôi sinh sản, nuôi sinh trưởng vì mục đích thương mại' },
  { code: 'Z', name: 'Vườn thú / Trưng bày', description: 'Vườn thú, khu du lịch sinh thái, trưng bày' },
  { code: 'Q', name: 'Rạp xiếc / Triển lãm lưu động', description: 'Biểu diễn xiếc, triển lãm lưu động hợp pháp' },
  { code: 'R', name: 'Nghiên cứu khoa học', description: 'Phục vụ đề tài nghiên cứu khoa học' },
  { code: 'S', name: 'Bảo tồn / Cứu hộ', description: 'Bảo tồn nguồn gen, cứu hộ, tái thả tự nhiên' },
  { code: 'C', name: 'Nuôi cảnh / Không thương mại', description: 'Nuôi làm cảnh, không vì mục đích thương mại' },
  { code: 'E', name: 'Giáo dục', description: 'Phục vụ giảng dạy, giáo dục môi trường' },
  { code: 'O', name: 'Mục đích khác', description: 'Các mục đích hợp pháp khác theo quy định' }
];

export function normalizeFieldEntityType(entityType?: string | null): FieldEntityType {
  const raw = String(entityType || 'facility')
    .normalize('NFC')
    .trim()
    .toLowerCase();
  if (!raw || raw === 'facility' || raw === 'facilities') return 'facility';
  if (raw === 'species') return 'species';
  if (raw === 'management_unit' || raw === 'management_units') return 'management_unit';
  if (raw === 'document' || raw === 'documents') return 'document';
  if (raw === 'vn_classification') return 'vn_classification';
  if (raw === 'cites_classification') return 'cites_classification';
  return 'facility';
}

export function normalizeFieldKey(key?: string | null): string {
  return String(key || '')
    .normalize('NFC')
    .trim()
    .toLowerCase();
}

/**
 * Deterministic ID theo cặp `(entity_type, key)` để mọi thiết bị và mọi lần seed/khôi phục
 * luôn dùng cùng 1 khóa duy nhất (chống tái phát lỗi nhân đôi 65 -> 130).
 */
export function getCanonicalFieldRegistryId(entityType: string | undefined, key: string): string {
  const normEntity = normalizeFieldEntityType(entityType);
  const normKey = normalizeFieldKey(key);
  return `core_${normEntity}_${normKey}`;
}

let officialCoreKeysCache: Map<FieldEntityType, Set<string>> | null = null;

/**
 * Trả về tập hợp mã trường (`key` chuẩn hóa) chính thức của 6 thực thể:
 * - `facility`: 65 trường hoạt động từ `public/data/field_registry_default.json` (bỏ `farming_forms` đã ẩn)
 * - 5 thực thể còn lại: từ `EXTRA_ENTITY_FIELDS`
 */
export async function loadOfficialCoreFieldKeys(): Promise<Map<FieldEntityType, Set<string>>> {
  if (officialCoreKeysCache) return officialCoreKeysCache;
  const map = new Map<FieldEntityType, Set<string>>();
  const ensureSet = (et: FieldEntityType) => {
    let s = map.get(et);
    if (!s) {
      s = new Set<string>();
      map.set(et, s);
    }
    return s;
  };

  for (const item of EXTRA_ENTITY_FIELDS) {
    ensureSet(normalizeFieldEntityType(item.entity_type)).add(normalizeFieldKey(item.key));
  }

  try {
    const res = await fetch(resolvePublicUrl('/data/field_registry_default.json'), { cache: 'no-cache' });
    if (res.ok) {
      const rawList: any[] = await res.json();
      const facSet = ensureSet('facility');
      for (const item of rawList) {
        const nk = normalizeFieldKey(item?.key);
        if (nk && nk !== 'farming_forms') facSet.add(nk);
      }
    }
  } catch {
    // non-fatal offline fallback
  }

  if ((map.get('facility')?.size || 0) > 0) {
    officialCoreKeysCache = map;
  }
  return map;
}

export function isOfficialCoreFieldKey(
  entityType: string | undefined,
  key: string,
  officialMap: Map<FieldEntityType, Set<string>> | null
): boolean {
  if (!officialMap) return true;
  const et = normalizeFieldEntityType(entityType);
  const set = officialMap.get(et);
  if (!set || set.size === 0) return true;
  return set.has(normalizeFieldKey(key));
}

/**
 * Chuẩn hóa cờ `is_core` / `is_custom` trong IndexedDB khớp 100% với danh sách mã trường chuẩn
 * (chỉ gọi khi cán bộ bấm "Chấp nhận" áp dụng bản *Test).
 */
export async function normalizeFieldRegistryCoreFlags(): Promise<number> {
  const officialMap = await loadOfficialCoreFieldKeys();
  if ((officialMap.get('facility')?.size || 0) === 0) return 0;
  const all = await db.field_registry.filter((r) => !r.is_deleted).toArray();
  const now = new Date().toISOString();
  let updated = 0;
  const toPut: FieldRegistryRecord[] = [];
  for (const r of all) {
    const isCore = isOfficialCoreFieldKey(r.entity_type, r.key, officialMap);
    const desiredCustom = !isCore;
    if (Boolean(r.is_core) !== isCore || Boolean(r.is_custom) !== desiredCustom) {
      toPut.push({
        ...r,
        is_core: isCore,
        is_custom: desiredCustom,
        updated_at: now,
        version: (r.version || 1) + 1,
        sync_status: 'pending'
      });
      updated++;
    }
  }
  if (toPut.length > 0) {
    await db.field_registry.bulkPut(toPut);
  }
  return updated;
}

const normViLabelForDedup = (s?: string | null): string =>
  String(s || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();

const CORE_DUPLICATE_LABEL_BLACKLIST = new Set([
  'ten tieng viet',
  'ten viet nam',
  'ten khoa hoc',
  'ten khoa hoc (cites)',
  'ten khoa hoc cites'
]);

/**
 * Dọn sạch an toàn các trường mở rộng rác / trùng nhãn lõi (như 12 cột "Tên khoa học (CITES)",
 * 10 cột "Tên tiếng Việt" không có dữ liệu thật trong bất kỳ cơ sở nào) khỏi `field_registry`
 * và khỏi các `column_templates` đã lưu. Tuyệt đối KHÔNG xóa cột đang chứa dữ liệu thật.
 */
export async function cleanupDuplicateLabelCustomFields(): Promise<{ removedKeys: string[] }> {
  const officialMap = await loadOfficialCoreFieldKeys();
  const facCoreSet = officialMap.get('facility');
  if (!facCoreSet || facCoreSet.size === 0) return { removedKeys: [] };

  const [allFacFields, allFacilities] = await Promise.all([
    db.field_registry
      .filter((f) => !f.is_deleted && normalizeFieldEntityType(f.entity_type) === 'facility')
      .toArray(),
    db.facilities.filter((f) => !f.is_deleted).toArray()
  ]);

  const coreLabels = new Set<string>(CORE_DUPLICATE_LABEL_BLACKLIST);
  for (const f of allFacFields) {
    if (facCoreSet.has(normalizeFieldKey(f.key))) {
      coreLabels.add(normViLabelForDedup(f.label));
      for (const a of f.aliases || []) coreLabels.add(normViLabelForDedup(a));
    }
  }

  const hasAnyRealData = (key: string): boolean => {
    for (const fac of allFacilities) {
      const v1 = (fac as any)[key];
      if (v1 !== undefined && v1 !== null && String(v1).trim() !== '') return true;
      const v2 = (fac as any).extra_fields?.[key];
      if (v2 !== undefined && v2 !== null && String(v2).trim() !== '') return true;
    }
    return false;
  };

  // Sửa các bản ghi thuộc thực thể khác (Đơn vị quản lý, Loài, Phân loại VN/CITES) bị gán nhầm entity_type = 'facility'
  const extraKeyToEntity = new Map<string, FieldEntityType>();
  for (const item of EXTRA_ENTITY_FIELDS) {
    const nk = normalizeFieldKey(item.key);
    if (!facCoreSet.has(nk)) {
      extraKeyToEntity.set(nk, item.entity_type);
    }
  }
  const allRegistryRecs = await db.field_registry.filter((f) => !f.is_deleted).toArray();
  const existingByEntityKey = new Set(
    allRegistryRecs.map((f) => `${normalizeFieldEntityType(f.entity_type)}::${normalizeFieldKey(f.key)}`)
  );
  const mistaggedDeletes: string[] = [];
  const mistaggedFixes: FieldRegistryRecord[] = [];
  for (const f of allFacFields) {
    const nk = normalizeFieldKey(f.key);
    const properEntity = extraKeyToEntity.get(nk);
    if (!properEntity) continue;
    if (existingByEntityKey.has(`${properEntity}::${nk}`)) {
      mistaggedDeletes.push(f.id);
    } else {
      mistaggedFixes.push({
        ...f,
        entity_type: properEntity,
        is_core: true,
        is_custom: false,
        updated_at: new Date().toISOString(),
        version: (f.version || 1) + 1,
        sync_status: 'pending'
      });
    }
  }
  if (mistaggedDeletes.length > 0) await db.field_registry.bulkDelete(mistaggedDeletes);
  if (mistaggedFixes.length > 0) await db.field_registry.bulkPut(mistaggedFixes);

  const nonCoreFields = allFacFields.filter(
    (f) => !facCoreSet.has(normalizeFieldKey(f.key)) && !extraKeyToEntity.has(normalizeFieldKey(f.key))
  );
  const seenGroupLabel = new Set<string>();
  const toSoftDelete: FieldRegistryRecord[] = [];
  const removedKeys: string[] = [];
  const now = new Date().toISOString();

  for (const f of nonCoreFields) {
    const lblNorm = normViLabelForDedup(f.label);
    const glKey = `${normViLabelForDedup(f.group_l1)}|${normViLabelForDedup(f.group_l2)}|${lblNorm}`;
    const hasData = hasAnyRealData(f.key);

    if (!hasData && (coreLabels.has(lblNorm) || seenGroupLabel.has(glKey))) {
      toSoftDelete.push({
        ...f,
        is_deleted: true,
        updated_at: now,
        version: (f.version || 1) + 1,
        sync_status: 'pending'
      });
      removedKeys.push(f.key);
    } else {
      seenGroupLabel.add(glKey);
    }
  }

  if (toSoftDelete.length > 0) {
    await db.field_registry.bulkPut(toSoftDelete);
    // Cắt các key rác vừa dọn khỏi wf_col_templates_v2 (localStorage + db.app_settings)
    const removedSet = new Set(removedKeys);
    try {
      const rawTpls = localStorage.getItem(FACILITIES_COL_TEMPLATES_STORAGE_KEY);
      if (rawTpls) {
        const parsed = JSON.parse(rawTpls);
        if (Array.isArray(parsed)) {
          let tplChanged = false;
          const cleanedTpls = parsed.map((t: any) => {
            if (!Array.isArray(t?.cols)) return t;
            const nextCols = t.cols.filter((k: string) => !removedSet.has(k));
            if (nextCols.length !== t.cols.length) tplChanged = true;
            return { ...t, cols: nextCols };
          });
          if (tplChanged) {
            await saveFacilitiesColTemplatesToDb(cleanedTpls);
          }
        }
      }
    } catch {
      // ignore
    }
  }

  return { removedKeys };
}

/**
 * Upsert an toàn vào `field_registry` theo cặp duy nhất `(entity_type, key)`,
 * tuyệt đối không tạo bản ghi thứ 2 trùng `key` trong cùng thực thể.
 */
export async function upsertFieldRegistryByKey(records: FieldRegistryRecord[]): Promise<void> {
  if (!records || records.length === 0) return;
  const existing = await db.field_registry.toArray();
  const byComposite = new Map<string, FieldRegistryRecord>();
  for (const r of existing) {
    const comp = `${normalizeFieldEntityType(r.entity_type)}::${normalizeFieldKey(r.key)}`;
    if (!byComposite.has(comp) || (!r.is_deleted && byComposite.get(comp)?.is_deleted)) {
      byComposite.set(comp, r);
    }
  }

  const toPut: FieldRegistryRecord[] = [];
  for (const incoming of records) {
    if (!incoming?.key) continue;
    const normEntity = normalizeFieldEntityType(incoming.entity_type);
    const normKey = normalizeFieldKey(incoming.key);
    const comp = `${normEntity}::${normKey}`;
    const prev = byComposite.get(comp);
    const isCore = incoming.is_core !== undefined ? Boolean(incoming.is_core) : !incoming.is_custom;
    const canonicalId = isCore ? getCanonicalFieldRegistryId(normEntity, normKey) : prev?.id || incoming.id || `custom_${normEntity}_${normKey}`;

    if (prev) {
      const merged: FieldRegistryRecord = {
        ...prev,
        ...incoming,
        id: prev.id,
        entity_type: normEntity,
        key: incoming.key.trim(),
        is_core: isCore
      };
      byComposite.set(comp, merged);
      toPut.push(merged);
    } else {
      const fresh: FieldRegistryRecord = {
        ...incoming,
        id: canonicalId,
        entity_type: normEntity,
        key: incoming.key.trim(),
        is_core: isCore
      };
      byComposite.set(comp, fresh);
      toPut.push(fresh);
    }
  }

  if (toPut.length > 0) {
    await db.field_registry.bulkPut(toPut);
  }
}

/**
 * Tự động gom nhóm `field_registry` theo cặp chuẩn hóa `(entity_type, key)`,
 * chỉ giữ lại DUY NHẤT 1 bản ghi chuẩn (ưu tiên chưa xóa -> is_core -> version cao -> updated_at mới nhất)
 * và xóa toàn bộ bản lặp thừa (dọn sạch 130 -> 65 mà không ảnh hưởng dữ liệu cơ sở nuôi).
 */
export async function deduplicateFieldRegistry(): Promise<{ removedCount: number; keptCount: number }> {
  const all = await db.field_registry.toArray();
  if (all.length === 0) return { removedCount: 0, keptCount: 0 };

  const groups = new Map<string, FieldRegistryRecord[]>();
  for (const rec of all) {
    const normEntity = normalizeFieldEntityType(rec.entity_type);
    const normKey = normalizeFieldKey(rec.key);
    if (!normKey) continue;
    const comp = `${normEntity}::${normKey}`;
    if (!groups.has(comp)) groups.set(comp, []);
    groups.get(comp)!.push(rec);
  }

  const scoreRecord = (r: FieldRegistryRecord, canonicalId: string): number => {
    let s = 0;
    if (!r.is_deleted) s += 10_000;
    if (r.is_core === true || (!r.is_custom && r.is_core !== false)) s += 1_000;
    if (r.is_system_locked) s += 500;
    if (r.id === canonicalId) s += 100;
    s += Math.min(99, Number(r.version || 0));
    return s;
  };

  const idsToDelete: string[] = [];
  const toUpdate: FieldRegistryRecord[] = [];

  for (const [comp, list] of groups.entries()) {
    const [normEntity, normKey] = comp.split('::');
    const canonicalId = getCanonicalFieldRegistryId(normEntity, normKey);

    if (list.length === 1) {
      const only = list[0];
      if (only.entity_type !== normEntity) {
        toUpdate.push({ ...only, entity_type: normEntity as FieldEntityType });
      }
      continue;
    }

    list.sort((a, b) => {
      const diffScore = scoreRecord(b, canonicalId) - scoreRecord(a, canonicalId);
      if (diffScore !== 0) return diffScore;
      return String(b.updated_at || '').localeCompare(String(a.updated_at || ''));
    });

    const winner = { ...list[0] };
    // Gộp giữ lại aliases/legacy_names người dùng từ các bản trùng (nếu có)
    const aliasSet = new Set<string>(Array.isArray(winner.aliases) ? winner.aliases : []);
    const legacySet = new Set<string>(Array.isArray(winner.legacy_names) ? winner.legacy_names : []);
    for (let i = 1; i < list.length; i++) {
      const dup = list[i];
      idsToDelete.push(dup.id);
      if (Array.isArray(dup.aliases)) dup.aliases.forEach((a) => a && aliasSet.add(a));
      if (Array.isArray(dup.legacy_names)) dup.legacy_names.forEach((a) => a && legacySet.add(a));
    }

    winner.entity_type = normEntity as FieldEntityType;
    winner.aliases = [...aliasSet];
    winner.legacy_names = [...legacySet];
    toUpdate.push(winner);
  }

  if (idsToDelete.length > 0 || toUpdate.length > 0) {
    await db.transaction('rw', [db.field_registry], async () => {
      if (toUpdate.length > 0) await db.field_registry.bulkPut(toUpdate);
      if (idsToDelete.length > 0) await db.field_registry.bulkDelete(idsToDelete);
    });
  }

  return { removedCount: idsToDelete.length, keptCount: groups.size };
}

let seedDefaultInFlight: Promise<{ registrySeeded: number; refsSeeded: number }> | null = null;

export async function seedDefaultReferenceData(): Promise<{
  registrySeeded: number;
  refsSeeded: number;
}> {
  if (seedDefaultInFlight) return seedDefaultInFlight;
  seedDefaultInFlight = runSeedDefaultReferenceData().finally(() => {
    seedDefaultInFlight = null;
  });
  return seedDefaultInFlight;
}

/**
 * Mốc thời gian hằng số cố định cho toàn bộ dữ liệu seed mặc định (field_registry,
 * classification_refs, breeding_purposes, report_templates, legal_documents).
 * Không dùng Date.now() mỗi lần mở máy mới để tránh tạo sai lệch metadata giả khi đồng bộ Drive.
 */
export const SEED_TIMESTAMP = '2026-01-01T00:00:00.000Z';

async function runSeedDefaultReferenceData(): Promise<{
  registrySeeded: number;
  refsSeeded: number;
}> {
  let registrySeeded = 0;
  let refsSeeded = 0;
  const now = new Date().toISOString();
  const seedTs = SEED_TIMESTAMP;

  // Dọn trùng trước nếu IndexedDB đã bị lặp từ trước
  await deduplicateFieldRegistry();

  // 1. Idempotent seed/backfill facility core fields from field_registry_default.json on every startup
  // (skipping deprecated 'farming_forms' and NEVER overwriting user edits or creating duplicates)
  try {
    const res = await fetch(resolvePublicUrl('/data/field_registry_default.json'), { cache: 'no-cache' });
    if (res.ok) {
      const rawList: any[] = await res.json();
      const existingAllFac = await db.field_registry
        .filter((f) => normalizeFieldEntityType(f.entity_type) === 'facility')
        .toArray();
      const existingFacKeySet = new Set(existingAllFac.map((f) => normalizeFieldKey(f.key)));
      const missingCoreRecords: FieldRegistryRecord[] = [];

      for (let idx = 0; idx < rawList.length; idx++) {
        const item = rawList[idx];
        const nk = normalizeFieldKey(item?.key);
        if (!nk || nk === 'farming_forms' || existingFacKeySet.has(nk)) continue;
        missingCoreRecords.push({
          id: getCanonicalFieldRegistryId('facility', item.key),
          entity_type: 'facility',
          key: item.key,
          label: item.label,
          default_label: item.label,
          group_l1: item.group_l1 ?? null,
          group_l2: item.group_l2 ?? null,
          data_type: item.data_type || 'text',
          required: Boolean(item.required),
          options: Array.isArray(item.options) ? item.options : [],
          aliases: Array.isArray(item.aliases) ? item.aliases : [],
          legacy_names: Array.isArray(item.legacy_names) ? item.legacy_names : [],
          is_system_locked: Boolean(item.is_system_locked),
          is_core: true,
          is_violation: VIOLATION_DETAIL_KEYS.has(item.key),
          order: item.order ?? idx + 1,
          created_at: seedTs,
          updated_at: seedTs,
          version: 1,
          is_deleted: false,
          sync_status: 'synced'
        });
      }
      if (missingCoreRecords.length > 0) {
        await upsertFieldRegistryByKey(missingCoreRecords);
        registrySeeded += missingCoreRecords.length;
      }
    }
  } catch {
    // non-fatal when offline without cache
  }

  // 2. Seed the remaining 5 entities if not yet present (non-destructive, deterministic ID)
  const existingAll = await db.field_registry.toArray();
  const existingKeys = new Set(
    existingAll.map((r) => `${normalizeFieldEntityType(r.entity_type)}::${normalizeFieldKey(r.key)}`)
  );
  const extraToInsert: FieldRegistryRecord[] = [];
  const orderCounters: Record<string, number> = {};

  for (const item of EXTRA_ENTITY_FIELDS) {
    const composite = `${normalizeFieldEntityType(item.entity_type)}::${normalizeFieldKey(item.key)}`;
    orderCounters[item.entity_type] = (orderCounters[item.entity_type] || 0) + 1;
    if (!existingKeys.has(composite)) {
      extraToInsert.push({
        id: getCanonicalFieldRegistryId(item.entity_type, item.key),
        entity_type: item.entity_type,
        key: item.key,
        label: item.label,
        default_label: item.label,
        group_l1: item.group_l1 ?? null,
        group_l2: item.group_l2 ?? null,
        data_type: item.data_type,
        required: Boolean(item.required),
        options: item.options || [],
        aliases: item.aliases || [],
        legacy_names: [],
        is_system_locked: Boolean(item.is_system_locked),
        is_core: true,
        order: orderCounters[item.entity_type],
        created_at: seedTs,
        updated_at: seedTs,
        version: 1,
        is_deleted: false,
        sync_status: 'synced'
      });
    }
  }
  if (extraToInsert.length > 0) {
    await upsertFieldRegistryByKey(extraToInsert);
    registrySeeded += extraToInsert.length;
  }

  // 3. Seed classification_refs (951 species)
  const refCount = await db.classification_refs.count();
  if (refCount === 0) {
    const res = await fetch(resolvePublicUrl('/data/classification_refs.json'));
    if (res.ok) {
      const rawRefs: any[] = await res.json();
      const records: ClassificationRef[] = rawRefs.map((item, idx) => ({
        id: `cref-${String(idx + 1).padStart(4, '0')}`,
        vietnamese_name: item.vietnamese_name || '',
        scientific_name: item.scientific_name || '',
        other_names: Array.isArray(item.other_names) ? item.other_names : [],
        old_scientific_names: Array.isArray(item.old_scientific_names) ? item.old_scientific_names : [],
        vn_group: item.vn_group || 'Thông thường',
        vn_priority: Boolean(item.vn_priority),
        cites_appendix: item.cites_appendix || 'Không',
        vn_document_ref: item.vn_document_ref || '85/2025/TT-BNNMT',
        created_at: seedTs,
        updated_at: seedTs,
        version: 1,
        is_deleted: false,
        sync_status: 'synced'
      }));
      await db.classification_refs.bulkPut(records);
      refsSeeded = records.length;
    }
  }

  // Idempotent normalization: Trăn đất -> Python bivittatus (old_scientific_names: ["Python molurus"]), VN: IIB, CITES: II
  // per Thông tư 85/2025/TT-BNNMT ("Python bivittatus (trước đây là Python molurus)")
  {
    const normLow = (s?: string) => String(s || '').normalize('NFC').trim().replace(/\s+/g, ' ').toLowerCase();
    const tranRefs = await db.classification_refs
      .filter((r) => {
        if (r.is_deleted) return false;
        const vn = normLow(r.vietnamese_name);
        const sci = normLow(r.scientific_name);
        return vn === 'trăn đất' || sci === 'python bivittatus' || (sci === 'python molurus' && (!vn || vn === 'trăn đất'));
      })
      .toArray();
    if (tranRefs.length > 0) {
      const canonical =
        tranRefs.find((r) => normLow(r.scientific_name) === 'python bivittatus') || tranRefs[0];
      const mergedOld: string[] = [];
      const seenOld = new Set<string>();
      const pushOld = (v?: string) => {
        const clean = String(v || '').trim();
        const low = normLow(clean);
        if (!low || low === 'python bivittatus' || seenOld.has(low)) return;
        seenOld.add(low);
        mergedOld.push(clean);
      };
      for (const r of tranRefs) {
        for (const o of r.old_scientific_names || []) pushOld(o);
      }
      pushOld('Python molurus');
      const curOld = (canonical.old_scientific_names || []).map((x) => normLow(x));
      const oldChanged =
        curOld.length !== mergedOld.length ||
        mergedOld.some((m, idx) => normLow(m) !== curOld[idx]);
      const needsFix =
        canonical.vietnamese_name !== 'Trăn đất' ||
        canonical.scientific_name !== 'Python bivittatus' ||
        oldChanged ||
        canonical.vn_group !== 'IIB' ||
        Boolean(canonical.vn_priority) !== false ||
        canonical.cites_appendix !== 'II';
      if (needsFix) {
        await db.classification_refs.update(canonical.id, {
          vietnamese_name: 'Trăn đất',
          scientific_name: 'Python bivittatus',
          old_scientific_names: mergedOld,
          vn_group: 'IIB',
          vn_priority: false,
          cites_appendix: 'II',
          updated_at: now,
          version: (canonical.version || 1) + 1,
          sync_status: 'pending'
        });
      }
      for (const dup of tranRefs) {
        if (dup.id === canonical.id) continue;
        await db.classification_refs.update(dup.id, {
          is_deleted: true,
          updated_at: now,
          version: (dup.version || 1) + 1,
          sync_status: 'pending'
        });
      }
    }

    const tranSpecies = await db.species
      .filter((s) => {
        if (s.is_deleted) return false;
        const vn = normLow(s.vietnamese_name);
        const sci = normLow(s.scientific_name);
        return vn === 'trăn đất' || sci === 'python bivittatus' || (sci === 'python molurus' && (!vn || vn === 'trăn đất'));
      })
      .toArray();
    for (const sp of tranSpecies) {
      const mergedOld: string[] = [];
      const seenOld = new Set<string>();
      const pushOld = (v?: string) => {
        const clean = String(v || '').trim();
        const low = normLow(clean);
        if (!low || low === 'python bivittatus' || seenOld.has(low)) return;
        seenOld.add(low);
        mergedOld.push(clean);
      };
      for (const o of sp.old_scientific_names || []) pushOld(o);
      pushOld('Python molurus');
      const curOld = (sp.old_scientific_names || []).map((x) => normLow(x));
      const oldChanged =
        curOld.length !== mergedOld.length ||
        mergedOld.some((m, idx) => normLow(m) !== curOld[idx]);
      const needsFix =
        sp.scientific_name !== 'Python bivittatus' ||
        oldChanged ||
        sp.vn_classification !== 'IIB' ||
        sp.cites_appendix !== 'II';
      if (needsFix) {
        await db.species.update(sp.id, {
          scientific_name: 'Python bivittatus',
          old_scientific_names: mergedOld,
          vn_classification: 'IIB',
          cites_appendix: 'II',
          updated_at: now,
          version: (sp.version || 1) + 1,
          sync_status: 'pending'
        });
      }
    }
  }

  // 4. Seed breeding_purposes if empty & sync names-only into field_registry (breeding_purpose)
  const purposeCount = await db.breeding_purposes.count();
  if (purposeCount === 0) {
    const purposeRecords: BreedingPurposeRecord[] = DEFAULT_BREEDING_PURPOSES.map((p) => ({
      ...createBaseMeta({ id: `purpose-${p.code}`, created_at: seedTs, updated_at: seedTs, sync_status: 'synced' }),
      code: p.code,
      name: p.name,
      description: p.description
    }));
    await db.breeding_purposes.bulkPut(purposeRecords);
  }
  await syncBreedingPurposesToFieldRegistry();
  await syncVnOptionsFromData();

  // 5. Seed default app branding settings if empty (version: 0, epoch 1970, is_customized: false so fresh devices NEVER overwrite customized branding!)
  const branding = await db.app_settings.get('branding');
  if (!branding) {
    const defaultBranding = {
      ...createBaseMeta({
        id: 'branding',
        created_at: DEFAULT_APP_EPOCH,
        updated_at: DEFAULT_APP_EPOCH,
        version: 0,
        sync_status: 'synced'
      }),
      key: 'branding',
      app_name: DEFAULT_APP_NAME,
      app_subtitle: DEFAULT_APP_SUBTITLE,
      logo_base64: null,
      is_customized: false
    };
    await db.app_settings.put(defaultBranding);
    mirrorBrandingToLocalStorage(defaultBranding);
  } else {
    const customized = isCustomizedBranding(branding);
    const needsSubFix =
      branding.app_subtitle === 'Offline-first · Kiểm lâm Việt Nam' ||
      branding.app_subtitle === 'Offline-first · Kiểm lâm VN';
    if (!customized && (branding.is_customized !== false || (branding.version || 0) !== 0 || branding.updated_at !== DEFAULT_APP_EPOCH || needsSubFix)) {
      const normalizedDefault = {
        ...branding,
        app_subtitle: DEFAULT_APP_SUBTITLE,
        is_customized: false,
        version: 0,
        updated_at: DEFAULT_APP_EPOCH,
        sync_status: 'synced' as const
      };
      await db.app_settings.put(normalizedDefault);
      mirrorBrandingToLocalStorage(normalizedDefault);
    } else if (customized && (branding.is_customized !== true || needsSubFix)) {
      const normalizedCustom = {
        ...branding,
        app_subtitle: needsSubFix ? DEFAULT_APP_SUBTITLE : branding.app_subtitle || DEFAULT_APP_SUBTITLE,
        is_customized: true,
        version: Math.max(2, Number(branding.version || 1)),
        updated_at: branding.updated_at || new Date().toISOString(),
        sync_status: 'pending' as const
      };
      await db.app_settings.put(normalizedCustom);
      mirrorBrandingToLocalStorage(normalizedCustom);
    } else {
      mirrorBrandingToLocalStorage(branding);
    }
  }

  // 6. Seed default report templates
  const tplCount = await db.report_templates.count();
  if (tplCount === 0) {
    await db.report_templates.bulkPut([
      {
        ...createBaseMeta({ id: 'tpl-quarterly-general', created_at: seedTs, updated_at: seedTs, sync_status: 'synced' }),
        template_code: 'BC-QUY-01',
        name: 'Báo cáo định kỳ hàng Quý tình hình gây nuôi ĐVHD',
        period_type: 'Quý',
        selected_metrics: [
          'active_facilities',
          'coded_facilities',
          'uncoded_facilities',
          'total_species',
          'total_individuals',
          'group_ib_individuals',
          'group_iib_individuals',
          'tx_imports',
          'tx_exports',
          'violations_total'
        ],
        due_day_note: 'Trước ngày 25 tháng cuối Quý',
        description: 'Tổng hợp số lượng cơ sở, loài, cá thể và biến động nhập/xuất trong kỳ theo Thông tư 85/2025/TT-BNNMT.'
      },
      {
        ...createBaseMeta({ id: 'tpl-biannual-cites', created_at: seedTs, updated_at: seedTs, sync_status: 'synced' }),
        template_code: 'BC-6TH-CITES',
        name: 'Báo cáo 6 tháng quản lý loài nguy cấp, quý, hiếm & CITES',
        period_type: '6 tháng',
        selected_metrics: [
          'active_facilities',
          'coded_facilities',
          'revoked_facilities',
          'group_ib_individuals',
          'group_iib_individuals',
          'cites_i_species',
          'violations_pending'
        ],
        due_day_note: 'Trước ngày 15/06 và 15/12 hàng năm',
        description: 'Phục vụ rà soát mã số cơ sở nuôi nhóm IB, IIB và Phụ lục CITES I, II.'
      },
      {
        ...createBaseMeta({ id: 'tpl-annual-summary', created_at: seedTs, updated_at: seedTs, sync_status: 'synced' }),
        template_code: 'BC-NAM-TH',
        name: 'Báo cáo tổng kết Năm công tác quản lý cơ sở nuôi & xử lý vi phạm',
        period_type: 'Năm',
        selected_metrics: [
          'active_facilities',
          'inactive_facilities',
          'total_species',
          'total_individuals',
          'tx_births',
          'tx_imports',
          'tx_exports',
          'violations_total',
          'violations_resolved'
        ],
        due_day_note: 'Trước ngày 20/12 hàng năm',
        description: 'Báo cáo tổng hợp toàn diện cuối năm cho Chi cục Kiểm lâm.'
      }
    ]);
  }

  const syncMeta = await db.sync_metadata.get('sync-primary');
  if (!syncMeta) {
    await db.sync_metadata.put({
      ...createBaseMeta({ id: 'sync-primary', created_at: seedTs, updated_at: seedTs, sync_status: 'synced' }),
      key: 'primary',
      drive_file_id: '',
      drive_folder_id: '',
      last_synced_at: '',
      last_modified_time: '',
      device_name: 'Thiết bị Kiểm lâm #1',
      auto_sync: true
    });
  }

  // 7. Seed & maintain real legal_documents chain (2 ACTIVE + 2 REAL PENDING_EFFECTIVE — ZERO fictional species!)
  const nowLegal = new Date().toISOString();
  const todayLegalISO = nowLegal.slice(0, 10);
  const REAL_POLICY_66 =
    'Thay thế toàn bộ Thông tư 85/2025/TT-BNNMT; gồm 5 chương, 39 điều; cập nhật Phụ lục I loài nguy cấp, quý, hiếm theo 3 nhóm (Ưu tiên bảo vệ / IA-IB / IIA-IIB); Phụ lục II CITES; Phụ lục III gồm 35 biểu mẫu mới.';
  const REAL_POLICY_COP20_2027 =
    'Mốc áp dụng muộn 18 tháng sau Hội nghị CITES CoP20 (hiệu lực từ 05/06/2027), bổ sung 8 nhóm loài thực tế vào Phụ lục II CITES.';

  const legalDocCount = await db.legal_documents.count();
  if (legalDocCount === 0) {
    await db.legal_documents.bulkPut([
      {
        ...createBaseMeta({ id: 'ldoc-85-2025-tt-bnnmt', created_at: seedTs, updated_at: seedTs, sync_status: 'synced' }),
        code: '85/2025/TT-BNNMT',
        domain: 'VN_APPENDIX',
        title: 'Thông tư 85/2025/TT-BNNMT quy định danh mục loài nguy cấp, quý, hiếm và quản lý gây nuôi ĐVHD',
        issued_date: '2025-12-31',
        effective_date: '2026-01-01',
        relation_type: 'BASE',
        status: 'ACTIVE',
        applied_at: '2026-01-01T00:00:00.000Z'
      },
      {
        ...createBaseMeta({ id: 'ldoc-66-2026-tt-bnnmt', created_at: seedTs, updated_at: seedTs, sync_status: 'synced' }),
        code: '66/2026/TT-BNNMT',
        domain: 'VN_APPENDIX',
        title: 'Thông tư quy định về Danh mục, chế độ quản lý loài nguy cấp, quý, hiếm và thực thi Công ước CITES',
        issued_date: '2026-11-28',
        effective_date: '2027-01-15',
        relation_type: 'REPLACES',
        target_doc_code: '85/2025/TT-BNNMT',
        policy_changes: REAL_POLICY_66,
        status: '2027-01-15' <= todayLegalISO ? 'READY_TO_APPLY' : 'PENDING_EFFECTIVE'
      },
      {
        ...createBaseMeta({ id: 'ldoc-cites-cop20', created_at: seedTs, updated_at: seedTs, sync_status: 'synced' }),
        code: 'CITES-CoP20',
        domain: 'CITES_APPENDIX',
        title: 'Phụ lục CITES cập nhật theo Hội nghị các nước thành viên CoP20 (hiệu lực chính)',
        issued_date: '2025-12-05',
        effective_date: '2026-03-05',
        relation_type: 'BASE',
        status: 'ACTIVE',
        applied_at: '2026-03-05T00:00:00.000Z'
      },
      {
        ...createBaseMeta({ id: 'ldoc-cites-cop20-delayed', created_at: seedTs, updated_at: seedTs, sync_status: 'synced' }),
        code: 'CITES-CoP20-2027',
        domain: 'CITES_APPENDIX',
        title: 'Phụ lục CITES CoP20 — Mốc áp dụng muộn 18 tháng',
        issued_date: '2025-12-05',
        effective_date: '2027-06-05',
        relation_type: 'AMENDS',
        target_doc_code: 'CITES-CoP20',
        policy_changes: REAL_POLICY_COP20_2027,
        status: '2027-06-05' <= todayLegalISO ? 'READY_TO_APPLY' : 'PENDING_EFFECTIVE'
      }
    ]);
  } else {
    // One-time migration: restore the 2 real pending documents with accurate titles & policy_changes
    // and purge any old mock proposals containing the 6 fictional species
    const MIGRATION_KEY = 'wf_legal_real_v2_restored';
    if (!localStorage.getItem(MIGRATION_KEY)) {
      const doc66 = await db.legal_documents.get('ldoc-66-2026-tt-bnnmt');
      if (!doc66 || (doc66.status !== 'APPLIED' && doc66.status !== 'ACTIVE')) {
        await db.legal_documents.put({
          ...createBaseMeta({ id: 'ldoc-66-2026-tt-bnnmt', sync_status: 'pending' }),
          code: '66/2026/TT-BNNMT',
          domain: 'VN_APPENDIX',
          title: 'Thông tư quy định về Danh mục, chế độ quản lý loài nguy cấp, quý, hiếm và thực thi Công ước CITES',
          issued_date: '2026-11-28',
          effective_date: '2027-01-15',
          relation_type: 'REPLACES',
          target_doc_code: '85/2025/TT-BNNMT',
          policy_changes: REAL_POLICY_66,
          status: '2027-01-15' <= todayLegalISO ? 'READY_TO_APPLY' : 'PENDING_EFFECTIVE',
          is_deleted: false,
          version: (doc66?.version || 1) + 1
        });
      }
      const docCop20 = await db.legal_documents.get('ldoc-cites-cop20-delayed');
      if (!docCop20 || (docCop20.status !== 'APPLIED' && docCop20.status !== 'ACTIVE')) {
        await db.legal_documents.put({
          ...createBaseMeta({ id: 'ldoc-cites-cop20-delayed', sync_status: 'pending' }),
          code: 'CITES-CoP20-2027',
          domain: 'CITES_APPENDIX',
          title: 'Phụ lục CITES CoP20 — Mốc áp dụng muộn 18 tháng',
          issued_date: '2025-12-05',
          effective_date: '2027-06-05',
          relation_type: 'AMENDS',
          target_doc_code: 'CITES-CoP20',
          policy_changes: REAL_POLICY_COP20_2027,
          status: '2027-06-05' <= todayLegalISO ? 'READY_TO_APPLY' : 'PENDING_EFFECTIVE',
          is_deleted: false,
          version: (docCop20?.version || 1) + 1
        });
      }

      // Clean old fictional proposals (containing Python bivittatus, Crocodylus siamensis, etc.)
      const FICTIONAL_MARKERS = ['Python bivittatus', 'Paradoxurus hermaphroditus', 'Cuora galbinifrons', 'Varanus salvator', 'Crocodylus siamensis', 'Naja kaouthia'];
      const oldProps = await db.legal_update_proposals.filter((p) => !p.is_deleted && p.status !== 'APPLIED').toArray();
      for (const op of oldProps) {
        if (FICTIONAL_MARKERS.some((m) => (op.changes_json || '').includes(m))) {
          await db.legal_update_proposals.update(op.id, {
            is_deleted: true,
            updated_at: nowLegal,
            version: (op.version || 1) + 1,
            sync_status: 'pending'
          });
        }
      }

      // Clean false-positive cached alerts (70/2026/TT-BNNMT, 39/2026/TT-BNNMT) from localStorage
      try {
        const rawAlerts = localStorage.getItem('wf_legal_detected_alerts');
        if (rawAlerts) {
          const parsed = JSON.parse(rawAlerts);
          if (Array.isArray(parsed)) {
            const cleaned = parsed.filter(
              (a: any) => !['70/2026/TT-BNNMT', '39/2026/TT-BNNMT'].includes(String(a?.id || a?.doc_code || '').toUpperCase())
            );
            localStorage.setItem('wf_legal_detected_alerts', JSON.stringify(cleaned));
          }
        }
      } catch {
        // ignore
      }

      localStorage.setItem(MIGRATION_KEY, '1');
    }

    // Ensure accurate CITES spelling "Holothuria lessoni" (single 'i') in any pending proposal
    const typoProps = await db.legal_update_proposals
      .filter((p) => !p.is_deleted && (p.changes_json || '').includes('Holothuria lessonii'))
      .toArray();
    for (const tp of typoProps) {
      await db.legal_update_proposals.update(tp.id, {
        changes_json: tp.changes_json.replace(/Holothuria lessonii/g, 'Holothuria lessoni').replace(/holothuria lessonii/g, 'holothuria lessoni'),
        updated_at: nowLegal,
        version: (tp.version || 1) + 1,
        sync_status: 'pending'
      });
    }

    // One-time cleanup: purge any CITES-SPECIESPLUS-* records mistakenly written into classification_refs
    // (does NOT touch user species table!) and restore 85/2025/TT-BNNMT as active VN baseline
    const CLEAN_REFS_KEY = 'wf_clean_spplus_refs_v1';
    if (!localStorage.getItem(CLEAN_REFS_KEY)) {
      const badRefs = await db.classification_refs
        .filter((r) => {
          if (r.is_deleted) return false;
          const vnRef = String(r.vn_document_ref || '').toUpperCase();
          const citesRef = String(r.cites_document_ref || '').toUpperCase();
          return vnRef.startsWith('CITES-SPECIESPLUS-') || citesRef.startsWith('CITES-SPECIESPLUS-');
        })
        .toArray();
      for (const br of badRefs) {
        const isPollutedVnOnly =
          String(br.vn_document_ref || '').toUpperCase().startsWith('CITES-SPECIESPLUS-') &&
          (!br.vietnamese_name?.trim() ||
            br.vietnamese_name.trim().toLowerCase() === (br.scientific_name || '').trim().toLowerCase());
        if (isPollutedVnOnly || !br.vn_document_ref || String(br.vn_document_ref).toUpperCase().startsWith('CITES-SPECIESPLUS-')) {
          await db.classification_refs.update(br.id, {
            is_deleted: true,
            updated_at: nowLegal,
            version: (br.version || 1) + 1,
            sync_status: 'pending'
          });
        } else {
          await db.classification_refs.update(br.id, {
            cites_document_ref: undefined,
            updated_at: nowLegal,
            version: (br.version || 1) + 1,
            sync_status: 'pending'
          });
        }
      }

      // Ensure 85/2025/TT-BNNMT is ACTIVE in VN_APPENDIX unless superseded by a real VN circular
      const activeVnDocs = await db.legal_documents
        .filter((d) => !d.is_deleted && d.domain === 'VN_APPENDIX' && d.status === 'ACTIVE')
        .toArray();
      if (activeVnDocs.length === 0) {
        const doc85 = await db.legal_documents.get('ldoc-85-2025-tt-bnnmt');
        if (doc85) {
          await db.legal_documents.update(doc85.id, {
            status: 'ACTIVE',
            is_deleted: false,
            updated_at: nowLegal,
            version: (doc85.version || 1) + 1,
            sync_status: 'pending'
          });
        }
      }
      localStorage.setItem(CLEAN_REFS_KEY, '1');
    }
  }

  // Safe migration: unify "Mã số thuế" -> "Mã số doanh nghiệp/Mã số thuế" in existing field_registry
  const taxFields = await db.field_registry
    .filter((f) => !f.is_deleted && (f.key === 'tax_code_number' || f.key === 'tax_code_issue_date'))
    .toArray();
  const taxNow = new Date().toISOString();
  for (const tf of taxFields) {
    const targetAliases =
      tf.key === 'tax_code_number'
        ? ['Mã số doanh nghiệp', 'Mã số thuế', 'Mã số doanh nghiệp/Mã số thuế', 'MSDN', 'MST']
        : ['Ngày cấp MST', 'Ngày cấp MSDN', 'Ngày cấp Mã số doanh nghiệp'];
    const mergedAliases = [...new Set([...(tf.aliases || []), ...targetAliases])];
    const needsGroupFix = tf.group_l1 === 'Mã số thuế' || !tf.group_l1;
    const needsAliasFix = mergedAliases.length !== (tf.aliases || []).length;
    if (needsGroupFix || needsAliasFix) {
      await db.field_registry.update(tf.id, {
        group_l1: needsGroupFix ? 'Mã số doanh nghiệp/Mã số thuế' : tf.group_l1,
        aliases: mergedAliases,
        legacy_names: [...new Set([...(tf.legacy_names || []), 'Mã số thuế'])],
        updated_at: taxNow,
        version: (tf.version || 0) + 1,
        sync_status: 'pending'
      });
    }
  }

  // Safe migration: unify owner_id_number & owner_id_issue_date under Chủ sở hữu > Định danh/CCCD > (Số, Ngày cấp)
  const ownerIdFields = await db.field_registry
    .filter(
      (f) =>
        !f.is_deleted &&
        (f.entity_type || 'facility') === 'facility' &&
        (f.key === 'owner_id_number' || f.key === 'owner_id_issue_date')
    )
    .toArray();
  for (const ofld of ownerIdFields) {
    const targetLabel = ofld.key === 'owner_id_number' ? 'Số' : 'Ngày cấp';
    if (ofld.group_l1 !== 'Chủ sở hữu' || ofld.group_l2 !== 'Định danh/CCCD' || ofld.label !== targetLabel) {
      await db.field_registry.update(ofld.id, {
        group_l1: 'Chủ sở hữu',
        group_l2: 'Định danh/CCCD',
        label: targetLabel,
        updated_at: new Date().toISOString(),
        version: (ofld.version || 0) + 1,
        sync_status: 'pending'
      });
    }
  }

  // Safe migration: remove legacy facility-level `farming_forms` core field (auto-aggregated from per-species `farming_form`)
  const legacyFarmingFormFields = await db.field_registry
    .filter((f) => !f.is_deleted && (f.entity_type || 'facility') === 'facility' && f.key === 'farming_forms')
    .toArray();
  for (const lf of legacyFarmingFormFields) {
    await db.field_registry.update(lf.id, {
      is_deleted: true,
      updated_at: new Date().toISOString(),
      version: (lf.version || 0) + 1,
      sync_status: 'pending'
    });
  }

  // Safe migration: ensure core fields for Mẫu 41 ("Mã số Ban Thư ký CITES") exist in field_registry
  const existingFacKeys = new Set(
    (await db.field_registry.filter((f) => !f.is_deleted && (f.entity_type || 'facility') === 'facility').toArray()).map(
      (f) => f.key
    )
  );
  const newCoreFacFields: Array<Omit<FieldRegistryRecord, keyof ReturnType<typeof createBaseMeta>>> = [
    {
      entity_type: 'facility',
      key: 'cites_secretariat_code',
      label: 'Mã số Ban Thư ký CITES',
      group_l1: 'Mã số Ban Thư ký CITES (Phụ lục I XK)',
      group_l2: null,
      data_type: 'text',
      required: false,
      options: [],
      aliases: ['Mã Ban Thư ký CITES', 'Mã số CITES xuất khẩu thương mại'],
      legacy_names: [],
      is_system_locked: false,
      order: 65
    },
    {
      entity_type: 'facility',
      key: 'cites_secretariat_issue_date',
      label: 'Ngày cấp',
      group_l1: 'Mã số Ban Thư ký CITES (Phụ lục I XK)',
      group_l2: null,
      data_type: 'date',
      required: false,
      options: [],
      aliases: ['Ngày cấp mã Ban Thư ký CITES'],
      legacy_names: [],
      is_system_locked: false,
      order: 66
    }
  ];
  for (const nf of newCoreFacFields) {
    if (!existingFacKeys.has(nf.key)) {
      await upsertFieldRegistryByKey([
        {
          ...createBaseMeta({ id: getCanonicalFieldRegistryId('facility', nf.key), sync_status: 'pending' }),
          ...nf,
          is_core: true
        }
      ]);
    }
  }

  // Bảo vệ cuối: đảm bảo không còn bản lặp thừa nào sau khi seed & migration
  await deduplicateFieldRegistry();
  await cleanupDuplicateLabelCustomFields();

  return { registrySeeded, refsSeeded };
}

/**
 * Restore ONLY original labels and clear legacy_names while PRESERVING user-defined aliases
 * (Requirement #2)
 */
/**
 * Syncs breeding_purposes names ONLY (without code prefixes like "(T)") into field_registry (breeding_purpose)
 * so Core Data, Filter Chips, Forms, and Excel templates stay 100% unified.
 */
export async function syncBreedingPurposesToFieldRegistry(): Promise<void> {
  const purposes = await db.breeding_purposes.filter((p) => !p.is_deleted).toArray();
  const namesOnly = [...new Set(purposes.map((p) => p.name?.trim()).filter(Boolean) as string[])];
  if (namesOnly.length === 0) return;

  const targetFields = await db.field_registry
    .filter((f) => !f.is_deleted && (f.key === 'breeding_purpose' || f.key === 'purpose'))
    .toArray();
  const now = new Date().toISOString();
  for (const field of targetFields) {
    await db.field_registry.update(field.id, {
      options: namesOnly,
      updated_at: now,
      version: (field.version || 1) + 1
    });
  }
}

/**
 * Identifies the 3 unified Vietnam legal classification fields across entities:
 * 1. facility -> vn_classification ("Phân loại Việt Nam")
 * 2. species -> vn_classification ("Phân loại pháp lý Việt Nam")
 * 3. vn_classification -> vn_group ("Nhóm pháp lý VN")
 */
export function isUnifiedVnClassificationField(
  f: Pick<FieldRegistryRecord, 'entity_type' | 'key'>
): boolean {
  const entity = f.entity_type || 'facility';
  return (
    (entity === 'facility' && f.key === 'vn_classification') ||
    (entity === 'species' && f.key === 'vn_classification') ||
    (entity === 'vn_classification' && f.key === 'vn_group')
  );
}

/**
 * Synchronizes changes made to ANY 1 of the 3 Vietnam classification fields
 * (manual edit or spreadsheet import) to ALL 3 fields in field_registry.
 */
export async function syncUnifiedVnClassificationFields(patch: {
  options?: string[];
  aliases?: string[];
  data_type?: string;
  label?: string;
  sourceFieldId?: string;
}): Promise<number> {
  const fields = await db.field_registry
    .filter((f) => !f.is_deleted && isUnifiedVnClassificationField(f))
    .toArray();
  if (fields.length === 0) return 0;

  const now = new Date().toISOString();
  let updatedCount = 0;

  for (const f of fields) {
    if (patch.sourceFieldId && f.id === patch.sourceFieldId) continue;

    const updates: Partial<FieldRegistryRecord> = {
      updated_at: now,
      version: (f.version || 1) + 1,
      sync_status: 'pending'
    };
    let changed = false;

    if (patch.options !== undefined) {
      const cleanOpts = [...new Set(patch.options.map((o) => o.trim()).filter(Boolean))];
      if (JSON.stringify(f.options || []) !== JSON.stringify(cleanOpts)) {
        updates.options = cleanOpts;
        changed = true;
      }
    }

    if (patch.aliases !== undefined) {
      const cleanAliases = [...new Set(patch.aliases.map((a) => a.trim()).filter(Boolean))];
      if (JSON.stringify(f.aliases || []) !== JSON.stringify(cleanAliases)) {
        updates.aliases = cleanAliases;
        changed = true;
      }
    }

    if (patch.data_type !== undefined && f.data_type !== patch.data_type) {
      updates.data_type = patch.data_type;
      changed = true;
    }

    if (patch.label !== undefined && patch.label.trim() && f.label !== patch.label.trim()) {
      const legacy = new Set(f.legacy_names || []);
      legacy.add(f.label);
      updates.label = patch.label.trim();
      updates.default_label = f.default_label || f.label;
      updates.legacy_names = [...legacy];
      changed = true;
    }

    if (changed) {
      await db.field_registry.update(f.id, updates);
      updatedCount++;
    }
  }

  return updatedCount;
}

/**
 * Merges VN classification values from classification_refs, species, and optional imported values
 * into the options of ALL 3 unified Vietnam classification fields in field_registry.
 */
export async function syncVnOptionsFromData(extraOptions: string[] = []): Promise<number> {
  const [fields, refs, species] = await Promise.all([
    db.field_registry.filter((f) => !f.is_deleted && isUnifiedVnClassificationField(f)).toArray(),
    db.classification_refs.filter((r) => !r.is_deleted).toArray(),
    db.species.filter((s) => !s.is_deleted).toArray()
  ]);
  if (fields.length === 0) return 0;

  const optionSet = new Set<string>();
  fields.forEach((f) => (f.options || []).forEach((o) => o?.trim() && optionSet.add(o.trim())));
  refs.forEach((r) => r.vn_group?.trim() && optionSet.add(r.vn_group.trim()));
  species.forEach((s) => s.vn_classification?.trim() && optionSet.add(s.vn_classification.trim()));
  extraOptions.forEach((o) => o?.trim() && optionSet.add(o.trim()));

  const mergedOptions = [...optionSet];
  if (mergedOptions.length === 0) return 0;

  return syncUnifiedVnClassificationFields({ options: mergedOptions });
}

export async function resetEntityLabelsPreserveAliases(entityType?: FieldEntityType): Promise<number> {
  const all = await db.field_registry
    .filter((f) => !f.is_deleted && (!entityType || (f.entity_type || 'facility') === entityType))
    .toArray();
  const now = new Date().toISOString();
  let updatedCount = 0;

  for (const f of all) {
    const targetLabel = f.default_label || f.label;
    if (f.label !== targetLabel || (f.legacy_names && f.legacy_names.length > 0)) {
      await db.field_registry.update(f.id, {
        label: targetLabel,
        legacy_names: [],
        // aliases are intentionally preserved!
        updated_at: now,
        version: (f.version || 1) + 1,
        sync_status: 'pending'
      });
      updatedCount++;
    }
  }
  return updatedCount;
}

function withBase<T extends Record<string, any>>(item: T): T & BaseEntity {
  const now = new Date().toISOString();
  return {
    ...item,
    id: item.id || crypto.randomUUID(),
    created_at: item.created_at || now,
    updated_at: item.updated_at || now,
    version: typeof item.version === 'number' ? item.version : 1,
    is_deleted: Boolean(item.is_deleted),
    sync_status: item.sync_status || 'synced'
  };
}

function generateDynamicSampleValue(field: FieldRegistryRecord, idx: number): any {
  if (field.options && field.options.length > 0) {
    return field.options[idx % field.options.length];
  }
  switch (field.data_type) {
    case 'number':
      return 10 + (idx + 1) * 5;
    case 'date':
      return `2025-${String((idx % 9) + 1).padStart(2, '0')}-${String(10 + (idx % 15)).padStart(2, '0')}`;
    case 'boolean':
      return idx % 2 === 0 ? 'Có' : 'Không';
    case 'coordinate':
      return Number((20.8 + idx * 0.015).toFixed(5));
    default:
      return `Mẫu ${field.label} #${idx + 1}`;
  }
}

function enrichFullFacilitySample(f: any, idx: number, facRegistry: FieldRegistryRecord[]): Facility {
  const base = withBase(f) as Facility;
  if (!base.commune || !base.province) {
    const parts = String(base.address_full || '')
      .split(',')
      .map((s) => s.trim())
      .filter(Boolean);
    if (parts.length >= 3) {
      base.village = base.village || parts[0];
      base.commune = base.commune || parts[parts.length - 2];
      base.province = base.province || parts[parts.length - 1];
    } else if (parts.length === 2) {
      base.commune = base.commune || parts[0];
      base.province = base.province || parts[1];
    }
  }
  base.province = base.province || 'Hải Phòng';
  base.commune = base.commune || 'Xã An Đồng';
  base.village = base.village || `Thôn ${(idx % 5) + 1}`;
  base.address_full = base.address_full || `Số ${12 + idx * 3} đường liên xã, khu trang trại ${(idx % 3) + 1}`;

  // Full Owner fields including Tỉnh/TP & ngày cấp CCCD
  base.owner_cccd = base.owner_cccd || `03108${String(1000000 + idx * 12345).slice(0, 7)}`;
  base.owner_cccd_issue_date = base.owner_cccd_issue_date || `2021-0${(idx % 9) + 1}-15`;
  base.owner_phone = base.owner_phone || `091234${String(5600 + idx * 17).slice(0, 4)}`;
  base.owner_province = base.owner_province || base.province;
  base.owner_commune = base.owner_commune || base.commune;
  base.owner_village = base.owner_village || base.village;
  base.owner_address_detail = base.owner_address_detail || `Số ${20 + idx * 2} ngõ ${idx + 1}`;

  // Full Direct Manager fields including Tỉnh/TP
  base.manager_name = base.manager_name || (base.owner_is_manager ? base.owner_name : `Trần Văn Quản ${idx + 1}`);
  base.manager_phone = base.manager_phone || (base.owner_is_manager ? base.owner_phone : `098765${String(4300 + idx * 13).slice(0, 4)}`);
  base.manager_cccd = base.manager_cccd || (base.owner_is_manager ? base.owner_cccd : `03109${String(2000000 + idx * 11111).slice(0, 7)}`);
  base.manager_cccd_issue_date = base.manager_cccd_issue_date || `2022-0${(idx % 9) + 1}-20`;
  base.manager_province = base.manager_province || base.owner_province;
  base.manager_commune = base.manager_commune || base.owner_commune;
  base.manager_village = base.manager_village || base.owner_village;
  base.manager_address_detail = base.manager_address_detail || base.owner_address_detail;

  // Business Reg & Tax Code (separated)
  base.business_reg_number = base.business_reg_number || `02A80${String(1000 + idx * 37)}`;
  base.business_reg_issue_date = base.business_reg_issue_date || `2023-0${(idx % 8) + 1}-10`;
  base.owner_tax_code = base.owner_tax_code || `0201${String(500000 + idx * 4123)}`;
  base.tax_code_issue_date = base.tax_code_issue_date || `2023-0${(idx % 8) + 1}-12`;

  // Breeding code & CITES code
  if (idx % 2 === 0) {
    base.cites_code = base.cites_code || `A-VN-${501 + idx}`;
    base.cites_code_status = base.cites_code_status || 'Hiện hành';
    base.cites_code_issue_date = base.cites_code_issue_date || '2025-01-15';
  }

  // Dynamic fill for ALL custom / user-modified fields in current field_registry!
  for (const field of facRegistry) {
    if (field.is_custom || (base[field.key] === undefined && !['stt', 'violations'].includes(field.key))) {
      if (base[field.key] === undefined || base[field.key] === null || base[field.key] === '') {
        base[field.key] = generateDynamicSampleValue(field, idx);
      }
    }
  }

  return base;
}

export async function loadSampleTestingData(): Promise<Record<string, number>> {
  const res = await fetch(resolvePublicUrl('/data/wildlife_management_sample.json'));
  if (!res.ok) {
    throw new Error('Không thể tải file dữ liệu mẫu /data/wildlife_management_sample.json');
  }
  const data = await res.json();

  const unitExtras: Record<string, Partial<ManagementUnitRecord>> = {
    'Hạt Kiểm lâm khu vực I': {
      address: 'Số 12 Trần Tất Văn, Kiến An, Hải Phòng',
      leader_name: 'Nguyễn Đức Hùng',
      lat: 20.8095,
      lng: 106.6251
    },
    'Hạt Kiểm lâm khu vực II': {
      address: 'Số 45 Đường 351, An Dương, Hải Phòng',
      leader_name: 'Trần Quang Vinh',
      lat: 20.8582,
      lng: 106.6012
    },
    'Hạt Kiểm lâm khu vực III': {
      address: 'Đường Lý Thánh Tông, Đồ Sơn, Hải Phòng',
      leader_name: 'Lê Minh Tuấn',
      lat: 20.7152,
      lng: 106.7842
    },
    'Đội Kiểm lâm cơ động': {
      address: 'Số 88 Lạch Tray, Ngô Quyền, Hải Phòng',
      leader_name: 'Phạm Hoàng Nam',
      lat: 20.8449,
      lng: 106.6881
    }
  };

  const activeRegistry = await db.field_registry.filter((r) => !r.is_deleted).toArray();
  const facRegistry = activeRegistry.filter((r) => (r.entity_type || 'facility') === 'facility');
  const spRegistry = activeRegistry.filter((r) => r.entity_type === 'species');

  const units: ManagementUnitRecord[] = (data.management_units || []).map((u: any, idx: number) =>
    withBase({ ...u, order: idx + 1, ...(unitExtras[u.name] || {}) })
  );
  const locations: LocationRecord[] = (data.locations || []).map(withBase);
  const species: Species[] = (data.species || []).map((sp: any, idx: number) => {
    const rec = withBase(sp) as Species;
    for (const f of spRegistry) {
      if (f.is_custom && (rec[f.key] === undefined || rec[f.key] === '')) {
        rec[f.key] = generateDynamicSampleValue(f, idx);
      }
    }
    return rec;
  });
  const facilities: Facility[] = (data.facilities || []).map((f: any, idx: number) =>
    enrichFullFacilitySample(f, idx, facRegistry)
  );
  const facilitySpecies: FacilitySpecies[] = (data.facility_species || []).map(withBase);
  const inventory: Inventory[] = (data.inventory || []).map((inv: any) => {
    const rec = withBase(inv) as Inventory;
    rec.total = computeInventoryTotal(rec);
    return rec;
  });
  const transactions: TransactionRecord[] = (data.transactions || []).map(withBase);
  const violations: ViolationRecord[] = (data.violations || []).map(withBase);

  await db.transaction(
    'rw',
    [
      db.management_units,
      db.locations,
      db.species,
      db.facilities,
      db.facility_species,
      db.inventory,
      db.transactions,
      db.violations
    ],
    async () => {
      await db.management_units.bulkPut(units);
      await db.locations.bulkPut(locations);
      await db.species.bulkPut(species);
      await db.facilities.bulkPut(facilities);
      await db.facility_species.bulkPut(facilitySpecies);
      await db.inventory.bulkPut(inventory);
      await db.transactions.bulkPut(transactions);
      await db.violations.bulkPut(violations);
    }
  );

  // Sample owner history & code history & legal documents & photos for facility 1
  if (facilities.length > 0) {
    const fac1 = '40000000-0001-4000-8000-000000000001';
    if ((await db.facility_owner_history.count()) === 0) {
      await db.facility_owner_history.put({
        ...createBaseMeta({ id: 'oh-sample-01', sync_status: 'synced' }),
        facility_id: fac1,
        owner_name: 'Nguyễn Văn Khải (Chủ tiền nhiệm)',
        owner_cccd: '031055009911',
        owner_phone: '0912000111',
        owner_address: 'Số 18 đường Trần Hưng Đạo, Thôn 2, Xã An Đồng, Hải Phòng',
        from_period: '2018',
        to_period: '04/2024',
        note: 'Chuyển nhượng quyền quản lý cơ sở cho con trai'
      });
    }
    if ((await db.facility_code_history.count()) === 0) {
      await db.facility_code_history.bulkPut([
        {
          ...createBaseMeta({ id: 'ch-sample-01', sync_status: 'synced' }),
          facility_id: fac1,
          code_type: 'Mã số nuôi trồng',
          code_number: 'VN-HP-001',
          event_type: 'Cấp mới',
          event_date: '2024-05-10',
          document_ref: 'GCN-105/KL-HP',
          note: 'Cấp mã cơ sở nuôi sinh sản thương mại'
        },
        {
          ...createBaseMeta({ id: 'ch-sample-02', sync_status: 'synced' }),
          facility_id: fac1,
          code_type: 'Mã CITES BTĐDSH',
          code_number: 'A-VN-501',
          event_type: 'Cấp mới',
          event_date: '2025-01-15',
          document_ref: 'CITES-VN/2025-01',
          note: 'Đăng ký cơ sở nuôi loài Phụ lục I CITES'
        }
      ]);
    }
    if ((await db.documents.count()) === 0) {
      await db.documents.bulkPut([
        {
          ...createBaseMeta({ id: 'doc-sample-01', sync_status: 'synced' }),
          facility_id: fac1,
          doc_type: 'license',
          doc_category: 'CITES',
          doc_number: 'GCN-105/KL-HP',
          issue_date: '2024-05-10',
          authority: 'Chi cục Kiểm lâm Hải Phòng',
          expiry_date: '2029-05-10',
          species_id: '30000000-0001-4000-8000-000000000001',
          transaction_id: '70000000-0001-4000-8000-000000000001',
          file_name: 'GCN_MaSoCoSo_VN-HP-001.jpg',
          mime_type: 'image/jpeg',
          page_count: 2,
          drive_file_id: 'drive-demo-hp001',
          drive_url: 'https://drive.google.com/drive/my-drive',
          drive_folder: 'DOCUMENTS',
          note: 'Ảnh nén 2 trang giấy chứng nhận mã số cơ sở nuôi (<= 2.000 px)'
        },
        {
          ...createBaseMeta({ id: 'photo-sample-01', sync_status: 'synced' }),
          facility_id: fac1,
          doc_type: 'photo',
          title: 'Khu chuồng nuôi Cá sấu nước ngọt - Khu A',
          captured_date: '2026-11-15',
          file_name: 'chuong_ca_sau_khu_A.jpg',
          mime_type: 'image/jpeg',
          drive_file_id: 'drive-photo-001',
          drive_url: 'https://drive.google.com/drive/my-drive',
          drive_folder: 'PHOTOS',
          note: 'Kiểm tra thực địa đợt Quý IV/2026, hàng rào bảo vệ đạt chuẩn'
        }
      ]);
    }
  }

  await logAudit(
    'LOAD_SAMPLE_DATA',
    'system',
    'sample-dataset',
    `Đã nạp dữ liệu mẫu kiểm thử (${facilities.length} cơ sở, ${species.length} loài, ${transactions.length} giao dịch, ${violations.length} vi phạm)`
  );

  await runDataAudit();

  return {
    facilities: facilities.length,
    species: species.length,
    inventory: inventory.length,
    transactions: transactions.length,
    violations: violations.length
  };
}

export async function runDataAudit(): Promise<DataWarningRecord[]> {
  const [facilities, species, facilitySpecies, inventories, transactions, violations, existingWarnings] =
    await Promise.all([
      db.facilities.filter((x) => !x.is_deleted).toArray(),
      db.species.filter((x) => !x.is_deleted).toArray(),
      db.facility_species.filter((x) => !x.is_deleted).toArray(),
      db.inventory.filter((x) => !x.is_deleted).toArray(),
      db.transactions.filter((x) => !x.is_deleted).toArray(),
      db.violations.filter((x) => !x.is_deleted).toArray(),
      db.data_warnings.toArray()
    ]);

  const existingMap = new Map(existingWarnings.map((w) => [w.id, w]));
  const detected = new Map<string, DataWarningRecord>();

  const speciesById = new Map(species.map((s) => [s.id, s]));
  const invTotalByFacSp = new Map<string, number>();
  for (const inv of inventories) {
    const key = `${inv.facility_id}::${inv.species_id}`;
    invTotalByFacSp.set(key, (invTotalByFacSp.get(key) || 0) + (inv.total || 0));
  }
  const speciesIdsByFac = new Map<string, Set<string>>();
  for (const fs of facilitySpecies) {
    if (!speciesIdsByFac.has(fs.facility_id)) speciesIdsByFac.set(fs.facility_id, new Set());
    speciesIdsByFac.get(fs.facility_id)!.add(fs.species_id);
  }
  for (const inv of inventories) {
    if (!speciesIdsByFac.has(inv.facility_id)) speciesIdsByFac.set(inv.facility_id, new Set());
    speciesIdsByFac.get(inv.facility_id)!.add(inv.species_id);
  }

  const formatFacilityAddress = (f: Facility): string =>
    [f.address_full, f.village, f.commune, f.province].map((x) => String(x || '').trim()).filter(Boolean).join(', ') ||
    'Chưa có địa chỉ';

  const formatFacilitySpecies = (facId: string): string => {
    const spIds = [...(speciesIdsByFac.get(facId) || [])];
    if (spIds.length === 0) return 'Chưa ghi nhận loài nuôi';
    const parts = spIds.slice(0, 5).map((sid) => {
      const sp = speciesById.get(sid);
      const name = sp?.vietnamese_name || sp?.scientific_name || sid;
      const qty = invTotalByFacSp.get(`${facId}::${sid}`);
      return qty !== undefined ? `${name} (${qty})` : name;
    });
    return spIds.length > 5 ? `${parts.join(', ')} (+${spIds.length - 5} loài)` : parts.join(', ');
  };

  const facilityById = new Map(facilities.map((f) => [f.id, f]));

  const pushWarning = (
    keySuffix: string,
    params: Omit<DataWarningRecord, keyof BaseEntity | 'status' | 'ignore_reason'>
  ) => {
    const id = `warn-${params.rule_code}-${keySuffix}`;
    const prev = existingMap.get(id);
    const now = new Date().toISOString();
    const status =
      params.severity === 'critical'
        ? 'open'
        : prev?.status === 'ignored'
          ? 'ignored'
          : 'open';

    let finalMessage = params.message;
    if (params.entity_table === 'facilities' && !finalMessage.includes('Địa chỉ:')) {
      const facObj = facilityById.get(params.entity_id);
      if (facObj) {
        finalMessage = `${finalMessage} | Địa chỉ: ${formatFacilityAddress(facObj)} | Loài nuôi: ${formatFacilitySpecies(facObj.id)}`;
      }
    }

    detected.set(id, {
      id,
      created_at: prev?.created_at || now,
      updated_at: now,
      version: (prev?.version ?? 0) + 1,
      is_deleted: false,
      sync_status: 'pending',
      ...params,
      message: finalMessage,
      status,
      ignore_reason: status === 'ignored' ? prev?.ignore_reason : undefined
    });
  };

  const activeCodeMap = new Map<string, Facility[]>();
  const nameAddrMap = new Map<string, Facility[]>();

  for (const f of facilities) {
    if (!f.facility_name?.trim()) {
      pushWarning(f.id, {
        rule_code: 'FAC_03',
        category: 'facility',
        severity: 'critical',
        entity_table: 'facilities',
        entity_id: f.id,
        entity_label: f.facility_code || f.id,
        field_key: 'facility_name',
        message: 'Tên cơ sở bị bỏ trống',
        suggestion: 'Bổ sung tên cơ sở nuôi hợp lệ'
      });
    }

    if (f.facility_code?.trim()) {
      const code = f.facility_code.trim().toUpperCase();
      if (f.activity_status === 'Đang hoạt động' || f.activity_status === 'Hoạt động') {
        activeCodeMap.set(code, [...(activeCodeMap.get(code) || []), f]);
      }
    }

    const naKey = `${(f.facility_name || '').trim().toLowerCase()}|${(f.address_full || '').trim().toLowerCase()}`;
    if (f.facility_name && f.address_full) {
      nameAddrMap.set(naKey, [...(nameAddrMap.get(naKey) || []), f]);
    }

    if (f.lat === null || f.lng === null || f.lat === undefined || f.lng === undefined) {
      pushWarning(`${f.id}-gps`, {
        rule_code: 'FAC_11',
        category: 'facility',
        severity: 'warning',
        entity_table: 'facilities',
        entity_id: f.id,
        entity_label: f.facility_name || f.id,
        field_key: 'lat',
        message: 'Thiếu tọa độ GPS của cơ sở nuôi',
        suggestion: 'Mở chi tiết cơ sở và lấy GPS hoặc nhập tọa độ'
      });
    } else if (Math.abs(f.lat) > 90 || Math.abs(f.lng) > 180) {
      pushWarning(`${f.id}-gps-range`, {
        rule_code: 'FAC_05',
        category: 'facility',
        severity: 'critical',
        entity_table: 'facilities',
        entity_id: f.id,
        entity_label: f.facility_name || f.id,
        field_key: 'lat',
        message: `Tọa độ vượt giới hạn hợp lệ (${f.lat}, ${f.lng})`,
        suggestion: 'Sửa lại Latitude [-90..90] và Longitude [-180..180]'
      });
    }

    if (!f.owner_name?.trim()) {
      pushWarning(`${f.id}-owner`, {
        rule_code: 'FAC_08',
        category: 'facility',
        severity: 'warning',
        entity_table: 'facilities',
        entity_id: f.id,
        entity_label: f.facility_name || f.id,
        field_key: 'owner_name',
        message: 'Thiếu họ tên chủ cơ sở',
        suggestion: 'Bổ sung thông tin chủ sở hữu'
      });
    }

    if (f.owner_phone && !/^0\d{9,10}$/.test(f.owner_phone.replace(/\s+/g, ''))) {
      pushWarning(`${f.id}-phone`, {
        rule_code: 'FAC_13',
        category: 'facility',
        severity: 'warning',
        entity_table: 'facilities',
        entity_id: f.id,
        entity_label: f.facility_name || f.id,
        field_key: 'owner_phone',
        message: `Số điện thoại không đúng định dạng 10–11 số (${f.owner_phone})`,
        suggestion: 'Kiểm tra và chuẩn hóa số điện thoại chủ cơ sở'
      });
    }
  }

  for (const [code, list] of activeCodeMap.entries()) {
    if (list.length > 1) {
      for (const f of list) {
        pushWarning(`${f.id}-dupcode`, {
          rule_code: 'FAC_01',
          category: 'facility',
          severity: 'critical',
          entity_table: 'facilities',
          entity_id: f.id,
          entity_label: f.facility_name,
          field_key: 'facility_code',
          message: `Trùng mã cơ sở đang hoạt động: ${code} (${list.length} cơ sở)`,
          suggestion: 'Kiểm tra và điều chỉnh mã cơ sở bị trùng'
        });
      }
    }
  }

  // Quét trùng cơ sở toàn diện theo cùng 3 tiêu chí dùng chung (Tên cơ sở, Tên chủ cơ sở, Mã số — bỏ tiền tố "Hộ ông/bà", không đòi hỏi address_full)
  // Chỉ báo DUY NHẤT 1 cảnh báo cho mỗi cặp (A, B), không báo lặp A trùng B rồi B trùng A!
  const seenDupPairs = new Set<string>();
  for (let i = 0; i < facilities.length; i++) {
    const f = facilities[i];
    const remaining = facilities.slice(i + 1);
    if (remaining.length === 0) continue;
    const dupHits = findDuplicateFacilities(f, remaining);
    for (const hit of dupHits) {
      const other = hit.existing;
      const pairIds = [f.id, other.id].sort();
      const pairKey = pairIds.join('__');
      if (seenDupPairs.has(pairKey)) continue;
      seenDupPairs.add(pairKey);

      const reasonSummary = hit.reasons.map((r) => `${r.label} ("${r.value}")`).join(', ');
      pushWarning(`${pairKey}-duppair`, {
        rule_code: 'FAC_07',
        category: 'facility',
        severity: 'warning',
        entity_table: 'facilities',
        entity_id: f.id,
        entity_label: `${f.facility_name} ↔ ${other.facility_name}`,
        field_key: 'facility_name',
        message: `Nghi trùng cơ sở (${reasonSummary}) | Cơ sở 1: "${f.facility_name}" [Địa chỉ: ${formatFacilityAddress(f)} · Loài nuôi: ${formatFacilitySpecies(f.id)}] | Cơ sở 2: "${other.facility_name}" [Địa chỉ: ${formatFacilityAddress(other)} · Loài nuôi: ${formatFacilitySpecies(other.id)}]`,
        suggestion: 'Bấm "Gộp cơ sở trùng" để gộp loài/tồn kho/biến động/hồ sơ vào 1 cơ sở duy nhất hoặc mở hồ sơ kiểm tra lại'
      });
    }
  }

  const bredSpeciesIds = new Set(facilitySpecies.map((fs) => fs.species_id));
  for (const sp of species) {
    if (!bredSpeciesIds.has(sp.id)) {
      pushWarning(`${sp.id}-unused`, {
        rule_code: 'SP_07',
        category: 'species',
        severity: 'warning',
        entity_table: 'species',
        entity_id: sp.id,
        entity_label: `${sp.vietnamese_name} (${sp.scientific_name})`,
        message: 'Loài hiện không còn cơ sở nào đang đăng ký nuôi',
        suggestion: 'Rà soát danh mục loài thực tế tại các cơ sở'
      });
    }
  }

  const facMap = new Map(facilities.map((f) => [f.id, f.facility_name]));
  for (const inv of inventories) {
    const sum5 = computeInventoryTotal(inv);
    if (inv.bm_duc < 0 || inv.bm_cai < 0 || inv.k_duc < 0 || inv.k_cai < 0 || inv.k_cxd < 0 || sum5 < 0) {
      pushWarning(`${inv.id}-neg`, {
        rule_code: 'INV_01',
        category: 'inventory',
        severity: 'critical',
        entity_table: 'inventory',
        entity_id: inv.id,
        entity_label: facMap.get(inv.facility_id) || inv.facility_id,
        message: 'Tồn kho có số lượng cá thể âm',
        suggestion: 'Kiểm tra lại các giao dịch xuất/giảm đàn'
      });
    }
    if (inv.total !== sum5) {
      pushWarning(`${inv.id}-sum`, {
        rule_code: 'INV_02',
        category: 'inventory',
        severity: 'critical',
        entity_table: 'inventory',
        entity_id: inv.id,
        entity_label: facMap.get(inv.facility_id) || inv.facility_id,
        message: `Tổng tồn kho (${inv.total}) lệch với tổng 5 nhóm (${sum5})`,
        suggestion: 'Hệ thống yêu cầu tính lại tổng từ 5 nhóm giới tính/độ tuổi'
      });
    }
  }

  for (const tx of transactions) {
    if (!tx.document_ref?.trim()) {
      pushWarning(`${tx.id}-doc`, {
        rule_code: 'TX_09',
        category: 'inventory',
        severity: 'warning',
        entity_table: 'transactions',
        entity_id: tx.id,
        entity_label: `${tx.tx_code} (${facMap.get(tx.facility_id) || ''})`,
        field_key: 'document_ref',
        message: 'Giao dịch biến động thiếu số hồ sơ/chứng từ chứng minh',
        suggestion: 'Bổ sung số bảng kê lâm sản hoặc biên bản xác nhận'
      });
    }
  }

  for (const v of violations) {
    if (!v.document_id?.trim()) {
      pushWarning(`${v.id}-file`, {
        rule_code: 'VIO_08',
        category: 'violation',
        severity: 'warning',
        entity_table: 'violations',
        entity_id: v.id,
        entity_label: `${v.decision_number} · ${facMap.get(v.facility_id) || ''}`,
        message: 'Chưa liên kết file ảnh/PDF quyết định xử phạt trên Google Drive',
        suggestion: 'Đính kèm tài liệu quyết định vào thư mục Drive/DOCUMENTS'
      });
    }
  }

  // Auto-purge obsolete warnings FAC_09 ("Thiếu họ tên người trực tiếp quản lý") & FAC_15 ("Chưa có ghi chú hồ sơ cơ sở")
  const obsoleteIds = existingWarnings
    .filter(
      (w) =>
        w.rule_code === 'FAC_09' ||
        w.rule_code === 'FAC_15' ||
        w.message === 'Thiếu họ tên người trực tiếp quản lý' ||
        w.message === 'Chưa có ghi chú hồ sơ cơ sở'
    )
    .map((w) => w.id);
  if (obsoleteIds.length > 0) {
    await db.data_warnings.bulkDelete(obsoleteIds);
  }

  const obsoleteSet = new Set(obsoleteIds);
  const toSave: DataWarningRecord[] = [...detected.values()];
  for (const old of existingWarnings) {
    if (obsoleteSet.has(old.id)) continue;
    if (!detected.has(old.id) && old.status !== 'resolved') {
      toSave.push({
        ...old,
        status: 'resolved',
        updated_at: new Date().toISOString(),
        version: old.version + 1
      });
    }
  }

  if (toSave.length > 0) {
    await db.data_warnings.bulkPut(toSave);
  }

  return db.data_warnings.filter((w) => !w.is_deleted).toArray();
}

/**
 * Gộp an toàn 2 cơ sở nuôi trùng nhau: giữ lại `keepId`, bổ sung thông tin còn thiếu từ `dropId`,
 * chuyển toàn bộ loài nuôi, tồn kho 5 nhóm (cộng gộp nếu cùng loài), giao dịch, vi phạm, giấy tờ và lịch sử sang `keepId`,
 * sau đó xóa mềm `dropId`.
 */
export async function mergeDuplicateFacilities(keepId: string, dropId: string): Promise<{ keepName: string; dropName: string }> {
  if (!keepId || !dropId || keepId === dropId) {
    throw new Error('Không thể gộp cùng một cơ sở');
  }
  const [keep, drop] = await Promise.all([db.facilities.get(keepId), db.facilities.get(dropId)]);
  if (!keep || !drop) {
    throw new Error('Không tìm thấy cơ sở cần gộp trong IndexedDB');
  }

  const now = new Date().toISOString();
  const patch: Partial<Facility> = {
    updated_at: now,
    version: (keep.version || 1) + 1,
    sync_status: 'pending'
  };

  const fillKeys: Array<keyof Facility> = [
    'facility_code', 'code_issue_date', 'code_status',
    'cites_code', 'cites_code_issue_date', 'cites_code_status',
    'cites_secretariat_code', 'cites_secretariat_issue_date',
    'business_reg_number', 'business_reg_issue_date', 'owner_tax_code',
    'owner_name', 'owner_phone', 'owner_cccd', 'owner_cccd_issue_date', 'owner_cccd_place',
    'owner_province', 'owner_commune', 'owner_village', 'owner_address_detail',
    'manager_name', 'manager_phone', 'manager_cccd', 'manager_cccd_issue_date',
    'province', 'commune', 'village', 'address_full', 'management_unit', 'note'
  ];
  for (const k of fillKeys) {
    const kv = (keep as any)[k];
    const dv = (drop as any)[k];
    if ((kv === undefined || kv === null || String(kv).trim() === '') && dv !== undefined && dv !== null && String(dv).trim() !== '') {
      (patch as any)[k] = dv;
    }
  }
  if ((keep.lat === null || keep.lat === undefined) && drop.lat !== null && drop.lat !== undefined) patch.lat = drop.lat;
  if ((keep.lng === null || keep.lng === undefined) && drop.lng !== null && drop.lng !== undefined) patch.lng = drop.lng;

  await db.transaction(
    'rw',
    [
      db.facilities,
      db.facility_species,
      db.inventory,
      db.transactions,
      db.violations,
      db.documents,
      db.facility_owner_history,
      db.facility_code_history
    ],
    async () => {
      await db.facilities.update(keep.id, patch);

      const [keepFs, dropFs, keepInvs, dropInvs] = await Promise.all([
        db.facility_species.filter((x) => !x.is_deleted && x.facility_id === keep.id).toArray(),
        db.facility_species.filter((x) => !x.is_deleted && x.facility_id === drop.id).toArray(),
        db.inventory.filter((x) => !x.is_deleted && x.facility_id === keep.id).toArray(),
        db.inventory.filter((x) => !x.is_deleted && x.facility_id === drop.id).toArray()
      ]);

      const keepFsBySpecies = new Map(keepFs.map((x) => [x.species_id, x]));
      const keepInvBySpecies = new Map(keepInvs.map((x) => [x.species_id, x]));

      for (const fs of dropFs) {
        const existingFs = keepFsBySpecies.get(fs.species_id);
        if (existingFs) {
          await db.facility_species.update(fs.id, {
            is_deleted: true,
            updated_at: now,
            version: (fs.version || 1) + 1,
            sync_status: 'pending'
          });
        } else {
          await db.facility_species.update(fs.id, {
            facility_id: keep.id,
            updated_at: now,
            version: (fs.version || 1) + 1,
            sync_status: 'pending'
          });
          keepFsBySpecies.set(fs.species_id, { ...fs, facility_id: keep.id });
        }
      }

      for (const inv of dropInvs) {
        const existingInv = keepInvBySpecies.get(inv.species_id);
        if (existingInv) {
          const nextNums = {
            bm_duc: (existingInv.bm_duc || 0) + (inv.bm_duc || 0),
            bm_cai: (existingInv.bm_cai || 0) + (inv.bm_cai || 0),
            k_duc: (existingInv.k_duc || 0) + (inv.k_duc || 0),
            k_cai: (existingInv.k_cai || 0) + (inv.k_cai || 0),
            k_cxd: (existingInv.k_cxd || 0) + (inv.k_cxd || 0)
          };
          await db.inventory.update(existingInv.id, {
            ...nextNums,
            total: computeInventoryTotal(nextNums),
            updated_at: now,
            version: (existingInv.version || 1) + 1,
            sync_status: 'pending'
          });
          await db.inventory.update(inv.id, {
            is_deleted: true,
            updated_at: now,
            version: (inv.version || 1) + 1,
            sync_status: 'pending'
          });
        } else {
          const targetFs = keepFsBySpecies.get(inv.species_id);
          await db.inventory.update(inv.id, {
            facility_id: keep.id,
            facility_species_id: targetFs?.id || inv.facility_species_id,
            updated_at: now,
            version: (inv.version || 1) + 1,
            sync_status: 'pending'
          });
        }
      }

      const dropTxs = await db.transactions
        .filter((t) => !t.is_deleted && (t.facility_id === drop.id || t.increase_facility_id === drop.id || t.decrease_facility_id === drop.id))
        .toArray();
      for (const t of dropTxs) {
        await db.transactions.update(t.id, {
          facility_id: t.facility_id === drop.id ? keep.id : t.facility_id,
          increase_facility_id: t.increase_facility_id === drop.id ? keep.id : t.increase_facility_id,
          decrease_facility_id: t.decrease_facility_id === drop.id ? keep.id : t.decrease_facility_id,
          updated_at: now,
          version: (t.version || 1) + 1,
          sync_status: 'pending'
        });
      }

      for (const tbl of [db.violations, db.documents, db.facility_owner_history, db.facility_code_history] as const) {
        const recs = await (tbl as any).filter((x: any) => !x.is_deleted && x.facility_id === drop.id).toArray();
        for (const r of recs) {
          await (tbl as any).update(r.id, {
            facility_id: keep.id,
            updated_at: now,
            version: (r.version || 1) + 1,
            sync_status: 'pending'
          });
        }
      }

      await db.facilities.update(drop.id, {
        is_deleted: true,
        updated_at: now,
        version: (drop.version || 1) + 1,
        sync_status: 'pending'
      });
    }
  );

  await logAudit(
    'MERGE_DUPLICATE_FACILITY',
    'facilities',
    keep.id,
    `Gộp cơ sở trùng "${drop.facility_name}" vào "${keep.facility_name}"`
  );
  await runDataAudit();
  return { keepName: keep.facility_name, dropName: drop.facility_name };
}
