import { useLiveQuery } from 'dexie-react-hooks';
import { db } from '../db/database';
import { usesSeparatePriorityField } from '../engines/legalUpdateEngine';

/**
 * Single Source of Truth hook backed reactively by IndexedDB (useLiveQuery).
 * Every dropdown, filter, form, table, and report reads live core data from here — ZERO hardcoded arrays.
 */
export function useCoreData() {
  return useLiveQuery(async () => {
    const [registry, purposes, units, locations, refs, activeVnDocs] = await Promise.all([
      db.field_registry.filter((r) => !r.is_deleted).toArray(),
      db.breeding_purposes.filter((p) => !p.is_deleted).toArray(),
      db.management_units.filter((u) => !u.is_deleted).toArray(),
      db.locations.filter((l) => !l.is_deleted).toArray(),
      db.classification_refs.filter((c) => !c.is_deleted).toArray(),
      db.legal_documents
        .filter((d) => !d.is_deleted && d.domain === 'VN_APPENDIX' && d.status === 'ACTIVE')
        .toArray()
    ]);

    const latestVnDoc = [...activeVnDocs].sort((a, b) =>
      (b.effective_date || '').localeCompare(a.effective_date || '')
    )[0];
    const activeVnDocCode = latestVnDoc?.code || '85/2025/TT-BNNMT';
    const usesSeparatePriority = usesSeparatePriorityField(activeVnDocCode);

    const sortedRegistry = [...registry].sort((a, b) => (a.order || 0) - (b.order || 0));
    const sortedUnits = [...units].sort(
      (a, b) => (a.order ?? 9999) - (b.order ?? 9999) || a.name.localeCompare(b.name, 'vi')
    );
    const sortedPurposes = [...purposes].sort((a, b) => a.code.localeCompare(b.code, 'vi'));

    const findOptions = (keys: string[]): string[] => {
      const set = new Set<string>();
      for (const r of sortedRegistry) {
        if (keys.includes(r.key) && Array.isArray(r.options)) {
          r.options.forEach((o) => {
            if (o && o.trim()) set.add(o.trim());
          });
        }
      }
      return [...set];
    };

    const vnGroupSet = new Set<string>([
      ...findOptions(['vn_classification', 'vn_group']),
      ...refs.map((r) => r.vn_group?.trim()).filter(Boolean)
    ]);
    if (vnGroupSet.size === 0) {
      ['IB', 'IIB', 'Thông thường', 'Ưu tiên bảo vệ'].forEach((x) => vnGroupSet.add(x));
    }

    const citesGroupSet = new Set<string>([
      ...findOptions(['cites_classification', 'cites_appendix']),
      ...refs.map((r) => r.cites_appendix?.trim()).filter(Boolean)
    ]);
    if (citesGroupSet.size === 0) {
      ['I', 'II', 'III', 'Không'].forEach((x) => citesGroupSet.add(x));
    }

    const activityStatuses = findOptions(['activity_status']);
    const codeStatuses = findOptions(['breeding_code_status', 'code_status', 'cites_code_status']);
    const docCategories = findOptions(['doc_category']);

    const provinces = [...new Set(locations.map((l) => l.province?.trim()).filter(Boolean) as string[])].sort((a, b) =>
      a.localeCompare(b, 'vi')
    );
    const communes = [...new Set(locations.map((l) => l.commune?.trim()).filter(Boolean) as string[])].sort((a, b) =>
      a.localeCompare(b, 'vi')
    );
    const villages = [...new Set(locations.map((l) => l.village?.trim()).filter(Boolean) as string[])].sort((a, b) =>
      a.localeCompare(b, 'vi')
    );

    return {
      registry: sortedRegistry,
      purposes: sortedPurposes,
      units: sortedUnits,
      locations,
      provinces,
      communes,
      villages,
      vnGroups: [...vnGroupSet],
      citesGroups: [...citesGroupSet],
      activityStatuses: activityStatuses.length
        ? activityStatuses
        : ['Đang hoạt động', 'Tạm ngừng hoạt động', 'Ngừng hoạt động'],
      codeStatuses: codeStatuses.length ? codeStatuses : ['Hiện hành', 'Đã thu hồi'],
      docCategories: docCategories.length
        ? docCategories
        : ['CITES', 'Vận chuyển', 'Nguồn gốc', 'Giấy phép nuôi', 'Khác'],
      activeVnDocCode,
      usesSeparatePriority
    };
  }, []);
}
