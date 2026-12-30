import React, { useMemo, useState } from 'react';
import { useConfirm } from '../components/ConfirmProvider';
import { useLiveQuery } from 'dexie-react-hooks';
import * as XLSX from 'xlsx';
import {
  Upload,
  Download,
  CheckCircle2,
  AlertTriangle,
  PlusCircle,
  MapPin,
  Building,
  Tags,
  Navigation,
  Pencil,
  Trash2,
  ChevronRight,
  ChevronDown,
  Plus,
  RotateCcw,
  BookOpenCheck,
  LocateFixed,
  ArrowUp,
  ArrowDown,
  ArrowLeft,
  ArrowRight,
  Columns3,
  GripVertical,
  Search,
  Check,
  X
} from 'lucide-react';
import { ClassificationSubTab } from './ClassificationSubTab';
import { computeVnPriorityForDoc, getActiveVnDocCodeFromDb } from '../engines/legalUpdateEngine';
import {
  buildSpeciesPlusLookupUrl,
  classifySpeciesThreeLayers,
  loadThreeLayerContext,
  normalizeSciKey,
  normalizeVnKey,
  saveCustomSpeciesOverride,
  UNVERIFIED_CLASSIFICATION_LABEL
} from '../engines/citesIndexEngine';
import {
  formatDateVN,
  formatDateForFilename,
  sanitizeFacilityCode,
  normalizeProvinceName,
  isPlaceholderCode,
  isCodeRevokedStatus
} from '../utils/formatters';
import { buildStyledWorksheet, writeStyledWorkbook } from '../utils/excelStyleHelper';
import { upsertFieldRegistryByKey } from '../db/seed';
import { AutocompleteInput } from '../components/AutocompleteInput';
import { ConfirmSkipModal, type ConfirmSkipState } from '../components/ConfirmSkipModal';
import { ConfirmActionModal, type ConfirmActionState } from '../components/ConfirmActionModal';
import {
  parseThreeTierExcel,
  exportThreeTierTemplate,
  buildFacilityIdentityKey,
  groupFacilityImportRows,
  detectInternalFacilityDuplicates,
  detectExistingFacilityDuplicates,
  type GroupedFacilityImport,
  type FieldRegistryItem,
  type DataType,
  type ImportPreviewResult,
  type NewColumnSuggestion
} from '../engines/excelEngine';
import {
  db,
  createBaseMeta,
  computeInventoryTotal,
  logAudit,
  type FieldRegistryRecord,
  type Facility,
  type Species,
  type ViolationRecord,
  type ManagementUnitRecord,
  type BreedingPurposeRecord,
  type LocationRecord
} from '../db/database';
import {
  runDataAudit,
  syncBreedingPurposesToFieldRegistry,
  syncUnifiedVnClassificationFields,
  syncVnOptionsFromData
} from '../db/seed';

function toEngineRegistry(
  records: FieldRegistryRecord[],
  liveCtx?: {
    units?: ManagementUnitRecord[];
    purposes?: BreedingPurposeRecord[];
    locations?: LocationRecord[];
  }
): FieldRegistryItem[] {
  const unitNames = (liveCtx?.units || []).map((u) => u.name).filter(Boolean);
  const purposeNames = (liveCtx?.purposes || []).map((p) => p.name).filter(Boolean);
  const provinceNames = [...new Set((liveCtx?.locations || []).map((l) => l.province).filter(Boolean))].sort();
  const communeNames = [...new Set((liveCtx?.locations || []).map((l) => l.commune).filter(Boolean))].sort();

  const facRecs = [...records]
    .filter((r) => (r.entity_type || 'facility') === 'facility')
    .sort((a, b) => (a.order || 0) - (b.order || 0));
  const spRecs = [...records]
    .filter((r) => r.entity_type === 'species')
    .sort((a, b) => (a.order || 0) - (b.order || 0));

  const seenKeys = new Set<string>();
  const combined: FieldRegistryRecord[] = [];
  for (const r of [...facRecs, ...spRecs]) {
    if (seenKeys.has(r.key)) continue;
    seenKeys.add(r.key);
    combined.push(r);
  }

  const items: FieldRegistryItem[] = combined.map((r) => {
    let dt: DataType = 'text';
    if (['number', 'date', 'select', 'multiselect', 'boolean'].includes(r.data_type)) {
      dt = r.data_type as DataType;
    } else if (r.data_type === 'coordinate') {
      dt = 'number';
    }
    let opts = Array.isArray(r.options) && r.options.length > 0 ? [...r.options] : undefined;
    if (r.key === 'management_unit' && unitNames.length) {
      dt = 'select';
      opts = unitNames;
    } else if (r.key === 'breeding_purpose' && purposeNames.length) {
      dt = 'multiselect';
      opts = purposeNames;
    } else if ((r.key === 'facility_province' || r.key === 'owner_province' || r.key === 'manager_province') && provinceNames.length) {
      dt = 'select';
      opts = provinceNames;
    } else if ((r.key === 'facility_commune' || r.key === 'owner_commune' || r.key === 'manager_commune') && communeNames.length) {
      dt = 'select';
      opts = communeNames;
    } else if (r.key === 'owner_is_manager') {
      dt = 'boolean';
      opts = ['Có', 'Không'];
    }
    return {
      key: r.key,
      label: r.label,
      group_l1: r.group_l1 || '',
      group_l2: r.group_l2 || '',
      data_type: dt,
      options: opts,
      aliases: r.aliases,
      legacy_names: r.legacy_names,
      is_system_locked: r.is_system_locked,
      required: r.required,
      is_violation: r.is_violation
    };
  });

  // Ensure Tab 2 columns (Giấy ĐKKD > Số/Ngày cấp & Tên loài > Hình thức nuôi) are always present for 1-to-1 sync
  const ensureExtra = (item: FieldRegistryItem) => {
    if (!seenKeys.has(item.key)) {
      seenKeys.add(item.key);
      items.push(item);
    }
  };
  ensureExtra({
    key: 'business_reg_number',
    label: 'Số ĐKKD',
    group_l1: 'Giấy ĐKKD',
    group_l2: '',
    data_type: 'text',
    aliases: ['Số Giấy ĐKKD', 'Giấy ĐKKD'],
    is_system_locked: false
  });
  ensureExtra({
    key: 'business_reg_issue_date',
    label: 'Ngày cấp',
    group_l1: 'Giấy ĐKKD',
    group_l2: '',
    data_type: 'date',
    aliases: ['Ngày cấp ĐKKD', 'Ngày cấp Giấy ĐKKD'],
    is_system_locked: false
  });
  ensureExtra({
    key: 'species_farming_form',
    label: 'Hình thức nuôi',
    group_l1: 'Tên loài',
    group_l2: '',
    data_type: 'select',
    options: ['Nuôi sinh sản', 'Nuôi sinh trưởng', 'Trồng cấy nhân tạo', 'Cơ sở BTĐDSH'],
    aliases: ['Hình thức nuôi trồng', 'Hình thức nuôi, trồng'],
    is_system_locked: false
  });

  return items;
}

interface Props {
  showToast: (msg: string) => void;
}

export const ExcelModule: React.FC<Props> = ({ showToast }) => {
  const confirm = useConfirm();
  const [subTab, setSubTab] = useState<'main' | 'classification' | 'units' | 'purposes' | 'locations'>('main');
  const [preview, setPreview] = useState<ImportPreviewResult | null>(null);
  const [fileName, setFileName] = useState('');
  const [parseErr, setParseErr] = useState('');
  // New column resolution: 'add' (Thêm mới vào dữ liệu lõi) | 'merge:<targetKey>' (Gộp vào trường sẵn có) | 'skip'
  const [newColActions, setNewColActions] = useState<Record<string, string>>({});

  // Auxiliary modals
  const [unitModal, setUnitModal] = useState<Partial<ManagementUnitRecord> | null>(null);
  const [unitCommuneSearch, setUnitCommuneSearch] = useState('');
  const [purposeModal, setPurposeModal] = useState<Partial<BreedingPurposeRecord> | null>(null);
  const [locModal, setLocModal] = useState<Partial<LocationRecord> | null>(null);
  const [expandedNodes, setExpandedNodes] = useState<Record<string, boolean>>({ 'p:Hải Phòng': true });

  // Smart Dedup & Overlapping-Tier Import Preview Modal (for Units, Locations, etc.)
  const [catalogImportModal, setCatalogImportModal] = useState<{
    kind: 'units' | 'locations';
    title: string;
    skippedExactCount: number;
    items: Array<{
      id: string;
      status: 'new' | 'overlap';
      label: string;
      detail: string;
      selected: boolean;
      payload: any;
      existingId?: string;
    }>;
  } | null>(null);

  // Per-row selection & smart verification/reconciliation state for 3-tier Excel import
  const [facRowSelected, setFacRowSelected] = useState<Record<number, boolean>>({});
  const [editedImportRows, setEditedImportRows] = useState<Record<string, any>[]>([]);
  // Safe "Xóa dữ liệu" (Thông tin cơ sở nuôi) modal — tách bạch hoàn toàn khỏi dữ liệu lõi
  const [deleteFacModalOpen, setDeleteFacModalOpen] = useState(false);
  const [alsoDeleteExcelCustomFields, setAlsoDeleteExcelCustomFields] = useState(false);
  const [deletingFacilities, setDeletingFacilities] = useState(false);
  // Import confirmation & grouped unmatched species actions (mutually exclusive: Chọn loài chuẩn <-> Lưu loài mới)
  const [importingExcel, setImportingExcel] = useState(false);
  const [importErrorBanner, setImportErrorBanner] = useState('');
  const [saveNewSpeciesMap, setSaveNewSpeciesMap] = useState<Record<string, boolean>>({});
  const [selectedStandardSpeciesMap, setSelectedStandardSpeciesMap] = useState<
    Record<
      string,
      {
        vietnamese_name: string;
        scientific_name: string;
        vn_classification: string;
        cites_appendix: string;
      }
    >
  >({});
  const [activeStandardPickerKey, setActiveStandardPickerKey] = useState<string | null>(null);
  const [standardPickerQuery, setStandardPickerQuery] = useState('');
  // Rule #1: Duplicate review choices (internal Excel & existing IndexedDB) + Rule #7 ConfirmSkipModal
  const [internalDupChoices, setInternalDupChoices] = useState<Record<string, 'merge' | 'split'>>({});
  const [existingDupChoices, setExistingDupChoices] = useState<Record<string, 'merge' | 'split' | 'skip'>>({});
  const [confirmSkipState, setConfirmSkipState] = useState<ConfirmSkipState | null>(null);
  const [confirmAction, setConfirmAction] = useState<ConfirmActionState | null>(null);
  const [rowVerifications, setRowVerifications] = useState<
    Array<{
      rowIdx: number;
      excelRowNum: number;
      speciesStatus: 'none' | 'exact' | 'auto_filled' | 'name_mismatch' | 'sci_mismatch' | 'class_mismatch' | 'unmatched';
      issues: string[];
      suggestedSpecies?: {
        vietnamese_name: string;
        scientific_name: string;
        vn_classification: string;
        cites_appendix: string;
        source: string;
      };
      candidateSpecies: Array<{
        vietnamese_name: string;
        scientific_name: string;
        vn_classification: string;
        cites_appendix: string;
      }>;
      fieldIssues: Array<{
        key: string;
        label: string;
        rawValue: string;
        message: string;
        suggestedValue?: string;
        options?: string[];
      }>;
    }>
  >([]);

  const data = useLiveQuery(async () => {
    const [
      registry,
      facilities,
      species,
      classificationRefs,
      facilitySpecies,
      inventories,
      violations,
      locations,
      units,
      purposes,
      lastSnapshot
    ] = await Promise.all([
      db.field_registry.filter((r) => !r.is_deleted).toArray(),
      db.facilities.filter((f) => !f.is_deleted).toArray(),
      db.species.filter((s) => !s.is_deleted).toArray(),
      db.classification_refs.filter((c) => !c.is_deleted).toArray(),
      db.facility_species.filter((fs) => !fs.is_deleted).toArray(),
      db.inventory.filter((i) => !i.is_deleted).toArray(),
      db.violations.filter((v) => !v.is_deleted).toArray(),
      db.locations.filter((l) => !l.is_deleted).toArray(),
      db.management_units.filter((u) => !u.is_deleted).toArray(),
      db.breeding_purposes.filter((p) => !p.is_deleted).toArray(),
      db.import_snapshots.get('latest-excel-import')
    ]);
    return {
      registry,
      facilities,
      species,
      classificationRefs,
      facilitySpecies,
      inventories,
      violations,
      locations,
      units,
      purposes,
      lastSnapshot
    };
  }, []);

  const engineRegistry = useMemo(
    () =>
      data
        ? toEngineRegistry(data.registry, {
            units: data.units,
            purposes: data.purposes,
            locations: data.locations
          })
        : [],
    [data]
  );

  // Unified searchable catalog (947 reference species + VN/CITES + existing species) for "Chọn loài chuẩn"
  const standardSpeciesCatalog = useMemo(() => {
    const stripAccents = (s: string) =>
      s
        .toLowerCase()
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .replace(/đ/g, 'd')
        .replace(/\s+/g, ' ')
        .trim();

    type CatalogItem = {
      id: string;
      vietnamese_name: string;
      scientific_name: string;
      other_names: string[];
      old_scientific_names: string[];
      vn_classification: string;
      cites_appendix: string;
      source: string;
      searchRaw: string;
      searchNoAccent: string;
    };

    const items: CatalogItem[] = [];
    const seen = new Set<string>();

    const pushEntry = (e: {
      id: string;
      vietnamese_name: string;
      scientific_name: string;
      other_names?: string[];
      old_scientific_names?: string[];
      vn_classification?: string;
      cites_appendix?: string;
      source?: string;
    }) => {
      const sciNorm = normalizeSciKey(e.scientific_name);
      const vnNorm = normalizeVnKey(e.vietnamese_name);
      const dedupKey = sciNorm ? `sci::${sciNorm}` : `vn::${vnNorm}`;
      if (!sciNorm && !vnNorm) return;
      if (seen.has(dedupKey)) return;
      seen.add(dedupKey);
      const otherNames = (e.other_names || []).filter(Boolean);
      const oldSci = (e.old_scientific_names || []).filter(Boolean);
      const combined = [e.vietnamese_name, e.scientific_name, ...otherNames, ...oldSci].filter(Boolean).join(' | ');
      items.push({
        id: e.id,
        vietnamese_name: e.vietnamese_name || '',
        scientific_name: e.scientific_name || '',
        other_names: otherNames,
        old_scientific_names: oldSci,
        vn_classification: e.vn_classification || 'Thông thường',
        cites_appendix: e.cites_appendix || 'Không',
        source: e.source || 'Phân loại chuẩn',
        searchRaw: combined.toLowerCase(),
        searchNoAccent: stripAccents(combined)
      });
    };

    for (const ref of data?.classificationRefs || []) {
      pushEntry({
        id: `ref-${ref.id}`,
        vietnamese_name: ref.vietnamese_name || '',
        scientific_name: ref.scientific_name || '',
        other_names: ref.other_names || [],
        old_scientific_names: ref.old_scientific_names || [],
        vn_classification: ref.vn_group || 'Thông thường',
        cites_appendix: ref.cites_appendix || 'Không',
        source: ref.vn_document_ref || 'Danh mục chuẩn'
      });
    }
    for (const sp of data?.species || []) {
      pushEntry({
        id: `sp-${sp.id}`,
        vietnamese_name: sp.vietnamese_name || '',
        scientific_name: sp.scientific_name || '',
        other_names: sp.other_names || [],
        old_scientific_names: sp.old_scientific_names || [],
        vn_classification: sp.vn_classification || 'Thông thường',
        cites_appendix: sp.cites_appendix || 'Không',
        source: 'Loài đang nuôi'
      });
    }
    return items;
  }, [data?.classificationRefs, data?.species]);

  // ===== Tùy chỉnh & Sắp xếp cột cho file Excel "Tải mẫu trống" (cơ chế ngang giống Tab 2 Cơ sở nuôi) =====
  const LOCKED_TEMPLATE_KEYS = useMemo(() => new Set(['facility_name', 'owner_name']), []);
  const [showTplColPicker, setShowTplColPicker] = useState(false);
  const [tplHiddenColQuery, setTplHiddenColQuery] = useState('');
  const normViTplCol = (s: string) =>
    String(s || '')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/đ/g, 'd')
      .replace(/Đ/g, 'D')
      .toLowerCase()
      .trim();
  const [dragTplKey, setDragTplKey] = useState<string | null>(null);
  const [customTplColKeys, setCustomTplColKeys] = useState<string[] | null>(() => {
    try {
      const raw = localStorage.getItem('wf_excel_blank_tpl_cols_v1');
      if (raw) {
        const parsed = JSON.parse(raw);
        if (Array.isArray(parsed) && parsed.length > 0) return parsed;
      }
    } catch {
      // ignore
    }
    return null;
  });

  const clusterTemplateFields = (items: FieldRegistryItem[]): FieldRegistryItem[] => {
    const result: FieldRegistryItem[] = [];
    const used = new Set<string>();
    for (const c of items) {
      if (used.has(c.key)) continue;
      if (!c.group_l1) {
        result.push(c);
        used.add(c.key);
      } else {
        const sameL1 = items.filter((x) => !used.has(x.key) && x.group_l1 === c.group_l1);
        const l2Used = new Set<string>();
        for (const c1 of sameL1) {
          if (l2Used.has(c1.key)) continue;
          if (!c1.group_l2) {
            result.push(c1);
            l2Used.add(c1.key);
            used.add(c1.key);
          } else {
            for (const c2 of sameL1.filter((x) => !l2Used.has(x.key) && x.group_l2 === c1.group_l2)) {
              result.push(c2);
              l2Used.add(c2.key);
              used.add(c2.key);
            }
          }
        }
      }
    }
    return result;
  };

  const activeTemplateFields = useMemo(() => {
    if (!engineRegistry.length) return [];
    if (!customTplColKeys) return clusterTemplateFields(engineRegistry);
    const byKey = new Map(engineRegistry.map((f) => [f.key, f]));
    const picked: FieldRegistryItem[] = [];
    const seen = new Set<string>();
    for (const k of customTplColKeys) {
      const f = byKey.get(k);
      if (f && !seen.has(f.key)) {
        picked.push(f);
        seen.add(f.key);
      }
    }
    for (const lk of LOCKED_TEMPLATE_KEYS) {
      const f = byKey.get(lk);
      if (f && !seen.has(f.key)) {
        picked.unshift(f);
        seen.add(f.key);
      }
    }
    return clusterTemplateFields(picked.length ? picked : engineRegistry);
  }, [engineRegistry, customTplColKeys, LOCKED_TEMPLATE_KEYS]);

  const hiddenTemplateFields = useMemo(() => {
    const activeSet = new Set(activeTemplateFields.map((f) => f.key));
    return engineRegistry.filter((f) => !activeSet.has(f.key));
  }, [engineRegistry, activeTemplateFields]);

  const tplGroupMeta = useMemo(() => {
    const blocks: Array<{ blockId: string; keys: string[] }> = [];
    const groupNumByKey = new Map<string, number>();
    for (const c of activeTemplateFields) {
      const l1 = c.group_l1 || '';
      const last = blocks[blocks.length - 1];
      if (l1 && last && last.blockId === `L1::${l1}`) {
        last.keys.push(c.key);
      } else {
        blocks.push({ blockId: l1 ? `L1::${l1}` : `COL::${c.key}`, keys: [c.key] });
      }
      groupNumByKey.set(c.key, blocks.length);
    }
    return { blocks, totalGroups: blocks.length, groupNumByKey };
  }, [activeTemplateFields]);

  const moveTplGroupToPosition = (colKey: string, rawTargetPos: number) => {
    const { blocks } = tplGroupMeta;
    if (!blocks.length || !Number.isFinite(rawTargetPos)) return;
    const oldIdx = blocks.findIndex((b) => b.keys.includes(colKey));
    if (oldIdx < 0) return;
    const clampedTarget = Math.max(1, Math.min(blocks.length, Math.round(rawTargetPos))) - 1;
    if (clampedTarget === oldIdx) return;
    const nextBlocks = [...blocks];
    const [moved] = nextBlocks.splice(oldIdx, 1);
    nextBlocks.splice(clampedTarget, 0, moved);
    saveTplColKeys(nextBlocks.flatMap((b) => b.keys));
  };

  const saveTplColKeys = (nextKeys: string[] | null) => {
    setCustomTplColKeys(nextKeys);
    if (nextKeys === null) {
      localStorage.removeItem('wf_excel_blank_tpl_cols_v1');
    } else {
      localStorage.setItem('wf_excel_blank_tpl_cols_v1', JSON.stringify(nextKeys));
    }
  };

  const toggleTplCol = (key: string) => {
    if (LOCKED_TEMPLATE_KEYS.has(key)) return;
    const cur = activeTemplateFields.map((f) => f.key);
    if (cur.includes(key)) {
      saveTplColKeys(cur.filter((k) => k !== key));
    } else {
      saveTplColKeys([...cur, key]);
    }
  };

  const reorderTplColByDrag = (srcKey: string, targetKey: string) => {
    if (!srcKey || !targetKey || srcKey === targetKey) return;
    const list = [...activeTemplateFields];
    const srcCol = list.find((f) => f.key === srcKey);
    const tgtCol = list.find((f) => f.key === targetKey);
    if (!srcCol || !tgtCol) return;

    const sameL1 = Boolean(srcCol.group_l1) && srcCol.group_l1 === tgtCol.group_l1;
    const sameL2 = sameL1 && Boolean(srcCol.group_l2) && srcCol.group_l2 === tgtCol.group_l2;

    let movingKeys: string[];
    if (sameL2 || (sameL1 && !srcCol.group_l2 && !tgtCol.group_l2)) {
      movingKeys = [srcKey];
    } else if (sameL1 && srcCol.group_l2) {
      movingKeys = list.filter((x) => x.group_l1 === srcCol.group_l1 && x.group_l2 === srcCol.group_l2).map((x) => x.key);
    } else if (srcCol.group_l1) {
      movingKeys = list.filter((x) => x.group_l1 === srcCol.group_l1).map((x) => x.key);
    } else {
      movingKeys = [srcKey];
    }

    const movingSet = new Set(movingKeys);
    if (movingSet.has(targetKey)) return;
    const srcIdx = list.findIndex((x) => x.key === srcKey);
    const tgtIdx = list.findIndex((x) => x.key === targetKey);
    const remaining = list.filter((x) => !movingSet.has(x.key)).map((x) => x.key);
    let insertAt = remaining.indexOf(targetKey);
    if (insertAt < 0) return;
    if (srcIdx < tgtIdx) {
      // Moving right: place after target (or after target's group if crossing groups)
      if (!sameL1 && tgtCol.group_l1) {
        const lastSameTgt = remaining.reduce((acc, k, idx) => {
          const item = list.find((f) => f.key === k);
          return item?.group_l1 === tgtCol.group_l1 ? idx : acc;
        }, insertAt);
        insertAt = lastSameTgt + 1;
      } else {
        insertAt += 1;
      }
    } else if (!sameL1 && tgtCol.group_l1) {
      const firstSameTgt = remaining.findIndex((k) => list.find((f) => f.key === k)?.group_l1 === tgtCol.group_l1);
      if (firstSameTgt >= 0) insertAt = firstSameTgt;
    }
    remaining.splice(insertAt, 0, ...movingKeys);
    saveTplColKeys(remaining);
  };

  const moveTplCol = (key: string, dir: -1 | 1) => {
    const idx = activeTemplateFields.findIndex((f) => f.key === key);
    const targetIdx = idx + dir;
    if (idx < 0 || targetIdx < 0 || targetIdx >= activeTemplateFields.length) return;
    reorderTplColByDrag(key, activeTemplateFields[targetIdx].key);
  };

  const syncTplColsFromTab2 = () => {
    try {
      const rawTpls = localStorage.getItem('wf_col_templates_v2');
      const tplIdx = Number(localStorage.getItem('wf_col_tpl') || 0);
      if (!rawTpls) {
        showToast('Chưa có cấu hình cột tùy chỉnh ở Tab 2 Cơ sở nuôi.');
        return;
      }
      const parsed = JSON.parse(rawTpls);
      const tab2Cols: string[] = parsed?.[tplIdx]?.cols || parsed?.[0]?.cols || [];
      if (!tab2Cols.length) {
        showToast('Không tìm thấy danh sách cột của Tab 2.');
        return;
      }
      const tab2ToRegMap: Record<string, string> = {
        facility_name: 'facility_name',
        activity_status: 'activity_status',
        management_unit: 'management_unit',
        province: 'facility_province',
        commune: 'facility_commune',
        village: 'facility_village',
        address_full: 'facility_address_detail',
        owner_name: 'owner_name',
        owner_type: 'owner_type',
        owner_phone: 'owner_phone',
        owner_cccd: 'owner_id_number',
        owner_cccd_issue_date: 'owner_id_issue_date',
        business_reg_number: 'business_reg_number',
        business_reg_issue_date: 'business_reg_issue_date',
        owner_tax_code: 'tax_code_number',
        manager_name: 'manager_name',
        facility_code: 'breeding_code_number',
        code_issue_date: 'breeding_code_issue_date',
        code_status_label: 'breeding_code_status',
        cites_code: 'cites_code_number',
        cites_code_status: 'cites_code_status',
        cites_secretariat_code: 'cites_secretariat_code',
        species_vietnamese_name: 'species_vietnamese_name',
        species_scientific_name: 'species_scientific_name',
        species_farming_form: 'species_farming_form',
        vn_classification: 'vn_classification',
        vn_priority_label: 'vn_priority',
        cites_appendix: 'cites_classification',
        bm_duc: 'quantity_parent_male',
        bm_cai: 'quantity_parent_female',
        k_duc: 'quantity_other_male',
        k_cai: 'quantity_other_female',
        k_cxd: 'quantity_other_unknown',
        species_total: 'quantity_total',
        last_violation: 'violation_decision_number',
        violation_status: 'violation_status'
      };
      const validKeys = new Set(engineRegistry.map((f) => f.key));
      const seenMapped = new Set<string>();
      const mapped: string[] = [];
      for (const k of tab2Cols) {
        const target = tab2ToRegMap[k] || k;
        if (validKeys.has(target) && !seenMapped.has(target)) {
          seenMapped.add(target);
          mapped.push(target);
        }
      }
      if (!mapped.length) {
        showToast('Không khớp cột nào từ Tab 2.');
        return;
      }
      saveTplColKeys(mapped);
      showToast(`Đã đồng bộ ${mapped.length} cột theo đúng thứ tự đang hiển thị ở Tab 2 Cơ sở nuôi!`);
    } catch {
      showToast('Không thể đọc cấu hình cột từ Tab 2.');
    }
  };

  const sortedUnits = useMemo(
    () =>
      [...(data?.units || [])].sort(
        (a, b) => (a.order ?? 9999) - (b.order ?? 9999) || a.name.localeCompare(b.name, 'vi')
      ),
    [data?.units]
  );

  const allCommunesFromTree = useMemo(
    () => [...new Set((data?.locations || []).map((l) => l.commune?.trim()).filter(Boolean) as string[])].sort((a, b) => a.localeCompare(b, 'vi')),
    [data?.locations]
  );

  const moveUnitOrder = async (unitId: string, dir: -1 | 1) => {
    const idx = sortedUnits.findIndex((u) => u.id === unitId);
    const targetIdx = idx + dir;
    if (idx < 0 || targetIdx < 0 || targetIdx >= sortedUnits.length) return;
    const nextList = [...sortedUnits];
    [nextList[idx], nextList[targetIdx]] = [nextList[targetIdx], nextList[idx]];
    const now = new Date().toISOString();
    await db.transaction('rw', [db.management_units], async () => {
      for (let i = 0; i < nextList.length; i++) {
        await db.management_units.update(nextList[i].id, {
          order: i + 1,
          updated_at: now,
          version: (nextList[i].version || 0) + 1,
          sync_status: 'pending'
        });
      }
    });
  };

  const handleCaptureUnitGPS = async () => {
    if (!unitModal) return;
    if (!navigator.geolocation) {
      showToast('Thiết bị không hỗ trợ GPS');
      return;
    }
    if (unitModal.lat !== null && unitModal.lat !== undefined && unitModal.lng !== null && unitModal.lng !== undefined) {
      if (
        !(await confirm({
          title: 'Ghi đè tọa độ GPS',
          message: `Đơn vị này đã có tọa độ GPS (${unitModal.lat}, ${unitModal.lng}). Bạn có muốn ghi đè bằng tọa độ GPS mới không?`,
          tone: 'warning'
        }))
      ) {
        return;
      }
    }
    navigator.geolocation.getCurrentPosition(
      (pos) => {
        const lat = Number(pos.coords.latitude.toFixed(5));
        const lng = Number(pos.coords.longitude.toFixed(5));
        setUnitModal((prev) => (prev ? { ...prev, lat, lng } : null));
        showToast(`Đã cập nhật tọa độ GPS đơn vị: ${lat}, ${lng}`);
      },
      () => showToast('Không lấy được GPS. Hãy cấp quyền truy cập vị trí.')
    );
  };

  // Purpose statistics (Requirement #4: auto stats of species count & total individuals per purpose)
  const purposeStats = useMemo(() => {
    if (!data) return [];
    const invByFs = new Map(data.inventories.map((i) => [i.facility_species_id, i.total || 0]));
    return data.purposes.map((p) => {
      const matchingFs = data.facilitySpecies.filter(
        (fs) =>
          fs.purpose?.toUpperCase() === p.code.toUpperCase() ||
          fs.purpose?.toLowerCase() === p.name.toLowerCase()
      );
      const uniqueSpecies = new Set(matchingFs.map((fs) => fs.species_id)).size;
      const totalIndividuals = matchingFs.reduce((sum, fs) => sum + (invByFs.get(fs.id) || 0), 0);
      return { ...p, speciesCount: uniqueSpecies, totalIndividuals, linkCount: matchingFs.length };
    });
  }, [data]);

  // 3-Level Location Tree (Tỉnh/TP -> Xã/Phường -> Thôn/TDP)
  const locationTree = useMemo(() => {
    if (!data) return [];
    const provinces = new Map<string, Map<string, LocationRecord[]>>();
    for (const loc of data.locations) {
      const p = loc.province?.trim() || 'Chưa phân Tỉnh/TP';
      const c = loc.commune?.trim() || 'Chưa phân Xã/Phường';
      if (!provinces.has(p)) provinces.set(p, new Map());
      const commMap = provinces.get(p)!;
      if (!commMap.has(c)) commMap.set(c, []);
      commMap.get(c)!.push(loc);
    }
    return [...provinces.entries()].map(([province, commMap]) => ({
      province,
      communes: [...commMap.entries()].map(([commune, villages]) => ({
        commune,
        villages
      }))
    }));
  }, [data]);

  const handleExportTemplate = (withCurrentData: boolean) => {
    if (!data) return;
    if (!withCurrentData) {
      exportThreeTierTemplate(activeTemplateFields, []);
      showToast(
        `Đã tải xuống biểu mẫu Excel 3 tầng trống (${activeTemplateFields.length}/${engineRegistry.length} cột theo cấu hình của bạn)`
      );
      return;
    }

    const spMap = new Map(data.species.map((s) => [s.id, s]));
    const rows: Record<string, any>[] = [];
    let stt = 1;

    for (const f of data.facilities) {
      const invs = data.inventories.filter((i) => i.facility_id === f.id);
      const vios = data.violations
        .filter((v) => v.facility_id === f.id)
        .map((v) => ({
          violation_subject: v.subject,
          violation_decision_date: v.decision_date,
          violation_decision_number: v.decision_number,
          violation_authority: v.authority,
          violation_act: v.act,
          violation_legal_basis: v.legal_basis
        }));

      const list = invs.length ? invs : [null];
      const facStt = stt++;
      for (const inv of list) {
        const sp = inv ? spMap.get(inv.species_id) : undefined;
        rows.push({
          ...f,
          __facility_id: f.id,
          stt: facStt,
          facility_province: f.province || 'Hải Phòng',
          facility_commune: f.commune || '',
          facility_village: f.village || '',
          facility_address_detail: f.address_full,
          species_vietnamese_name: sp?.vietnamese_name || '',
          species_scientific_name: sp?.scientific_name || '',
          vn_classification: sp?.vn_classification || 'Thông thường',
          cites_classification: sp?.cites_appendix || 'Không',
          breeding_purpose:
            Array.isArray(f.breeding_purposes) && f.breeding_purposes.length > 0
              ? f.breeding_purposes.join(', ')
              : '',
          breeding_code_number: f.facility_code,
          breeding_code_issue_date: f.code_issue_date,
          owner_is_manager: f.owner_is_manager ? 'Có' : 'Không',
          coord_google_x: f.lat ?? '',
          coord_google_y: f.lng ?? '',
          quantity_total: inv?.total ?? 0,
          quantity_parent_male: inv?.bm_duc ?? 0,
          quantity_parent_female: inv?.bm_cai ?? 0,
          quantity_other_male: inv?.k_duc ?? 0,
          quantity_other_female: inv?.k_cai ?? 0,
          quantity_other_unknown: inv?.k_cxd ?? 0,
          violation_status: vios.length ? 'Đã xử lý' : 'Không vi phạm',
          violations: vios,
          notes: f.note
        });
      }
    }

    exportThreeTierTemplate(engineRegistry, rows);
    showToast(`Đã xuất ${rows.length} dòng dữ liệu ra Excel header gộp 3 tầng!`);
  };

  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setFileName(file.name);
    setParseErr('');
    setImportErrorBanner('');
    setSaveNewSpeciesMap({});
    setSelectedStandardSpeciesMap({});
    setActiveStandardPickerKey(null);
    setStandardPickerQuery('');
    setInternalDupChoices({});
    setExistingDupChoices({});
    try {
      const res = await parseThreeTierExcel(file, engineRegistry);
      setPreview(res);
      const initActions: Record<string, string> = {};
      res.newColumns.forEach((nc) => (initActions[nc.suggested_key] = 'add'));
      setNewColActions(initActions);

      // Build unified species catalog from both `species` (đang nuôi) and `classification_refs` (chuẩn VN & CITES)
      const normKey = (s?: string) =>
        String(s || '')
          .toLowerCase()
          .normalize('NFD')
          .replace(/[\u0300-\u036f]/g, '')
          .replace(/đ/g, 'd')
          .replace(/\s+/g, ' ')
          .trim();

      type RefEntry = {
        vietnamese_name: string;
        scientific_name: string;
        other_names: string[];
        old_scientific_names: string[];
        vn_classification: string;
        cites_appendix: string;
        source: string;
      };
      const catalog: RefEntry[] = [];
      const seenCatalog = new Set<string>();
      for (const s of data?.species || []) {
        const k = `${normKey(s.scientific_name)}::${normKey(s.vietnamese_name)}`;
        if (seenCatalog.has(k)) continue;
        seenCatalog.add(k);
        catalog.push({
          vietnamese_name: s.vietnamese_name || '',
          scientific_name: s.scientific_name || '',
          other_names: s.other_names || [],
          old_scientific_names: s.old_scientific_names || [],
          vn_classification: s.vn_classification || 'Thông thường',
          cites_appendix: s.cites_appendix || 'Không',
          source: 'Danh mục loài đang nuôi'
        });
      }
      for (const ref of data?.classificationRefs || []) {
        const k = `${normKey(ref.scientific_name)}::${normKey(ref.vietnamese_name)}`;
        if (seenCatalog.has(k)) continue;
        seenCatalog.add(k);
        catalog.push({
          vietnamese_name: ref.vietnamese_name || '',
          scientific_name: ref.scientific_name || '',
          other_names: ref.other_names || [],
          old_scientific_names: ref.old_scientific_names || [],
          vn_classification: ref.vn_group || 'Thông thường',
          cites_appendix: ref.cites_appendix || 'Không',
          source: ref.vn_document_ref || 'Phân loại chuẩn'
        });
      }

      const threeLayerCtx = await loadThreeLayerContext();
      const unitNames = (data?.units || []).map((u) => u.name).filter(Boolean);
      const communeNames = [...new Set((data?.locations || []).map((l) => l.commune).filter(Boolean))].sort();
      const warningsByRow = new Map<number, typeof res.warnings>();
      for (const w of res.warnings || []) {
        const arr = warningsByRow.get(w.row) || [];
        arr.push(w);
        warningsByRow.set(w.row, arr);
      }

      const reconciledRows: Record<string, any>[] = [];
      const verifications: typeof rowVerifications = [];
      const initSel: Record<number, boolean> = {};

      res.rows.forEach((rawRow, idx) => {
        const r: Record<string, any> = { ...rawRow };
        const rawVn = String(r.species_vietnamese_name || '').trim();
        const rawSci = String(r.species_scientific_name || '').trim();
        const rawVnCls = String(r.vn_classification || '').trim();
        const rawCites = String(r.cites_classification || '').trim();

        const nVn = normKey(rawVn);
        const nSci = normKey(rawSci);

        let speciesStatus: (typeof rowVerifications)[number]['speciesStatus'] = 'none';
        const issues: string[] = [];
        let matched: RefEntry | undefined;
        let candidates: RefEntry[] = [];

        if (rawVn || rawSci) {
          const sciMatch = nSci
            ? catalog.find(
                (c) =>
                  normKey(c.scientific_name) === nSci ||
                  c.old_scientific_names.some((old) => normKey(old) === nSci)
              )
            : undefined;
          const vnMatch = nVn
            ? catalog.find(
                (c) =>
                  normKey(c.vietnamese_name) === nVn ||
                  c.other_names.some((o) => normKey(o) === nVn)
              )
            : undefined;

          if (sciMatch && vnMatch && normKey(sciMatch.scientific_name) === normKey(vnMatch.scientific_name)) {
            matched = sciMatch;
            // Auto-fill classification if blank in Excel
            if (!rawVnCls) r.vn_classification = matched.vn_classification;
            if (!rawCites) r.cites_classification = matched.cites_appendix;
            // Check classification discrepancy if Excel supplied different values
            const vnDiff = rawVnCls && normKey(rawVnCls) !== normKey(matched.vn_classification);
            const citesDiff = rawCites && normKey(rawCites) !== normKey(matched.cites_appendix);
            if (vnDiff || citesDiff) {
              speciesStatus = 'class_mismatch';
              if (vnDiff) issues.push(`Phân loại VN khác chuẩn (Excel: "${rawVnCls}" · App: "${matched.vn_classification}")`);
              if (citesDiff) issues.push(`Phụ lục CITES khác chuẩn (Excel: "${rawCites}" · App: "${matched.cites_appendix}")`);
            } else {
              speciesStatus = !rawVnCls || !rawCites ? 'auto_filled' : 'exact';
            }
          } else if (sciMatch) {
            matched = sciMatch;
            if (!rawVnCls) r.vn_classification = matched.vn_classification;
            if (!rawCites) r.cites_classification = matched.cites_appendix;
            if (!rawVn || normKey(matched.vietnamese_name) !== nVn) {
              speciesStatus = 'name_mismatch';
              issues.push(
                rawVn
                  ? `Tên tiếng Việt chênh lệch (Excel: "${rawVn}" · Chuẩn App: "${matched.vietnamese_name}")`
                  : `Thiếu tên tiếng Việt (Đề xuất theo tên KH: "${matched.vietnamese_name}")`
              );
            } else {
              speciesStatus = 'auto_filled';
            }
          } else if (vnMatch) {
            matched = vnMatch;
            if (!rawVnCls) r.vn_classification = matched.vn_classification;
            if (!rawCites) r.cites_classification = matched.cites_appendix;
            if (!rawSci || normKey(matched.scientific_name) !== nSci) {
              speciesStatus = 'sci_mismatch';
              issues.push(
                rawSci
                  ? `Tên khoa học chênh lệch (Excel: "${rawSci}" · Chuẩn App: "${matched.scientific_name}")`
                  : `Thiếu tên khoa học (Đề xuất theo tên Việt: "${matched.scientific_name}")`
              );
            } else {
              speciesStatus = 'auto_filled';
            }
          } else {
            // Check unified 2-branch parallel engine (VN + CITES Layer 2 > Layer 3 > Overrides)
            const hit3 = classifySpeciesThreeLayers(
              { scientific_name: rawSci, vietnamese_name: rawVn },
              threeLayerCtx
            );
            if (hit3.matched_any) {
              if (hit3.vn_matched && !rawVnCls) r.vn_classification = hit3.vn_classification;
              if (hit3.cites_matched && !rawCites) r.cites_classification = hit3.cites_appendix;
              const vnDiff = hit3.vn_matched && rawVnCls && normKey(rawVnCls) !== normKey(hit3.vn_classification);
              const citesDiff = hit3.cites_matched && rawCites && normKey(rawCites) !== normKey(hit3.cites_appendix);
              if (vnDiff || citesDiff) {
                speciesStatus = 'class_mismatch';
                if (vnDiff) issues.push(`Phân loại VN khác chuẩn (${hit3.vn_source_label}: "${hit3.vn_classification}" · Excel: "${rawVnCls}")`);
                if (citesDiff) issues.push(`Phụ lục CITES khác chuẩn (${hit3.cites_source_label}: "${hit3.cites_appendix}" · Excel: "${rawCites}")`);
              } else {
                speciesStatus = 'auto_filled';
              }
            } else {
              speciesStatus = 'unmatched';
              if (!rawVnCls) r.vn_classification = UNVERIFIED_CLASSIFICATION_LABEL;
              issues.push(
                `${UNVERIFIED_CLASSIFICATION_LABEL} — Chưa khớp ở cả 2 nhánh (VN & CITES). Không tự gán Thông thường.`
              );
              const firstVn = nVn.split(' ').slice(0, 2).join(' ');
              const firstSci = nSci.split(' ')[0];
              candidates = catalog
                .filter((c) => {
                  const cv = normKey(c.vietnamese_name);
                  const cs = normKey(c.scientific_name);
                  return (
                    (firstVn.length >= 3 && (cv.includes(firstVn) || firstVn.includes(cv))) ||
                    (firstSci.length >= 4 && cs.startsWith(firstSci))
                  );
                })
                .slice(0, 8);
            }
          }
        }

        // Check non-standard facility fields & parser warnings
        const fieldIssues: (typeof rowVerifications)[number]['fieldIssues'] = [];
        const rawUnit = String(r.management_unit || '').trim();
        if (rawUnit && unitNames.length && !unitNames.some((u) => normKey(u) === normKey(rawUnit))) {
          const bestUnit = unitNames.find((u) => normKey(u).includes(normKey(rawUnit)) || normKey(rawUnit).includes(normKey(u)));
          fieldIssues.push({
            key: 'management_unit',
            label: 'Đơn vị quản lý',
            rawValue: rawUnit,
            message: 'Tên đơn vị quản lý chưa khớp danh mục',
            suggestedValue: bestUnit,
            options: unitNames
          });
        }
        const rawCommune = String(r.facility_commune || '').trim();
        if (rawCommune && communeNames.length && !communeNames.some((c) => normKey(c) === normKey(rawCommune))) {
          const bestCom = communeNames.find((c) => normKey(c).includes(normKey(rawCommune)) || normKey(rawCommune).includes(normKey(c)));
          fieldIssues.push({
            key: 'facility_commune',
            label: 'Xã/Phường',
            rawValue: rawCommune,
            message: 'Tên Xã/Phường chưa khớp Cây địa danh',
            suggestedValue: bestCom,
            options: communeNames
          });
        }
        for (const pw of warningsByRow.get(r._row) || []) {
          if (fieldIssues.some((fi) => fi.key === pw.key)) continue;
          const regField = engineRegistry.find((f) => f.key === pw.key);
          fieldIssues.push({
            key: pw.key,
            label: pw.label,
            rawValue: pw.rawValue,
            message: pw.message,
            options: regField?.options
          });
        }

        reconciledRows.push(r);
        verifications.push({
          rowIdx: idx,
          excelRowNum: r._row || idx + 4,
          speciesStatus,
          issues,
          suggestedSpecies: matched
            ? {
                vietnamese_name: matched.vietnamese_name,
                scientific_name: matched.scientific_name,
                vn_classification: matched.vn_classification,
                cites_appendix: matched.cites_appendix,
                source: matched.source
              }
            : undefined,
          candidateSpecies: candidates.map((c) => ({
            vietnamese_name: c.vietnamese_name,
            scientific_name: c.scientific_name,
            vn_classification: c.vn_classification,
            cites_appendix: c.cites_appendix
          })),
          fieldIssues
        });

        // Auto-skip exact duplicate facility+species rows
        const fName = String(r.facility_name || '').trim().toLowerCase();
        const spName = String(r.species_vietnamese_name || '').trim().toLowerCase();
        const existingFac = data?.facilities.find((f) => f.facility_name.trim().toLowerCase() === fName);
        const exactMatch =
          existingFac &&
          (!spName ||
            data?.inventories.some((inv) => {
              if (inv.facility_id !== existingFac.id) return false;
              const sp = data?.species.find((s) => s.id === inv.species_id);
              return (
                sp?.vietnamese_name.trim().toLowerCase() === spName &&
                (inv.total || 0) === (Number(r.quantity_total) || 0)
              );
            }));
        initSel[idx] = !exactMatch;
      });

      setEditedImportRows(reconciledRows);
      setRowVerifications(verifications);
      setFacRowSelected(initSel);
    } catch (err: any) {
      setPreview(null);
      setEditedImportRows([]);
      setRowVerifications([]);
      setParseErr(err?.message || 'Không thể đọc cấu trúc Excel 3 tầng');
    }
  };

  const updateEditedImportRow = (rowIdx: number, patch: Record<string, any>) => {
    setEditedImportRows((prev) => prev.map((row, i) => (i === rowIdx ? { ...row, ...patch } : row)));
  };

  const updateEditedImportRowsBatch = (rowIndices: number[], patch: Record<string, any>) => {
    const idxSet = new Set(rowIndices);
    setEditedImportRows((prev) => prev.map((row, i) => (idxSet.has(i) ? { ...row, ...patch } : row)));
  };

  const excelCustomFieldsList = useMemo(
    () => (data?.registry || []).filter((f) => f.is_core === false || f.source === 'excel_import'),
    [data?.registry]
  );

  const handleDeleteFacilityDataOnly = async () => {
    if (!data) return;
    setDeletingFacilities(true);
    try {
      const now = new Date().toISOString();
      // Capture pre-delete snapshot in IndexedDB so user can still Undo if needed
      const snapPayload = {
        facilities: await db.facilities.toArray(),
        species: await db.species.toArray(),
        facility_species: await db.facility_species.toArray(),
        inventory: await db.inventory.toArray(),
        transactions: await db.transactions.toArray(),
        violations: await db.violations.toArray(),
        documents: await db.documents.toArray(),
        facility_owner_history: await db.facility_owner_history.toArray(),
        facility_code_history: await db.facility_code_history.toArray(),
        field_registry: await db.field_registry.toArray()
      };
      await db.import_snapshots.put({
        ...createBaseMeta({ id: 'latest-excel-import' }),
        file_name: `Before_Clear_Facilities_${formatDateForFilename()}.json`,
        imported_rows: data.facilities.length,
        snapshot_json: JSON.stringify(snapPayload)
      });

      let deletedCustomFieldCount = 0;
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
          db.facility_code_history,
          db.field_registry
        ],
        async () => {
          const softDeleteAll = async (tbl: any) => {
            const activeRows = await tbl.filter((x: any) => !x.is_deleted).toArray();
            for (const row of activeRows) {
              await tbl.update(row.id, {
                is_deleted: true,
                updated_at: now,
                version: (row.version || 0) + 1,
                sync_status: 'pending'
              });
            }
          };

          // ONLY soft-delete facility operational tables (propagates cleanly via DongBo_*.json!)
          // NEVER touch species, classification_refs, cites_index_cache, legal_documents, custom_species_overrides, units, locations, purposes!
          await softDeleteAll(db.facilities);
          await softDeleteAll(db.facility_species);
          await softDeleteAll(db.inventory);
          await softDeleteAll(db.transactions);
          await softDeleteAll(db.violations);
          await softDeleteAll(db.documents);
          await softDeleteAll(db.facility_owner_history);
          await softDeleteAll(db.facility_code_history);

          if (alsoDeleteExcelCustomFields) {
            const nonCoreFields = await db.field_registry
              .filter((f) => !f.is_deleted && (f.is_core === false || f.source === 'excel_import') && !f.is_system_locked)
              .toArray();
            for (const f of nonCoreFields) {
              await db.field_registry.update(f.id, {
                is_deleted: true,
                updated_at: now,
                version: (f.version || 0) + 1,
                sync_status: 'pending'
              });
              deletedCustomFieldCount++;
            }
          }
        }
      );

      await logAudit(
        'CLEAR_FACILITY_DATA_ONLY',
        'facilities',
        'all',
        `Xóa sạch dữ liệu cơ sở nuôi (${data.facilities.length} cơ sở)${
          deletedCustomFieldCount > 0 ? ` và ${deletedCustomFieldCount} trường phụ thêm từ Excel` : ''
        } — giữ nguyên toàn bộ dữ liệu lõi`
      );
      await runDataAudit();
      setDeleteFacModalOpen(false);
      setAlsoDeleteExcelCustomFields(false);
      showToast(
        `Đã xóa sạch dữ liệu cơ sở nuôi${
          deletedCustomFieldCount > 0 ? ` & ${deletedCustomFieldCount} trường phụ Excel` : ''
        } (toàn bộ dữ liệu lõi vẫn nguyên vẹn)!`
      );
    } finally {
      setDeletingFacilities(false);
    }
  };

  const applyAllStandardSuggestions = () => {
    setEditedImportRows((prev) =>
      prev.map((row, i) => {
        const v = rowVerifications[i];
        if (!v) return row;
        const next = { ...row };
        if (v.suggestedSpecies) {
          next.species_vietnamese_name = v.suggestedSpecies.vietnamese_name;
          next.species_scientific_name = v.suggestedSpecies.scientific_name;
          next.vn_classification = v.suggestedSpecies.vn_classification;
          next.cites_classification = v.suggestedSpecies.cites_appendix;
        }
        for (const fi of v.fieldIssues) {
          if (fi.suggestedValue) next[fi.key] = fi.suggestedValue;
        }
        return next;
      })
    );
    showToast('Đã áp dụng toàn bộ đề xuất tên loài, phân loại VN/CITES và địa danh chuẩn của App!');
  };

  const handleApproveNewColumn = async (nc: NewColumnSuggestion) => {
    if (!data) return;
    const facFields = data.registry.filter((r) => (r.entity_type || 'facility') === 'facility');
    const normLbl = (s?: string | null) =>
      String(s || '')
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .replace(/đ/g, 'd')
        .replace(/Đ/g, 'D')
        .replace(/\s+/g, ' ')
        .trim()
        .toLowerCase();
    const headerNorm = normLbl(nc.header);

    // Chặn tạo trường mở rộng trùng nhãn với trường lõi hoặc trường đã có (VD: "Tên tiếng Việt", "Tên khoa học (CITES)")
    const builtinSpeciesLabelMatch =
      ['ten tieng viet', 'ten viet nam', 'ten pho thong'].includes(headerNorm)
        ? facFields.find((f) => f.key === 'species_vietnamese_name')
        : ['ten khoa hoc', 'ten khoa hoc (cites)', 'ten khoa hoc cites'].includes(headerNorm)
          ? facFields.find((f) => f.key === 'species_scientific_name')
          : undefined;
    const existingMatch =
      builtinSpeciesLabelMatch ||
      facFields.find(
        (f) =>
          normLbl(f.label) === headerNorm ||
          (f.aliases || []).some((a) => normLbl(a) === headerNorm)
      );

    if (existingMatch) {
      showToast(
        `Không thể thêm mới: cột "${nc.header}" trùng với trường "${existingMatch.label}" (${existingMatch.key}) đã có trong hệ thống! Hãy chọn "Gộp vào cột có sẵn" hoặc "Bỏ qua".`
      );
      return;
    }

    const nextOrder = Math.max(0, ...facFields.map((r) => r.order || 0)) + 1;
    await upsertFieldRegistryByKey([
      {
        ...createBaseMeta({ id: `custom_facility_${nc.suggested_key}` }),
        entity_type: 'facility',
        key: nc.suggested_key,
        label: nc.header,
        default_label: nc.header,
        group_l1: nc.group_l1 || null,
        group_l2: nc.group_l2 || null,
        data_type: nc.suggested_type,
        required: false,
        options: [],
        aliases: [nc.header],
        legacy_names: [],
        is_system_locked: false,
        is_custom: true,
        is_core: false,
        source: 'excel_import',
        order: nextOrder
      } as any
    ]);
    // Auto-add new core column to Facilities table's saved templates so it appears immediately
    try {
      const rawTpls = localStorage.getItem('wf_col_templates_v2');
      if (rawTpls) {
        const parsed = JSON.parse(rawTpls);
        if (Array.isArray(parsed)) {
          const updatedTpls = parsed.map((t: any, idx: number) =>
            idx === 1 && Array.isArray(t.cols) && !t.cols.includes(nc.suggested_key)
              ? { ...t, cols: [...t.cols, nc.suggested_key] }
              : t
          );
          localStorage.setItem('wf_col_templates_v2', JSON.stringify(updatedTpls));
        }
      }
    } catch {
      // ignore
    }
  };

  const handleConfirmAtomicImport = async () => {
    setImportErrorBanner('');
    if (!preview || !data) {
      const msg = 'Chưa có dữ liệu xem trước từ file Excel để nhập.';
      setImportErrorBanner(msg);
      showToast(msg);
      return;
    }
    if (preview.errors.length > 0) {
      const msg = `Không thể nhập: File đang có ${preview.errors.length} lỗi nghiêm trọng. Vui lòng xem mục "Danh sách lỗi cần sửa" bên dưới và xử lý trước khi nhập.`;
      setImportErrorBanner(msg);
      showToast(msg);
      return;
    }

    const rowsToImport = editedImportRows.length === preview.rows.length ? editedImportRows : preview.rows;
    const validSelectedRows = rowsToImport.filter(
      (r, idx) => facRowSelected[idx] !== false && String(r?.facility_name || '').trim() !== ''
    );
    if (validSelectedRows.length === 0) {
      const msg =
        'Không có dòng cơ sở nuôi hợp lệ nào được chọn để nhập (hãy kiểm tra cột "Tên cơ sở" có dữ liệu và ít nhất 1 dòng được chọn).';
      setImportErrorBanner(msg);
      showToast(msg);
      return;
    }

    const invalidNewCols = preview.newColumns.filter((nc) => {
      const act = newColActions[nc.suggested_key] || 'add';
      return act !== 'add' && act !== 'skip' && !act.startsWith('merge:');
    });
    if (invalidNewCols.length > 0) {
      const msg = `Vui lòng chọn cách xử lý (Thêm mới / Gộp / Bỏ qua) cho cột mới: ${invalidNewCols.map((c) => c.header).join(', ')}.`;
      setImportErrorBanner(msg);
      showToast(msg);
      return;
    }

    setImportingExcel(true);
    try {
      // Đọc mã văn bản VN hiện hành TRƯỚC khi mở db.transaction (vì db.legal_documents không nằm trong store của transaction!)
      const activeVnDocCode = await getActiveVnDocCodeFromDb();

      // 1. Capture pre-import snapshot in IndexedDB so user can Undo completely (Requirement #2)
      const snapshotPayload = {
        facilities: await db.facilities.toArray(),
        species: await db.species.toArray(),
        facility_species: await db.facility_species.toArray(),
        inventory: await db.inventory.toArray(),
        violations: await db.violations.toArray(),
        field_registry: await db.field_registry.toArray()
      };
      await db.import_snapshots.put({
        ...createBaseMeta({ id: 'latest-excel-import' }),
        file_name: fileName || 'excel_import.xlsx',
        imported_rows: validSelectedRows.length,
        snapshot_json: JSON.stringify(snapshotPayload)
      });

      let mergedVnAliases: string[] | null = null;
      const importedVnGroups = new Set<string>();
      let createdFacilityCount = 0;
      let updatedFacilityCount = 0;
      let skippedFacilityCount = 0;
      let totalSpeciesLinked = 0;

      await db.transaction(
        'rw',
        [db.field_registry, db.facilities, db.species, db.facility_species, db.inventory, db.violations],
        async () => {
          const mergeMap = new Map<string, string>();
          const extraKeys = new Set<string>();
          const skippedKeys = new Set<string>();
          for (const nc of preview.newColumns) {
            const action = newColActions[nc.suggested_key] || 'add';
            if (action === 'add') {
              await handleApproveNewColumn(nc);
              extraKeys.add(nc.suggested_key);
            } else if (action.startsWith('merge:')) {
              const targetKey = action.slice(6);
              mergeMap.set(nc.suggested_key, targetKey);
              const targetField = data.registry.find(
                (f) => (f.entity_type || 'facility') === 'facility' && f.key === targetKey
              );
              if (targetField) {
                const nextAliases = [...new Set([...(targetField.aliases || []), nc.header])];
                await db.field_registry.update(targetField.id, {
                  aliases: nextAliases,
                  updated_at: new Date().toISOString(),
                  version: (targetField.version || 1) + 1
                });
                if (targetKey === 'vn_classification') {
                  mergedVnAliases = nextAliases;
                }
              }
            } else {
              // Rule #4: Bỏ qua / không chọn Thêm mới hoặc Gộp -> loại bỏ hoàn toàn
              skippedKeys.add(nc.suggested_key);
            }
          }
          for (const cf of data.registry.filter((f) => f.is_core === false || f.source === 'excel_import' || f.is_custom)) {
            if (!skippedKeys.has(cf.key)) {
              extraKeys.add(cf.key);
            }
          }

          const knownProvinces = [...new Set((data.locations || []).map((l) => l.province).filter(Boolean))];
          const vioByRow = new Map(preview.violations.map((v) => [v.row, v.items]));
          const baseGroupedFacilities = groupFacilityImportRows(rowsToImport, {
            selectedMap: facRowSelected,
            mergeMap,
            extraKeys,
            skippedKeys,
            violationsByRow: vioByRow
          });

          // Apply user-chosen internal duplicate merges ("Gộp chung 1 cơ sở")
          const internalMatches = detectInternalFacilityDuplicates(baseGroupedFacilities);
          const groupByKey = new Map<string, GroupedFacilityImport>(
            baseGroupedFacilities.map((g) => [g.identityKey, { ...g, facilityRow: { ...g.facilityRow }, breedingPurposes: [...g.breedingPurposes], extraFields: { ...g.extraFields }, speciesItems: [...g.speciesItems], violations: [...g.violations] }])
          );
          const mergedAwayKeys = new Set<string>();
          for (const m of internalMatches) {
            if (internalDupChoices[m.id] !== 'merge') continue;
            const left = groupByKey.get(m.leftKey);
            const right = groupByKey.get(m.rightKey);
            if (!left || !right || mergedAwayKeys.has(m.leftKey) || mergedAwayKeys.has(m.rightKey)) continue;
            for (const [k, v] of Object.entries(right.facilityRow)) {
              if (v !== undefined && v !== null && String(v).trim() !== '' && (left.facilityRow[k] === undefined || String(left.facilityRow[k]).trim() === '')) {
                left.facilityRow[k] = v;
              }
            }
            for (const [k, v] of Object.entries(right.extraFields)) {
              if (v !== undefined && v !== null && String(v).trim() !== '' && left.extraFields[k] === undefined) {
                left.extraFields[k] = v;
              }
            }
            for (const p of right.breedingPurposes) {
              if (!left.breedingPurposes.includes(p)) left.breedingPurposes.push(p);
            }
            left.speciesItems.push(...right.speciesItems);
            left.violations.push(...right.violations);
            left.rowIndices.push(...right.rowIndices);
            left.excelRowNums.push(...right.excelRowNums);
            mergedAwayKeys.add(m.rightKey);
          }
          const groupedFacilities = [...groupByKey.values()].filter((g) => !mergedAwayKeys.has(g.identityKey));

          // Build existing facility index & existing duplicate matches (3 explicit choices: Gộp / Tách / Bỏ)
          const existingFacilities = await db.facilities.filter((f) => !f.is_deleted).toArray();
          const existingFacById = new Map<string, Facility>(existingFacilities.map((ef) => [ef.id, ef]));
          const existingFacByKey = new Map<string, Facility>();
          for (const ef of existingFacilities) {
            existingFacByKey.set(buildFacilityIdentityKey(ef), ef);
          }
          const existingMatches = detectExistingFacilityDuplicates(groupedFacilities, existingFacilities);
          const existingMatchByIncomingKey = new Map(existingMatches.map((m) => [m.incomingKey, m]));

          const existingFsAll = await db.facility_species.filter((fs) => !fs.is_deleted).toArray();
          const existingInvAll = await db.inventory.filter((inv) => !inv.is_deleted).toArray();
          const existingVioAll = await db.violations.filter((v) => !v.is_deleted).toArray();

          const cleanCodeStatus = (rawCode: string, rawStatus: unknown): string => {
            const st = String(rawStatus || '').trim();
            if (isCodeRevokedStatus(st)) return 'Đã thu hồi';
            if (rawCode) return st && !isPlaceholderCode(st) ? st : 'Hiện hành';
            return '';
          };

          const parseCoordNum = (v: unknown): number | null => {
            if (typeof v === 'number' && Number.isFinite(v)) return v;
            const s = String(v ?? '').trim().replace(',', '.');
            if (!s) return null;
            const n = Number(s);
            return Number.isFinite(n) ? n : null;
          };

          for (const grp of groupedFacilities) {
            const r = grp.facilityRow;
            const cleanFacCode = sanitizeFacilityCode(r.breeding_code_number ?? r.facility_code);
            const cleanCitesCode = sanitizeFacilityCode(r.cites_code_number ?? r.cites_code);
            const cleanSecCitesCode = sanitizeFacilityCode(r.cites_secretariat_code);
            const facName = String(r.facility_name || '').trim() || cleanFacCode;
            if (!facName) continue;

            // Rule #1: Honor user's 3-way choice (Gộp / Tách / Bỏ) for duplicates against existing IndexedDB facilities
            const dbMatch = existingMatchByIncomingKey.get(grp.identityKey);
            const dbChoice = dbMatch ? existingDupChoices[dbMatch.id] || 'merge' : 'split';
            if (dbMatch && dbChoice === 'skip') {
              skippedFacilityCount++;
              continue;
            }

            const normalizedProvince = normalizeProvinceName(r.facility_province, knownProvinces);
            const normalizedOwnerProvince = normalizeProvinceName(r.owner_province, knownProvinces);
            const normalizedManagerProvince = normalizeProvinceName(r.manager_province, knownProvinces);
            // Rule #1: NEVER auto-concatenate address_detail from province/commune/village! Keep each tier independent.
            const incomingFacDetail = String(r.facility_address_detail || '').trim();
            const incomingOwnerDetail = String(r.owner_address_detail || '').trim();
            const incomingManagerDetail = String(r.manager_address_detail || '').trim();
            const incomingLat = parseCoordNum(r.coord_google_x);
            const incomingLng = parseCoordNum(r.coord_google_y);

            // Rule #4: Filter extraFields strictly to approved extraKeys only (never skippedKeys)
            const approvedExtra: Record<string, any> = {};
            for (const [ek, ev] of Object.entries(grp.extraFields)) {
              if (!skippedKeys.has(ek) && extraKeys.has(ek)) {
                approvedExtra[ek] = ev;
              }
            }

            const existingFac =
              dbChoice === 'split'
                ? undefined
                : (dbMatch ? existingFacById.get(dbMatch.existingFacilityId) : undefined) ||
                  existingFacByKey.get(grp.identityKey);
            let facId: string;
            const finalOwnerName = String(r.owner_name || existingFac?.owner_name || '').trim();

            if (existingFac) {
              facId = existingFac.id;
              const mergedPurposes = [
                ...new Set([...(existingFac.breeding_purposes || []), ...grp.breedingPurposes].filter(Boolean))
              ];
              const mergedExtra = {
                ...(existingFac.extra_fields || {}),
                ...approvedExtra
              };
              const finalFacCode = cleanFacCode || sanitizeFacilityCode(existingFac.facility_code);
              const finalCitesCode = cleanCitesCode || sanitizeFacilityCode(existingFac.cites_code);
              const finalProvince =
                normalizedProvince || normalizeProvinceName(existingFac.province, knownProvinces) || '';
              const finalCommune = String(r.facility_commune || existingFac.commune || '').trim();
              const finalVillage = String(r.facility_village || existingFac.village || '').trim();

              const updatedFac: Facility = {
                ...existingFac,
                ...mergedExtra,
                extra_fields: Object.keys(mergedExtra).length > 0 ? mergedExtra : existingFac.extra_fields,
                facility_code: finalFacCode,
                code_status:
                  cleanCodeStatus(finalFacCode, r.breeding_code_status) ||
                  cleanCodeStatus(finalFacCode, existingFac.code_status),
                code_issue_date: String(r.breeding_code_issue_date || existingFac.code_issue_date || ''),
                cites_code: finalCitesCode,
                cites_code_issue_date: String(r.cites_code_issue_date || existingFac.cites_code_issue_date || ''),
                cites_code_status:
                  cleanCodeStatus(finalCitesCode, r.cites_code_status) ||
                  cleanCodeStatus(finalCitesCode, existingFac.cites_code_status),
                cites_secretariat_code: cleanSecCitesCode || sanitizeFacilityCode(existingFac.cites_secretariat_code),
                cites_secretariat_issue_date: String(
                  r.cites_secretariat_issue_date || existingFac.cites_secretariat_issue_date || ''
                ),
                facility_name: facName || existingFac.facility_name,
                activity_status: String(r.activity_status || existingFac.activity_status || 'Đang hoạt động'),
                breeding_purposes: mergedPurposes,
                owner_name: finalOwnerName,
                owner_type: String(r.owner_type || existingFac.owner_type || 'Cá nhân'),
                owner_phone: String(r.owner_phone || existingFac.owner_phone || ''),
                owner_cccd: String(r.owner_id_number || existingFac.owner_cccd || ''),
                owner_cccd_issue_date: String(r.owner_id_issue_date || existingFac.owner_cccd_issue_date || ''),
                owner_province: normalizedOwnerProvince || existingFac.owner_province || '',
                owner_commune: String(r.owner_commune || existingFac.owner_commune || '').trim(),
                owner_village: String(r.owner_village || existingFac.owner_village || '').trim(),
                owner_address_detail: incomingOwnerDetail || existingFac.owner_address_detail || '',
                owner_address: incomingOwnerDetail || existingFac.owner_address || '',
                business_reg_number: String(r.business_reg_number || existingFac.business_reg_number || ''),
                business_reg_issue_date: String(r.business_reg_issue_date || existingFac.business_reg_issue_date || ''),
                owner_tax_code: String(r.tax_code_number || existingFac.owner_tax_code || ''),
                tax_code_issue_date: String(r.tax_code_issue_date || existingFac.tax_code_issue_date || ''),
                owner_is_manager:
                  r.owner_is_manager !== undefined
                    ? r.owner_is_manager === 'Có' || r.owner_is_manager === true
                    : existingFac.owner_is_manager,
                // Rule #3: NEVER auto-copy owner_name to manager_name!
                manager_name: String(r.manager_name || existingFac.manager_name || '').trim(),
                manager_phone: String(r.manager_phone || existingFac.manager_phone || ''),
                manager_cccd: String(r.manager_id_number || existingFac.manager_cccd || ''),
                manager_cccd_issue_date: String(r.manager_id_issue_date || existingFac.manager_cccd_issue_date || ''),
                manager_province: normalizedManagerProvince || existingFac.manager_province || '',
                manager_commune: String(r.manager_commune || existingFac.manager_commune || '').trim(),
                manager_village: String(r.manager_village || existingFac.manager_village || '').trim(),
                manager_address_detail: incomingManagerDetail || existingFac.manager_address_detail || '',
                manager_address: incomingManagerDetail || existingFac.manager_address || '',
                province: finalProvince,
                commune: finalCommune,
                village: finalVillage,
                address_full: incomingFacDetail || existingFac.address_full || '',
                lat: incomingLat !== null ? incomingLat : existingFac.lat,
                lng: incomingLng !== null ? incomingLng : existingFac.lng,
                management_unit: String(r.management_unit || existingFac.management_unit || 'Hạt Kiểm lâm khu vực I'),
                violation_status: grp.violations.length > 0 ? 'Đã xử phạt' : existingFac.violation_status,
                note: String(r.notes || existingFac.note || ''),
                updated_at: new Date().toISOString(),
                version: (existingFac.version || 1) + 1,
                sync_status: 'pending'
              };
              await db.facilities.put(updatedFac);
              existingFacByKey.set(grp.identityKey, updatedFac);
              existingFacById.set(updatedFac.id, updatedFac);
              updatedFacilityCount++;
            } else {
              facId = crypto.randomUUID();
              const finalProvince = normalizedProvince || '';
              const finalCommune = String(r.facility_commune || '').trim();
              const finalVillage = String(r.facility_village || '').trim();

              const newFac: Facility = {
                ...createBaseMeta({ id: facId }),
                ...approvedExtra,
                extra_fields: Object.keys(approvedExtra).length > 0 ? approvedExtra : undefined,
                facility_code: cleanFacCode,
                code_status: cleanCodeStatus(cleanFacCode, r.breeding_code_status),
                code_issue_date: String(r.breeding_code_issue_date || ''),
                cites_code: cleanCitesCode,
                cites_code_issue_date: String(r.cites_code_issue_date || ''),
                cites_code_status: cleanCodeStatus(cleanCitesCode, r.cites_code_status),
                cites_secretariat_code: cleanSecCitesCode,
                cites_secretariat_issue_date: String(r.cites_secretariat_issue_date || ''),
                facility_name: facName,
                activity_status: String(r.activity_status || 'Đang hoạt động'),
                breeding_purposes: grp.breedingPurposes,
                owner_name: finalOwnerName,
                owner_type: String(r.owner_type || 'Cá nhân'),
                owner_phone: String(r.owner_phone || ''),
                owner_cccd: String(r.owner_id_number || ''),
                owner_cccd_issue_date: String(r.owner_id_issue_date || ''),
                owner_province: normalizedOwnerProvince,
                owner_commune: String(r.owner_commune || '').trim(),
                owner_village: String(r.owner_village || '').trim(),
                owner_address_detail: incomingOwnerDetail,
                owner_address: incomingOwnerDetail,
                business_reg_number: String(r.business_reg_number || ''),
                business_reg_issue_date: String(r.business_reg_issue_date || ''),
                owner_tax_code: String(r.tax_code_number || ''),
                tax_code_issue_date: String(r.tax_code_issue_date || ''),
                owner_is_manager: r.owner_is_manager === 'Có' || r.owner_is_manager === true,
                // Rule #3: NEVER auto-copy owner_name to manager_name! Leave blank ("") if missing in Excel
                manager_name: String(r.manager_name || '').trim(),
                manager_phone: String(r.manager_phone || ''),
                manager_cccd: String(r.manager_id_number || ''),
                manager_cccd_issue_date: String(r.manager_id_issue_date || ''),
                manager_province: normalizedManagerProvince,
                manager_commune: String(r.manager_commune || '').trim(),
                manager_village: String(r.manager_village || '').trim(),
                manager_address_detail: incomingManagerDetail,
                manager_address: incomingManagerDetail,
                province: finalProvince,
                commune: finalCommune,
                village: finalVillage,
                address_full: incomingFacDetail,
                lat: incomingLat,
                lng: incomingLng,
                management_unit: String(r.management_unit || 'Hạt Kiểm lâm khu vực I'),
                violation_status: grp.violations.length > 0 ? 'Đã xử phạt' : 'Chưa xử phạt',
                note: String(r.notes || '')
              };
              await db.facilities.put(newFac);
              if (dbChoice !== 'split') {
                existingFacByKey.set(grp.identityKey, newFac);
              }
              existingFacById.set(newFac.id, newFac);
              createdFacilityCount++;
            }

            // Link all species items belonging to this unique facility (upsert per species to avoid duplicates)
            for (const spItem of grp.speciesItems) {
              if (
                spItem.vn_classification &&
                spItem.vn_classification !== UNVERIFIED_CLASSIFICATION_LABEL
              ) {
                importedVnGroups.add(spItem.vn_classification);
              }
              const targetVn = spItem.species_vietnamese_name;
              const targetSci = spItem.species_scientific_name;
              let sp = await db.species
                .filter(
                  (s) =>
                    !s.is_deleted &&
                    Boolean(
                      (targetSci && normalizeSciKey(s.scientific_name) === normalizeSciKey(targetSci)) ||
                        (targetVn && s.vietnamese_name.toLowerCase() === targetVn.toLowerCase())
                    )
                )
                .first();
              if (!sp) {
                const importedVnCls =
                  spItem.vn_classification === UNVERIFIED_CLASSIFICATION_LABEL ? '' : spItem.vn_classification;
                const spId = crypto.randomUUID();
                sp = {
                  ...createBaseMeta({ id: spId }),
                  species_code: `SP-IMP-${Math.floor(100 + Math.random() * 900)}`,
                  vietnamese_name: targetVn,
                  scientific_name: targetSci,
                  other_names: spItem.species_other_name ? [spItem.species_other_name] : [],
                  vn_classification: importedVnCls,
                  vn_priority: computeVnPriorityForDoc(importedVnCls, activeVnDocCode, false),
                  cites_appendix: spItem.cites_classification || 'Không',
                  legal_source: importedVnCls ? activeVnDocCode : '',
                  effective_date: '2026-01-01',
                  status: 'Đang áp dụng'
                } as Species;
                await db.species.put(sp);
              }

              const invNums = {
                bm_duc: spItem.bm_duc,
                bm_cai: spItem.bm_cai,
                k_duc: spItem.k_duc,
                k_cai: spItem.k_cai,
                k_cxd: spItem.k_cxd
              };

              const existingFs = existingFsAll.find(
                (fs) => fs.facility_id === facId && fs.species_id === sp!.id
              );
              if (existingFs) {
                await db.facility_species.update(existingFs.id, {
                  purpose: grp.breedingPurposes.join(', ') || existingFs.purpose,
                  farming_form: spItem.species_farming_form || existingFs.farming_form,
                  updated_at: new Date().toISOString(),
                  version: (existingFs.version || 1) + 1,
                  sync_status: 'pending'
                });
                const existingInv = existingInvAll.find(
                  (inv) => inv.facility_species_id === existingFs.id
                );
                if (existingInv) {
                  await db.inventory.update(existingInv.id, {
                    ...invNums,
                    total: computeInventoryTotal(invNums),
                    updated_at: new Date().toISOString(),
                    version: (existingInv.version || 1) + 1,
                    sync_status: 'pending'
                  });
                } else {
                  const newInv = {
                    ...createBaseMeta(),
                    facility_species_id: existingFs.id,
                    facility_id: facId,
                    species_id: sp.id,
                    ...invNums,
                    total: computeInventoryTotal(invNums)
                  };
                  await db.inventory.put(newInv);
                  existingInvAll.push(newInv);
                }
              } else {
                const fsId = crypto.randomUUID();
                const newFs = {
                  ...createBaseMeta({ id: fsId }),
                  facility_id: facId,
                  species_id: sp.id,
                  purpose: grp.breedingPurposes.join(', '),
                  farming_form: spItem.species_farming_form || undefined
                };
                await db.facility_species.put(newFs);
                existingFsAll.push(newFs);

                const newInv = {
                  ...createBaseMeta(),
                  facility_species_id: fsId,
                  facility_id: facId,
                  species_id: sp.id,
                  ...invNums,
                  total: computeInventoryTotal(invNums)
                };
                await db.inventory.put(newInv);
                existingInvAll.push(newInv);
              }
              totalSpeciesLinked++;
            }

            // Link deduplicated violations for this facility
            for (const vItem of grp.violations) {
              const decNum = String(vItem.violation_decision_number || '');
              const decDate = String(vItem.violation_decision_date || '');
              const act = String(vItem.violation_act || '');
              const dupVio = existingVioAll.some(
                (ev) =>
                  ev.facility_id === facId &&
                  ev.decision_number === decNum &&
                  ev.decision_date === decDate &&
                  ev.act === act
              );
              if (dupVio) continue;
              const vio: ViolationRecord = {
                ...createBaseMeta(),
                facility_id: facId,
                decision_number: decNum,
                decision_date: decDate,
                authority: String(vItem.violation_authority || ''),
                subject: String(vItem.violation_subject || finalOwnerName),
                act,
                legal_basis: String(vItem.violation_legal_basis || ''),
                fine_amount: 0,
                status: 'Đã xử lý',
                note: 'Tách tự động từ ô Alt+Enter Excel 3 tầng'
              };
              await db.violations.put(vio);
              existingVioAll.push(vio);
            }
          }
        }
      );

      const importedFacilityCount = createdFacilityCount + updatedFacilityCount;

      // Save toggled "Lưu loài mới" entries into custom_species_overrides (auto-synced via DongBo_*.json on Google Drive)
      let savedNewSpeciesCount = 0;
      const savedOverrideKeys = new Set<string>();
      for (const v of rowVerifications) {
        if (v.speciesStatus !== 'unmatched') continue;
        const baseRow = preview.rows[v.rowIdx] || {};
        const sciNorm = normalizeSciKey(baseRow.species_scientific_name);
        const vnNorm = normalizeVnKey(baseRow.species_vietnamese_name);
        const gKey = sciNorm ? `sci::${sciNorm}` : vnNorm ? `vn::${vnNorm}` : `row::${v.rowIdx}`;
        if (!saveNewSpeciesMap[gKey] || savedOverrideKeys.has(gKey)) continue;
        savedOverrideKeys.add(gKey);
        const curRow = rowsToImport[v.rowIdx] || {};
        const sciVal = String(curRow.species_scientific_name || '').trim();
        const vnVal = String(curRow.species_vietnamese_name || '').trim();
        const vnClsRaw = String(curRow.vn_classification || '').trim();
        const citesVal = String(curRow.cites_classification || 'Không').trim();
        if (sciVal || vnVal) {
          await saveCustomSpeciesOverride({
            scientific_name: sciVal || vnVal,
            vietnamese_name: vnVal,
            vn_classification: vnClsRaw === UNVERIFIED_CLASSIFICATION_LABEL ? '' : vnClsRaw,
            cites_appendix: citesVal || 'Không'
          });
          savedNewSpeciesCount++;
        }
      }

      if (mergedVnAliases) {
        await syncUnifiedVnClassificationFields({ aliases: mergedVnAliases });
      }
      if (importedVnGroups.size > 0) {
        await syncVnOptionsFromData([...importedVnGroups]);
      }

      await logAudit(
        'IMPORT_EXCEL_3TIER',
        'facilities',
        'batch',
        `Nhập thành công ${importedFacilityCount} cơ sở nuôi (tạo mới ${createdFacilityCount}, cập nhật ${updatedFacilityCount} · ${totalSpeciesLinked} mục loài) từ ${fileName}${
          savedNewSpeciesCount > 0 ? ` (lưu ${savedNewSpeciesCount} loài mới)` : ''
        }`
      );
      await runDataAudit();
      showToast(
        `Đã nhập thành công ${importedFacilityCount} cơ sở nuôi (${
          updatedFacilityCount > 0 || skippedFacilityCount > 0
            ? `tạo mới ${createdFacilityCount}, gộp ${updatedFacilityCount}${skippedFacilityCount > 0 ? `, bỏ qua ${skippedFacilityCount}` : ''}`
            : `gộp từ ${validSelectedRows.length} dòng loài`
        })${
          savedNewSpeciesCount > 0 ? ` & lưu ${savedNewSpeciesCount} loài mới (tự đồng bộ Drive)` : ''
        }!`
      );
      setPreview(null);
      setSaveNewSpeciesMap({});
      setSelectedStandardSpeciesMap({});
      setActiveStandardPickerKey(null);
      setStandardPickerQuery('');
      setImportErrorBanner('');
    } catch (err: any) {
      console.error('handleConfirmAtomicImport error:', err);
      const errMsg = `Lỗi khi nhập dữ liệu: ${err?.message || String(err)}`;
      setImportErrorBanner(errMsg);
      showToast(errMsg);
    } finally {
      setImportingExcel(false);
    }
  };

  const handleUndoLastImport = async () => {
    const snap = data?.lastSnapshot;
    if (!snap) return;
    const ok = await confirm({
      title: 'Hoàn tác lần nhập Excel',
      message: `Xác nhận HOÀN TÁC lần nhập file "${snap.file_name}" (${snap.imported_rows} dòng, lúc ${new Date(snap.created_at).toLocaleString('vi-VN')})?`,
      detail: 'Toàn bộ dữ liệu cơ sở, loài, tồn kho, vi phạm và Field Registry sẽ trở về nguyên trạng trước khi nhập.',
      tone: 'warning',
      confirmLabel: 'Xác nhận hoàn tác'
    });
    if (!ok) return;

    const restored = JSON.parse(snap.snapshot_json);
    await db.transaction(
      'rw',
      [db.facilities, db.species, db.facility_species, db.inventory, db.violations, db.field_registry, db.import_snapshots],
      async () => {
        await db.facilities.clear();
        await db.species.clear();
        await db.facility_species.clear();
        await db.inventory.clear();
        await db.violations.clear();
        await db.field_registry.clear();

        if (restored.facilities?.length) await db.facilities.bulkPut(restored.facilities);
        if (restored.species?.length) await db.species.bulkPut(restored.species);
        if (restored.facility_species?.length) await db.facility_species.bulkPut(restored.facility_species);
        if (restored.inventory?.length) await db.inventory.bulkPut(restored.inventory);
        if (restored.violations?.length) await db.violations.bulkPut(restored.violations);
        if (restored.field_registry?.length) await db.field_registry.bulkPut(restored.field_registry);
        await db.import_snapshots.delete('latest-excel-import');
      }
    );

    await logAudit('UNDO_EXCEL_IMPORT', 'facilities', 'batch', `Hoàn tác lần nhập Excel "${snap.file_name}"`);
    await runDataAudit();
    showToast(`Đã hoàn tác nguyên trạng trước khi nhập file "${snap.file_name}"!`);
  };

  // Export / Import Management Units Excel (with Styled A4 + Smart Dedup Preview + Reset)
  const exportUnitsExcel = () => {
    if (!data) return;
    const headers = ['STT', 'Tên đơn vị', 'Địa bàn phụ trách', 'Địa chỉ', 'Điện thoại', 'Người phụ trách', 'Vĩ độ (Lat)', 'Kinh độ (Lng)'];
    const body = sortedUnits.map((u, idx) => [
      idx + 1,
      u.name,
      u.area || '',
      u.address || '',
      u.phone || '',
      u.leader_name || '',
      u.lat ?? '',
      u.lng ?? ''
    ]);
    const aoa = [headers, ...body];
    const ws = buildStyledWorksheet({
      aoa,
      headerStartRow: 0,
      headerRowCount: 1,
      dataStartRow: 1,
      dataEndRow: Math.max(1, aoa.length - 1),
      colCount: headers.length,
      centerColIndices: [0, 6, 7]
    });
    writeStyledWorkbook([{ name: 'DonViQuanLy', ws }], `danh_muc_don_vi_quan_ly_${formatDateForFilename()}.xlsx`);
    showToast('Đã xuất file Excel danh mục Đơn vị quản lý chuẩn A4!');
  };

  const importUnitsExcel = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file || !data) return;
    const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const rows: any[] = XLSX.utils.sheet_to_json(ws);

    const norm = (s: string) => s.trim().toLowerCase();
    let skippedExactCount = 0;
    const items: NonNullable<typeof catalogImportModal>['items'] = [];

    rows.forEach((r, idx) => {
      const name = String(r['Tên đơn vị'] || r['name'] || '').trim();
      if (!name) return;
      const area = String(r['Địa bàn phụ trách'] || r['area'] || '').trim();
      const address = String(r['Địa chỉ'] || r['address'] || '').trim();
      const phone = String(r['Điện thoại'] || r['phone'] || '').trim();
      const leader_name = String(r['Người phụ trách'] || r['leader_name'] || '').trim();
      const lat = r['Vĩ độ (Lat)'] !== undefined && r['Vĩ độ (Lat)'] !== '' ? Number(r['Vĩ độ (Lat)']) : null;
      const lng = r['Kinh độ (Lng)'] !== undefined && r['Kinh độ (Lng)'] !== '' ? Number(r['Kinh độ (Lng)']) : null;

      const existing = data.units.find((u) => norm(u.name) === norm(name));
      if (existing) {
        const isExact =
          norm(existing.area || '') === norm(area) &&
          norm(existing.address || '') === norm(address) &&
          norm(existing.phone || '') === norm(phone) &&
          norm(existing.leader_name || '') === norm(leader_name);
        if (isExact) {
          skippedExactCount++;
          return;
        }
        items.push({
          id: `u-${idx}`,
          status: 'overlap',
          label: name,
          detail: `Trùng tên đơn vị — Địa bàn mới: "${area || '—'}", SĐT: "${phone || '—'}" (Cũ: "${existing.area || '—'}")`,
          selected: true,
          existingId: existing.id,
          payload: { name, area, address, phone, leader_name, lat, lng }
        });
      } else {
        items.push({
          id: `u-${idx}`,
          status: 'new',
          label: name,
          detail: `Mới hoàn toàn — Địa bàn: "${area || '—'}"`,
          selected: true,
          payload: { name, area, address, phone, leader_name, lat, lng }
        });
      }
    });

    e.target.value = '';
    if (items.length === 0) {
      showToast(`Tất cả ${skippedExactCount} đơn vị trong file đều trùng hoàn toàn với dữ liệu hiện có (đã tự động bỏ qua)!`);
      return;
    }
    setCatalogImportModal({
      kind: 'units',
      title: `Xem trước nhập Đơn vị quản lý (${file.name})`,
      skippedExactCount,
      items
    });
  };

  const handleResetUnits = async () => {
    if (!data || data.units.length === 0) {
      showToast('Danh mục Đơn vị quản lý hiện đang trống.');
      return;
    }
    if (
      !(await confirm({
        title: 'Xóa toàn bộ Đơn vị quản lý',
        message: `Xác nhận XÓA TOÀN BỘ ${data.units.length} Đơn vị quản lý hiện có để nạp lại từ đầu?`,
        detail: 'Hệ thống sẽ tự lưu 1 bản snapshot tạm và ghi Nhật ký thao tác trước khi xóa.',
        tone: 'danger',
        confirmLabel: 'Xác nhận xóa tất cả'
      }))
    ) {
      return;
    }
    const allUnits = await db.management_units.toArray();
    await db.import_snapshots.put({
      ...createBaseMeta({ id: 'reset-units-snapshot' }),
      file_name: 'snapshot_truoc_khi_xoa_don_vi_ql.json',
      imported_rows: allUnits.length,
      snapshot_json: JSON.stringify({ management_units: allUnits })
    });
    await db.management_units.clear();
    await logAudit('RESET_MANAGEMENT_UNITS', 'management_units', 'all', `Xóa sạch ${allUnits.length} đơn vị quản lý (đã lưu snapshot tạm)`);
    showToast(`Đã xóa sạch ${allUnits.length} đơn vị quản lý (đã lưu snapshot dự phòng)!`);
  };

  // Export / Import Locations 3-level Excel (with Styled A4 + Smart Dedup Preview + Reset)
  const exportLocationsExcel = () => {
    if (!data) return;
    const headers = ['STT', 'Tỉnh/Thành phố', 'Xã/Phường', 'Thôn/TDP'];
    const body = data.locations.map((l, idx) => [idx + 1, l.province, l.commune, l.village]);
    const aoa = [headers, ...body];
    const ws = buildStyledWorksheet({
      aoa,
      headerStartRow: 0,
      headerRowCount: 1,
      dataStartRow: 1,
      dataEndRow: Math.max(1, aoa.length - 1),
      colCount: headers.length,
      centerColIndices: [0]
    });
    writeStyledWorkbook([{ name: 'DiaDanh3Cap', ws }], `cay_dia_danh_3_cap_${formatDateForFilename()}.xlsx`);
    showToast('Đã xuất file Excel Cây địa danh 3 cấp chuẩn A4!');
  };

  const importLocationsExcel = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file || !data) return;
    const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const rows: any[] = XLSX.utils.sheet_to_json(ws);

    const norm = (s: string) => s.trim().toLowerCase();
    let skippedExactCount = 0;
    const items: NonNullable<typeof catalogImportModal>['items'] = [];
    const seenInFile = new Set<string>();

    rows.forEach((r, idx) => {
      const province = String(r['Tỉnh/Thành phố'] || r['province'] || '').trim();
      const commune = String(r['Xã/Phường'] || r['commune'] || '').trim();
      const village = String(r['Thôn/TDP'] || r['village'] || '').trim();
      if (!province && !commune) return;

      const sig = `${norm(province)}|${norm(commune)}|${norm(village)}`;
      if (seenInFile.has(sig)) return;
      seenInFile.add(sig);

      const exact = data.locations.find(
        (l) => norm(l.province) === norm(province) && norm(l.commune) === norm(commune) && norm(l.village) === norm(village)
      );
      if (exact) {
        skippedExactCount++;
        return;
      }

      const overlapParent = data.locations.some(
        (l) => norm(l.province) === norm(province) && norm(l.commune) === norm(commune)
      );
      items.push({
        id: `loc-${idx}`,
        status: overlapParent ? 'overlap' : 'new',
        label: [province, commune, village].filter(Boolean).join(' › '),
        detail: overlapParent
          ? `Trùng phân tầng Tỉnh/Xã đã có — bổ sung Thôn/TDP mới: "${village || '(Cấp xã)'}"`
          : 'Phân tầng địa danh mới hoàn toàn',
        selected: true,
        payload: { province, commune, village }
      });
    });

    e.target.value = '';
    if (items.length === 0) {
      showToast(`Tất cả ${skippedExactCount} địa danh trong file đều trùng hoàn toàn với Cây địa danh hiện có (đã tự động bỏ qua)!`);
      return;
    }
    setCatalogImportModal({
      kind: 'locations',
      title: `Xem trước nhập Cây Địa danh 3 cấp (${file.name})`,
      skippedExactCount,
      items
    });
  };

  const handleConfirmCatalogImport = async () => {
    if (!catalogImportModal) return;
    const chosen = catalogImportModal.items.filter((i) => i.selected);
    if (chosen.length === 0) {
      setCatalogImportModal(null);
      showToast('Không có mục nào được chọn để nhập.');
      return;
    }
    if (catalogImportModal.kind === 'units') {
      const now = new Date().toISOString();
      for (const it of chosen) {
        const existing = it.existingId ? await db.management_units.get(it.existingId) : undefined;
        await db.management_units.put({
          ...createBaseMeta({
            id: existing?.id || it.existingId,
            created_at: existing?.created_at || now,
            updated_at: now,
            version: (existing?.version || 0) + 1,
            sync_status: 'pending'
          }),
          ...it.payload
        });
      }
      await logAudit('IMPORT_UNITS_EXCEL', 'management_units', 'batch', `Nhập ${chosen.length} đơn vị quản lý (bỏ qua ${catalogImportModal.skippedExactCount} trùng)`);
      showToast(`Đã áp dụng ${chosen.length} đơn vị quản lý (tự bỏ qua ${catalogImportModal.skippedExactCount} dòng trùng hoàn toàn)!`);
    } else {
      for (const it of chosen) {
        await db.locations.put({
          ...createBaseMeta(),
          ...it.payload
        });
      }
      await logAudit('IMPORT_LOCATIONS_EXCEL', 'locations', 'batch', `Nhập ${chosen.length} địa danh 3 cấp (bỏ qua ${catalogImportModal.skippedExactCount} trùng)`);
      showToast(`Đã thêm ${chosen.length} địa danh mới (tự bỏ qua ${catalogImportModal.skippedExactCount} dòng trùng hoàn toàn)!`);
    }
    setCatalogImportModal(null);
  };

  const handleResetLocations = async () => {
    if (!data || data.locations.length === 0) {
      showToast('Cây Địa danh 3 cấp hiện đang trống.');
      return;
    }
    if (
      !(await confirm({
        title: 'Xóa toàn bộ Cây Địa danh 3 cấp',
        message: `Xác nhận XÓA TOÀN BỘ ${data.locations.length} địa danh trong Cây Địa danh 3 cấp để nạp lại từ đầu?`,
        detail: 'Hệ thống sẽ tự lưu 1 bản snapshot tạm và ghi Nhật ký thao tác trước khi xóa.',
        tone: 'danger',
        confirmLabel: 'Xác nhận xóa tất cả'
      }))
    ) {
      return;
    }
    const allLocs = await db.locations.toArray();
    await db.import_snapshots.put({
      ...createBaseMeta({ id: 'reset-locations-snapshot' }),
      file_name: 'snapshot_truoc_khi_xoa_dia_danh.json',
      imported_rows: allLocs.length,
      snapshot_json: JSON.stringify({ locations: allLocs })
    });
    await db.locations.clear();
    await logAudit('RESET_LOCATIONS', 'locations', 'all', `Xóa sạch ${allLocs.length} địa danh 3 cấp (đã lưu snapshot tạm)`);
    showToast(`Đã xóa sạch ${allLocs.length} địa danh 3 cấp (đã lưu snapshot dự phòng)!`);
  };

  if (!data) return <div className="p-6 text-sm text-slate-500">Đang tải bộ máy Excel & Danh mục phụ trợ...</div>;

  return (
    <div className="space-y-4">
      <div className="bg-white rounded-xl border border-forest-200 p-3 flex flex-wrap items-center justify-between gap-2">
        <div className="flex flex-wrap gap-1.5">
          {[
            { id: 'main', label: 'Thông tin cơ sở nuôi', icon: Download },
            { id: 'classification', label: 'Phân loại (VN & CITES)', icon: BookOpenCheck },
            { id: 'units', label: `Đơn vị quản lý (${data.units.length})`, icon: Building },
            { id: 'purposes', label: `Mục đích nuôi (${data.purposes.length})`, icon: Tags },
            { id: 'locations', label: `Cây Địa danh 3 cấp (${data.locations.length})`, icon: MapPin }
          ].map((t) => {
            const Icon = t.icon;
            const active = subTab === t.id;
            return (
              <button
                key={t.id}
                onClick={() => setSubTab(t.id as any)}
                className={`h-9 px-3 rounded-lg text-xs font-medium flex items-center gap-1.5 border transition ${
                  active
                    ? 'bg-forest-600 text-white border-forest-600'
                    : 'bg-forest-50/50 text-forest-800 border-forest-200 hover:bg-forest-100'
                }`}
              >
                <Icon className="w-4 h-4" /> {t.label}
              </button>
            );
          })}
        </div>

        {subTab === 'main' && (
          <div className="flex flex-wrap gap-2">
            {data.lastSnapshot && (
              <button
                onClick={handleUndoLastImport}
                className="h-9 px-3 rounded-lg border border-amber-400 bg-amber-50 hover:bg-amber-100 text-amber-900 text-xs font-semibold flex items-center gap-1.5"
                title={`Khôi phục trước khi nhập ${data.lastSnapshot.file_name}`}
              >
                <RotateCcw className="w-4 h-4" /> Hoàn tác lần nhập gần nhất ({data.lastSnapshot.imported_rows} dòng)
              </button>
            )}
            <button
              type="button"
              onClick={() => setShowTplColPicker((prev) => !prev)}
              className={`h-9 px-3 rounded-lg border text-xs font-medium flex items-center gap-1.5 transition ${
                showTplColPicker
                  ? 'bg-forest-600 text-white border-forest-600'
                  : 'border-forest-300 bg-white hover:bg-forest-50 text-forest-800'
              }`}
            >
              <Columns3 className="w-4 h-4" /> Tùy chỉnh cột mẫu trống ({activeTemplateFields.length}/{engineRegistry.length})
            </button>
            <button
              onClick={() => handleExportTemplate(false)}
              className="h-9 px-3 rounded-lg border border-forest-300 bg-white hover:bg-forest-50 text-forest-800 text-xs font-medium flex items-center gap-1.5"
            >
              <Download className="w-4 h-4" /> Tải mẫu trống ({activeTemplateFields.length} cột)
            </button>
            <button
              onClick={() => handleExportTemplate(true)}
              className="h-9 px-3 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-xs font-medium flex items-center gap-1.5"
            >
              <Download className="w-4 h-4" /> Xuất dữ liệu ra Excel 3 tầng
            </button>
            <button
              type="button"
              onClick={() => {
                setAlsoDeleteExcelCustomFields(false);
                setDeleteFacModalOpen(true);
              }}
              className="h-9 px-3 rounded-lg border border-red-300 bg-white hover:bg-red-50 text-red-700 text-xs font-semibold flex items-center gap-1.5"
              title="Xóa dữ liệu cơ sở nuôi (tuyệt đối không ảnh hưởng dữ liệu lõi)"
            >
              <Trash2 className="w-4 h-4" /> Xóa dữ liệu
            </button>
          </div>
        )}
      </div>

      {/* TAB 1: EXCEL 3 TIERS */}
      {subTab === 'main' && (
        <div className="space-y-4">
          {/* Horizontal Drag-and-Drop & Left/Right Column Organizer for Blank Excel Template */}
          {showTplColPicker && (
            <div className="bg-white rounded-xl border border-forest-300 p-4 space-y-3 shadow-sm">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div>
                  <div className="text-xs font-semibold text-forest-950">
                    Tùy chỉnh &amp; Sắp xếp cột file Excel mẫu trống ({activeTemplateFields.length}/{engineRegistry.length} cột)
                  </div>
                  <div className="text-[11px] text-slate-500">
                    Kéo thả, bấm ← / →, hoặc sửa số thứ tự nhóm (1–{tplGroupMeta.totalGroups}) rồi nhấn Enter để di chuyển cả nhóm cột. Nhập dữ liệu ngược vào app luôn khớp theo tên cột nên không bao giờ lệch dữ liệu.
                  </div>
                </div>
                <div className="flex flex-wrap items-center gap-1.5">
                  <button
                    type="button"
                    onClick={syncTplColsFromTab2}
                    className="h-7 px-2.5 rounded-lg border border-forest-300 bg-forest-50 hover:bg-forest-100 text-forest-900 text-[11px] font-medium"
                  >
                    Đồng bộ theo Tab 2 Cơ sở nuôi
                  </button>
                  <button
                    type="button"
                    onClick={async () => {
                      const ok = await confirm({
                        title: 'Khôi phục cấu hình cột mẫu trống mặc định',
                        message: 'Khôi phục toàn bộ thứ tự và danh sách cột mẫu trống về mặc định ban đầu?',
                        tone: 'warning',
                        confirmLabel: 'Xác nhận khôi phục'
                      });
                      if (!ok) return;
                      saveTplColKeys(null);
                      showToast('Đã khôi phục toàn bộ cột mẫu trống về mặc định!');
                    }}
                    className="h-7 px-2.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 text-[11px] font-medium"
                  >
                    Khôi phục mặc định
                  </button>
                  <button
                    type="button"
                    onClick={() => setShowTplColPicker(false)}
                    className="h-7 px-2 rounded-lg text-slate-500 hover:text-forest-800 text-[11px] inline-flex items-center gap-1"
                  >
                    Thu gọn <X className="w-3.5 h-3.5" />
                  </button>
                </div>
              </div>

              {/* Ordered horizontal strip matching exact Excel column order */}
              <div className="flex items-stretch gap-1.5 overflow-x-auto pb-2 scroll-thin">
                {activeTemplateFields.map((c, idx) => {
                  const tiers = [c.group_l1, c.group_l2].filter(Boolean);
                  const isLocked = LOCKED_TEMPLATE_KEYS.has(c.key);
                  const groupNum = tplGroupMeta.groupNumByKey.get(c.key) ?? idx + 1;
                  return (
                    <div
                      key={c.key}
                      draggable
                      onDragStart={() => setDragTplKey(c.key)}
                      onDragOver={(e) => e.preventDefault()}
                      onDrop={() => {
                        if (dragTplKey) reorderTplColByDrag(dragTplKey, c.key);
                        setDragTplKey(null);
                      }}
                      onDragEnd={() => setDragTplKey(null)}
                      className={`shrink-0 w-36 rounded-lg border p-2 bg-forest-50/70 hover:bg-forest-50 cursor-grab active:cursor-grabbing flex flex-col justify-between gap-1.5 transition ${
                        dragTplKey === c.key ? 'border-forest-600 opacity-50' : 'border-forest-200'
                      }`}
                    >
                      <div className="flex items-center justify-between gap-1 pb-1 border-b border-forest-200/60">
                        <label
                          className="inline-flex items-center gap-1 text-[10px] font-semibold text-forest-800"
                          title={`Số thứ tự nhóm cột (1–${tplGroupMeta.totalGroups}). Sửa số và nhấn Enter hoặc bấm ra ngoài để di chuyển cả nhóm.`}
                          onMouseDown={(e) => e.stopPropagation()}
                          onClick={(e) => e.stopPropagation()}
                        >
                          <span>Nhóm</span>
                          <input
                            key={`${c.key}-g${groupNum}`}
                            type="number"
                            min={1}
                            max={tplGroupMeta.totalGroups}
                            defaultValue={groupNum}
                            draggable={false}
                            onMouseDown={(e) => e.stopPropagation()}
                            onKeyDown={(e) => {
                              if (e.key === 'Enter') {
                                const val = Number((e.currentTarget as HTMLInputElement).value);
                                moveTplGroupToPosition(c.key, val);
                                (e.currentTarget as HTMLInputElement).blur();
                              }
                            }}
                            onBlur={(e) => {
                              const val = Number(e.currentTarget.value);
                              if (Number.isFinite(val) && val !== groupNum) {
                                moveTplGroupToPosition(c.key, val);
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
                        {tiers.length > 0 && (
                          <div className="text-[10px] text-forest-700 font-medium truncate" title={tiers.join(' › ')}>
                            {tiers.join(' › ')}
                          </div>
                        )}
                        <div className="text-xs font-semibold text-forest-950 truncate" title={c.label}>
                          {c.label}
                        </div>
                      </div>
                      <div className="flex items-center justify-between gap-1 pt-1 border-t border-forest-200/70">
                        <button
                          type="button"
                          disabled={idx === 0}
                          onClick={() => moveTplCol(c.key, -1)}
                          className="h-6 px-1.5 rounded border border-slate-200 bg-white hover:bg-forest-100 text-slate-700 disabled:opacity-30"
                          title="Dịch sang trái"
                        >
                          <ArrowLeft className="w-3 h-3" />
                        </button>
                        {!isLocked ? (
                          <button
                            type="button"
                            onClick={() => toggleTplCol(c.key)}
                            className="h-6 px-1.5 rounded text-red-600 hover:bg-red-50 text-[10px] font-medium"
                            title="Ẩn cột này khỏi file mẫu trống"
                          >
                            Ẩn
                          </button>
                        ) : (
                          <span className="text-[10px] text-slate-400">Bắt buộc</span>
                        )}
                        <button
                          type="button"
                          disabled={idx === activeTemplateFields.length - 1}
                          onClick={() => moveTplCol(c.key, 1)}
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

              {/* Hidden columns quick-add strip with direct inline search filter (identical to Tab 2, no dropdown) */}
              {hiddenTemplateFields.length > 0 && (() => {
                const qNorm = normViTplCol(tplHiddenColQuery);
                const matchedHiddenTpl = qNorm
                  ? hiddenTemplateFields.filter((c) =>
                      normViTplCol(`${c.label} ${c.group_l1 || ''} ${c.group_l2 || ''} ${c.key}`).includes(qNorm)
                    )
                  : hiddenTemplateFields;
                return (
                <div className="pt-2 border-t border-forest-100 space-y-2">
                  <div className="text-[11px] font-semibold text-slate-600">
                    Các cột đang ẩn ({qNorm ? `${matchedHiddenTpl.length}/${hiddenTemplateFields.length}` : hiddenTemplateFields.length} cột — bấm để thêm lại vào file mẫu):
                  </div>
                  <div className="relative max-w-md">
                    <input
                      type="text"
                      value={tplHiddenColQuery}
                      onChange={(e) => setTplHiddenColQuery(e.target.value)}
                      placeholder="Tìm lọc cột đang ẩn (có dấu hoặc không dấu, VD: giay phep, cccd, toa do...)"
                      className="w-full h-8 pl-3 pr-7 rounded-lg border border-forest-300 bg-white text-xs text-slate-800 focus:outline-none focus:ring-2 focus:ring-forest-400"
                    />
                    {tplHiddenColQuery && (
                      <button
                        type="button"
                        onClick={() => setTplHiddenColQuery('')}
                        className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700"
                        title="Xóa từ khóa tìm kiếm"
                      >
                        <X className="w-3.5 h-3.5" />
                      </button>
                    )}
                  </div>
                  <div className="flex flex-wrap gap-1.5 max-h-36 overflow-y-auto scroll-thin">
                    {matchedHiddenTpl.map((c) => {
                      const tiers = [c.group_l1, c.group_l2].filter(Boolean);
                      return (
                        <button
                          key={c.key}
                          type="button"
                          onClick={() => toggleTplCol(c.key)}
                          className="px-2.5 py-1 rounded-full border border-dashed border-forest-300 bg-white hover:bg-forest-50 text-[11px] text-forest-800 inline-flex items-center gap-1"
                        >
                          <Plus className="w-3 h-3 text-forest-600" />
                          {tiers.length > 0 && <span className="text-slate-400">{tiers.join(' › ')} ·</span>}
                          <span>{c.label}</span>
                        </button>
                      );
                    })}
                    {matchedHiddenTpl.length === 0 && qNorm && (
                      <span className="text-[11px] text-slate-400 italic">
                        Không có cột đang ẩn nào khớp từ khóa &ldquo;{tplHiddenColQuery}&rdquo;.
                      </span>
                    )}
                  </div>
                </div>
                );
              })()}
            </div>
          )}

          <div className="bg-white rounded-xl border-2 border-dashed border-forest-300 p-6 text-center space-y-2">
            <Upload className="w-10 h-10 mx-auto text-forest-500" />
            <h3 className="font-semibold text-forest-900">Nhập file Excel (.xlsx) Header gộp tối đa 3 tầng</h3>
            <p className="text-xs text-slate-500 max-w-xl mx-auto">
              Tự động đọc cấu trúc cột mới nhất từ Field Registry (kể cả tên đổi mới, <code>aliases</code>, <code>legacy_names</code> và trường mở rộng), tách nhiều quyết định xử phạt theo <code>Alt+Enter</code> và kiểm tra toàn vẹn trước khi lưu.
            </p>
            <div className="pt-2">
              <label className="inline-flex items-center gap-2 h-10 px-4 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-sm font-medium cursor-pointer">
                <Upload className="w-4 h-4" /> Chọn file Excel từ thiết bị
                <input type="file" accept=".xlsx,.xls" onChange={handleFileChange} className="hidden" />
              </label>
            </div>
            {fileName && <div className="text-xs text-forest-700 font-medium">Đã chọn: {fileName}</div>}
            {parseErr && <div className="text-xs text-red-600 font-medium">{parseErr}</div>}
          </div>

          {preview && (() => {
            const previewRowsActive =
              editedImportRows.length === preview.rows.length ? editedImportRows : preview.rows;
            const previewGroups = groupFacilityImportRows(previewRowsActive, {
              selectedMap: facRowSelected
            });
            return (
            <div className="bg-white rounded-xl border border-forest-200 p-4 space-y-4">
              <div className="flex flex-wrap items-center justify-between gap-2 border-b border-forest-100 pb-3">
                <div>
                  <h4 className="font-semibold text-forest-900">Xem trước trước khi nhập</h4>
                  <p className="text-xs text-slate-600">
                    <b className="text-forest-900">{previewGroups.length} cơ sở nuôi</b> (gộp từ <b>{preview.total}</b> dòng loài trong Excel) · Khớp <b>{Object.keys(preview.mapped).length}</b> cột ·{' '}
                    <b>{preview.violations.length}</b> dòng có vi phạm · <b>{preview.errors.length}</b> lỗi
                  </p>
                </div>
                <button
                  type="button"
                  onClick={() => {
                    if (preview.errors.length > 0 || previewGroups.length === 0) {
                      void handleConfirmAtomicImport();
                      return;
                    }
                    setConfirmAction({
                      title: 'Xác nhận nhập dữ liệu cơ sở nuôi',
                      message: `Xác nhận nhập ${previewGroups.length} cơ sở nuôi (gộp từ ${preview.total} dòng loài trong file "${fileName}") vào hệ thống?`,
                      detail:
                        'Hệ thống sẽ tự động chụp bản sao lưu Hoàn tác trước khi ghi dữ liệu vào IndexedDB và đánh dấu đồng bộ Google Drive.',
                      confirmLabel: 'Xác nhận nhập dữ liệu',
                      cancelLabel: 'Hủy',
                      tone: 'primary',
                      onConfirm: () => handleConfirmAtomicImport()
                    });
                  }}
                  disabled={importingExcel}
                  className="h-10 px-4 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-sm font-medium flex items-center gap-1.5 disabled:opacity-50"
                >
                  <CheckCircle2 className="w-4 h-4" />
                  {importingExcel ? 'Đang nhập dữ liệu...' : 'Xác nhận nhập dữ liệu'}
                </button>
              </div>

              {importErrorBanner && (
                <div className="rounded-lg bg-red-50 border border-red-300 px-3.5 py-2.5 text-xs text-red-800 font-medium flex items-start gap-2">
                  <AlertTriangle className="w-4 h-4 text-red-600 shrink-0 mt-0.5" />
                  <span>{importErrorBanner}</span>
                </div>
              )}

              {preview.newColumns.length > 0 && (
                <div className="rounded-xl bg-[#C2410C] border-2 border-[#2563EB] p-4 space-y-2.5 shadow-md text-white">
                  <div className="text-xs font-bold text-white flex items-center gap-1.5">
                    <PlusCircle className="w-4 h-4 text-white shrink-0" /> Phát hiện {preview.newColumns.length} cột/trường thông tin mới — Chọn Thêm mới (gắn cờ trường phụ Excel), Gộp vào trường có sẵn, hoặc Bỏ qua:
                  </div>
                  {preview.newColumns.map((nc) => (
                    <div key={nc.suggested_key} className="flex flex-wrap items-center justify-between gap-2 text-xs bg-white text-slate-900 p-2.5 rounded-lg border border-[#2563EB]/40 shadow-sm">
                      <span className="font-medium text-slate-900">
                        <b className="text-slate-950">{nc.header}</b> → <code className="px-1 py-0.5 rounded bg-slate-100 text-slate-800">{nc.suggested_key}</code> ({nc.suggested_type})
                      </span>
                      <select
                        value={newColActions[nc.suggested_key] || 'add'}
                        onChange={(e) => {
                          const val = e.target.value;
                          if (val === 'skip') {
                            setConfirmSkipState({
                              itemLabel: `Cột Excel mới "${nc.header}" (${nc.suggested_key})`,
                              warningDetail:
                                'Dữ liệu của cột này sẽ bị loại bỏ hoàn toàn và KHÔNG được lưu vào Cơ sở nuôi hay đồng bộ Google Drive.',
                              onConfirm: () =>
                                setNewColActions((prev) => ({ ...prev, [nc.suggested_key]: 'skip' }))
                            });
                          } else {
                            setNewColActions({ ...newColActions, [nc.suggested_key]: val });
                          }
                        }}
                        className="h-8 rounded border border-slate-300 bg-white text-slate-900 px-2 text-xs font-semibold"
                      >
                        <option value="add">(a) Thêm mới (trường phụ từ Excel)</option>
                        <option value="skip">Bỏ qua cột này</option>
                        {engineRegistry.map((f) => (
                          <option key={f.key} value={`merge:${f.key}`}>
                            (b) Gộp vào trường: {f.label} ({f.key})
                          </option>
                        ))}
                      </select>
                    </div>
                  ))}
                </div>
              )}

              {/* Rule #1: Internal Excel Duplicate Detection (Gộp chung 1 cơ sở / Tách riêng) */}
              {(() => {
                const internalDups = detectInternalFacilityDuplicates(previewGroups);
                if (!internalDups.length) return null;
                return (
                  <div className="rounded-xl border-2 border-amber-400 bg-amber-50/90 p-3.5 space-y-2.5 text-xs">
                    <div className="font-bold text-amber-950 flex items-center gap-1.5">
                      <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0" />
                      Phát hiện {internalDups.length} cặp cơ sở có dấu hiệu trùng thông tin trong file Excel — Chọn Gộp chung hoặc Tách riêng:
                    </div>
                    {internalDups.map((m) => {
                      const choice = internalDupChoices[m.id] || 'split';
                      return (
                        <div key={m.id} className="rounded-lg bg-white border border-amber-200 p-2.5 space-y-1.5">
                          <div className="flex flex-wrap items-center justify-between gap-2">
                            <div className="font-semibold text-slate-900">
                              <span>{m.leftName}</span>{' '}
                              <span className="text-slate-500 font-normal">(Dòng {m.leftRows.join(', ')})</span>
                              {' ↔ '}
                              <span>{m.rightName}</span>{' '}
                              <span className="text-slate-500 font-normal">(Dòng {m.rightRows.join(', ')})</span>
                            </div>
                            <div className="flex items-center gap-1.5">
                              <button
                                type="button"
                                onClick={() => setInternalDupChoices((prev) => ({ ...prev, [m.id]: 'merge' }))}
                                className={`h-7 px-2.5 rounded-lg text-[11px] font-semibold border ${
                                  choice === 'merge'
                                    ? 'bg-forest-600 text-white border-forest-600'
                                    : 'bg-white text-forest-800 border-forest-300 hover:bg-forest-50'
                                }`}
                              >
                                Gộp chung 1 cơ sở
                              </button>
                              <button
                                type="button"
                                onClick={() => setInternalDupChoices((prev) => ({ ...prev, [m.id]: 'split' }))}
                                className={`h-7 px-2.5 rounded-lg text-[11px] font-semibold border ${
                                  choice === 'split'
                                    ? 'bg-blue-600 text-white border-blue-600'
                                    : 'bg-white text-blue-800 border-blue-300 hover:bg-blue-50'
                                }`}
                              >
                                Tách riêng
                              </button>
                            </div>
                          </div>
                          <div className="text-[11px] text-amber-900">
                            <b>Trùng trường:</b>{' '}
                            {m.matchedFields.map((f) => `${f.label}: "${f.value}"`).join(' · ')}
                          </div>
                          {m.differences.length > 0 && (
                            <div className="text-[11px] text-slate-600">
                              <b>Khác nhau:</b>{' '}
                              {m.differences.map((d) => `${d.label} (${d.left} ≠ ${d.right})`).join(' · ')}
                            </div>
                          )}
                        </div>
                      );
                    })}
                  </div>
                );
              })()}

              {/* Rule #1: Duplicate Detection against Existing IndexedDB Facilities (Gộp / Tách / Bỏ) */}
              {(() => {
                const existingDups = detectExistingFacilityDuplicates(previewGroups, data?.facilities || []);
                if (!existingDups.length) return null;
                return (
                  <div className="rounded-xl border-2 border-blue-400 bg-blue-50/90 p-3.5 space-y-2.5 text-xs">
                    <div className="font-bold text-blue-950 flex items-center gap-1.5">
                      <AlertTriangle className="w-4 h-4 text-blue-700 shrink-0" />
                      Phát hiện {existingDups.length} cơ sở trùng với dữ liệu đã có trong App — Chọn Gộp / Tách / Bỏ:
                    </div>
                    {existingDups.map((m) => {
                      const choice = existingDupChoices[m.id] || 'merge';
                      return (
                        <div key={m.id} className="rounded-lg bg-white border border-blue-200 p-2.5 space-y-1.5">
                          <div className="flex flex-wrap items-center justify-between gap-2">
                            <div className="font-semibold text-slate-900">
                              File Excel: <span className="text-blue-900">{m.incomingName}</span>{' '}
                              <span className="text-slate-500 font-normal">(Dòng {m.incomingRows.join(', ')})</span>
                              {' ↔ '}Đã có: <span className="text-forest-800">{m.existingFacilityName}</span>
                            </div>
                            <div className="flex items-center gap-1.5">
                              <button
                                type="button"
                                onClick={() => setExistingDupChoices((prev) => ({ ...prev, [m.id]: 'merge' }))}
                                className={`h-7 px-2.5 rounded-lg text-[11px] font-semibold border ${
                                  choice === 'merge'
                                    ? 'bg-forest-600 text-white border-forest-600'
                                    : 'bg-white text-forest-800 border-forest-300 hover:bg-forest-50'
                                }`}
                              >
                                Gộp
                              </button>
                              <button
                                type="button"
                                onClick={() => setExistingDupChoices((prev) => ({ ...prev, [m.id]: 'split' }))}
                                className={`h-7 px-2.5 rounded-lg text-[11px] font-semibold border ${
                                  choice === 'split'
                                    ? 'bg-blue-600 text-white border-blue-600'
                                    : 'bg-white text-blue-800 border-blue-300 hover:bg-blue-50'
                                }`}
                              >
                                Tách
                              </button>
                              <button
                                type="button"
                                onClick={() =>
                                  setConfirmSkipState({
                                    itemLabel: `Cơ sở "${m.incomingName}" (Dòng ${m.incomingRows.join(', ')})`,
                                    warningDetail:
                                      'Cơ sở này sẽ bị bỏ qua hoàn toàn khi bấm Xác nhận nhập dữ liệu (không gộp, không tạo mới).',
                                    onConfirm: () =>
                                      setExistingDupChoices((prev) => ({ ...prev, [m.id]: 'skip' }))
                                  })
                                }
                                className={`h-7 px-2.5 rounded-lg text-[11px] font-semibold border ${
                                  choice === 'skip'
                                    ? 'bg-slate-600 text-white border-slate-600'
                                    : 'bg-white text-amber-800 border-amber-300 hover:bg-amber-50'
                                }`}
                              >
                                Bỏ
                              </button>
                            </div>
                          </div>
                          <div className="text-[11px] text-blue-900">
                            <b>Trùng trường:</b>{' '}
                            {m.matchedFields.map((f) => `${f.label}: "${f.value}"`).join(' · ')}
                          </div>
                          {m.differences.length > 0 && (
                            <div className="text-[11px] text-slate-600">
                              <b>Khác nhau:</b>{' '}
                              {m.differences.map((d) => `${d.label} (Excel: ${d.incoming} ≠ App: ${d.existing})`).join(' · ')}
                            </div>
                          )}
                        </div>
                      );
                    })}
                  </div>
                );
              })()}

              {preview.errors.length > 0 && (
                <div className="rounded-lg bg-red-50 border border-red-200 p-3 space-y-1">
                  <div className="text-xs font-semibold text-red-800 flex items-center gap-1.5">
                    <AlertTriangle className="w-4 h-4" /> Danh sách lỗi cần sửa:
                  </div>
                  <ul className="text-xs text-red-700 list-disc pl-5 max-h-40 overflow-auto">
                    {preview.errors.map((e, i) => (
                      <li key={i}>Dòng {e.row} · <code>{e.key}</code>: {e.message}</li>
                    ))}
                  </ul>
                </div>
              )}

              {/* Bảng Đối chiếu Phân loại VN/CITES tự động & Xác minh/Chỉnh sửa từng thông tin chênh lệch */}
              {rowVerifications.length > 0 && (() => {
                const autoOkCount = rowVerifications.filter(
                  (v) => (v.speciesStatus === 'exact' || v.speciesStatus === 'auto_filled') && v.fieldIssues.length === 0
                ).length;
                const vnGroupOpts =
                  engineRegistry.find((f) => f.key === 'vn_classification')?.options || [
                    'Ưu tiên bảo vệ',
                    'IB',
                    'IIB',
                    'Thông thường'
                  ];
                const citesOpts = ['Không', 'I', 'II', 'III'];

                const unmatchedRows = rowVerifications.filter((v) => v.speciesStatus === 'unmatched');
                const nonUnmatchedReviewList = rowVerifications.filter(
                  (v) =>
                    ['name_mismatch', 'sci_mismatch', 'class_mismatch'].includes(v.speciesStatus) ||
                    (v.speciesStatus !== 'unmatched' && v.fieldIssues.length > 0)
                );

                // Group duplicate unmatched species by stable original normalized scientific_name (fallback vietnamese_name)
                const groupedUnmatchedMap = new Map<
                  string,
                  {
                    groupKey: string;
                    rowIndices: number[];
                    relatedItems: Array<{ excelRowNum: number; facilityName: string; facilityKey: string }>;
                    firstVerification: (typeof rowVerifications)[number];
                    candidates: (typeof rowVerifications)[number]['candidateSpecies'];
                  }
                >();
                for (const v of unmatchedRows) {
                  const baseRow = preview.rows[v.rowIdx] || editedImportRows[v.rowIdx] || {};
                  const curRow = editedImportRows[v.rowIdx] || baseRow;
                  const sciNorm = normalizeSciKey(baseRow.species_scientific_name);
                  const vnNorm = normalizeVnKey(baseRow.species_vietnamese_name);
                  const gKey = sciNorm ? `sci::${sciNorm}` : vnNorm ? `vn::${vnNorm}` : `row::${v.rowIdx}`;
                  const facLabel = String(curRow.facility_name || '(Chưa có tên cơ sở)').trim();
                  const facKey = buildFacilityIdentityKey(curRow);
                  const existing = groupedUnmatchedMap.get(gKey);
                  if (existing) {
                    existing.rowIndices.push(v.rowIdx);
                    existing.relatedItems.push({ excelRowNum: v.excelRowNum, facilityName: facLabel, facilityKey: facKey });
                  } else {
                    groupedUnmatchedMap.set(gKey, {
                      groupKey: gKey,
                      rowIndices: [v.rowIdx],
                      relatedItems: [{ excelRowNum: v.excelRowNum, facilityName: facLabel, facilityKey: facKey }],
                      firstVerification: v,
                      candidates: v.candidateSpecies
                    });
                  }
                }
                const groupedUnmatchedList = [...groupedUnmatchedMap.values()];

                const stripAccentQuery = (s: string) =>
                  s
                    .toLowerCase()
                    .normalize('NFD')
                    .replace(/[\u0300-\u036f]/g, '')
                    .replace(/đ/g, 'd')
                    .replace(/\s+/g, ' ')
                    .trim();

                return (
                  <div className="rounded-xl border border-forest-200 bg-forest-50/40 p-3.5 space-y-3">
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <div className="text-xs space-y-0.5">
                        <div className="font-semibold text-forest-950">
                          Đối chiếu tự động Phân loại Việt Nam &amp; CITES từ dữ liệu chuẩn của App
                        </div>
                        <div className="text-slate-600">
                          <span className="text-emerald-700 font-semibold">{autoOkCount} dòng khớp chuẩn &amp; tự động phân loại</span>
                          {groupedUnmatchedList.length > 0 && (
                            <>
                              {' '}·{' '}
                              <span className="text-amber-800 font-semibold">
                                {groupedUnmatchedList.length} loài chưa có trong phân loại VN/CITES ({unmatchedRows.length} dòng đã gom nhóm)
                              </span>
                            </>
                          )}
                          {nonUnmatchedReviewList.length > 0 && (
                            <>
                              {' '}·{' '}
                              <span className="text-orange-800 font-semibold">
                                {nonUnmatchedReviewList.length} dòng chênh lệch tên / thông tin chưa chuẩn
                              </span>
                            </>
                          )}
                        </div>
                      </div>
                      {nonUnmatchedReviewList.length > 0 && (
                        <button
                          type="button"
                          onClick={applyAllStandardSuggestions}
                          className="h-8 px-3 rounded-lg bg-emerald-700 hover:bg-emerald-800 text-white text-xs font-semibold"
                        >
                          Áp dụng toàn bộ đề xuất chuẩn của App
                        </button>
                      )}
                    </div>

                    {/* Grouped Alert Cards for Unmatched Species (1 unique card per species, batch-applied to all related rows!) */}
                    {groupedUnmatchedList.length > 0 && (
                      <div className="space-y-2.5">
                        {groupedUnmatchedList.map((grp) => {
                          const firstRow = editedImportRows[grp.rowIndices[0]] || {};
                          const sciVal = String(firstRow.species_scientific_name || '');
                          const vnVal = String(firstRow.species_vietnamese_name || '');
                          const vnClsVal = String(firstRow.vn_classification || UNVERIFIED_CLASSIFICATION_LABEL);
                          const citesVal = String(firstRow.cites_classification || 'Không');
                          const uniqueFacCount = new Set(grp.relatedItems.map((x) => x.facilityKey)).size;
                          const isSaveNewSelected = !!saveNewSpeciesMap[grp.groupKey];
                          const pickedStandard = selectedStandardSpeciesMap[grp.groupKey];
                          const isPickerOpen = activeStandardPickerKey === grp.groupKey;

                          const filteredStandardList = isPickerOpen
                            ? (() => {
                                const qRaw = standardPickerQuery.trim().toLowerCase();
                                const qNoAccent = stripAccentQuery(standardPickerQuery);
                                if (!qRaw) return standardSpeciesCatalog.slice(0, 30);
                                return standardSpeciesCatalog
                                  .filter(
                                    (item) =>
                                      item.searchRaw.includes(qRaw) || item.searchNoAccent.includes(qNoAccent)
                                  )
                                  .slice(0, 30);
                              })()
                            : [];

                          return (
                            <div
                              key={grp.groupKey}
                              className="rounded-xl border border-amber-300 bg-amber-50/90 p-3 space-y-2.5 text-xs shadow-sm"
                            >
                              <div className="flex flex-wrap items-start justify-between gap-2">
                                <div className="space-y-0.5">
                                  <div className="font-bold text-amber-950 flex items-center gap-1.5 flex-wrap">
                                    <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0" />
                                    {UNVERIFIED_CLASSIFICATION_LABEL}:{' '}
                                    <span>{vnVal || '(Chưa có tên Việt)'}</span>
                                    {sciVal && <i className="font-semibold text-slate-700">({sciVal})</i>}
                                    {pickedStandard && (
                                      <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full bg-emerald-100 text-emerald-800 border border-emerald-300 text-[10.5px] font-semibold">
                                        <Check className="w-3 h-3" /> Đã ánh xạ loài chuẩn
                                      </span>
                                    )}
                                  </div>
                                  <div className="text-[11px] text-amber-900">
                                    Loài chưa khớp ở cả 2 nhánh VN &amp; CITES — không tự gán Thông thường. Thao tác bên dưới sẽ áp dụng đồng loạt cho toàn bộ <b>{grp.rowIndices.length} dòng</b> liên quan.
                                  </div>
                                </div>
                                <div className="flex flex-wrap items-center gap-1.5">
                                  <a
                                    href={buildSpeciesPlusLookupUrl(sciVal || vnVal)}
                                    target="_blank"
                                    rel="noopener noreferrer"
                                    className="h-7 px-2.5 rounded-lg border border-blue-300 bg-white hover:bg-blue-50 text-blue-700 text-[11px] font-semibold inline-flex items-center gap-1"
                                  >
                                    Tra cứu Species+
                                  </a>

                                  <button
                                    type="button"
                                    onClick={() => {
                                      if (isPickerOpen) {
                                        setActiveStandardPickerKey(null);
                                      } else {
                                        setActiveStandardPickerKey(grp.groupKey);
                                        setStandardPickerQuery(vnVal || sciVal || '');
                                      }
                                    }}
                                    className={`h-7 px-2.5 rounded-lg text-[11px] font-semibold inline-flex items-center gap-1 transition-colors ${
                                      pickedStandard
                                        ? 'bg-emerald-700 hover:bg-emerald-800 text-white'
                                        : 'bg-forest-600 hover:bg-forest-700 text-white'
                                    }`}
                                  >
                                    <Search className="w-3 h-3" />
                                    {pickedStandard ? 'Đổi loài chuẩn' : 'Chọn loài chuẩn'}
                                  </button>

                                  <button
                                    type="button"
                                    onClick={() => {
                                      const nextVal = !isSaveNewSelected;
                                      setSaveNewSpeciesMap((prev) => ({ ...prev, [grp.groupKey]: nextVal }));
                                      if (nextVal) {
                                        // Loại trừ lẫn nhau: bật Lưu loài mới -> tự hủy Chọn loài chuẩn
                                        setSelectedStandardSpeciesMap((prev) => {
                                          if (!prev[grp.groupKey]) return prev;
                                          const copy = { ...prev };
                                          delete copy[grp.groupKey];
                                          return copy;
                                        });
                                        if (activeStandardPickerKey === grp.groupKey) {
                                          setActiveStandardPickerKey(null);
                                        }
                                      }
                                    }}
                                    className={`h-7 px-2.5 rounded-lg text-[11px] font-semibold inline-flex items-center gap-1 transition-colors ${
                                      isSaveNewSelected
                                        ? 'bg-slate-500 hover:bg-slate-600 text-white'
                                        : 'bg-blue-600 hover:bg-blue-700 text-white'
                                    }`}
                                  >
                                    {isSaveNewSelected && <Check className="w-3.5 h-3.5" />}
                                    {isSaveNewSelected ? 'Đã chọn: Lưu loài mới' : 'Lưu loài mới'}
                                  </button>
                                </div>
                              </div>

                              {/* Quick-search Standard Species Picker (947 loài chuẩn + VN/CITES) */}
                              {isPickerOpen && (
                                <div className="rounded-lg border-2 border-forest-500 bg-white p-2.5 space-y-2 shadow-sm">
                                  <div className="flex items-center gap-2">
                                    <div className="relative flex-1">
                                      <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
                                      <input
                                        autoFocus
                                        value={standardPickerQuery}
                                        onChange={(e) => setStandardPickerQuery(e.target.value)}
                                        placeholder="Tìm theo tên tiếng Việt (có dấu/không dấu), tên khoa học mới hoặc cũ..."
                                        className="w-full h-8 pl-8 pr-2.5 rounded-lg border border-slate-300 text-xs focus:border-forest-600 outline-none"
                                      />
                                    </div>
                                    <button
                                      type="button"
                                      onClick={() => setActiveStandardPickerKey(null)}
                                      className="h-8 px-2.5 rounded-lg border border-slate-300 text-xs text-slate-600 hover:bg-slate-100"
                                    >
                                      Đóng
                                    </button>
                                  </div>
                                  <div className="max-h-52 overflow-y-auto divide-y divide-slate-100 border border-slate-200 rounded-lg">
                                    {filteredStandardList.length === 0 ? (
                                      <div className="p-3 text-center text-[11px] text-slate-500">
                                        Không tìm thấy loài chuẩn phù hợp với &ldquo;{standardPickerQuery}&rdquo;.
                                      </div>
                                    ) : (
                                      filteredStandardList.map((item) => (
                                        <button
                                          key={item.id}
                                          type="button"
                                          onClick={() => {
                                            updateEditedImportRowsBatch(grp.rowIndices, {
                                              species_vietnamese_name: item.vietnamese_name,
                                              species_scientific_name: item.scientific_name,
                                              vn_classification: item.vn_classification,
                                              cites_classification: item.cites_appendix
                                            });
                                            setSelectedStandardSpeciesMap((prev) => ({
                                              ...prev,
                                              [grp.groupKey]: {
                                                vietnamese_name: item.vietnamese_name,
                                                scientific_name: item.scientific_name,
                                                vn_classification: item.vn_classification,
                                                cites_appendix: item.cites_appendix
                                              }
                                            }));
                                            // Loại trừ lẫn nhau: chọn loài chuẩn -> tự tắt Lưu loài mới
                                            setSaveNewSpeciesMap((prev) => ({ ...prev, [grp.groupKey]: false }));
                                            setActiveStandardPickerKey(null);
                                            showToast(
                                              `Đã ánh xạ loài chuẩn "${item.vietnamese_name} (${item.scientific_name})" cho ${grp.rowIndices.length} dòng liên quan!`
                                            );
                                          }}
                                          className="w-full text-left px-2.5 py-2 hover:bg-forest-50 flex flex-wrap items-center justify-between gap-2 transition-colors"
                                        >
                                          <div className="min-w-0">
                                            <div className="font-semibold text-forest-950 text-xs">
                                              {item.vietnamese_name || '(Chưa có tên Việt)'}{' '}
                                              <i className="font-normal text-slate-600">({item.scientific_name})</i>
                                            </div>
                                            {item.old_scientific_names.length > 0 && (
                                              <div className="text-[10.5px] text-slate-500 truncate">
                                                Tên KH cũ/đồng nghĩa: <i>{item.old_scientific_names.join(', ')}</i>
                                              </div>
                                            )}
                                          </div>
                                          <div className="flex items-center gap-1 shrink-0">
                                            <span className="px-1.5 py-0.5 rounded bg-forest-100 text-forest-800 text-[10px] font-semibold">
                                              VN: {item.vn_classification || 'Không'}
                                            </span>
                                            <span className="px-1.5 py-0.5 rounded bg-blue-100 text-blue-800 text-[10px] font-semibold">
                                              CITES: {item.cites_appendix || 'Không'}
                                            </span>
                                          </div>
                                        </button>
                                      ))
                                    )}
                                  </div>
                                </div>
                              )}

                              <div className="grid sm:grid-cols-2 lg:grid-cols-4 gap-2 bg-white rounded-lg border border-amber-200 p-2.5">
                                <div>
                                  <label className="block text-[10.5px] font-semibold text-slate-600 mb-0.5">Tên tiếng Việt</label>
                                  <input
                                    value={vnVal}
                                    onChange={(e) =>
                                      updateEditedImportRowsBatch(grp.rowIndices, { species_vietnamese_name: e.target.value })
                                    }
                                    className="w-full h-8 rounded border border-slate-300 px-2 text-xs"
                                  />
                                </div>
                                <div>
                                  <label className="block text-[10.5px] font-semibold text-slate-600 mb-0.5">Tên khoa học</label>
                                  <input
                                    value={sciVal}
                                    onChange={(e) =>
                                      updateEditedImportRowsBatch(grp.rowIndices, { species_scientific_name: e.target.value })
                                    }
                                    className="w-full h-8 rounded border border-slate-300 px-2 text-xs italic"
                                  />
                                </div>
                                <div>
                                  <label className="block text-[10.5px] font-semibold text-slate-600 mb-0.5">Phân loại VN</label>
                                  <select
                                    value={vnClsVal}
                                    onChange={(e) =>
                                      updateEditedImportRowsBatch(grp.rowIndices, { vn_classification: e.target.value })
                                    }
                                    className="w-full h-8 rounded border border-slate-300 bg-white px-1.5 text-xs"
                                  >
                                    <option value={UNVERIFIED_CLASSIFICATION_LABEL}>{UNVERIFIED_CLASSIFICATION_LABEL}</option>
                                    <option value="">Không thuộc Danh mục VN</option>
                                    {vnGroupOpts.map((opt) => (
                                      <option key={opt} value={opt}>{opt}</option>
                                    ))}
                                  </select>
                                </div>
                                <div>
                                  <label className="block text-[10.5px] font-semibold text-slate-600 mb-0.5">Phụ lục CITES</label>
                                  <select
                                    value={citesVal}
                                    onChange={(e) =>
                                      updateEditedImportRowsBatch(grp.rowIndices, { cites_classification: e.target.value })
                                    }
                                    className="w-full h-8 rounded border border-slate-300 bg-white px-1.5 text-xs"
                                  >
                                    {citesOpts.map((opt) => (
                                      <option key={opt} value={opt}>{opt}</option>
                                    ))}
                                  </select>
                                </div>
                              </div>

                              <div className="text-[11px] text-slate-700 bg-white/80 rounded-lg border border-amber-200/80 px-2.5 py-1.5 leading-relaxed">
                                <b className="text-amber-950">Liên quan ({uniqueFacCount} cơ sở):</b>{' '}
                                {grp.relatedItems
                                  .map((it) => `Dòng ${it.excelRowNum} – ${it.facilityName}`)
                                  .join('; ')}
                              </div>
                            </div>
                          );
                        })}
                      </div>
                    )}

                    {nonUnmatchedReviewList.length > 0 && (
                      <div className="overflow-x-auto rounded-lg border border-amber-200 bg-white">
                        <table className="min-w-full text-xs">
                          <thead>
                            <tr className="bg-amber-50 border-b border-amber-200 text-amber-950">
                              <th className="px-2.5 py-2 text-center w-14">Dòng</th>
                              <th className="px-2.5 py-2 text-left min-w-[150px]">Cơ sở &amp; Cảnh báo xác minh</th>
                              <th className="px-2.5 py-2 text-left min-w-[160px]">Tên tiếng Việt (Sửa)</th>
                              <th className="px-2.5 py-2 text-left min-w-[160px]">Tên khoa học (Sửa)</th>
                              <th className="px-2.5 py-2 text-center min-w-[130px]">Phân loại VN</th>
                              <th className="px-2.5 py-2 text-center min-w-[95px]">CITES</th>
                              <th className="px-2.5 py-2 text-center min-w-[120px]">Đề xuất chuẩn</th>
                            </tr>
                          </thead>
                          <tbody>
                            {nonUnmatchedReviewList.map((v) => {
                              const row = editedImportRows[v.rowIdx] || {};
                              return (
                                <React.Fragment key={v.rowIdx}>
                                  <tr className="border-b border-amber-100 hover:bg-amber-50/30">
                                    <td className="px-2 py-2 text-center font-mono font-semibold text-slate-600">
                                      #{v.excelRowNum}
                                    </td>
                                    <td className="px-2.5 py-2 space-y-1">
                                      <div className="font-semibold text-forest-900">
                                        {row.facility_name || '(Chưa có tên cơ sở)'}
                                      </div>
                                      {v.issues.map((msg, mi) => (
                                        <div key={mi} className="text-[11px] text-amber-800 leading-snug">
                                          • {msg}
                                        </div>
                                      ))}
                                      {v.fieldIssues.length > 0 && (
                                        <div className="pt-1 space-y-1.5">
                                          {v.fieldIssues.map((fi) => (
                                            <div key={fi.key} className="bg-amber-50/80 border border-amber-200 rounded p-1.5 space-y-1">
                                              <div className="text-[10.5px] font-semibold text-amber-900">
                                                {fi.label}: {fi.message}
                                              </div>
                                              <div className="flex flex-wrap items-center gap-1">
                                                {fi.options && fi.options.length > 0 ? (
                                                  <select
                                                    value={String(row[fi.key] || '')}
                                                    onChange={(e) => updateEditedImportRow(v.rowIdx, { [fi.key]: e.target.value })}
                                                    className="h-7 rounded border border-amber-300 bg-white px-1.5 text-[11px] flex-1 min-w-[130px]"
                                                  >
                                                    <option value={String(row[fi.key] || '')}>
                                                      {String(row[fi.key] || '(Giữ nguyên)')}
                                                    </option>
                                                    {fi.options.map((opt) => (
                                                      <option key={opt} value={opt}>{opt}</option>
                                                    ))}
                                                  </select>
                                                ) : (
                                                  <input
                                                    value={String(row[fi.key] || '')}
                                                    onChange={(e) => updateEditedImportRow(v.rowIdx, { [fi.key]: e.target.value })}
                                                    className="h-7 rounded border border-amber-300 bg-white px-1.5 text-[11px] flex-1 min-w-[120px]"
                                                  />
                                                )}
                                                {fi.suggestedValue && (
                                                  <button
                                                    type="button"
                                                    onClick={() => updateEditedImportRow(v.rowIdx, { [fi.key]: fi.suggestedValue })}
                                                    className="h-7 px-2 rounded bg-forest-600 text-white text-[10px] font-medium"
                                                  >
                                                    Chọn: {fi.suggestedValue}
                                                  </button>
                                                )}
                                              </div>
                                            </div>
                                          ))}
                                        </div>
                                      )}
                                    </td>
                                    <td className="px-2 py-2">
                                      <input
                                        value={String(row.species_vietnamese_name || '')}
                                        onChange={(e) => updateEditedImportRow(v.rowIdx, { species_vietnamese_name: e.target.value })}
                                        className="w-full h-8 rounded border border-slate-300 px-2 text-xs"
                                      />
                                    </td>
                                    <td className="px-2 py-2">
                                      <input
                                        value={String(row.species_scientific_name || '')}
                                        onChange={(e) => updateEditedImportRow(v.rowIdx, { species_scientific_name: e.target.value })}
                                        className="w-full h-8 rounded border border-slate-300 px-2 text-xs italic"
                                      />
                                    </td>
                                    <td className="px-2 py-2">
                                      <select
                                        value={String(row.vn_classification || UNVERIFIED_CLASSIFICATION_LABEL)}
                                        onChange={(e) => updateEditedImportRow(v.rowIdx, { vn_classification: e.target.value })}
                                        className="w-full h-8 rounded border border-slate-300 bg-white px-1.5 text-xs"
                                      >
                                        <option value={UNVERIFIED_CLASSIFICATION_LABEL}>{UNVERIFIED_CLASSIFICATION_LABEL}</option>
                                        {vnGroupOpts.map((opt) => (
                                          <option key={opt} value={opt}>{opt}</option>
                                        ))}
                                      </select>
                                    </td>
                                    <td className="px-2 py-2">
                                      <select
                                        value={String(row.cites_classification || 'Không')}
                                        onChange={(e) => updateEditedImportRow(v.rowIdx, { cites_classification: e.target.value })}
                                        className="w-full h-8 rounded border border-slate-300 bg-white px-1.5 text-xs"
                                      >
                                        {citesOpts.map((opt) => (
                                          <option key={opt} value={opt}>{opt}</option>
                                        ))}
                                      </select>
                                    </td>
                                    <td className="px-2 py-2 text-center space-y-1">
                                      {v.suggestedSpecies ? (
                                        <button
                                          type="button"
                                          onClick={() =>
                                            updateEditedImportRow(v.rowIdx, {
                                              species_vietnamese_name: v.suggestedSpecies!.vietnamese_name,
                                              species_scientific_name: v.suggestedSpecies!.scientific_name,
                                              vn_classification: v.suggestedSpecies!.vn_classification,
                                              cites_classification: v.suggestedSpecies!.cites_appendix
                                            })
                                          }
                                          className="h-7 px-2.5 rounded bg-forest-600 hover:bg-forest-700 text-white text-[11px] font-medium"
                                          title={`${v.suggestedSpecies.vietnamese_name} (${v.suggestedSpecies.scientific_name}) · ${v.suggestedSpecies.vn_classification} / CITES ${v.suggestedSpecies.cites_appendix}`}
                                        >
                                          Dùng chuẩn App
                                        </button>
                                      ) : v.candidateSpecies.length > 0 ? (
                                        <select
                                          defaultValue=""
                                          onChange={(e) => {
                                            const pick = v.candidateSpecies[Number(e.target.value)];
                                            if (!pick) return;
                                            updateEditedImportRow(v.rowIdx, {
                                              species_vietnamese_name: pick.vietnamese_name,
                                              species_scientific_name: pick.scientific_name,
                                              vn_classification: pick.vn_classification,
                                              cites_classification: pick.cites_appendix
                                            });
                                          }}
                                          className="w-full h-7 rounded border border-forest-300 bg-forest-50 px-1 text-[11px]"
                                        >
                                          <option value="">— Chọn loài gần giống —</option>
                                          {v.candidateSpecies.map((cs, ci) => (
                                            <option key={ci} value={ci}>
                                              {cs.vietnamese_name} ({cs.scientific_name})
                                            </option>
                                          ))}
                                        </select>
                                      ) : (
                                        <a
                                          href={buildSpeciesPlusLookupUrl(String(row.species_scientific_name || row.species_vietnamese_name || ''))}
                                          target="_blank"
                                          rel="noopener noreferrer"
                                          className="inline-flex items-center gap-1 h-7 px-2 rounded bg-blue-600 hover:bg-blue-700 text-white text-[10.5px] font-semibold"
                                        >
                                          Tra Species+
                                        </a>
                                      )}
                                    </td>
                                  </tr>
                                </React.Fragment>
                              );
                            })}
                          </tbody>
                        </table>
                      </div>
                    )}
                  </div>
                );
              })()}
            </div>
            );
          })()}
        </div>
      )}

      {/* TAB 1B: PHÂN LOẠI (VIỆT NAM & CITES) */}
      {subTab === 'classification' && <ClassificationSubTab showToast={showToast} />}

      {/* TAB 2: ĐƠN VỊ QUẢN LÝ */}
      {subTab === 'units' && (
        <div className="bg-white rounded-xl border border-forest-200 overflow-hidden">
          <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex flex-wrap items-center justify-between gap-2">
            <span className="font-semibold text-forest-900 text-sm">Danh mục Đơn vị Kiểm lâm quản lý ({data.units.length})</span>
            <div className="flex flex-wrap gap-2">
              <button onClick={exportUnitsExcel} className="h-8 px-3 rounded-lg border border-forest-300 bg-white text-forest-800 text-xs font-medium flex items-center gap-1">
                <Download className="w-3.5 h-3.5" /> Xuất Excel
              </button>
              <label className="h-8 px-3 rounded-lg border border-forest-300 bg-white text-forest-800 text-xs font-medium flex items-center gap-1 cursor-pointer">
                <Upload className="w-3.5 h-3.5" /> Nhập Excel
                <input type="file" accept=".xlsx,.xls" onChange={importUnitsExcel} className="hidden" />
              </label>
              <button
                onClick={handleResetUnits}
                className="h-8 px-3 rounded-lg border border-red-200 bg-white hover:bg-red-50 text-red-700 text-xs font-medium flex items-center gap-1"
              >
                <Trash2 className="w-3.5 h-3.5" /> Xóa dữ liệu
              </button>
              <button
                onClick={() => setUnitModal({ name: '', area: '', address: '', phone: '', leader_name: '', lat: null, lng: null })}
                className="h-8 px-3 rounded-lg bg-forest-600 text-white text-xs font-medium flex items-center gap-1"
              >
                <Plus className="w-3.5 h-3.5" /> Thêm đơn vị
              </button>
            </div>
          </div>
          <div className="overflow-x-auto scroll-thin">
            <table className="min-w-full text-sm">
              <thead>
                <tr className="bg-forest-50 border-b border-forest-200 text-forest-900">
                  <th className="px-3 py-2 text-left font-semibold">Tên đơn vị</th>
                  <th className="px-3 py-2 text-left font-semibold">Địa bàn phụ trách</th>
                  <th className="px-3 py-2 text-left font-semibold">Địa chỉ trụ sở</th>
                  <th className="px-3 py-2 text-left font-semibold">Người phụ trách & SĐT</th>
                  <th className="px-3 py-2 text-center font-semibold">Tọa độ & Dẫn đường</th>
                  <th className="px-3 py-2 text-center font-semibold w-24">Thao tác</th>
                </tr>
              </thead>
              <tbody>
                {sortedUnits.map((u, uIdx) => (
                  <tr key={u.id} className="border-b border-forest-100 hover:bg-forest-50/40">
                    <td className="px-3 py-2 font-semibold text-forest-900">{u.name}</td>
                    <td className="px-3 py-2 text-xs">{u.area || '—'}</td>
                    <td className="px-3 py-2 text-xs text-slate-600">{u.address || '—'}</td>
                    <td className="px-3 py-2 text-xs">
                      <div className="font-medium">{u.leader_name || '—'}</div>
                      <div className="text-slate-500 font-mono">{u.phone || '—'}</div>
                    </td>
                    <td className="px-3 py-2 text-center text-xs">
                      {u.lat && u.lng ? (
                        <a
                          href={`https://www.google.com/maps/dir/?api=1&destination=${u.lat},${u.lng}`}
                          target="_blank"
                          rel="noopener noreferrer"
                          className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg border border-forest-300 text-forest-800 hover:bg-forest-50 font-medium"
                        >
                          <Navigation className="w-3.5 h-3.5" /> Google Maps
                        </a>
                      ) : (
                        <span className="text-slate-400">Chưa có tọa độ</span>
                      )}
                    </td>
                    <td className="px-3 py-2 text-center whitespace-nowrap">
                      <button
                        type="button"
                        disabled={uIdx === 0}
                        onClick={() => moveUnitOrder(u.id, -1)}
                        className="w-7 h-7 inline-grid place-items-center rounded hover:bg-forest-100 text-slate-600 disabled:opacity-30"
                        title="Di chuyển lên"
                      >
                        <ArrowUp className="w-3.5 h-3.5" />
                      </button>
                      <button
                        type="button"
                        disabled={uIdx === sortedUnits.length - 1}
                        onClick={() => moveUnitOrder(u.id, 1)}
                        className="w-7 h-7 inline-grid place-items-center rounded hover:bg-forest-100 text-slate-600 disabled:opacity-30"
                        title="Di chuyển xuống"
                      >
                        <ArrowDown className="w-3.5 h-3.5" />
                      </button>
                      <button
                        onClick={() => {
                          setUnitCommuneSearch('');
                          setUnitModal(u);
                        }}
                        className="w-7 h-7 inline-grid place-items-center rounded hover:bg-forest-100 text-forest-700"
                      >
                        <Pencil className="w-3.5 h-3.5" />
                      </button>
                      <button
                        onClick={async () => {
                          if (!(await confirm(`Xóa mềm đơn vị "${u.name}"?`))) return;
                          await db.management_units.update(u.id, {
                            is_deleted: true,
                            updated_at: new Date().toISOString(),
                            version: (u.version || 0) + 1,
                            sync_status: 'pending'
                          });
                          showToast(`Đã xóa đơn vị "${u.name}"`);
                        }}
                        className="w-7 h-7 inline-grid place-items-center rounded hover:bg-red-50 text-red-600"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* TAB 3: MỤC ĐÍCH NUÔI */}
      {subTab === 'purposes' && (
        <div className="bg-white rounded-xl border border-forest-200 overflow-hidden">
          <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex flex-wrap items-center justify-between gap-2">
            <div>
              <span className="font-semibold text-forest-900 text-sm">Danh mục Mục đích nuôi (Mã ký hiệu CITES / VN)</span>
              <p className="text-xs text-slate-600">Tự động thống kê số loài và tổng số cá thể đang nuôi theo từng mã mục đích.</p>
            </div>
            <button
              onClick={() => setPurposeModal({ code: '', name: '', description: '' })}
              className="h-8 px-3 rounded-lg bg-forest-600 text-white text-xs font-medium flex items-center gap-1"
            >
              <Plus className="w-3.5 h-3.5" /> Thêm mục đích nuôi
            </button>
          </div>
          <div className="overflow-x-auto scroll-thin">
            <table className="min-w-full text-sm">
              <thead>
                <tr className="bg-forest-50 border-b border-forest-200 text-forest-900">
                  <th className="px-3 py-2 text-center font-semibold w-24">Mã ký hiệu</th>
                  <th className="px-3 py-2 text-left font-semibold">Tên mục đích nuôi</th>
                  <th className="px-3 py-2 text-left font-semibold">Mô tả</th>
                  <th className="px-3 py-2 text-center font-semibold">Số loài nuôi</th>
                  <th className="px-3 py-2 text-right font-semibold">Tổng cá thể</th>
                  <th className="px-3 py-2 text-center font-semibold w-24">Thao tác</th>
                </tr>
              </thead>
              <tbody>
                {purposeStats.map((p) => (
                  <tr key={p.id} className="border-b border-forest-100 hover:bg-forest-50/40">
                    <td className="px-3 py-2 text-center">
                      <span className="inline-block w-8 py-0.5 rounded bg-forest-600 text-white font-mono font-bold text-xs">
                        {p.code}
                      </span>
                    </td>
                    <td className="px-3 py-2 font-semibold text-forest-900">{p.name}</td>
                    <td className="px-3 py-2 text-xs text-slate-600">{p.description || '—'}</td>
                    <td className="px-3 py-2 text-center font-semibold text-forest-800">{p.speciesCount} loài</td>
                    <td className="px-3 py-2 text-right font-bold text-forest-900">
                      {p.totalIndividuals.toLocaleString('vi-VN')} cá thể
                    </td>
                    <td className="px-3 py-2 text-center whitespace-nowrap">
                      <button onClick={() => setPurposeModal(p)} className="w-8 h-8 inline-grid place-items-center rounded hover:bg-forest-100 text-forest-700"><Pencil className="w-4 h-4" /></button>
                      <button
                        onClick={async () => {
                          if (!(await confirm(`Xác nhận xóa mục đích nuôi "[${p.code}] ${p.name}"?`))) return;
                          await db.breeding_purposes.update(p.id, {
                            is_deleted: true,
                            updated_at: new Date().toISOString(),
                            version: (p.version || 0) + 1,
                            sync_status: 'pending'
                          });
                          await syncBreedingPurposesToFieldRegistry();
                          showToast(`Đã xóa mục đích nuôi [${p.code}] và cập nhật dữ liệu lõi!`);
                        }}
                        className="w-8 h-8 inline-grid place-items-center rounded hover:bg-red-50 text-red-600"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* TAB 4: CÂY ĐỊA DANH 3 CẤP */}
      {subTab === 'locations' && (
        <div className="bg-white rounded-xl border border-forest-200 overflow-hidden">
          <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex flex-wrap items-center justify-between gap-2">
            <div>
              <span className="font-semibold text-forest-900 text-sm">Cây Địa danh hành chính 3 cấp (Tỉnh/TP → Xã/Phường → Thôn/TDP)</span>
            </div>
            <div className="flex flex-wrap gap-2">
              <button onClick={exportLocationsExcel} className="h-8 px-3 rounded-lg border border-forest-300 bg-white text-forest-800 text-xs font-medium flex items-center gap-1">
                <Download className="w-3.5 h-3.5" /> Xuất Excel
              </button>
              <label className="h-8 px-3 rounded-lg border border-forest-300 bg-white text-forest-800 text-xs font-medium flex items-center gap-1 cursor-pointer">
                <Upload className="w-3.5 h-3.5" /> Nhập Excel
                <input type="file" accept=".xlsx,.xls" onChange={importLocationsExcel} className="hidden" />
              </label>
              <button
                onClick={handleResetLocations}
                className="h-8 px-3 rounded-lg border border-red-200 bg-white hover:bg-red-50 text-red-700 text-xs font-medium flex items-center gap-1"
              >
                <Trash2 className="w-3.5 h-3.5" /> Xóa dữ liệu
              </button>
              <button
                onClick={() => setLocModal({ province: 'Hải Phòng', commune: '', village: '' })}
                className="h-8 px-3 rounded-lg bg-forest-600 text-white text-xs font-medium flex items-center gap-1"
              >
                <Plus className="w-3.5 h-3.5" /> Thêm địa danh
              </button>
            </div>
          </div>

          <div className="p-4 space-y-2">
            {locationTree.map((pNode) => {
              const pKey = `p:${pNode.province}`;
              const pOpen = expandedNodes[pKey] ?? true;
              return (
                <div key={pKey} className="rounded-lg border border-forest-200 overflow-hidden">
                  <div className="px-3 py-2 bg-forest-50 flex items-center justify-between gap-2">
                    <button
                      onClick={() => setExpandedNodes({ ...expandedNodes, [pKey]: !pOpen })}
                      className="flex items-center gap-1.5 font-semibold text-sm text-forest-900"
                    >
                      {pOpen ? <ChevronDown className="w-4 h-4" /> : <ChevronRight className="w-4 h-4" />}
                      Tỉnh/TP: {pNode.province}
                      <span className="text-xs font-normal text-slate-500">({pNode.communes.length} xã/phường)</span>
                    </button>
                    <div className="flex items-center gap-2">
                      <button
                        onClick={() => setLocModal({ province: pNode.province, commune: '', village: '' })}
                        className="text-xs text-forest-700 hover:underline font-medium"
                      >
                        + Thêm xã/phường
                      </button>
                      <button
                        onClick={async () => {
                          const newProv = window.prompt(`Đổi tên Tỉnh/Thành phố "${pNode.province}" thành:`, pNode.province);
                          if (!newProv || !newProv.trim() || newProv.trim() === pNode.province) return;
                          const targets = data.locations.filter((l) => l.province === pNode.province);
                          const now = new Date().toISOString();
                          await Promise.all(
                            targets.map((l) =>
                              db.locations.update(l.id, {
                                province: newProv.trim(),
                                updated_at: now,
                                version: (l.version || 0) + 1,
                                sync_status: 'pending'
                              })
                            )
                          );
                          showToast(`Đã đổi tên Tỉnh/TP thành "${newProv.trim()}" (${targets.length} địa danh)`);
                        }}
                        className="p-1 rounded hover:bg-forest-200/70 text-forest-700"
                        title="Sửa tên Tỉnh/TP"
                      >
                        <Pencil className="w-3.5 h-3.5" />
                      </button>
                      <button
                        onClick={async () => {
                          if (!(await confirm(`Xóa mềm toàn bộ Tỉnh/TP "${pNode.province}" cùng các xã/phường và thôn/TDP trực thuộc?`))) return;
                          const targets = data.locations.filter((l) => l.province === pNode.province);
                          const now = new Date().toISOString();
                          await Promise.all(
                            targets.map((l) =>
                              db.locations.update(l.id, {
                                is_deleted: true,
                                updated_at: now,
                                version: (l.version || 0) + 1,
                                sync_status: 'pending'
                              })
                            )
                          );
                          showToast(`Đã xóa mềm Tỉnh/TP "${pNode.province}"`);
                        }}
                        className="p-1 rounded hover:bg-red-50 text-red-600"
                        title="Xóa Tỉnh/TP"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </div>
                  </div>
                  {pOpen && (
                    <div className="p-2 pl-6 space-y-1.5 bg-white">
                      {pNode.communes.map((cNode) => {
                        const cKey = `c:${pNode.province}|${cNode.commune}`;
                        const cOpen = expandedNodes[cKey] ?? true;
                        return (
                          <div key={cKey} className="border-l-2 border-forest-200 pl-3 py-1">
                            <div className="flex items-center justify-between gap-2">
                              <button
                                onClick={() => setExpandedNodes({ ...expandedNodes, [cKey]: !cOpen })}
                                className="flex items-center gap-1.5 font-medium text-sm text-slate-800"
                              >
                                {cOpen ? <ChevronDown className="w-3.5 h-3.5" /> : <ChevronRight className="w-3.5 h-3.5" />}
                                {cNode.commune}
                                <span className="text-xs text-slate-400">({cNode.villages.length} thôn/TDP)</span>
                              </button>
                              <div className="flex items-center gap-2">
                                <button
                                  onClick={() => setLocModal({ province: pNode.province, commune: cNode.commune, village: '' })}
                                  className="text-xs text-forest-700 hover:underline font-medium"
                                >
                                  + Thêm thôn/TDP
                                </button>
                                <button
                                  onClick={async () => {
                                    const newComm = window.prompt(
                                      `Đổi tên Xã/Phường "${cNode.commune}" (thuộc ${pNode.province}) thành:`,
                                      cNode.commune
                                    );
                                    if (!newComm || !newComm.trim() || newComm.trim() === cNode.commune) return;
                                    const targets = data.locations.filter(
                                      (l) =>
                                        (l.province?.trim() || 'Chưa phân Tỉnh/TP') === pNode.province &&
                                        (l.commune?.trim() || 'Chưa phân Xã/Phường') === cNode.commune
                                    );
                                    const now = new Date().toISOString();
                                    await Promise.all(
                                      targets.map((l) =>
                                        db.locations.update(l.id, {
                                          commune: newComm.trim(),
                                          updated_at: now,
                                          version: (l.version || 1) + 1,
                                          sync_status: 'pending'
                                        })
                                      )
                                    );
                                    await logAudit(
                                      'UPDATE_LOCATION',
                                      'locations',
                                      cKey,
                                      `Đổi tên Xã/Phường "${cNode.commune}" → "${newComm.trim()}" (${targets.length} bản ghi)`
                                    );
                                    showToast(`Đã đổi tên Xã/Phường thành "${newComm.trim()}" (${targets.length} địa danh)`);
                                  }}
                                  className="p-1 rounded hover:bg-forest-100 text-forest-700"
                                  title="Sửa tên Xã/Phường"
                                >
                                  <Pencil className="w-3.5 h-3.5" />
                                </button>
                                <button
                                  onClick={async () => {
                                    if (
                                      !(await confirm(
                                        `Xóa mềm toàn bộ Xã/Phường "${cNode.commune}" (thuộc ${pNode.province}) cùng ${cNode.villages.length} thôn/TDP trực thuộc?`
                                      ))
                                    ) {
                                      return;
                                    }
                                    const targets = data.locations.filter(
                                      (l) =>
                                        (l.province?.trim() || 'Chưa phân Tỉnh/TP') === pNode.province &&
                                        (l.commune?.trim() || 'Chưa phân Xã/Phường') === cNode.commune
                                    );
                                    const now = new Date().toISOString();
                                    await Promise.all(
                                      targets.map((l) =>
                                        db.locations.update(l.id, {
                                          is_deleted: true,
                                          updated_at: now,
                                          version: (l.version || 1) + 1,
                                          sync_status: 'pending'
                                        })
                                      )
                                    );
                                    await logAudit(
                                      'DELETE_LOCATION',
                                      'locations',
                                      cKey,
                                      `Xóa mềm Xã/Phường "${cNode.commune}" (${targets.length} bản ghi)`
                                    );
                                    showToast(`Đã xóa mềm Xã/Phường "${cNode.commune}"`);
                                  }}
                                  className="p-1 rounded hover:bg-red-50 text-red-600"
                                  title="Xóa Xã/Phường"
                                >
                                  <Trash2 className="w-3.5 h-3.5" />
                                </button>
                              </div>
                            </div>
                            {cOpen && (
                              <div className="mt-2 pl-3 flex flex-wrap gap-1.5">
                                {cNode.villages.map((v) => (
                                  <div
                                    key={v.id}
                                    className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg border border-forest-200 bg-forest-50/50 hover:bg-forest-100/70 text-xs text-slate-800 transition"
                                  >
                                    <span className="font-medium">{v.village || '(Cấp xã/phường)'}</span>
                                    <button
                                      onClick={() => setLocModal(v)}
                                      className="p-0.5 rounded hover:bg-white text-forest-700"
                                      title="Sửa thôn/TDP"
                                    >
                                      <Pencil className="w-3 h-3" />
                                    </button>
                                    <button
                                      onClick={async () => {
                                        if (!(await confirm(`Xác nhận xóa thôn/TDP "${v.village || v.commune}"?`))) return;
                                        await db.locations.update(v.id, {
                                          is_deleted: true,
                                          updated_at: new Date().toISOString(),
                                          version: (v.version || 0) + 1,
                                          sync_status: 'pending'
                                        });
                                        showToast('Đã xóa địa danh');
                                      }}
                                      className="p-0.5 rounded hover:bg-red-50 text-red-600"
                                      title="Xóa thôn/TDP"
                                    >
                                      <Trash2 className="w-3 h-3" />
                                    </button>
                                  </div>
                                ))}
                              </div>
                            )}
                          </div>
                        );
                      })}
                    </div>
                  )}
                </div>
              );
            })}
            {locationTree.length === 0 && (
              <div className="p-6 text-center text-sm text-slate-500">Chưa có dữ liệu địa danh 3 cấp.</div>
            )}
          </div>
        </div>
      )}

      {/* Smart Dedup & Overlapping-Tier Catalog Import Preview Modal */}
      {catalogImportModal && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center overflow-y-auto">
          <div className="w-full max-w-2xl bg-white rounded-xl shadow-2xl border border-forest-200 overflow-hidden">
            <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
              <div>
                <h3 className="font-semibold text-forest-900 text-sm">{catalogImportModal.title}</h3>
                <p className="text-xs text-slate-600">
                  Đã tự động bỏ qua <b>{catalogImportModal.skippedExactCount}</b> dòng trùng hoàn toàn · Tích chọn các dòng muốn <b>Thêm vào</b>:
                </p>
              </div>
              <button onClick={() => setCatalogImportModal(null)}><X className="w-5 h-5 text-slate-500" /></button>
            </div>
            <div className="px-4 py-2 bg-forest-50 border-b border-forest-100 flex items-center justify-between text-xs">
              <span className="font-medium text-forest-900">
                Đang chọn: {catalogImportModal.items.filter((i) => i.selected).length}/{catalogImportModal.items.length} mục
              </span>
              <div className="flex gap-2">
                <button
                  type="button"
                  onClick={() =>
                    setCatalogImportModal({
                      ...catalogImportModal,
                      items: catalogImportModal.items.map((i) => ({ ...i, selected: true }))
                    })
                  }
                  className="text-forest-700 hover:underline font-semibold"
                >
                  Chọn tất cả
                </button>
                <button
                  type="button"
                  onClick={() =>
                    setCatalogImportModal({
                      ...catalogImportModal,
                      items: catalogImportModal.items.map((i) => ({ ...i, selected: false }))
                    })
                  }
                  className="text-slate-600 hover:underline font-medium"
                >
                  Bỏ chọn tất cả
                </button>
              </div>
            </div>
            <div className="p-3 max-h-[60vh] overflow-y-auto divide-y divide-forest-100 text-xs">
              {catalogImportModal.items.map((it) => (
                <label
                  key={it.id}
                  className={`flex items-start gap-2.5 p-2 rounded-lg cursor-pointer ${
                    it.status === 'overlap' ? 'bg-amber-50/60 hover:bg-amber-50' : 'hover:bg-forest-50'
                  }`}
                >
                  <input
                    type="checkbox"
                    checked={it.selected}
                    onChange={(e) =>
                      setCatalogImportModal({
                        ...catalogImportModal,
                        items: catalogImportModal.items.map((x) =>
                          x.id === it.id ? { ...x, selected: e.target.checked } : x
                        )
                      })
                    }
                    className="accent-[#2f7a47] mt-0.5 w-4 h-4 shrink-0"
                  />
                  <div className="min-w-0 flex-1">
                    <div className="flex items-center gap-1.5 font-semibold text-forest-900">
                      <span>{it.label}</span>
                      <span
                        className={`text-[10px] px-1.5 py-0.5 rounded font-medium ${
                          it.status === 'overlap' ? 'bg-amber-200 text-amber-900' : 'bg-forest-100 text-forest-800'
                        }`}
                      >
                        {it.status === 'overlap' ? 'Trùng phân tầng (có thông tin mới)' : 'Mới'}
                      </span>
                    </div>
                    <div className="text-slate-600 text-[11px]">{it.detail}</div>
                  </div>
                </label>
              ))}
            </div>
            <div className="p-3 bg-forest-50 border-t border-forest-200 flex justify-end gap-2">
              <button onClick={() => setCatalogImportModal(null)} className="h-9 px-3 rounded-lg border border-slate-300 bg-white text-xs">
                Hủy
              </button>
              <button onClick={handleConfirmCatalogImport} className="h-9 px-4 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-xs font-semibold">
                Xác nhận thêm các mục đã chọn
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Unit Modal */}
      {unitModal && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center">
          <form
            onSubmit={async (e) => {
              e.preventDefault();
              if (!unitModal.name?.trim()) return;
              const existingUnit = unitModal.id ? await db.management_units.get(unitModal.id) : undefined;
              const now = new Date().toISOString();
              await db.management_units.put({
                ...createBaseMeta({
                  id: existingUnit?.id || unitModal.id,
                  created_at: existingUnit?.created_at || unitModal.created_at || now,
                  updated_at: now,
                  version: (existingUnit?.version || unitModal.version || 0) + 1,
                  sync_status: 'pending'
                }),
                order: existingUnit?.order ?? unitModal.order,
                name: unitModal.name.trim(),
                area: unitModal.area || '',
                address: unitModal.address || '',
                phone: unitModal.phone || '',
                leader_name: unitModal.leader_name || '',
                head_name: unitModal.head_name?.trim() || '',
                deputy_head_name: unitModal.deputy_head_name?.trim() || '',
                lat: unitModal.lat !== null && unitModal.lat !== undefined && String(unitModal.lat) !== '' ? Number(unitModal.lat) : null,
                lng: unitModal.lng !== null && unitModal.lng !== undefined && String(unitModal.lng) !== '' ? Number(unitModal.lng) : null
              });
              setUnitModal(null);
              showToast('Đã lưu thông tin Đơn vị quản lý!');
            }}
            className="w-full max-w-lg bg-white rounded-xl shadow-xl border border-forest-200 overflow-hidden"
          >
            <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
              <h3 className="font-semibold text-forest-900">Thông tin Đơn vị quản lý</h3>
              <button type="button" onClick={() => setUnitModal(null)}><X className="w-5 h-5 text-slate-500" /></button>
            </div>
            <div className="p-4 grid sm:grid-cols-2 gap-3 text-sm">
              <div className="sm:col-span-2">
                <label className="block font-medium text-slate-700 mb-1">Tên đơn vị *</label>
                <input required value={unitModal.name || ''} onChange={(e) => setUnitModal({ ...unitModal, name: e.target.value })} className="w-full h-9 rounded-lg border border-slate-300 px-2.5" />
              </div>
              <div className="sm:col-span-2 space-y-1.5">
                <label className="block font-medium text-slate-700">
                  Địa bàn phụ trách (Chọn Xã/Phường từ Cây Địa danh 3 cấp — tự đề xuất cho Cơ sở nuôi)
                </label>
                <div className="flex flex-wrap gap-1">
                  {(unitModal.area || '')
                    .split(/[,;\n]+/)
                    .map((s) => s.trim())
                    .filter(Boolean)
                    .map((comm) => (
                      <span
                        key={comm}
                        className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full bg-forest-100 text-forest-900 text-xs font-medium"
                      >
                        {comm}
                        <button
                          type="button"
                          onClick={() => {
                            const next = (unitModal.area || '')
                              .split(/[,;\n]+/)
                              .map((s) => s.trim())
                              .filter((s) => s && s !== comm);
                            setUnitModal({ ...unitModal, area: next.join(', ') });
                          }}
                        >
                          ×
                        </button>
                      </span>
                    ))}
                </div>
                <AutocompleteInput
                  value={unitCommuneSearch}
                  onChange={setUnitCommuneSearch}
                  options={allCommunesFromTree}
                  placeholder="Tìm kiếm & chọn Xã/Phường trong Cây Địa danh..."
                  clearable
                  onSelectOption={(opt) => {
                    const cur = (unitModal.area || '')
                      .split(/[,;\n]+/)
                      .map((s) => s.trim())
                      .filter(Boolean);
                    if (!cur.includes(opt.value)) cur.push(opt.value);
                    setUnitModal({ ...unitModal, area: cur.join(', ') });
                    setUnitCommuneSearch('');
                  }}
                />
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Tên Hạt trưởng</label>
                <input
                  value={unitModal.head_name || ''}
                  onChange={(e) => setUnitModal({ ...unitModal, head_name: e.target.value })}
                  placeholder="VD: Nguyễn Văn A"
                  className="w-full h-9 rounded-lg border border-slate-300 px-2.5"
                />
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Tên Phó Hạt trưởng</label>
                <input
                  value={unitModal.deputy_head_name || ''}
                  onChange={(e) => setUnitModal({ ...unitModal, deputy_head_name: e.target.value })}
                  placeholder="VD: Trần Văn B"
                  className="w-full h-9 rounded-lg border border-slate-300 px-2.5"
                />
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Người phụ trách</label>
                <input value={unitModal.leader_name || ''} onChange={(e) => setUnitModal({ ...unitModal, leader_name: e.target.value })} className="w-full h-9 rounded-lg border border-slate-300 px-2.5" />
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Điện thoại</label>
                <input value={unitModal.phone || ''} onChange={(e) => setUnitModal({ ...unitModal, phone: e.target.value })} className="w-full h-9 rounded-lg border border-slate-300 px-2.5" />
              </div>
              <div className="sm:col-span-2">
                <label className="block font-medium text-slate-700 mb-1">Địa chỉ trụ sở</label>
                <input value={unitModal.address || ''} onChange={(e) => setUnitModal({ ...unitModal, address: e.target.value })} className="w-full h-9 rounded-lg border border-slate-300 px-2.5" />
              </div>
              <div className="sm:col-span-2 grid grid-cols-[1fr_1fr_auto] gap-2 items-end">
                <div>
                  <label className="block font-medium text-slate-700 mb-1 text-xs">Vĩ độ (Lat)</label>
                  <input type="number" step="any" value={unitModal.lat ?? ''} onChange={(e) => setUnitModal({ ...unitModal, lat: e.target.value === '' ? null : Number(e.target.value) })} className="w-full h-9 rounded-lg border border-slate-300 px-2 text-xs" />
                </div>
                <div>
                  <label className="block font-medium text-slate-700 mb-1 text-xs">Kinh độ (Lng)</label>
                  <input type="number" step="any" value={unitModal.lng ?? ''} onChange={(e) => setUnitModal({ ...unitModal, lng: e.target.value === '' ? null : Number(e.target.value) })} className="w-full h-9 rounded-lg border border-slate-300 px-2 text-xs" />
                </div>
                <button
                  type="button"
                  onClick={handleCaptureUnitGPS}
                  className="h-9 px-3 rounded-lg border border-forest-300 bg-forest-50 hover:bg-forest-100 text-forest-800 text-xs font-medium inline-flex items-center gap-1"
                >
                  <LocateFixed className="w-3.5 h-3.5" /> Lấy GPS
                </button>
              </div>
            </div>
            <div className="p-3 bg-forest-50 border-t border-forest-200 flex justify-end gap-2">
              <button type="button" onClick={() => setUnitModal(null)} className="h-9 px-3 rounded-lg border border-slate-300 bg-white text-sm">Hủy</button>
              <button type="submit" className="h-9 px-4 rounded-lg bg-forest-600 text-white text-sm font-medium">Lưu đơn vị</button>
            </div>
          </form>
        </div>
      )}

      {/* Purpose Modal */}
      {purposeModal && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center">
          <form
            onSubmit={async (e) => {
              e.preventDefault();
              if (!purposeModal.code?.trim() || !purposeModal.name?.trim()) return;
              await db.breeding_purposes.put({
                ...createBaseMeta({ id: purposeModal.id || `purpose-${purposeModal.code.trim().toUpperCase()}` }),
                code: purposeModal.code.trim().toUpperCase(),
                name: purposeModal.name.trim(),
                description: purposeModal.description || ''
              });
              await syncBreedingPurposesToFieldRegistry();
              setPurposeModal(null);
              showToast('Đã lưu Mục đích nuôi & tự động đồng bộ vào Dữ liệu lõi (chỉ lấy tên)!');
            }}
            className="w-full max-w-md bg-white rounded-xl shadow-xl border border-forest-200 overflow-hidden"
          >
            <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
              <h3 className="font-semibold text-forest-900">Thông tin Mục đích nuôi</h3>
              <button type="button" onClick={() => setPurposeModal(null)}><X className="w-5 h-5 text-slate-500" /></button>
            </div>
            <div className="p-4 space-y-3 text-sm">
              <div className="grid grid-cols-3 gap-2">
                <div>
                  <label className="block font-medium text-slate-700 mb-1">Mã ký hiệu *</label>
                  <input required value={purposeModal.code || ''} onChange={(e) => setPurposeModal({ ...purposeModal, code: e.target.value })} placeholder="T, Z, Q..." className="w-full h-9 rounded-lg border border-slate-300 px-2.5 uppercase font-mono" />
                </div>
                <div className="col-span-2">
                  <label className="block font-medium text-slate-700 mb-1">Tên mục đích *</label>
                  <input required value={purposeModal.name || ''} onChange={(e) => setPurposeModal({ ...purposeModal, name: e.target.value })} className="w-full h-9 rounded-lg border border-slate-300 px-2.5" />
                </div>
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Mô tả chi tiết</label>
                <input value={purposeModal.description || ''} onChange={(e) => setPurposeModal({ ...purposeModal, description: e.target.value })} className="w-full h-9 rounded-lg border border-slate-300 px-2.5" />
              </div>
            </div>
            <div className="p-3 bg-forest-50 border-t border-forest-200 flex justify-end gap-2">
              <button type="button" onClick={() => setPurposeModal(null)} className="h-9 px-3 rounded-lg border border-slate-300 bg-white text-sm">Hủy</button>
              <button type="submit" className="h-9 px-4 rounded-lg bg-forest-600 text-white text-sm font-medium">Lưu</button>
            </div>
          </form>
        </div>
      )}

      {/* Location Modal */}
      {locModal && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center">
          <form
            onSubmit={async (e) => {
              e.preventDefault();
              if (!locModal.province?.trim() || !locModal.commune?.trim()) return;
              await db.locations.put({
                ...createBaseMeta({ id: locModal.id }),
                province: locModal.province.trim(),
                commune: locModal.commune.trim(),
                village: locModal.village?.trim() || ''
              });
              setLocModal(null);
              showToast('Đã lưu địa danh vào cây 3 cấp!');
            }}
            className="w-full max-w-md bg-white rounded-xl shadow-xl border border-forest-200 overflow-hidden"
          >
            <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
              <h3 className="font-semibold text-forest-900">Thông tin Địa danh 3 cấp</h3>
              <button type="button" onClick={() => setLocModal(null)}><X className="w-5 h-5 text-slate-500" /></button>
            </div>
            <div className="p-4 space-y-3 text-sm">
              <div>
                <label className="block font-medium text-slate-700 mb-1">Cấp 1: Tỉnh / Thành phố *</label>
                <input required value={locModal.province || ''} onChange={(e) => setLocModal({ ...locModal, province: e.target.value })} className="w-full h-9 rounded-lg border border-slate-300 px-2.5" />
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Cấp 2: Xã / Phường *</label>
                <input required value={locModal.commune || ''} onChange={(e) => setLocModal({ ...locModal, commune: e.target.value })} className="w-full h-9 rounded-lg border border-slate-300 px-2.5" />
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Cấp 3: Thôn / Tổ dân phố</label>
                <input value={locModal.village || ''} onChange={(e) => setLocModal({ ...locModal, village: e.target.value })} className="w-full h-9 rounded-lg border border-slate-300 px-2.5" />
              </div>
            </div>
            <div className="p-3 bg-forest-50 border-t border-forest-200 flex justify-end gap-2">
              <button type="button" onClick={() => setLocModal(null)} className="h-9 px-3 rounded-lg border border-slate-300 bg-white text-sm">Hủy</button>
              <button type="submit" className="h-9 px-4 rounded-lg bg-forest-600 text-white text-sm font-medium">Lưu địa danh</button>
            </div>
          </form>
        </div>
      )}

      {/* Confirm Delete Facility Data Only Modal */}
      {deleteFacModalOpen && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center">
          <div className="w-full max-w-lg bg-white rounded-xl shadow-xl border border-red-200 overflow-hidden">
            <div className="px-4 py-3 bg-red-50 border-b border-red-200 flex items-center justify-between">
              <h3 className="font-semibold text-red-900 flex items-center gap-2 text-sm">
                <AlertTriangle className="w-4 h-4 text-red-600" />
                Xác nhận xóa dữ liệu Cơ sở nuôi
              </h3>
              <button
                type="button"
                disabled={deletingFacilities}
                onClick={() => setDeleteFacModalOpen(false)}
                className="text-slate-500 hover:text-slate-700 disabled:opacity-40"
              >
                <X className="w-5 h-5" />
              </button>
            </div>
            <div className="p-4 space-y-3 text-xs text-slate-700 leading-relaxed">
              <div className="rounded-lg bg-red-50/70 border border-red-200 p-3 text-red-900 space-y-1">
                <div className="font-semibold">
                  Dữ liệu sẽ bị xóa (chuyển vào Thùng rác xóa mềm &amp; đồng bộ Google Drive):
                </div>
                <ul className="list-disc pl-4 space-y-0.5">
                  <li>Toàn bộ danh sách Cơ sở nuôi &amp; các loài đang nuôi trong từng cơ sở</li>
                  <li>Tồn kho, giao dịch biến động, vi phạm, hồ sơ/giấy tờ đính kèm và lịch sử chủ sở hữu / mã số</li>
                </ul>
              </div>

              <div className="rounded-lg bg-emerald-50 border border-emerald-200 p-3 text-emerald-900 space-y-1">
                <div className="font-semibold">Dữ liệu lõi được BẢO TOÀN 100% (không bị ảnh hưởng):</div>
                <ul className="list-disc pl-4 space-y-0.5">
                  <li>Danh mục 947 loài chuẩn, Phân loại Việt Nam (TT 85 / TT 66) &amp; Phụ lục CITES (chỉ mục nền + ngoại lệ đã lưu)</li>
                  <li>Đơn vị quản lý, Cây địa danh 3 cấp, Mục đích nuôi &amp; cấu trúc trường dữ liệu lõi của App</li>
                </ul>
              </div>

              <label
                className={`flex items-start gap-2.5 p-2.5 rounded-lg border cursor-pointer transition-colors ${
                  excelCustomFieldsList.length > 0
                    ? 'border-amber-200 bg-amber-50/60 hover:bg-amber-50'
                    : 'border-slate-200 bg-slate-50 opacity-60 cursor-not-allowed'
                }`}
              >
                <input
                  type="checkbox"
                  checked={alsoDeleteExcelCustomFields}
                  disabled={excelCustomFieldsList.length === 0 || deletingFacilities}
                  onChange={(e) => setAlsoDeleteExcelCustomFields(e.target.checked)}
                  className="mt-0.5 w-4 h-4 rounded border-slate-300 text-red-600 focus:ring-red-500"
                />
                <div className="space-y-0.5">
                  <div className="font-semibold text-slate-800">
                    Xóa luôn các trường thông tin phụ từng thêm từ Excel ({excelCustomFieldsList.length} trường)
                  </div>
                  <div className="text-[11px] text-slate-600">
                    {excelCustomFieldsList.length > 0
                      ? `Chỉ xóa các trường phụ thêm khi nhập Excel (${excelCustomFieldsList.map((f) => f.label).slice(0, 4).join(', ')}${excelCustomFieldsList.length > 4 ? '...' : ''}); tuyệt đối không xóa trường dữ liệu lõi.`
                      : 'Hiện chưa có trường thông tin phụ nào được thêm từ Excel.'}
                  </div>
                </div>
              </label>
            </div>
            <div className="p-3 bg-slate-50 border-t border-slate-200 flex justify-end gap-2">
              <button
                type="button"
                disabled={deletingFacilities}
                onClick={() => setDeleteFacModalOpen(false)}
                className="h-9 px-3.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-xs font-medium text-slate-700 disabled:opacity-50"
              >
                Hủy
              </button>
              <button
                type="button"
                disabled={deletingFacilities}
                onClick={handleDeleteFacilityDataOnly}
                className="h-9 px-4 rounded-lg bg-red-600 hover:bg-red-700 text-white text-xs font-semibold inline-flex items-center gap-1.5 disabled:opacity-50"
              >
                <Trash2 className="w-3.5 h-3.5" />
                {deletingFacilities ? 'Đang xóa dữ liệu...' : 'Xác nhận xóa dữ liệu'}
              </button>
            </div>
          </div>
        </div>
      )}
      <ConfirmSkipModal state={confirmSkipState} onCancel={() => setConfirmSkipState(null)} />
      <ConfirmActionModal state={confirmAction} onCancel={() => setConfirmAction(null)} />
    </div>
  );
};
