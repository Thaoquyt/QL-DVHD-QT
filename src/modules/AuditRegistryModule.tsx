import React, { useEffect, useMemo, useState } from 'react';
import { useConfirm } from '../components/ConfirmProvider';
import { useLiveQuery } from 'dexie-react-hooks';
import * as XLSX from 'xlsx';
import {
  ShieldAlert,
  AlertTriangle,
  Info,
  RefreshCw,
  Lock,
  RotateCcw,
  ExternalLink,
  EyeOff,
  Pencil,
  Plus,
  GitMerge,
  Trash2,
  Download,
  History,
  X
} from 'lucide-react';
import {
  db,
  createBaseMeta,
  logAudit,
  type DataWarningRecord,
  type FieldRegistryRecord,
  type FieldEntityType
} from '../db/database';
import {
  runDataAudit,
  resetEntityLabelsPreserveAliases,
  isUnifiedVnClassificationField,
  syncUnifiedVnClassificationFields,
  upsertFieldRegistryByKey,
  loadOfficialCoreFieldKeys,
  isOfficialCoreFieldKey,
  normalizeFieldRegistryCoreFlags,
  mergeDuplicateFacilities
} from '../db/seed';
import { findDuplicateFacilities } from '../engines/excelEngine';
import { formatDateTimeVN, formatDateForFilename } from '../utils/formatters';
import { ConfirmSkipModal, type ConfirmSkipState } from '../components/ConfirmSkipModal';
import { buildStyledWorksheet, writeStyledWorkbook } from '../utils/excelStyleHelper';
import { DateInputVN } from '../components/DateInputVN';
import { LegalUpdateSubTab } from './LegalUpdateSubTab';
import type { ModuleId } from '../types/navigation';

const ENTITIES: Array<{ id: FieldEntityType; label: string; tableName: string }> = [
  { id: 'facility', label: 'Cơ sở nuôi', tableName: 'facilities' },
  { id: 'species', label: 'Danh mục loài', tableName: 'species' },
  { id: 'management_unit', label: 'Đơn vị quản lý', tableName: 'management_units' },
  { id: 'document', label: 'Giấy tờ cơ sở', tableName: 'documents' },
  { id: 'vn_classification', label: 'Phân loại Việt Nam', tableName: 'classification_refs' },
  { id: 'cites_classification', label: 'Phân loại CITES', tableName: 'classification_refs' }
];

const DATA_TYPES: Array<{ value: string; label: string }> = [
  { value: 'text', label: 'Văn bản (text)' },
  { value: 'number', label: 'Số (number)' },
  { value: 'date', label: 'Ngày tháng (date)' },
  { value: 'select', label: 'Danh sách chọn (select)' },
  { value: 'coordinate', label: 'Tọa độ (coordinate)' },
  { value: 'multiline', label: 'Nhiều dòng (multiline)' },
  { value: 'entity_ref', label: 'Liên kết thực thể (entity_ref)' }
];

const slugKey = (s: string) =>
  s
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/[^a-z0-9]+/g, '_')
    .replace(/^_|_$/g, '') || `truong_${Date.now().toString().slice(-4)}`;

interface Props {
  onOpenFacility: (facilityId: string) => void;
  onNavigate: (mod: ModuleId) => void;
  initialSubTab?: 'warnings' | 'registry' | 'logs' | 'legal';
  showToast: (msg: string) => void;
}

export const AuditRegistryModule: React.FC<Props> = ({ onOpenFacility, onNavigate, initialSubTab, showToast }) => {
  const confirm = useConfirm();
  const [confirmSkipState, setConfirmSkipState] = useState<ConfirmSkipState | null>(null);
  const [subTab, setSubTab] = useState<'warnings' | 'registry' | 'logs' | 'legal'>(initialSubTab || 'warnings');

  React.useEffect(() => {
    if (initialSubTab) setSubTab(initialSubTab);
  }, [initialSubTab]);
  const [selectedEntity, setSelectedEntity] = useState<FieldEntityType>('facility');
  const [fieldScopeFilter, setFieldScopeFilter] = useState<'all' | 'core' | 'custom'>('all');

  // *Test: Đối chiếu Trường lõi theo đúng danh sách 65 mã chuẩn từ field_registry_default.json (có nút Chấp nhận / Không)
  const TEST_CORE_KEYS_STORAGE = 'wf_test_official_core_keys_v1';
  const [testCoreStatus, setTestCoreStatus] = useState<'testing' | 'accepted' | 'rejected'>(() => {
    try {
      const v = localStorage.getItem(TEST_CORE_KEYS_STORAGE);
      if (v === 'accepted' || v === 'rejected') return v;
    } catch {
      // ignore
    }
    return 'testing';
  });
  const [officialCoreKeyMap, setOfficialCoreKeyMap] = useState<Map<FieldEntityType, Set<string>> | null>(null);

  useEffect(() => {
    let active = true;
    loadOfficialCoreFieldKeys().then((m) => {
      if (active) setOfficialCoreKeyMap(m);
    });
    return () => {
      active = false;
    };
  }, []);

  const useOfficialCoreCheck = testCoreStatus !== 'rejected' && officialCoreKeyMap !== null;

  const isCustomField = (f: FieldRegistryRecord) => {
    if (useOfficialCoreCheck) {
      return !isOfficialCoreFieldKey(f.entity_type, f.key, officialCoreKeyMap);
    }
    return Boolean(f.is_custom === true || f.is_core === false);
  };
  const [sevFilter, setSevFilter] = useState<string>('');
  const [statusFilter, setStatusFilter] = useState<string>('open');
  const [scanning, setScanning] = useState(false);

  // Audit logs filters
  const [logFromDate, setLogFromDate] = useState('');
  const [logToDate, setLogToDate] = useState('');
  const [logActionFilter, setLogActionFilter] = useState('');
  const [logQuery, setLogQuery] = useState('');

  // Edit field modal
  const [editingField, setEditingField] = useState<FieldRegistryRecord | null>(null);
  const [fieldForm, setFieldForm] = useState({
    label: '',
    group_l1: '',
    group_l2: '',
    data_type: 'text',
    aliases: '',
    options: [] as string[],
    newOption: ''
  });

  // Add new field modal
  const [addFieldOpen, setAddFieldOpen] = useState(false);
  const [newFieldForm, setNewFieldForm] = useState({
    label: '',
    key: '',
    group_l1: 'Thông tin mở rộng',
    group_l2: '',
    data_type: 'text',
    aliases: '',
    options: ''
  });

  // Merge fields modal
  const [mergeOpen, setMergeOpen] = useState(false);
  const [mergeSourceId, setMergeSourceId] = useState('');
  const [mergeTargetId, setMergeTargetId] = useState('');
  const [mergeOverwrite, setMergeOverwrite] = useState(false);

  // Duplicate Core Fields Audit Modal (e.g. Loài nuôi vs Tên loài, duplicate labels/aliases)
  const [dupModal, setDupModal] = useState<
    Array<{
      id: string;
      fieldA: FieldRegistryRecord;
      fieldB: FieldRegistryRecord;
      reason: string;
      keepId: string;
      targetGroupL1: string;
      targetGroupL2: string;
    }> | null
  >(null);

  const data = useLiveQuery(async () => {
    const [warnings, registry, auditLogs, mergeSnapshot, pendingLegalProposals] = await Promise.all([
      db.data_warnings.filter((w) => !w.is_deleted).toArray(),
      db.field_registry.filter((r) => !r.is_deleted).toArray(),
      db.audit_logs.orderBy('created_at').reverse().toArray(),
      db.import_snapshots.get('merge_preview_snapshot'),
      db.legal_update_proposals.filter((p) => !p.is_deleted && p.status === 'PENDING_REVIEW').count()
    ]);
    return {
      warnings,
      registry: [...registry].sort((a, b) => (a.order || 0) - (b.order || 0)),
      auditLogs,
      mergeSnapshot,
      pendingLegalProposals
    };
  }, []);

  const filteredLogs = useMemo(() => {
    if (!data) return [];
    const q = logQuery.trim().toLowerCase();
    return data.auditLogs.filter((l) => {
      const d = (l.created_at || '').slice(0, 10);
      if (logFromDate && d < logFromDate) return false;
      if (logToDate && d > logToDate) return false;
      if (logActionFilter && l.action !== logActionFilter) return false;
      if (q && !`${l.action} ${l.entity_table} ${l.summary} ${l.actor_device}`.toLowerCase().includes(q)) {
        return false;
      }
      return true;
    });
  }, [data, logFromDate, logToDate, logActionFilter, logQuery]);

  const distinctActions = useMemo(
    () => [...new Set((data?.auditLogs || []).map((l) => l.action))].sort(),
    [data]
  );

  const handleExportLogsExcel = () => {
    const headers = ['STT', 'Thời gian', 'Loại thao tác', 'Bảng dữ liệu', 'ID đối tượng', 'Nội dung chi tiết', 'Thiết bị'];
    const body = filteredLogs.map((l, idx) => [
      idx + 1,
      formatDateTimeVN(l.created_at),
      l.action,
      l.entity_table,
      l.entity_id,
      l.summary,
      l.actor_device
    ]);
    const aoa = [headers, ...body];
    const ws = buildStyledWorksheet({
      aoa,
      headerStartRow: 0,
      headerRowCount: 1,
      dataStartRow: 1,
      dataEndRow: aoa.length - 1,
      colCount: headers.length,
      centerColIndices: [0, 1, 2, 3]
    });
    writeStyledWorkbook(
      [{ name: 'NhatKyThaoTac', ws }],
      `nhat_ky_thao_tac_${formatDateForFilename()}.xlsx`
    );
    showToast(`Đã xuất ${body.length} dòng nhật ký thao tác ra file Excel có kẻ khung chuẩn!`);
  };

  const entityFields = useMemo(
    () => (data?.registry || []).filter((r) => (r.entity_type || 'facility') === selectedEntity),
    [data, selectedEntity]
  );

  const entityCoreCount = useMemo(
    () => entityFields.filter((f) => !isCustomField(f)).length,
    [entityFields]
  );
  const entityCustomCount = entityFields.length - entityCoreCount;

  const displayedEntityFields = useMemo(() => {
    if (fieldScopeFilter === 'core') return entityFields.filter((f) => !isCustomField(f));
    if (fieldScopeFilter === 'custom') return entityFields.filter((f) => isCustomField(f));
    return entityFields;
  }, [entityFields, fieldScopeFilter]);

  const counts = useMemo(() => {
    const open = (data?.warnings || []).filter((w) => w.status === 'open');
    return {
      critical: open.filter((w) => w.severity === 'critical').length,
      warning: open.filter((w) => w.severity === 'warning').length,
      suggestion: open.filter((w) => w.severity === 'suggestion').length,
      ignored: (data?.warnings || []).filter((w) => w.status === 'ignored').length,
      resolved: (data?.warnings || []).filter((w) => w.status === 'resolved').length
    };
  }, [data]);

  const filteredWarnings = useMemo(() => {
    if (!data) return [];
    return data.warnings.filter((w) => {
      if (statusFilter && w.status !== statusFilter) return false;
      if (sevFilter && w.severity !== sevFilter) return false;
      return true;
    });
  }, [data, sevFilter, statusFilter]);

  const handleRescan = async () => {
    setScanning(true);
    try {
      await runDataAudit();
      showToast('Đã quét và đối chiếu toàn bộ quy tắc dữ liệu theo PRD Mục III!');
    } finally {
      setScanning(false);
    }
  };

  const handleIgnoreOne = async (w: DataWarningRecord) => {
    if (w.severity === 'critical') {
      showToast('Không cho phép bỏ qua cảnh báo mức Nghiêm trọng (Quy tắc PRD III.6)!');
      return;
    }
    const reason =
      w.severity === 'warning'
        ? window.prompt('Nhập lý do xác nhận bỏ qua cảnh báo này:', 'Đã kiểm tra thực tế hồ sơ giấy')
        : 'Bỏ qua gợi ý';
    if (reason === null) return;
    await db.data_warnings.update(w.id, {
      status: 'ignored',
      ignore_reason: reason || 'Người dùng xác nhận bỏ qua',
      updated_at: new Date().toISOString(),
      version: (w.version || 1) + 1
    });
    showToast('Đã lưu trạng thái bỏ qua cảnh báo vào lịch sử rà soát');
  };

  const handleIgnoreGroup = async (ruleCode: string, severity: DataWarningRecord['severity']) => {
    if (severity === 'critical') return;
    const reason = window.prompt(
      `Nhập lý do bỏ qua toàn bộ nhóm cảnh báo [${ruleCode}]:`,
      'Đã đối chiếu theo đợt rà soát định kỳ'
    );
    if (reason === null) return;
    const targets = (data?.warnings || []).filter((w) => w.rule_code === ruleCode && w.status === 'open');
    await Promise.all(
      targets.map((t) =>
        db.data_warnings.update(t.id, {
          status: 'ignored',
          ignore_reason: reason || 'Bỏ qua theo nhóm',
          updated_at: new Date().toISOString(),
          version: (t.version || 1) + 1
        })
      )
    );
    showToast(`Đã bỏ qua ${targets.length} cảnh báo cùng nhóm ${ruleCode}`);
  };

  const openEditFieldModal = (f: FieldRegistryRecord) => {
    setEditingField(f);
    setFieldForm({
      label: f.label,
      group_l1: f.group_l1 || '',
      group_l2: f.group_l2 || '',
      data_type: f.data_type,
      aliases: (f.aliases || []).join(', '),
      options: [...(f.options || [])],
      newOption: ''
    });
  };

  const handleSaveField = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!editingField) return;
    const newLabel = fieldForm.label.trim() || editingField.label;
    const legacy = new Set(editingField.legacy_names || []);
    if (newLabel !== editingField.label) {
      legacy.add(editingField.label);
    }

    const updated: FieldRegistryRecord = {
      ...editingField,
      label: newLabel,
      default_label: editingField.default_label || editingField.label,
      group_l1: fieldForm.group_l1.trim() || null,
      group_l2: fieldForm.group_l2.trim() || null,
      data_type: fieldForm.data_type,
      aliases: fieldForm.aliases
        .split(',')
        .map((x) => x.trim())
        .filter(Boolean),
      options: editingField.is_system_locked ? editingField.options : fieldForm.options,
      legacy_names: [...legacy],
      updated_at: new Date().toISOString(),
      version: (editingField.version || 1) + 1,
      sync_status: 'pending'
    };

    await db.field_registry.put(updated);
    let syncedVnCount = 0;
    if (isUnifiedVnClassificationField(updated)) {
      const labelChanged = newLabel !== editingField.label;
      syncedVnCount = await syncUnifiedVnClassificationFields({
        options: updated.options,
        aliases: updated.aliases,
        data_type: updated.data_type,
        label: labelChanged ? updated.label : undefined,
        sourceFieldId: updated.id
      });
    }
    await logAudit(
      'UPDATE_FIELD_REGISTRY',
      'field_registry',
      updated.id,
      syncedVnCount > 0
        ? `Cập nhật trường ${updated.key} và đồng bộ ${syncedVnCount} trường Phân loại Việt Nam liên kết`
        : `Cập nhật trường ${updated.key}`
    );
    setEditingField(null);
    showToast(
      syncedVnCount > 0
        ? `Đã cập nhật "${updated.label}" và đồng bộ tự động cả 3 trường Phân loại Việt Nam (Cơ sở nuôi, Danh mục loài, Phân loại Việt Nam)!`
        : `Đã cập nhật "${updated.label}". Bộ lọc, bảng cột, biểu mẫu & Excel 3 tầng đã tự đồng bộ!`
    );
  };

  const handleAddNewField = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!newFieldForm.label.trim()) return;
    const key = newFieldForm.key.trim() ? slugKey(newFieldForm.key) : slugKey(newFieldForm.label);
    const exists = entityFields.some((f) => f.key === key);
    if (exists) {
      showToast(`Mã trường "${key}" đã tồn tại trong thực thể này!`);
      return;
    }

    const nextOrder = Math.max(0, ...entityFields.map((r) => r.order || 0)) + 1;
    const rec: FieldRegistryRecord = {
      ...createBaseMeta({ id: `fr-${selectedEntity}-${key}` }),
      entity_type: selectedEntity,
      key,
      label: newFieldForm.label.trim(),
      default_label: newFieldForm.label.trim(),
      group_l1: newFieldForm.group_l1.trim() || null,
      group_l2: newFieldForm.group_l2.trim() || null,
      data_type: newFieldForm.data_type,
      required: false,
      options: newFieldForm.options
        .split(',')
        .map((x) => x.trim())
        .filter(Boolean),
      aliases: newFieldForm.aliases
        .split(',')
        .map((x) => x.trim())
        .filter(Boolean),
      legacy_names: [],
      is_system_locked: false,
      is_custom: true,
      order: nextOrder
    };

    await upsertFieldRegistryByKey([rec]);
    await logAudit('ADD_CUSTOM_FIELD', 'field_registry', rec.id, `Thêm trường mở rộng ${rec.label} (${selectedEntity})`);
    setAddFieldOpen(false);
    setNewFieldForm({
      label: '',
      key: '',
      group_l1: 'Thông tin mở rộng',
      group_l2: '',
      data_type: 'text',
      aliases: '',
      options: ''
    });
    showToast(`Đã thêm trường mới "${rec.label}" vào thực thể ${ENTITIES.find((e) => e.id === selectedEntity)?.label}!`);
  };

  const handleMergeFields = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!mergeSourceId || !mergeTargetId || mergeSourceId === mergeTargetId) {
      showToast('Vui lòng chọn 2 trường khác nhau để gộp!');
      return;
    }
    const src = entityFields.find((f) => f.id === mergeSourceId);
    const tgt = entityFields.find((f) => f.id === mergeTargetId);
    if (!src || !tgt) return;
    if (src.is_system_locked) {
      showToast('Không thể gộp/xóa trường bị khóa hệ thống!');
      return;
    }

    const entityMeta = ENTITIES.find((x) => x.id === selectedEntity);
    const table = entityMeta ? (db as any)[entityMeta.tableName] : null;
    let migratedRecords = 0;

    if (table) {
      const rows = await table.toArray();
      const now = new Date().toISOString();
      for (const r of rows) {
        const srcVal = r[src.key];
        if (srcVal !== undefined && srcVal !== null && String(srcVal).trim() !== '') {
          const tgtEmpty = r[tgt.key] === undefined || r[tgt.key] === null || String(r[tgt.key]).trim() === '';
          if (tgtEmpty || mergeOverwrite) {
            await table.update(r.id, {
              [tgt.key]: srcVal,
              updated_at: now,
              version: (r.version || 1) + 1,
              sync_status: 'pending'
            });
            migratedRecords++;
          }
        }
      }
    }

    const mergedAliases = new Set([...(tgt.aliases || []), src.label, ...(src.aliases || [])]);
    mergedAliases.delete(tgt.label);

    await db.transaction('rw', [db.field_registry], async () => {
      await db.field_registry.update(tgt.id, {
        aliases: [...mergedAliases],
        updated_at: new Date().toISOString(),
        version: (tgt.version || 1) + 1,
        sync_status: 'pending'
      });
      await db.field_registry.update(src.id, {
        is_deleted: true,
        updated_at: new Date().toISOString(),
        version: (src.version || 1) + 1,
        sync_status: 'pending'
      });
    });

    if (isUnifiedVnClassificationField(tgt)) {
      await syncUnifiedVnClassificationFields({
        aliases: [...mergedAliases],
        sourceFieldId: tgt.id
      });
    }

    await logAudit(
      'MERGE_FIELDS',
      'field_registry',
      tgt.id,
      `Gộp trường "${src.label}" (${src.key}) -> "${tgt.label}" (${tgt.key}), chuyển ${migratedRecords} bản ghi`
    );
    setMergeOpen(false);
    setMergeSourceId('');
    setMergeTargetId('');
    showToast(`Đã gộp "${src.label}" vào "${tgt.label}" (chuyển ${migratedRecords} bản ghi & bổ sung alias tự động)!`);
  };

  const handleDeleteCoreField = async (f: FieldRegistryRecord) => {
    if (!isCustomField(f) || f.is_system_locked) {
      showToast('Không thể xóa trường dữ liệu lõi của hệ thống!');
      return;
    }
    if (f.is_system_locked) {
      showToast('Trường này đang bị khóa hệ thống, không thể xóa!');
      return;
    }
    const entityMeta = ENTITIES.find((x) => x.id === (f.entity_type || selectedEntity));
    const table = entityMeta ? (db as any)[entityMeta.tableName] : null;
    if (table) {
      const activeRows = await table.filter((r: any) => !r.is_deleted).toArray();
      const nonEmptyCount = activeRows.filter((r: any) => {
        const val = r[f.key];
        return val !== undefined && val !== null && String(val).trim() !== '';
      }).length;
      if (nonEmptyCount > 0) {
        showToast(
          `Không thể xóa trường "${f.label}" vì vẫn còn ${nonEmptyCount} bản ghi đang chứa dữ liệu. Hãy xóa sạch dữ liệu liên quan trước!`
        );
        return;
      }
    }
    if (!(await confirm(`Xác nhận xóa trường dữ liệu lõi "${f.label}" (${f.key})?`))) return;
    await db.field_registry.update(f.id, {
      is_deleted: true,
      updated_at: new Date().toISOString(),
      version: (f.version || 1) + 1,
      sync_status: 'pending'
    });
    await logAudit('DELETE_CORE_FIELD', 'field_registry', f.id, `Xóa trường dữ liệu lõi ${f.label} (${f.key})`);
    showToast(`Đã xóa trường "${f.label}" khỏi dữ liệu lõi!`);
  };

  const handleScanDuplicateFields = () => {
    if (!data) return;
    const normStr = (s?: string | null) =>
      String(s || '')
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .replace(/đ/g, 'd')
        .replace(/Đ/g, 'd')
        .toLowerCase()
        .replace(/[^a-z0-9]+/g, ' ')
        .trim();

    const all = data.registry;
    const pairs: NonNullable<typeof dupModal> = [];
    const seen = new Set<string>();

    for (let i = 0; i < all.length; i++) {
      for (let j = i + 1; j < all.length; j++) {
        const a = all[i];
        const b = all[j];
        const pairKey = [a.id, b.id].sort().join('|');
        if (seen.has(pairKey)) continue;

        const aLabel = normStr(a.label);
        const bLabel = normStr(b.label);
        const aKey = normStr(a.key);
        const bKey = normStr(b.key);
        const aAll = new Set([aLabel, ...(a.aliases || []).map(normStr), ...(a.legacy_names || []).map(normStr)].filter(Boolean));
        const bAll = new Set([bLabel, ...(b.aliases || []).map(normStr), ...(b.legacy_names || []).map(normStr)].filter(Boolean));

        let reason = '';
        if (aLabel && aLabel === bLabel) {
          reason = `Trùng tên hiển thị "${a.label}" (Tầng A: "${[a.group_l1, a.group_l2].filter(Boolean).join(' › ') || 'Không'}" vs Tầng B: "${[b.group_l1, b.group_l2].filter(Boolean).join(' › ') || 'Không'}")`;
        } else if (aKey === bKey || aKey.replace(/^species /, '') === bKey.replace(/^species /, '')) {
          reason = `Trùng khóa ngữ nghĩa (${a.key} ↔ ${b.key})`;
        } else if ([...aAll].some((x) => bAll.has(x))) {
          reason = `Khớp alias / tên cũ giữa "${a.label}" và "${b.label}"`;
        } else if (
          ((normStr(a.group_l1) === 'ten loai' && normStr(b.group_l1) === 'loai nuoi') ||
            (normStr(a.group_l1) === 'loai nuoi' && normStr(b.group_l1) === 'ten loai')) &&
          (aLabel.includes('viet') === bLabel.includes('viet') || aLabel.includes('khoa hoc') === bLabel.includes('khoa hoc'))
        ) {
          reason = `Phân tầng chồng lấn giữa "Tên loài" và "Loài nuôi"`;
        }

        if (reason) {
          seen.add(pairKey);
          pairs.push({
            id: pairKey,
            fieldA: a,
            fieldB: b,
            reason,
            keepId: a.id,
            targetGroupL1: a.group_l1 || b.group_l1 || '',
            targetGroupL2: a.group_l2 || b.group_l2 || ''
          });
        }
      }
    }

    setDupModal(pairs);
    if (pairs.length === 0) {
      showToast('Không phát hiện trường dữ liệu lõi nào bị trùng lặp!');
    }
  };

  const handleMergeDuplicatePair = async (pair: NonNullable<typeof dupModal>[number], isTestMerge = false) => {
    const keep = pair.keepId === pair.fieldA.id ? pair.fieldA : pair.fieldB;
    const drop = pair.keepId === pair.fieldA.id ? pair.fieldB : pair.fieldA;

    // If Test Merge: capture full snapshot into merge_preview_snapshot (keep original pre-test snapshot if chaining)
    if (isTestMerge) {
      const existingSnap = await db.import_snapshots.get('merge_preview_snapshot');
      if (!existingSnap) {
        const snapPayload = {
          field_registry: await db.field_registry.toArray(),
          facilities: await db.facilities.toArray(),
          species: await db.species.toArray(),
          management_units: await db.management_units.toArray(),
          documents: await db.documents.toArray()
        };
        await db.import_snapshots.put({
          ...createBaseMeta({ id: 'merge_preview_snapshot' }),
          file_name: `Thử gộp: ${drop.label} -> ${keep.label}`,
          imported_rows: 1,
          snapshot_json: JSON.stringify(snapPayload)
        });
      }
    }

    const entMeta = ENTITIES.find((x) => x.id === (drop.entity_type || 'facility'));
    const tbl = entMeta ? (db as any)[entMeta.tableName] : null;
    let migrated = 0;
    if (tbl && keep.entity_type === drop.entity_type) {
      const rows = await tbl.toArray();
      const now = new Date().toISOString();
      for (const r of rows) {
        const srcVal = r[drop.key];
        const tgtEmpty = r[keep.key] === undefined || r[keep.key] === null || String(r[keep.key]).trim() === '';
        if (srcVal !== undefined && srcVal !== null && String(srcVal).trim() !== '' && tgtEmpty) {
          await tbl.update(r.id, { [keep.key]: srcVal, updated_at: now, version: (r.version || 1) + 1 });
          migrated++;
        }
      }
    }

    const mergedAliases = [...new Set([...(keep.aliases || []), drop.label, ...(drop.aliases || [])])].filter(
      (x) => x !== keep.label
    );
    const mergedLegacy = [...new Set([...(keep.legacy_names || []), ...(drop.legacy_names || [])])];

    await db.transaction('rw', [db.field_registry], async () => {
      await db.field_registry.update(keep.id, {
        group_l1: pair.targetGroupL1.trim() || null,
        group_l2: pair.targetGroupL2.trim() || null,
        aliases: mergedAliases,
        legacy_names: mergedLegacy,
        updated_at: new Date().toISOString(),
        version: (keep.version || 1) + 1,
        sync_status: 'pending'
      });
      await db.field_registry.update(drop.id, {
        is_deleted: true,
        updated_at: new Date().toISOString(),
        version: (drop.version || 1) + 1,
        sync_status: 'pending'
      });
    });

    await logAudit(
      isTestMerge ? 'TEST_MERGE_FIELD' : 'MERGE_DUPLICATE_FIELD',
      'field_registry',
      keep.id,
      `${isTestMerge ? '[Thử gộp] ' : ''}Gộp trường trùng "${drop.label}" (${drop.key}) vào "${keep.label}" (${keep.key}), tầng "${pair.targetGroupL1 || 'Không'}", chuyển ${migrated} bản ghi`
    );
    setDupModal((prev) => (prev ? prev.filter((p) => p.id !== pair.id) : null));
    showToast(
      isTestMerge
        ? `Đã áp dụng THỬ GỘP "${drop.label}" → "${keep.label}". Hãy kiểm tra bảng/bộ lọc rồi bấm Xác nhận hoặc Phục hồi trên thanh thông báo!`
        : `Đã gộp "${drop.label}" vào "${keep.label}" và cập nhật tầng nhóm!`
    );
  };

  const handleResetEntityLabels = async () => {
    const label = ENTITIES.find((e) => e.id === selectedEntity)?.label;
    if (
      !(await confirm({
        title: 'Khôi phục tên hiển thị gốc',
        message: `Khôi phục tên hiển thị gốc và xóa tên cũ (legacy_names) cho thực thể "${label}"?`,
        detail: 'Các aliases do bạn tự khai báo vẫn được GIỮ NGUYÊN.',
        tone: 'warning',
        confirmLabel: 'Xác nhận khôi phục'
      }))
    ) {
      return;
    }
    const n = await resetEntityLabelsPreserveAliases(selectedEntity);
    showToast(`Đã đưa ${n} trường về tên gốc (giữ nguyên toàn bộ aliases người dùng)!`);
  };

  if (!data) return <div className="p-6 text-sm text-slate-500">Đang tải phân hệ rà soát & cấu hình...</div>;

  return (
    <div className="space-y-4">
      <div className="bg-white rounded-xl border border-forest-200 p-3.5 flex flex-wrap items-center justify-between gap-2">
        <div className="inline-flex p-1 rounded-lg bg-forest-100 border border-forest-200">
          <button
            onClick={() => setSubTab('warnings')}
            className={`px-3 py-1.5 rounded-md text-sm font-medium ${
              subTab === 'warnings' ? 'bg-white text-forest-800 shadow-sm' : 'text-forest-700'
            }`}
          >
            Rà soát dữ liệu 3 mức ({counts.critical + counts.warning + counts.suggestion})
          </button>
          <button
            onClick={() => setSubTab('registry')}
            className={`px-3 py-1.5 rounded-md text-sm font-medium ${
              subTab === 'registry' ? 'bg-white text-forest-800 shadow-sm' : 'text-forest-700'
            }`}
          >
            Cấu hình dữ liệu lõi (6 thực thể · {data.registry.length} trường)
          </button>
          <button
            onClick={() => setSubTab('logs')}
            className={`px-3 py-1.5 rounded-md text-sm font-medium flex items-center gap-1.5 ${
              subTab === 'logs' ? 'bg-white text-forest-800 shadow-sm' : 'text-forest-700'
            }`}
          >
            <History className="w-4 h-4" /> Nhật ký thao tác ({data.auditLogs.length})
          </button>
          <button
            onClick={() => setSubTab('legal')}
            className={`px-3 py-1.5 rounded-md text-sm font-medium flex items-center gap-1.5 ${
              subTab === 'legal' ? 'bg-white text-forest-800 shadow-sm' : 'text-forest-700'
            }`}
          >
            Cập nhật Pháp lý (VN &amp; CITES)
            {(data.pendingLegalProposals || 0) > 0 && (
              <span className="px-1.5 py-0.5 rounded-full bg-amber-500 text-white text-[10px] font-bold">
                {data.pendingLegalProposals}
              </span>
            )}
          </button>
        </div>

        {subTab === 'warnings' && (
          <button
            onClick={handleRescan}
            disabled={scanning}
            className="h-9 px-3 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-xs font-medium flex items-center gap-1.5"
          >
            <RefreshCw className={`w-4 h-4 ${scanning ? 'animate-spin' : ''}`} />
            Quét kiểm tra toàn hệ thống
          </button>
        )}
        {subTab === 'logs' && (
          <div className="flex flex-wrap items-center gap-2">
            {(() => {
              const totalStored = data.auditLogs.length;
              const unexportedCount = data.auditLogs.filter((l) => !l.exported_to_excel).length;
              return (
                <span
                  className="h-9 px-3 rounded-lg bg-forest-50 border border-forest-200 text-forest-800 text-xs font-medium inline-flex items-center gap-1.5"
                  title="Tự động xuất file Excel mỗi khi đủ 100 nhật ký mới chưa xuất và giữ lại tối đa 100 bản ghi gần nhất trong IndexedDB"
                >
                  Đang lưu: <b>{totalStored}/100</b> · Chờ xuất lô tiếp theo: <b>{unexportedCount}/100</b>
                </span>
              );
            })()}
            <button
              onClick={handleExportLogsExcel}
              className="h-9 px-3 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-xs font-medium flex items-center gap-1.5"
            >
              <Download className="w-4 h-4" /> Xuất nhật ký ra Excel
            </button>
          </div>
        )}
      </div>

      {subTab === 'legal' && (
        <LegalUpdateSubTab onOpenFacility={onOpenFacility} showToast={showToast} />
      )}

      {subTab === 'logs' && (
        <div className="space-y-3">
          <div className="bg-white rounded-xl border border-forest-200 p-3 flex flex-wrap items-center gap-2 text-xs">
            <input
              value={logQuery}
              onChange={(e) => setLogQuery(e.target.value)}
              placeholder="Tìm nội dung thao tác, bảng dữ liệu..."
              className="h-9 rounded-lg border border-slate-300 px-3 flex-1 min-w-[200px]"
            />
            <select
              value={logActionFilter}
              onChange={(e) => setLogActionFilter(e.target.value)}
              className="h-9 rounded-lg border border-slate-300 px-2.5 bg-white"
            >
              <option value="">Tất cả loại thao tác</option>
              {distinctActions.map((a) => (
                <option key={a} value={a}>{a}</option>
              ))}
            </select>
            <span className="text-slate-500">Từ:</span>
            <div className="w-36">
              <DateInputVN value={logFromDate} onChange={setLogFromDate} />
            </div>
            <span className="text-slate-500">Đến:</span>
            <div className="w-36">
              <DateInputVN value={logToDate} onChange={setLogToDate} />
            </div>
            {(logQuery || logActionFilter || logFromDate || logToDate) && (
              <button
                onClick={() => {
                  setLogQuery('');
                  setLogActionFilter('');
                  setLogFromDate('');
                  setLogToDate('');
                }}
                className="text-forest-700 hover:underline font-medium"
              >
                Xóa lọc
              </button>
            )}
          </div>

          <div className="bg-white rounded-xl border border-forest-200 overflow-hidden">
            <div className="overflow-x-auto scroll-thin">
              <table className="min-w-full text-sm">
                <thead>
                  <tr className="bg-forest-100 border-b border-forest-200 text-forest-900">
                    <th className="px-3 py-2 text-left font-semibold">Thời gian</th>
                    <th className="px-3 py-2 text-left font-semibold">Loại thao tác</th>
                    <th className="px-3 py-2 text-left font-semibold">Bảng dữ liệu</th>
                    <th className="px-3 py-2 text-left font-semibold">Nội dung chi tiết</th>
                    <th className="px-3 py-2 text-left font-semibold">Thiết bị</th>
                  </tr>
                </thead>
                <tbody>
                  {filteredLogs.map((l) => (
                    <tr key={l.id} className="border-b border-forest-100 hover:bg-forest-50/40 text-xs">
                      <td className="px-3 py-2 whitespace-nowrap font-mono text-slate-600">
                        {formatDateTimeVN(l.created_at)}
                      </td>
                      <td className="px-3 py-2">
                        <span className="px-2 py-0.5 rounded bg-forest-100 text-forest-800 font-mono font-semibold text-[11px]">
                          {l.action}
                        </span>
                      </td>
                      <td className="px-3 py-2 font-mono text-slate-600">{l.entity_table}</td>
                      <td className="px-3 py-2 text-slate-800">{l.summary}</td>
                      <td className="px-3 py-2 text-slate-500 whitespace-nowrap">{l.actor_device}</td>
                    </tr>
                  ))}
                  {filteredLogs.length === 0 && (
                    <tr>
                      <td colSpan={5} className="p-8 text-center text-slate-500">Chưa có bản ghi nhật ký thao tác phù hợp.</td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {subTab === 'warnings' ? (
        <>
          <div className="grid sm:grid-cols-3 gap-3">
            <button
              onClick={() => setSevFilter(sevFilter === 'critical' ? '' : 'critical')}
              className={`rounded-xl border p-4 text-left transition ${
                sevFilter === 'critical' ? 'bg-red-50 border-red-400' : 'bg-white border-forest-200'
              }`}
            >
              <div className="flex items-center justify-between text-xs font-semibold text-red-700">
                <span>MỨC 1 · NGHIÊM TRỌNG</span>
                <ShieldAlert className="w-4 h-4" />
              </div>
              <div className="text-2xl font-bold text-red-800 mt-1">{counts.critical}</div>
              <div className="text-xs text-slate-500 mt-0.5">Không cho phép bỏ qua; bắt buộc xử lý</div>
            </button>

            <button
              onClick={() => setSevFilter(sevFilter === 'warning' ? '' : 'warning')}
              className={`rounded-xl border p-4 text-left transition ${
                sevFilter === 'warning' ? 'bg-amber-50 border-amber-400' : 'bg-white border-forest-200'
              }`}
            >
              <div className="flex items-center justify-between text-xs font-semibold text-amber-700">
                <span>MỨC 2 · CẢNH BÁO</span>
                <AlertTriangle className="w-4 h-4" />
              </div>
              <div className="text-2xl font-bold text-amber-800 mt-1">{counts.warning}</div>
              <div className="text-xs text-slate-500 mt-0.5">Thiếu GPS, trùng tên, thiếu chứng từ...</div>
            </button>

            <button
              onClick={() => setSevFilter(sevFilter === 'suggestion' ? '' : 'suggestion')}
              className={`rounded-xl border p-4 text-left transition ${
                sevFilter === 'suggestion' ? 'bg-blue-50 border-blue-400' : 'bg-white border-forest-200'
              }`}
            >
              <div className="flex items-center justify-between text-xs font-semibold text-blue-700">
                <span>MỨC 3 · GỢI Ý CẢI THIỆN</span>
                <Info className="w-4 h-4" />
              </div>
              <div className="text-2xl font-bold text-blue-800 mt-1">{counts.suggestion}</div>
              <div className="text-xs text-slate-500 mt-0.5">Chuẩn hóa ghi chú, bổ sung alias...</div>
            </button>
          </div>

          <div className="bg-white rounded-xl border border-forest-200 overflow-hidden">
            <div className="px-4 py-2.5 bg-forest-100 border-b border-forest-200 flex flex-wrap items-center justify-between gap-2">
              <span className="font-semibold text-forest-900 text-sm">
                Danh sách phát hiện ({filteredWarnings.length})
              </span>
              <select
                value={statusFilter}
                onChange={(e) => setStatusFilter(e.target.value)}
                className="h-8 rounded border border-forest-300 bg-white px-2 text-xs"
              >
                <option value="open">Đang mở ({counts.critical + counts.warning + counts.suggestion})</option>
                <option value="ignored">Đã bỏ qua ({counts.ignored})</option>
                <option value="resolved">Đã khắc phục ({counts.resolved})</option>
                <option value="">Tất cả lịch sử</option>
              </select>
            </div>

            <div className="divide-y divide-forest-100">
              {filteredWarnings.map((w) => {
                const badgeCls =
                  w.severity === 'critical'
                    ? 'bg-red-100 text-red-800 border-red-200'
                    : w.severity === 'warning'
                      ? 'bg-amber-100 text-amber-800 border-amber-200'
                      : 'bg-blue-100 text-blue-800 border-blue-200';
                const sevText =
                  w.severity === 'critical' ? 'Nghiêm trọng' : w.severity === 'warning' ? 'Cảnh báo' : 'Gợi ý';

                return (
                  <div key={w.id} className="p-3.5 flex flex-col md:flex-row md:items-center justify-between gap-3 hover:bg-forest-50/40">
                    <div className="space-y-1">
                      <div className="flex flex-wrap items-center gap-2">
                        <span className={`px-2 py-0.5 rounded-full text-xs font-semibold border ${badgeCls}`}>
                          {sevText}
                        </span>
                        <span className="text-xs font-mono text-slate-500">[{w.rule_code}]</span>
                        <span className="font-semibold text-sm text-forest-900">{w.entity_label}</span>
                      </div>
                      <p className="text-sm text-slate-800">{w.message}</p>
                      <p className="text-xs text-slate-500">Đề xuất: {w.suggestion}</p>
                      {w.ignore_reason && (
                        <p className="text-xs text-amber-700 italic">Lý do bỏ qua: {w.ignore_reason}</p>
                      )}
                    </div>

                    <div className="flex flex-wrap items-center gap-2 shrink-0">
                      {w.entity_table === 'facilities' ? (
                        <>
                          {(w.rule_code === 'FAC_07' || w.rule_code === 'FAC_01') && (
                            <button
                              type="button"
                              onClick={async () => {
                                const allActiveFacs = await db.facilities.filter((f) => !f.is_deleted).toArray();
                                const targetFac = allActiveFacs.find((f) => f.id === w.entity_id);
                                if (!targetFac) return;
                                const hits = findDuplicateFacilities(
                                  targetFac,
                                  allActiveFacs.filter((f) => f.id !== targetFac.id)
                                );
                                if (hits.length === 0) {
                                  await runDataAudit();
                                  showToast('Không còn cơ sở trùng nào khác — đã làm mới danh sách cảnh báo!');
                                  return;
                                }
                                const keepFac = hits[0].existing;
                                const [allFs, allInvs, allSp] = await Promise.all([
                                  db.facility_species.filter((x) => !x.is_deleted).toArray(),
                                  db.inventory.filter((x) => !x.is_deleted).toArray(),
                                  db.species.filter((x) => !x.is_deleted).toArray()
                                ]);
                                const spById = new Map(allSp.map((s) => [s.id, s]));
                                const fmtAddr = (f: typeof targetFac) =>
                                  [f.address_full, f.village, f.commune, f.province].filter(Boolean).join(', ') || 'Chưa có địa chỉ';
                                const fmtSp = (fid: string) => {
                                  const sids = new Set<string>();
                                  allFs.filter((x) => x.facility_id === fid).forEach((x) => sids.add(x.species_id));
                                  allInvs.filter((x) => x.facility_id === fid).forEach((x) => sids.add(x.species_id));
                                  if (sids.size === 0) return 'Chưa có loài';
                                  return [...sids]
                                    .slice(0, 5)
                                    .map((sid) => {
                                      const sp = spById.get(sid);
                                      const qty = allInvs
                                        .filter((x) => x.facility_id === fid && x.species_id === sid)
                                        .reduce((sum, x) => sum + (x.total || 0), 0);
                                      return `${sp?.vietnamese_name || sp?.scientific_name || sid} (${qty})`;
                                    })
                                    .join(', ');
                                };
                                const ok = await confirm({
                                  title: 'Xác nhận gộp cơ sở nuôi trùng',
                                  message: `Gộp cơ sở "${targetFac.facility_name}" vào cơ sở "${keepFac.facility_name}"?`,
                                  detail:
                                    `• Cơ sở bị gộp (sẽ xóa mềm): ${targetFac.facility_name}\n  Địa chỉ: ${fmtAddr(targetFac)}\n  Loài nuôi: ${fmtSp(targetFac.id)}\n• Cơ sở giữ lại: ${keepFac.facility_name}\n  Địa chỉ: ${fmtAddr(keepFac)}\n  Loài nuôi: ${fmtSp(keepFac.id)}\n\nToàn bộ loài nuôi, tồn kho 5 nhóm, giao dịch biến động, vi phạm và giấy tờ sẽ được chuyển an toàn sang cơ sở giữ lại.`,
                                  tone: 'warning',
                                  confirmLabel: 'Xác nhận gộp'
                                });
                                if (!ok) return;
                                const res = await mergeDuplicateFacilities(keepFac.id, targetFac.id);
                                showToast(`Đã gộp "${res.dropName}" vào "${res.keepName}" thành công!`);
                              }}
                              className="h-8 px-3 rounded-lg bg-amber-600 hover:bg-amber-700 text-white text-xs font-semibold flex items-center gap-1"
                            >
                              <GitMerge className="w-3.5 h-3.5" /> Gộp cơ sở trùng
                            </button>
                          )}
                          <button
                            onClick={() => onOpenFacility(w.entity_id)}
                            className="h-8 px-3 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-xs font-medium flex items-center gap-1"
                          >
                            <ExternalLink className="w-3.5 h-3.5" /> Mở hồ sơ sửa
                          </button>
                        </>
                      ) : (
                        <button
                          onClick={() =>
                            onNavigate(
                              w.entity_table === 'species'
                                ? 'species'
                                : w.entity_table === 'transactions' || w.entity_table === 'inventory'
                                  ? 'inventory'
                                  : 'facilities'
                            )
                          }
                          className="h-8 px-3 rounded-lg border border-forest-300 text-forest-800 text-xs font-medium hover:bg-forest-50"
                        >
                          Mở phân hệ
                        </button>
                      )}

                      {w.status === 'open' && w.severity !== 'critical' && (
                        <>
                          <button
                            onClick={() =>
                              setConfirmSkipState({
                                itemLabel: `Cảnh báo rà soát [${w.rule_code}]: ${w.message}`,
                                warningDetail: 'Cảnh báo này sẽ chuyển sang trạng thái Đã bỏ qua và không còn nằm trong danh sách cần xử lý.',
                                onConfirm: () => handleIgnoreOne(w)
                              })
                            }
                            className="h-8 px-2.5 rounded-lg border border-slate-300 text-slate-700 text-xs hover:bg-slate-50 flex items-center gap-1"
                          >
                            <EyeOff className="w-3.5 h-3.5" /> Bỏ qua
                          </button>
                          <button
                            onClick={() =>
                              setConfirmSkipState({
                                itemLabel: `Toàn bộ nhóm cảnh báo [${w.rule_code}]`,
                                warningDetail: 'Tất cả cảnh báo đang mở thuộc nhóm này sẽ chuyển sang trạng thái Đã bỏ qua.',
                                onConfirm: () => handleIgnoreGroup(w.rule_code, w.severity)
                              })
                            }
                            className="h-8 px-2.5 rounded-lg border border-slate-200 text-slate-500 text-xs hover:bg-slate-50"
                          >
                            Bỏ qua nhóm
                          </button>
                        </>
                      )}
                    </div>
                  </div>
                );
              })}

              {filteredWarnings.length === 0 && (
                <div className="p-8 text-center text-sm text-slate-500">
                  Không có cảnh báo nào ở trạng thái đang chọn.
                </div>
              )}
            </div>
          </div>
        </>
      ) : subTab === 'registry' ? (
        /* 6-Entity Field Registry Manager (Single Source of Truth: Define Once -> Inherit Across Screens) */
        <div className="space-y-3">
          {testCoreStatus === 'testing' && (
            <div className="bg-amber-50 border-2 border-amber-300 rounded-xl px-4 py-2.5 text-xs text-amber-950 flex flex-wrap items-center justify-between gap-2">
              <span>
                <b>*Test:</b> Đang tách <b>Trường lõi</b> và <b>Trường mở rộng</b> theo đúng danh sách 65 mã chuẩn của{' '}
                <code>field_registry_default.json</code> (chưa ghi thay đổi vào IndexedDB). Kiểm tra danh sách xong hãy chọn:
              </span>
              <div className="flex items-center gap-2 shrink-0">
                <button
                  type="button"
                  onClick={async () => {
                    const ok = await confirm({
                      title: 'Chấp nhận chuẩn hóa Trường lõi / Mở rộng',
                      message:
                        'Áp dụng chính thức quy tắc phân loại Trường lõi (65 mã chuẩn) / Trường mở rộng và cập nhật cờ is_core/is_custom trong IndexedDB?',
                      tone: 'primary',
                      confirmLabel: 'Chấp nhận'
                    });
                    if (!ok) return;
                    const updated = await normalizeFieldRegistryCoreFlags();
                    localStorage.setItem(TEST_CORE_KEYS_STORAGE, 'accepted');
                    setTestCoreStatus('accepted');
                    showToast(`Đã chấp nhận áp dụng chính thức (chuẩn hóa cờ cho ${updated} trường)!`);
                  }}
                  className="h-8 px-3 rounded-lg bg-forest-600 hover:bg-forest-700 text-white font-semibold"
                >
                  Chấp nhận
                </button>
                <button
                  type="button"
                  onClick={() => {
                    localStorage.setItem(TEST_CORE_KEYS_STORAGE, 'rejected');
                    setTestCoreStatus('rejected');
                    showToast('Đã hủy bản *Test — quay về cách phân loại trước đó.');
                  }}
                  className="h-8 px-3 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-slate-700 font-semibold"
                >
                  Không
                </button>
              </div>
            </div>
          )}
          <div className="bg-forest-50 border border-forest-200 rounded-xl px-4 py-2.5 text-xs text-forest-900 flex flex-wrap items-center justify-between gap-2">
            <span>
              <b>Mô hình Định nghĩa 1 nơi — Kế thừa đa màn hình:</b> Mỗi trường dữ liệu lõi chỉ định nghĩa gốc tại 1 thực thể chuẩn (ví dụ <i>Phân loại Việt Nam</i>, <i>Loài ưu tiên bảo vệ</i>, <i>Phân loại CITES</i> thuộc nhóm Loài/Phân loại) và được tự động kế thừa sang bảng Cơ sở nuôi, bộ lọc thẻ chip, Tổng quan và Báo cáo định kỳ.
            </span>
          </div>
          {/* 6 Entity Selector Pills */}
          <div className="bg-white rounded-xl border border-forest-200 p-3 flex flex-wrap items-center gap-2 justify-between">
            <div className="flex flex-wrap gap-1.5">
              {ENTITIES.map((ent) => {
                const entList = data.registry.filter((r) => (r.entity_type || 'facility') === ent.id);
                const coreCnt = entList.filter((r) => !isCustomField(r)).length;
                const customCnt = entList.length - coreCnt;
                const active = ent.id === selectedEntity;
                return (
                  <button
                    key={ent.id}
                    onClick={() => {
                      setSelectedEntity(ent.id);
                      setFieldScopeFilter('all');
                    }}
                    className={`h-9 px-3 rounded-lg text-xs font-medium border transition flex items-center gap-1.5 ${
                      active
                        ? 'bg-forest-600 text-white border-forest-600 shadow-sm'
                        : 'bg-forest-50/50 text-forest-800 border-forest-200 hover:bg-forest-100'
                    }`}
                  >
                    <span>{ent.label}</span>
                    <span
                      className={`px-1.5 py-0.5 rounded-full text-[10px] font-semibold ${
                        active ? 'bg-white/20 text-white' : 'bg-white text-forest-700'
                      }`}
                    >
                      {customCnt > 0 ? `${coreCnt} lõi + ${customCnt} mở rộng` : `${coreCnt} lõi · 0 mở rộng`}
                    </span>
                  </button>
                );
              })}
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <button
                onClick={handleScanDuplicateFields}
                className="h-9 px-3 rounded-lg border border-amber-300 bg-amber-50 hover:bg-amber-100 text-amber-900 text-xs font-semibold flex items-center gap-1.5"
              >
                <ShieldAlert className="w-4 h-4" /> Rà soát trường trùng lặp
              </button>
              <button
                onClick={() => setAddFieldOpen(true)}
                className="h-9 px-3 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-xs font-medium flex items-center gap-1.5"
              >
                <Plus className="w-4 h-4" /> Thêm trường mới
              </button>
              <button
                onClick={() => setMergeOpen(true)}
                className="h-9 px-3 rounded-lg border border-forest-300 bg-white hover:bg-forest-50 text-forest-800 text-xs font-medium flex items-center gap-1.5"
              >
                <GitMerge className="w-4 h-4" /> Gộp trường
              </button>
              <button
                onClick={handleResetEntityLabels}
                className="h-9 px-3 rounded-lg border border-amber-300 bg-amber-50 hover:bg-amber-100 text-amber-900 text-xs font-medium flex items-center gap-1.5"
                title="Chỉ khôi phục tên gốc và xóa legacy_names, giữ nguyên aliases người dùng tự khai báo"
              >
                <RotateCcw className="w-4 h-4" /> Về mặc định
              </button>
            </div>
          </div>

          <div className="bg-white rounded-xl border border-forest-200 overflow-hidden">
            <div className="px-4 py-2.5 bg-forest-100 border-b border-forest-200 flex flex-wrap items-center justify-between gap-2 text-xs text-forest-900">
              <div className="flex flex-wrap items-center gap-2">
                <span className="font-semibold text-sm">
                  Cấu trúc trường của thực thể: {ENTITIES.find((e) => e.id === selectedEntity)?.label} (
                  {entityCustomCount > 0
                    ? `${entityCoreCount} lõi + ${entityCustomCount} mở rộng`
                    : `${entityCoreCount} lõi · 0 mở rộng`}
                  )
                </span>
                <div className="inline-flex rounded-lg border border-forest-300 bg-white p-0.5">
                  <button
                    type="button"
                    onClick={() => setFieldScopeFilter('all')}
                    className={`h-7 px-2.5 rounded-md text-xs font-medium transition ${
                      fieldScopeFilter === 'all'
                        ? 'bg-forest-600 text-white'
                        : 'text-slate-700 hover:bg-forest-50'
                    }`}
                  >
                    Tất cả ({entityFields.length})
                  </button>
                  <button
                    type="button"
                    onClick={() => setFieldScopeFilter('core')}
                    className={`h-7 px-2.5 rounded-md text-xs font-medium transition ${
                      fieldScopeFilter === 'core'
                        ? 'bg-forest-600 text-white'
                        : 'text-slate-700 hover:bg-forest-50'
                    }`}
                  >
                    Trường lõi ({entityCoreCount})
                  </button>
                  <button
                    type="button"
                    onClick={() => setFieldScopeFilter('custom')}
                    className={`h-7 px-2.5 rounded-md text-xs font-medium transition ${
                      fieldScopeFilter === 'custom'
                        ? 'bg-amber-600 text-white'
                        : entityCustomCount > 0
                          ? 'text-amber-900 bg-amber-50/70 hover:bg-amber-100'
                          : 'text-slate-500 hover:bg-slate-50'
                    }`}
                  >
                    Trường mở rộng ({entityCustomCount})
                  </button>
                </div>
              </div>
              <span className="flex items-center gap-1 text-amber-800">
                <Lock className="w-3.5 h-3.5" /> Trường lõi được bảo vệ không cho xóa
              </span>
            </div>
            <div className="overflow-x-auto scroll-thin">
              <table className="min-w-full text-sm">
                <thead>
                  <tr className="bg-forest-50 border-b border-forest-200 text-forest-900">
                    <th className="px-3 py-2 text-center font-semibold">TT</th>
                    <th className="px-3 py-2 text-left font-semibold">Mã trường (Key)</th>
                    <th className="px-3 py-2 text-left font-semibold">Tầng nhóm 1 / 2</th>
                    <th className="px-3 py-2 text-left font-semibold">Tên hiển thị &amp; Tên cũ</th>
                    <th className="px-3 py-2 text-center font-semibold">Kiểu dữ liệu</th>
                    <th className="px-3 py-2 text-left font-semibold">Danh sách chọn / Aliases Excel</th>
                    <th className="px-3 py-2 text-center font-semibold">Khóa</th>
                    <th className="px-3 py-2 text-center font-semibold">Sửa</th>
                  </tr>
                </thead>
                <tbody>
                  {displayedEntityFields.map((f, idx) => {
                    const custom = isCustomField(f);
                    const sourceLabel =
                      f.source === 'excel_import' ? 'Mở rộng · Từ Excel' : 'Mở rộng · Thủ công';
                    return (
                    <tr key={f.id} className="border-b border-forest-100 hover:bg-forest-50/40">
                      <td className="px-3 py-2 text-center text-xs text-slate-500">{idx + 1}</td>
                      <td className="px-3 py-2 font-mono text-xs text-forest-800">
                        <span>{f.key}</span>
                        {custom ? (
                          <span className="ml-1.5 text-[10px] px-1.5 py-0.5 rounded bg-amber-100 border border-amber-300 text-amber-900 font-sans font-semibold">
                            {sourceLabel}
                          </span>
                        ) : (
                          <span className="ml-1.5 text-[10px] px-1.5 py-0.5 rounded bg-slate-100 border border-slate-200 text-slate-600 font-sans">
                            Trường lõi
                          </span>
                        )}
                        {isUnifiedVnClassificationField(f) && (
                          <span
                            title="Đồng bộ 3 chiều: Phân loại Việt Nam (Cơ sở nuôi) ↔ Phân loại pháp lý Việt Nam (Danh mục loài) ↔ Nhóm pháp lý VN (Phân loại Việt Nam)"
                            className="ml-1.5 text-[10px] px-1.5 py-0.5 rounded bg-blue-100 text-blue-800 font-sans font-semibold"
                          >
                            Đồng bộ 3 thực thể
                          </span>
                        )}
                      </td>
                      <td className="px-3 py-2 text-xs text-slate-600">
                        {[f.group_l1, f.group_l2].filter(Boolean).join(' › ') || '—'}
                      </td>
                      <td className="px-3 py-2">
                        <div className="font-medium text-forest-900">{f.label}</div>
                        {f.legacy_names?.length > 0 && (
                          <div className="text-[11px] text-slate-400">Tên cũ: {f.legacy_names.join(', ')}</div>
                        )}
                      </td>
                      <td className="px-3 py-2 text-center">
                        <span className="px-2 py-0.5 rounded bg-slate-100 text-slate-700 text-xs font-mono">
                          {f.data_type}
                        </span>
                      </td>
                      <td className="px-3 py-2 text-xs max-w-xs">
                        {f.options?.length > 0 && (
                          <div className="truncate">
                            Chọn: <span className="text-forest-800 font-medium">{f.options.join(' | ')}</span>
                          </div>
                        )}
                        {f.aliases?.length > 0 && (
                          <div className="text-slate-500 truncate">Alias: {f.aliases.join(', ')}</div>
                        )}
                      </td>
                      <td className="px-3 py-2 text-center">
                        {f.is_system_locked && (
                          <span className="inline-flex items-center gap-1 text-xs text-amber-700 bg-amber-50 px-2 py-0.5 rounded-full">
                            <Lock className="w-3 h-3" /> Khóa
                          </span>
                        )}
                      </td>
                      <td className="px-3 py-2 text-center">
                        <div className="inline-flex items-center gap-1">
                          <button
                            onClick={() => openEditFieldModal(f)}
                            className="w-8 h-8 inline-grid place-items-center rounded hover:bg-forest-100 text-forest-700"
                            title="Chỉnh sửa trường"
                          >
                            <Pencil className="w-4 h-4" />
                          </button>
                          {custom && !f.is_system_locked && (
                            <button
                              onClick={() => handleDeleteCoreField(f)}
                              className="w-8 h-8 inline-grid place-items-center rounded hover:bg-red-50 text-red-600"
                              title="Xóa trường mở rộng (chỉ khi đã xóa sạch dữ liệu liên quan)"
                            >
                              <Trash2 className="w-4 h-4" />
                            </button>
                          )}
                        </div>
                      </td>
                    </tr>
                    );
                  })}
                  {displayedEntityFields.length === 0 && (
                    <tr>
                      <td colSpan={8} className="p-6 text-center text-xs text-slate-500">
                        Không có trường nào trong nhóm lọc này.
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      ) : null}

      {/* Edit Field Modal */}
      {editingField && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center overflow-y-auto">
          <form
            onSubmit={handleSaveField}
            className="w-full max-w-lg bg-white rounded-xl shadow-xl border border-forest-200 overflow-hidden"
          >
            <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
              <h3 className="font-semibold text-forest-900">Cấu hình trường: {editingField.key}</h3>
              <button type="button" onClick={() => setEditingField(null)}>
                <X className="w-5 h-5 text-slate-500" />
              </button>
            </div>
            <div className="p-4 space-y-3 text-sm max-h-[75vh] overflow-y-auto">
              <div>
                <label className="block font-medium text-slate-700 mb-1">
                  Tên hiển thị (Khi đổi tên, tên cũ tự động lưu vào <code>legacy_names</code>)
                </label>
                <input
                  required
                  value={fieldForm.label}
                  onChange={(e) => setFieldForm({ ...fieldForm, label: e.target.value })}
                  className="w-full h-10 rounded-lg border border-slate-300 px-3"
                />
              </div>
              <div className="grid grid-cols-2 gap-2">
                <div>
                  <label className="block font-medium text-slate-700 mb-1">Nhóm tầng 1 (Header Excel)</label>
                  <input
                    value={fieldForm.group_l1}
                    onChange={(e) => setFieldForm({ ...fieldForm, group_l1: e.target.value })}
                    className="w-full h-9 rounded-lg border border-slate-300 px-3"
                  />
                </div>
                <div>
                  <label className="block font-medium text-slate-700 mb-1">Nhóm tầng 2 (Header Excel)</label>
                  <input
                    value={fieldForm.group_l2}
                    onChange={(e) => setFieldForm({ ...fieldForm, group_l2: e.target.value })}
                    className="w-full h-9 rounded-lg border border-slate-300 px-3"
                  />
                </div>
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Kiểu dữ liệu</label>
                <select
                  value={fieldForm.data_type}
                  onChange={(e) => setFieldForm({ ...fieldForm, data_type: e.target.value })}
                  className="w-full h-10 rounded-lg border border-slate-300 px-3"
                >
                  {DATA_TYPES.map((dt) => (
                    <option key={dt.value} value={dt.value}>
                      {dt.label}
                    </option>
                  ))}
                </select>
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">
                  Tên cột thay thế khi nhập Excel (Aliases, phân cách dấu phẩy)
                </label>
                <input
                  value={fieldForm.aliases}
                  onChange={(e) => setFieldForm({ ...fieldForm, aliases: e.target.value })}
                  placeholder="VD: Tên chủ trại, Cơ sở nuôi..."
                  className="w-full h-10 rounded-lg border border-slate-300 px-3"
                />
              </div>

              {/* Interactive Options Editor (Locked for 4 system-locked fields) */}
              <div className="space-y-2 pt-1">
                <div className="flex items-center justify-between">
                  <label className="font-medium text-slate-700">Danh sách giá trị lựa chọn (Options)</label>
                  {editingField.is_system_locked && (
                    <span className="text-xs text-amber-700 font-semibold flex items-center gap-1">
                      <Lock className="w-3.5 h-3.5" /> Khóa chỉ xem (Quy tắc PRD)
                    </span>
                  )}
                </div>
                <div className="space-y-1.5">
                  {fieldForm.options.map((opt, idx) => (
                    <div key={idx} className="flex items-center gap-1.5">
                      <input
                        value={opt}
                        disabled={editingField.is_system_locked}
                        onChange={(e) => {
                          const next = [...fieldForm.options];
                          next[idx] = e.target.value;
                          setFieldForm({ ...fieldForm, options: next });
                        }}
                        className="flex-1 h-9 rounded border border-slate-300 px-2.5 text-xs disabled:bg-slate-100 disabled:text-slate-500"
                      />
                      {!editingField.is_system_locked && (
                        <button
                          type="button"
                          onClick={async () => {
                            if (!(await confirm(`Xác nhận xóa giá trị lựa chọn "${opt}"?`))) return;
                            setFieldForm({
                              ...fieldForm,
                              options: fieldForm.options.filter((_, i) => i !== idx)
                            });
                          }}
                          className="w-9 h-9 grid place-items-center rounded border border-red-200 text-red-600 hover:bg-red-50"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      )}
                    </div>
                  ))}
                  {!editingField.is_system_locked && (
                    <div className="flex gap-1.5 pt-1">
                      <input
                        value={fieldForm.newOption}
                        onChange={(e) => setFieldForm({ ...fieldForm, newOption: e.target.value })}
                        placeholder="Thêm giá trị lựa chọn mới..."
                        className="flex-1 h-9 rounded border border-slate-300 px-2.5 text-xs"
                      />
                      <button
                        type="button"
                        onClick={() => {
                          if (!fieldForm.newOption.trim()) return;
                          setFieldForm({
                            ...fieldForm,
                            options: [...fieldForm.options, fieldForm.newOption.trim()],
                            newOption: ''
                          });
                        }}
                        className="h-9 px-3 rounded bg-forest-100 text-forest-800 text-xs font-medium hover:bg-forest-200"
                      >
                        + Thêm
                      </button>
                    </div>
                  )}
                </div>
              </div>
            </div>
            <div className="p-3 bg-forest-50 border-t border-forest-200 flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setEditingField(null)}
                className="h-9 px-4 rounded-lg border border-slate-300 bg-white text-sm"
              >
                Hủy
              </button>
              <button type="submit" className="h-9 px-4 rounded-lg bg-forest-600 text-white text-sm font-medium">
                Lưu cấu hình
              </button>
            </div>
          </form>
        </div>
      )}

      {/* Add New Field Modal */}
      {addFieldOpen && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center">
          <form
            onSubmit={handleAddNewField}
            className="w-full max-w-md bg-white rounded-xl shadow-xl border border-forest-200 overflow-hidden"
          >
            <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
              <h3 className="font-semibold text-forest-900">
                Thêm trường mới cho: {ENTITIES.find((e) => e.id === selectedEntity)?.label}
              </h3>
              <button type="button" onClick={() => setAddFieldOpen(false)}>
                <X className="w-5 h-5 text-slate-500" />
              </button>
            </div>
            <div className="p-4 space-y-3 text-sm">
              <div>
                <label className="block font-medium text-slate-700 mb-1">Tên hiển thị trường *</label>
                <input
                  required
                  value={newFieldForm.label}
                  onChange={(e) => setNewFieldForm({ ...newFieldForm, label: e.target.value })}
                  placeholder="VD: Diện tích chuồng trại (m2)"
                  className="w-full h-10 rounded-lg border border-slate-300 px-3"
                />
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Mã kỹ thuật (bỏ trống sẽ tự sinh)</label>
                <input
                  value={newFieldForm.key}
                  onChange={(e) => setNewFieldForm({ ...newFieldForm, key: e.target.value })}
                  placeholder={newFieldForm.label ? slugKey(newFieldForm.label) : 'dien_tich_chuong'}
                  className="w-full h-10 rounded-lg border border-slate-300 px-3 font-mono text-xs"
                />
              </div>
              <div className="grid grid-cols-2 gap-2">
                <div>
                  <label className="block font-medium text-slate-700 mb-1">Nhóm tầng 1</label>
                  <input
                    value={newFieldForm.group_l1}
                    onChange={(e) => setNewFieldForm({ ...newFieldForm, group_l1: e.target.value })}
                    className="w-full h-9 rounded-lg border border-slate-300 px-3"
                  />
                </div>
                <div>
                  <label className="block font-medium text-slate-700 mb-1">Kiểu dữ liệu</label>
                  <select
                    value={newFieldForm.data_type}
                    onChange={(e) => setNewFieldForm({ ...newFieldForm, data_type: e.target.value })}
                    className="w-full h-9 rounded-lg border border-slate-300 px-2"
                  >
                    {DATA_TYPES.map((dt) => (
                      <option key={dt.value} value={dt.value}>
                        {dt.label}
                      </option>
                    ))}
                  </select>
                </div>
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Danh sách chọn (nếu là select, cách bằng dấu phẩy)</label>
                <input
                  value={newFieldForm.options}
                  onChange={(e) => setNewFieldForm({ ...newFieldForm, options: e.target.value })}
                  className="w-full h-9 rounded-lg border border-slate-300 px-3"
                />
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Tên cột thay thế (Aliases Excel)</label>
                <input
                  value={newFieldForm.aliases}
                  onChange={(e) => setNewFieldForm({ ...newFieldForm, aliases: e.target.value })}
                  className="w-full h-9 rounded-lg border border-slate-300 px-3"
                />
              </div>
            </div>
            <div className="p-3 bg-forest-50 border-t border-forest-200 flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setAddFieldOpen(false)}
                className="h-9 px-4 rounded-lg border border-slate-300 bg-white text-sm"
              >
                Hủy
              </button>
              <button type="submit" className="h-9 px-4 rounded-lg bg-forest-600 text-white text-sm font-medium">
                Thêm trường
              </button>
            </div>
          </form>
        </div>
      )}

      {/* Duplicate Core Fields Review Modal */}
      {dupModal && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center overflow-y-auto">
          <div className="w-full max-w-3xl bg-white rounded-xl shadow-2xl border border-forest-200 overflow-hidden">
            <div className="px-4 py-3 bg-amber-50 border-b border-amber-200 flex items-center justify-between">
              <div>
                <h3 className="font-semibold text-amber-950 text-sm">
                  Rà soát các trường dữ liệu lõi trùng lặp / chồng lấn ({dupModal.length} cặp)
                </h3>
                <p className="text-xs text-amber-900">
                  Xem chi tiết từng cặp trường (gồm cả phân tầng Loài nuôi vs Tên loài) để quyết định Gộp (cập nhật dữ liệu &amp; tầng nhóm) hoặc Giữ nguyên.
                </p>
              </div>
              <button onClick={() => setDupModal(null)}><X className="w-5 h-5 text-amber-800" /></button>
            </div>
            <div className="p-4 space-y-3 max-h-[70vh] overflow-y-auto text-xs">
              {dupModal.length === 0 ? (
                <div className="p-6 text-center text-forest-700 font-medium">
                  Không còn cặp trường dữ liệu trùng lặp nào cần xử lý!
                </div>
              ) : (
                dupModal.map((pair) => (
                  <div key={pair.id} className="p-3 rounded-xl border border-forest-200 bg-forest-50/40 space-y-2.5">
                    <div className="font-semibold text-amber-900">{pair.reason}</div>
                    <div className="grid sm:grid-cols-2 gap-2">
                      {[pair.fieldA, pair.fieldB].map((f) => {
                        const selected = pair.keepId === f.id;
                        return (
                          <label
                            key={f.id}
                            className={`p-2.5 rounded-lg border cursor-pointer space-y-1 ${
                              selected ? 'bg-white border-forest-500 ring-1 ring-forest-400' : 'bg-white/70 border-slate-200'
                            }`}
                          >
                            <div className="flex items-center gap-1.5 font-semibold text-forest-900">
                              <input
                                type="radio"
                                name={`keep-${pair.id}`}
                                checked={selected}
                                onChange={() =>
                                  setDupModal((prev) =>
                                    prev
                                      ? prev.map((p) =>
                                          p.id === pair.id
                                            ? {
                                                ...p,
                                                keepId: f.id,
                                                targetGroupL1: f.group_l1 || '',
                                                targetGroupL2: f.group_l2 || ''
                                              }
                                            : p
                                        )
                                      : null
                                  )
                                }
                                className="accent-[#2f7a47]"
                              />
                              Giữ trường này: {f.label}
                            </div>
                            <div className="text-[11px] text-slate-600">
                              Thực thể: <b>{ENTITIES.find((e) => e.id === (f.entity_type || 'facility'))?.label}</b> · Mã: <code>{f.key}</code>
                            </div>
                            <div className="text-[11px] text-slate-600">
                              Phân tầng trên: <b>{[f.group_l1, f.group_l2].filter(Boolean).join(' › ') || '(Không phân tầng)'}</b> · Kiểu: <code>{f.data_type}</code>
                            </div>
                          </label>
                        );
                      })}
                    </div>
                    <div className="grid sm:grid-cols-2 gap-2">
                      <div>
                        <label className="block text-[11px] text-slate-600 mb-0.5">Tầng nhóm 1 sau khi gộp</label>
                        <input
                          value={pair.targetGroupL1}
                          onChange={(e) =>
                            setDupModal((prev) =>
                              prev ? prev.map((p) => (p.id === pair.id ? { ...p, targetGroupL1: e.target.value } : p)) : null
                            )
                          }
                          placeholder="VD: Tên loài / Loài nuôi"
                          className="w-full h-8 rounded border border-slate-300 bg-white px-2"
                        />
                      </div>
                      <div>
                        <label className="block text-[11px] text-slate-600 mb-0.5">Tầng nhóm 2 sau khi gộp (nếu có)</label>
                        <input
                          value={pair.targetGroupL2}
                          onChange={(e) =>
                            setDupModal((prev) =>
                              prev ? prev.map((p) => (p.id === pair.id ? { ...p, targetGroupL2: e.target.value } : p)) : null
                            )
                          }
                          placeholder="Để trống nếu không có"
                          className="w-full h-8 rounded border border-slate-300 bg-white px-2"
                        />
                      </div>
                    </div>
                    <div className="flex flex-wrap justify-end gap-2">
                      <button
                        type="button"
                        onClick={() => setDupModal((prev) => (prev ? prev.filter((p) => p.id !== pair.id) : null))}
                        className="h-8 px-3 rounded border border-slate-300 bg-white text-slate-700 font-medium"
                      >
                        Giữ nguyên cả 2
                      </button>
                      <button
                        type="button"
                        onClick={() => handleMergeDuplicatePair(pair, true)}
                        className="h-8 px-3 rounded border border-amber-400 bg-amber-50 hover:bg-amber-100 text-amber-950 font-semibold"
                        title="Chụp snapshot tạm để bạn kiểm tra thực tế trên bảng/bộ lọc, có thể Phục hồi 100% về như cũ"
                      >
                        Thử gộp (Test Merge)
                      </button>
                      <button
                        type="button"
                        onClick={() => handleMergeDuplicatePair(pair, false)}
                        className="h-8 px-3 rounded bg-forest-600 hover:bg-forest-700 text-white font-medium"
                      >
                        Gộp ngay
                      </button>
                    </div>
                  </div>
                ))
              )}
            </div>
            <div className="p-3 bg-forest-50 border-t border-forest-200 flex justify-end">
              <button onClick={() => setDupModal(null)} className="h-9 px-4 rounded-lg bg-forest-600 text-white text-xs font-medium">
                Đóng
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Merge Fields Modal */}
      {mergeOpen && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center">
          <form
            onSubmit={handleMergeFields}
            className="w-full max-w-md bg-white rounded-xl shadow-xl border border-forest-200 overflow-hidden"
          >
            <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
              <h3 className="font-semibold text-forest-900 flex items-center gap-1.5">
                <GitMerge className="w-4 h-4" /> Gộp trường trùng lặp ({ENTITIES.find((e) => e.id === selectedEntity)?.label})
              </h3>
              <button type="button" onClick={() => setMergeOpen(false)}>
                <X className="w-5 h-5 text-slate-500" />
              </button>
            </div>
            <div className="p-4 space-y-3 text-sm">
              <p className="text-xs text-slate-600">
                Chuyển toàn bộ dữ liệu từ <b>Trường nguồn</b> sang <b>Trường đích</b>, tự động thêm tên trường nguồn vào danh sách <code>aliases</code> của trường đích và xóa mềm trường nguồn.
              </p>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Trường nguồn (sẽ chuyển dữ liệu đi & đóng)</label>
                <select
                  required
                  value={mergeSourceId}
                  onChange={(e) => setMergeSourceId(e.target.value)}
                  className="w-full h-10 rounded-lg border border-slate-300 px-3"
                >
                  <option value="">-- Chọn trường nguồn --</option>
                  {entityFields
                    .filter((f) => !f.is_system_locked)
                    .map((f) => (
                      <option key={f.id} value={f.id}>
                        {f.label} ({f.key}) {f.is_custom ? '[Mở rộng]' : ''}
                      </option>
                    ))}
                </select>
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Trường đích (nhận dữ liệu)</label>
                <select
                  required
                  value={mergeTargetId}
                  onChange={(e) => setMergeTargetId(e.target.value)}
                  className="w-full h-10 rounded-lg border border-slate-300 px-3"
                >
                  <option value="">-- Chọn trường đích --</option>
                  {entityFields
                    .filter((f) => f.id !== mergeSourceId)
                    .map((f) => (
                      <option key={f.id} value={f.id}>
                        {f.label} ({f.key})
                      </option>
                    ))}
                </select>
              </div>
              <label className="flex items-center gap-2 text-xs text-slate-700 pt-1">
                <input
                  type="checkbox"
                  checked={mergeOverwrite}
                  onChange={(e) => setMergeOverwrite(e.target.checked)}
                  className="accent-[#2f7a47] w-4 h-4"
                />
                Ghi đè kể cả khi trường đích đã có dữ liệu (mặc định chỉ điền khi trường đích đang trống)
              </label>
            </div>
            <div className="p-3 bg-forest-50 border-t border-forest-200 flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setMergeOpen(false)}
                className="h-9 px-4 rounded-lg border border-slate-300 bg-white text-sm"
              >
                Hủy
              </button>
              <button type="submit" className="h-9 px-4 rounded-lg bg-forest-600 text-white text-sm font-medium">
                Thực hiện gộp trường
              </button>
            </div>
          </form>
        </div>
      )}
      <ConfirmSkipModal state={confirmSkipState} onCancel={() => setConfirmSkipState(null)} />
    </div>
  );
};
