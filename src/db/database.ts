import Dexie, { type Table } from 'dexie';

export type SyncStatus = 'synced' | 'pending' | 'conflict';

export interface BaseEntity {
  id: string;
  created_at: string;
  updated_at: string;
  version: number;
  is_deleted: boolean;
  sync_status: SyncStatus;
}

export type FieldEntityType =
  | 'facility'
  | 'species'
  | 'management_unit'
  | 'document'
  | 'vn_classification'
  | 'cites_classification';

export interface DocAttachmentRef {
  file_name: string;
  drive_file_id?: string;
  drive_folder_id?: string;
  drive_folder_url?: string;
  drive_url: string;
  local_rel_path?: string;
  mime_type?: string;
  file_size?: number;
  modified_time?: string;
  thumbnail_data_url?: string; // <= 15KB ultra-light thumbnail
  preview_data_url?: string;   // legacy base64 (stripped from Drive JSON sync)
}

export interface BusinessRegHistoryItem {
  id: string;
  business_reg_number: string;
  business_reg_issue_date: string;
  issuer?: string;
  note?: string;
}

export interface Facility extends BaseEntity {
  facility_code: string;
  code_status: string;
  code_issue_date: string;
  code_revoke_date?: string;
  cites_code?: string;
  cites_code_status?: string;
  cites_code_issue_date?: string;
  cites_secretariat_code?: string;
  cites_secretariat_issue_date?: string;
  farming_forms?: string[]; // ['Nuôi sinh sản', 'Nuôi sinh trưởng', 'Trồng cấy nhân tạo', 'Cơ sở BTĐDSH']
  facility_name: string;
  activity_status: string;
  owner_name: string;
  owner_type: string;
  owner_phone: string;
  owner_cccd: string;
  owner_cccd_issue_date?: string;
  owner_cccd_place?: string;
  owner_province?: string;
  owner_commune?: string;
  owner_village?: string;
  owner_address_detail?: string;
  owner_address?: string;
  business_reg_number?: string;
  business_reg_issue_date?: string;
  business_reg_history?: BusinessRegHistoryItem[];
  owner_tax_code?: string;
  tax_code_issue_date?: string;
  owner_is_manager: boolean;
  manager_name: string;
  manager_phone?: string;
  manager_cccd?: string;
  manager_cccd_issue_date?: string;
  manager_cccd_place?: string;
  manager_province?: string;
  manager_commune?: string;
  manager_village?: string;
  manager_address_detail?: string;
  province?: string;
  commune?: string;
  village?: string;
  address_full: string;
  lat: number | null;
  lng: number | null;
  management_unit: string;
  violation_status: string;
  note: string;
  drive_folder_id?: string;
  drive_unit_folder_id?: string;
  drive_folder_url?: string;
  drive_folder_dirty?: boolean;
  local_folder_rel_path?: string;
  previous_local_folder_rel_path?: string;
  attachments?: Record<string, DocAttachmentRef>;
  /** Dữ liệu các trường phụ thêm từ Excel (tách bạch khỏi dữ liệu lõi) */
  extra_fields?: Record<string, any>;
  [extraKey: string]: any;
}

export interface FacilityOwnerHistory extends BaseEntity {
  facility_id: string;
  owner_name: string;
  owner_cccd?: string;
  owner_phone?: string;
  owner_address?: string;
  from_period: string; // yyyy, mm/yyyy, or dd/mm/yyyy
  to_period: string;   // yyyy, mm/yyyy, or dd/mm/yyyy
  note?: string;
}

export interface FacilityCodeHistory extends BaseEntity {
  facility_id: string;
  code_type: 'Mã số nuôi trồng' | 'Mã CITES BTĐDSH';
  code_number: string;
  event_type:
    | 'Cấp mới'
    | 'Cấp lại'
    | 'Tạm ngừng'
    | 'Thu hồi'
    | 'Thay thế'
    | 'Gia hạn'
    | 'Đã thay thế'
    | 'Đã thu hồi';
  event_date: string;
  document_ref?: string;
  note?: string;
}

export interface Species extends BaseEntity {
  species_code: string;
  vietnamese_name: string;
  scientific_name: string;
  other_names: string[];
  old_scientific_names?: string[];
  species_group?: string;
  vn_classification: string;
  vn_priority: boolean;
  cites_appendix: string;
  origin_type?: string;
  legal_source: string;
  cites_document_ref?: string;
  last_legal_doc_code?: string;
  has_import_exception?: boolean;
  import_exception_note?: string;
  taxon_rank?: 'species' | 'genus';
  excluded_taxa?: string[];
  genus_rule_label?: string;
  effective_date: string;
  status: string;
  notes?: string;
  audit_accepted?: boolean;
  audit_accepted_at?: string;
  [extraKey: string]: any;
}

export interface ClassificationRef extends BaseEntity {
  vietnamese_name: string;
  scientific_name: string;
  other_names: string[];
  old_scientific_names: string[];
  vn_group: string;
  vn_priority: boolean;
  cites_appendix: string;
  vn_document_ref: string;
  cites_document_ref?: string;
  has_import_exception?: boolean;
  import_exception_note?: string;
  taxon_rank?: 'species' | 'genus';
  excluded_taxa?: string[];
  genus_rule_label?: string;
  [extraKey: string]: any;
}

export interface FacilitySpecies extends BaseEntity {
  facility_id: string;
  species_id: string;
  purpose: string;
  farming_form?: string; // 'Nuôi sinh sản' | 'Nuôi sinh trưởng' | 'Trồng cấy nhân tạo' | 'Cơ sở BTĐDSH'
}

export interface Inventory extends BaseEntity {
  facility_species_id: string;
  facility_id: string;
  species_id: string;
  bm_duc: number;
  bm_cai: number;
  k_duc: number;
  k_cai: number;
  k_cxd: number;
  total: number;
}

export type InventoryGroupKey = 'bm_duc' | 'bm_cai' | 'k_duc' | 'k_cai' | 'k_cxd';

export interface TransactionGroupDeltas {
  bm_duc: number;
  bm_cai: number;
  k_duc: number;
  k_cai: number;
  k_cxd: number;
}

export interface TransactionRecord extends BaseEntity {
  tx_code: string;
  tx_date: string;
  facility_id: string;
  increase_facility_id?: string;
  decrease_facility_id?: string;
  target_facility_id?: string;
  species_id: string;
  tx_type: string;
  group_key: InventoryGroupKey;
  group_deltas?: TransactionGroupDeltas;
  quantity_change: number;
  related_party?: string;
  document_ref: string;
  attachment?: DocAttachmentRef;
  note: string;
  status?: 'confirmed' | 'cancelled';
}

export interface ViolationRecord extends BaseEntity {
  facility_id: string;
  decision_number: string;
  decision_date: string;
  violation_date?: string;
  authority: string;
  subject: string;
  act: string;
  legal_basis: string;
  fine_amount: number;
  status: string;
  document_id?: string;
  note: string;
}

export interface DocumentLink extends BaseEntity {
  facility_id: string;
  related_id?: string;
  doc_type: 'photo' | 'license' | 'violation' | 'transaction' | 'other';
  doc_category?: string; // CITES, Vận chuyển, Nguồn gốc, Giấy phép nuôi, Khác
  doc_number?: string;
  issue_date?: string;
  authority?: string;
  expiry_date?: string;
  species_id?: string;
  transaction_id?: string;
  captured_date?: string;
  title?: string;
  thumbnail_data_url?: string; // <= 15KB ultra-light thumbnail
  preview_data_url?: string;   // legacy base64 (stripped from Drive JSON sync)
  file_name: string;
  mime_type: string;
  file_size?: number;
  modified_time?: string;
  page_count?: number;
  drive_file_id: string;
  drive_folder_id?: string;
  drive_folder_url?: string;
  drive_url: string;
  local_rel_path?: string;
  drive_folder: 'FACILITIES' | 'DOCUMENTS' | 'PHOTOS' | 'BACKUPS';
  note?: string;
  [extraKey: string]: any;
}

export interface ReportTemplate extends BaseEntity {
  template_code: string;
  name: string;
  period_type: 'Tháng' | 'Quý' | '6 tháng' | 'Năm';
  selected_metrics: string[];
  mapped_columns?: Array<{ header: string; field_key: string; group_l1?: string | null; group_l2?: string | null }>;
  source_file_name?: string;
  layout_mode?: 'horizontal_hierarchy' | 'standard_table';
  header_notes?: string[];
  footer_notes?: string[];
  due_day_note: string;
  description: string;
}

export interface PeriodicReport extends BaseEntity {
  template_id: string;
  report_name: string;
  period_label: string;
  period_start: string;
  period_end: string;
  status: 'Nháp' | 'Đã tổng hợp' | 'Đã nộp';
  due_date: string;
  computed_values: Record<string, number>;
  override_values: Record<string, number>;
  note: string;
}

export interface FieldRegistryRecord extends BaseEntity {
  entity_type: FieldEntityType;
  key: string;
  label: string;
  default_label?: string;
  group_l1: string | null;
  group_l2: string | null;
  data_type: string;
  ref_entity?: FieldEntityType;
  required: boolean;
  options: string[];
  aliases: string[];
  legacy_names: string[];
  is_system_locked: boolean;
  is_custom?: boolean;
  /** true = trường lõi hệ thống; false = trường phụ thêm từ nhập Excel */
  is_core?: boolean;
  source?: 'core' | 'excel_import' | 'manual';
  is_violation?: boolean;
  order: number;
}

export interface AuditLogRecord extends BaseEntity {
  action: string;
  entity_table: string;
  entity_id: string;
  summary: string;
  actor_device: string;
  exported_to_excel?: boolean;
}

export type WarningSeverity = 'critical' | 'warning' | 'suggestion';

export interface DataWarningRecord extends BaseEntity {
  rule_code: string;
  category: 'facility' | 'species' | 'inventory' | 'violation' | 'sync';
  severity: WarningSeverity;
  entity_table: string;
  entity_id: string;
  entity_label: string;
  field_key?: string;
  message: string;
  suggestion: string;
  status: 'open' | 'ignored' | 'resolved';
  ignore_reason?: string;
}

export interface SyncMetadataRecord extends BaseEntity {
  key: string;
  drive_file_id: string;
  drive_folder_id: string;
  last_synced_at: string;
  last_modified_time: string;
  device_name: string;
  auto_sync: boolean;
  pending_conflicts_json?: string;
}

export interface LocationRecord extends BaseEntity {
  province: string;
  commune: string;
  village: string;
}

export interface ManagementUnitRecord extends BaseEntity {
  name: string;
  area: string;
  address?: string;
  phone: string;
  leader_name?: string;
  head_name?: string;        // Tên Hạt trưởng
  deputy_head_name?: string; // Tên Phó Hạt trưởng
  lat?: number | null;
  lng?: number | null;
  order?: number;
  [extraKey: string]: any;
}

export interface BreedingPurposeRecord extends BaseEntity {
  code: string;
  name: string;
  description?: string;
}

export interface AppSettingsRecord extends BaseEntity {
  key: string; // 'branding' | 'facility_template_meta' | 'facilities_col_templates'
  app_name: string;
  app_subtitle?: string;
  logo_base64?: string | null;
  is_customized?: boolean;
  extra_json?: string;
}

export interface ImportSnapshotRecord extends BaseEntity {
  file_name: string;
  imported_rows: number;
  snapshot_json: string;
}

export interface LegalUpdateItem {
  id: string;
  vietnamese_name: string;
  scientific_name: string;
  change_type: 'changed' | 'added' | 'removed';
  old_value: string;
  new_value: string;
  decision: 'pending' | 'approved' | 'skipped';
}

export interface LegalUpdateBatchRecord extends BaseEntity {
  document_name: string;
  scope: 'VN' | 'CITES';
  effective_date: string; // YYYY-MM-DD
  status: 'pending_effective' | 'ready_for_review' | 'completed';
  items: LegalUpdateItem[];
}

export type LegalDomain = 'VN_APPENDIX' | 'CITES_APPENDIX';
export type LegalRelationType = 'BASE' | 'REPLACES' | 'AMENDS';
export type LegalDocumentStatus = 'ACTIVE' | 'PENDING_EFFECTIVE' | 'READY_TO_APPLY' | 'APPLIED' | 'SUPERSEDED' | 'DISMISSED';

export interface LegalDocumentRecord extends BaseEntity {
  code: string; // e.g. '85/2025/TT-BNNMT', '66/2026/TT-BNNMT', 'CITES-CoP20'
  domain: LegalDomain;
  title: string;
  issued_date: string; // YYYY-MM-DD
  effective_date: string; // YYYY-MM-DD
  relation_type: LegalRelationType;
  target_doc_code?: string;
  status: LegalDocumentStatus;
  policy_changes?: string;
  source_url?: string;
  applied_at?: string;
}

export interface LegalUpdateProposalRecord extends BaseEntity {
  doc_code: string;
  domain: LegalDomain;
  title?: string;
  issued_date?: string;
  effective_date: string; // YYYY-MM-DD
  relation_type?: LegalRelationType;
  target_doc_code?: string;
  policy_changes?: string;
  genus_rules_json?: string; // Serialized VnAppendixRuleEntry[] (genus-rank rules with excluded_taxa)
  exact_unchanged_count?: number; // Verification counter for exact-matched unchanged species
  total_scanned_count?: number; // Total unified local catalog species scanned
  matcher_version?: number; // Auto-recomputes stale PENDING_REVIEW cache when matcher logic upgrades
  diff_summary: string;
  changes_json: string; // Serialized LegalDiffEntry[]
  affected_facilities_count: number;
  status: 'PENDING_REVIEW' | 'APPLIED' | 'DISMISSED';
}

// --- Local-only Stream 2 tables (NEVER included in SYNC_TABLES) ---

export interface PendingUploadFolderMeta {
  management_unit: string;
  facility_folder: string;
  doc_category_folder: string;
  doc_item_folder: string;
}

export interface PendingUploadRecord {
  id: string;
  entity_type: 'facility_attachment' | 'document' | 'transaction';
  entity_id: string;
  attachment_key?: string;
  facility_id?: string;
  blob: Blob;
  file_name: string;
  mime_type: string;
  file_size: number;
  target_rel_path: string;
  folder_meta: PendingUploadFolderMeta;
  status: 'pending' | 'uploading' | 'failed';
  error_message?: string;
  created_at: string;
  updated_at: string;
}

export interface LocalSyncMetaRecord {
  id: string; // 'windows_root_handle', 'fac_dir:<facility_id>', or drive_file_id
  kind: 'root_handle' | 'file_index' | 'facility_folder';
  handle?: any; // FileSystemDirectoryHandle
  folder_name?: string;
  facility_id?: string;
  local_unit_name?: string;
  local_facility_folder?: string;
  drive_file_id?: string;
  local_rel_path?: string;
  file_size?: number;
  modified_time?: string;
  synced_at?: string;
}

export interface OfflinePreviewCacheRecord {
  drive_file_id: string;
  blob: Blob;
  page_blobs?: Blob[];
  total_pages?: number;
  mime_type: string;
  file_name: string;
  size_bytes: number;
  last_accessed_at: string;
}

/**
 * Local-only cache for `public/data/cites_index_compact.json` (NEVER included in SYNC_TABLES).
 */
export interface CitesIndexCacheRecord {
  id: string; // singleton 'default'
  updated_at: string; // YYYY-MM-DD from cites_index_compact.json
  fetched_at: string; // ISO timestamp
  entry_count: number;
  index: Record<string, string[]>; // lowercase scientific_name -> [appendix, optional_iso_country]
}

/**
 * Officer-curated manual classification overrides (SYNCED across devices via DongBo_*.json).
 */
export interface CustomSpeciesOverrideRecord extends BaseEntity {
  scientific_name: string;       // normalized lowercase key for lookup
  display_scientific_name?: string;
  vietnamese_name?: string;
  vn_classification?: string;    // optional VN group override
  vn_priority?: boolean;
  cites_appendix?: string;       // e.g. 'I' | 'II' | 'III' | 'Không'
  cites_country_code?: string;   // e.g. 'PK' for Appendix III
  note?: string;
}

export class WildlifeManagementDB extends Dexie {
  facilities!: Table<Facility, string>;
  facility_owner_history!: Table<FacilityOwnerHistory, string>;
  facility_code_history!: Table<FacilityCodeHistory, string>;
  species!: Table<Species, string>;
  facility_species!: Table<FacilitySpecies, string>;
  inventory!: Table<Inventory, string>;
  transactions!: Table<TransactionRecord, string>;
  violations!: Table<ViolationRecord, string>;
  documents!: Table<DocumentLink, string>;
  reports!: Table<PeriodicReport, string>;
  report_templates!: Table<ReportTemplate, string>;
  field_registry!: Table<FieldRegistryRecord, string>;
  audit_logs!: Table<AuditLogRecord, string>;
  data_warnings!: Table<DataWarningRecord, string>;
  sync_metadata!: Table<SyncMetadataRecord, string>;
  locations!: Table<LocationRecord, string>;
  management_units!: Table<ManagementUnitRecord, string>;
  classification_refs!: Table<ClassificationRef, string>;
  breeding_purposes!: Table<BreedingPurposeRecord, string>;
  app_settings!: Table<AppSettingsRecord, string>;
  import_snapshots!: Table<ImportSnapshotRecord, string>;
  legal_update_batches!: Table<LegalUpdateBatchRecord, string>;
  legal_documents!: Table<LegalDocumentRecord, string>;
  legal_update_proposals!: Table<LegalUpdateProposalRecord, string>;
  pending_uploads!: Table<PendingUploadRecord, string>;
  local_sync_meta!: Table<LocalSyncMetaRecord, string>;
  offline_preview_cache!: Table<OfflinePreviewCacheRecord, string>;
  cites_index_cache!: Table<CitesIndexCacheRecord, string>;
  custom_species_overrides!: Table<CustomSpeciesOverrideRecord, string>;

  constructor() {
    super('WildlifeManagementVN_DB');

    this.version(1).stores({
      facilities: 'id, facility_code, facility_name, activity_status, code_status, management_unit, violation_status, updated_at, is_deleted, sync_status',
      species: 'id, species_code, vietnamese_name, scientific_name, vn_classification, cites_appendix, updated_at, is_deleted, sync_status',
      facility_species: 'id, facility_id, species_id, [facility_id+species_id], updated_at, is_deleted, sync_status',
      inventory: 'id, facility_species_id, facility_id, species_id, updated_at, is_deleted, sync_status',
      transactions: 'id, tx_code, tx_date, facility_id, species_id, tx_type, updated_at, is_deleted, sync_status',
      violations: 'id, facility_id, decision_number, decision_date, status, updated_at, is_deleted, sync_status',
      documents: 'id, facility_id, related_id, doc_type, drive_file_id, updated_at, is_deleted, sync_status',
      reports: 'id, template_id, period_label, status, due_date, updated_at, is_deleted, sync_status',
      report_templates: 'id, template_code, period_type, updated_at, is_deleted, sync_status',
      field_registry: 'id, &key, group_l1, order, is_system_locked, updated_at, is_deleted, sync_status',
      audit_logs: 'id, entity_table, entity_id, action, created_at, updated_at, is_deleted, sync_status',
      data_warnings: 'id, rule_code, category, severity, entity_table, entity_id, status, updated_at, is_deleted, sync_status',
      sync_metadata: 'id, &key, updated_at, is_deleted, sync_status',
      locations: 'id, province, commune, village, updated_at, is_deleted, sync_status',
      management_units: 'id, name, area, updated_at, is_deleted, sync_status',
      classification_refs: 'id, vietnamese_name, scientific_name, vn_group, cites_appendix, updated_at, is_deleted, sync_status'
    });

    // Version 2: Non-destructive upgrade preserving all existing v1 data
    this.version(2)
      .stores({
        facilities: 'id, facility_code, facility_name, activity_status, code_status, management_unit, violation_status, updated_at, is_deleted, sync_status',
        facility_owner_history: 'id, facility_id, owner_name, updated_at, is_deleted, sync_status',
        facility_code_history: 'id, facility_id, code_type, code_number, event_date, updated_at, is_deleted, sync_status',
        species: 'id, species_code, vietnamese_name, scientific_name, vn_classification, cites_appendix, updated_at, is_deleted, sync_status',
        facility_species: 'id, facility_id, species_id, [facility_id+species_id], updated_at, is_deleted, sync_status',
        inventory: 'id, facility_species_id, facility_id, species_id, updated_at, is_deleted, sync_status',
        transactions: 'id, tx_code, tx_date, facility_id, species_id, tx_type, updated_at, is_deleted, sync_status',
        violations: 'id, facility_id, decision_number, decision_date, status, updated_at, is_deleted, sync_status',
        documents: 'id, facility_id, related_id, doc_type, doc_category, drive_file_id, updated_at, is_deleted, sync_status',
        reports: 'id, template_id, period_label, status, due_date, updated_at, is_deleted, sync_status',
        report_templates: 'id, template_code, period_type, updated_at, is_deleted, sync_status',
        field_registry: 'id, [entity_type+key], entity_type, key, group_l1, order, is_system_locked, updated_at, is_deleted, sync_status',
        audit_logs: 'id, entity_table, entity_id, action, created_at, updated_at, is_deleted, sync_status',
        data_warnings: 'id, rule_code, category, severity, entity_table, entity_id, status, updated_at, is_deleted, sync_status',
        sync_metadata: 'id, &key, updated_at, is_deleted, sync_status',
        locations: 'id, province, commune, village, updated_at, is_deleted, sync_status',
        management_units: 'id, name, area, updated_at, is_deleted, sync_status',
        classification_refs: 'id, vietnamese_name, scientific_name, vn_group, cites_appendix, updated_at, is_deleted, sync_status',
        breeding_purposes: 'id, &code, name, updated_at, is_deleted, sync_status',
        app_settings: 'id, &key, updated_at, is_deleted, sync_status'
      })
      .upgrade(async (tx) => {
        await tx
          .table('field_registry')
          .toCollection()
          .modify((item: any) => {
            if (!item.entity_type) item.entity_type = 'facility';
            if (!item.default_label) item.default_label = item.label;
          });
      });

    // Version 3: Add import_snapshots (for Undo 3-tier Excel) and legal_update_batches (future-effective legal docs)
    this.version(3).stores({
      facilities: 'id, facility_code, facility_name, activity_status, code_status, management_unit, violation_status, updated_at, is_deleted, sync_status',
      facility_owner_history: 'id, facility_id, owner_name, updated_at, is_deleted, sync_status',
      facility_code_history: 'id, facility_id, code_type, code_number, event_date, updated_at, is_deleted, sync_status',
      species: 'id, species_code, vietnamese_name, scientific_name, vn_classification, cites_appendix, updated_at, is_deleted, sync_status',
      facility_species: 'id, facility_id, species_id, [facility_id+species_id], updated_at, is_deleted, sync_status',
      inventory: 'id, facility_species_id, facility_id, species_id, updated_at, is_deleted, sync_status',
      transactions: 'id, tx_code, tx_date, facility_id, species_id, tx_type, status, updated_at, is_deleted, sync_status',
      violations: 'id, facility_id, decision_number, decision_date, status, updated_at, is_deleted, sync_status',
      documents: 'id, facility_id, related_id, doc_type, doc_category, drive_file_id, updated_at, is_deleted, sync_status',
      reports: 'id, template_id, period_label, status, due_date, updated_at, is_deleted, sync_status',
      report_templates: 'id, template_code, period_type, updated_at, is_deleted, sync_status',
      field_registry: 'id, [entity_type+key], entity_type, key, group_l1, order, is_system_locked, updated_at, is_deleted, sync_status',
      audit_logs: 'id, entity_table, entity_id, action, created_at, updated_at, is_deleted, sync_status',
      data_warnings: 'id, rule_code, category, severity, entity_table, entity_id, status, updated_at, is_deleted, sync_status',
      sync_metadata: 'id, &key, updated_at, is_deleted, sync_status',
      locations: 'id, province, commune, village, updated_at, is_deleted, sync_status',
      management_units: 'id, name, area, updated_at, is_deleted, sync_status',
      classification_refs: 'id, vietnamese_name, scientific_name, vn_group, cites_appendix, updated_at, is_deleted, sync_status',
      breeding_purposes: 'id, &code, name, updated_at, is_deleted, sync_status',
      app_settings: 'id, &key, updated_at, is_deleted, sync_status',
      import_snapshots: 'id, created_at, updated_at, is_deleted, sync_status',
      legal_update_batches: 'id, scope, effective_date, status, updated_at, is_deleted, sync_status'
    });

    // Version 4: Add 2-stream local-only storage tables (pending_uploads, local_sync_meta, offline_preview_cache)
    // Non-destructive upgrade preserving 100% of existing IndexedDB data
    this.version(4).stores({
      facilities: 'id, facility_code, facility_name, activity_status, code_status, management_unit, violation_status, updated_at, is_deleted, sync_status',
      facility_owner_history: 'id, facility_id, owner_name, updated_at, is_deleted, sync_status',
      facility_code_history: 'id, facility_id, code_type, code_number, event_date, updated_at, is_deleted, sync_status',
      species: 'id, species_code, vietnamese_name, scientific_name, vn_classification, cites_appendix, updated_at, is_deleted, sync_status',
      facility_species: 'id, facility_id, species_id, [facility_id+species_id], updated_at, is_deleted, sync_status',
      inventory: 'id, facility_species_id, facility_id, species_id, updated_at, is_deleted, sync_status',
      transactions: 'id, tx_code, tx_date, facility_id, species_id, tx_type, status, updated_at, is_deleted, sync_status',
      violations: 'id, facility_id, decision_number, decision_date, status, updated_at, is_deleted, sync_status',
      documents: 'id, facility_id, related_id, doc_type, doc_category, drive_file_id, updated_at, is_deleted, sync_status',
      reports: 'id, template_id, period_label, status, due_date, updated_at, is_deleted, sync_status',
      report_templates: 'id, template_code, period_type, updated_at, is_deleted, sync_status',
      field_registry: 'id, [entity_type+key], entity_type, key, group_l1, order, is_system_locked, updated_at, is_deleted, sync_status',
      audit_logs: 'id, entity_table, entity_id, action, created_at, updated_at, is_deleted, sync_status',
      data_warnings: 'id, rule_code, category, severity, entity_table, entity_id, status, updated_at, is_deleted, sync_status',
      sync_metadata: 'id, &key, updated_at, is_deleted, sync_status',
      locations: 'id, province, commune, village, updated_at, is_deleted, sync_status',
      management_units: 'id, name, area, updated_at, is_deleted, sync_status',
      classification_refs: 'id, vietnamese_name, scientific_name, vn_group, cites_appendix, updated_at, is_deleted, sync_status',
      breeding_purposes: 'id, &code, name, updated_at, is_deleted, sync_status',
      app_settings: 'id, &key, updated_at, is_deleted, sync_status',
      import_snapshots: 'id, created_at, updated_at, is_deleted, sync_status',
      legal_update_batches: 'id, scope, effective_date, status, updated_at, is_deleted, sync_status',
      pending_uploads: 'id, entity_type, entity_id, facility_id, status, created_at',
      local_sync_meta: 'id, kind, drive_file_id, local_rel_path, synced_at',
      offline_preview_cache: 'drive_file_id, last_accessed_at, size_bytes'
    });

    // Version 5: Add legal_documents & legal_update_proposals (synced via DongBo_*.json)
    this.version(5).stores({
      facilities: 'id, facility_code, facility_name, activity_status, code_status, management_unit, violation_status, updated_at, is_deleted, sync_status',
      facility_owner_history: 'id, facility_id, owner_name, updated_at, is_deleted, sync_status',
      facility_code_history: 'id, facility_id, code_type, code_number, event_date, updated_at, is_deleted, sync_status',
      species: 'id, species_code, vietnamese_name, scientific_name, vn_classification, cites_appendix, updated_at, is_deleted, sync_status',
      facility_species: 'id, facility_id, species_id, [facility_id+species_id], updated_at, is_deleted, sync_status',
      inventory: 'id, facility_species_id, facility_id, species_id, updated_at, is_deleted, sync_status',
      transactions: 'id, tx_code, tx_date, facility_id, species_id, tx_type, status, updated_at, is_deleted, sync_status',
      violations: 'id, facility_id, decision_number, decision_date, status, updated_at, is_deleted, sync_status',
      documents: 'id, facility_id, related_id, doc_type, doc_category, drive_file_id, updated_at, is_deleted, sync_status',
      reports: 'id, template_id, period_label, status, due_date, updated_at, is_deleted, sync_status',
      report_templates: 'id, template_code, period_type, updated_at, is_deleted, sync_status',
      field_registry: 'id, [entity_type+key], entity_type, key, group_l1, order, is_system_locked, updated_at, is_deleted, sync_status',
      audit_logs: 'id, entity_table, entity_id, action, created_at, updated_at, is_deleted, sync_status',
      data_warnings: 'id, rule_code, category, severity, entity_table, entity_id, status, updated_at, is_deleted, sync_status',
      sync_metadata: 'id, &key, updated_at, is_deleted, sync_status',
      locations: 'id, province, commune, village, updated_at, is_deleted, sync_status',
      management_units: 'id, name, area, updated_at, is_deleted, sync_status',
      classification_refs: 'id, vietnamese_name, scientific_name, vn_group, cites_appendix, updated_at, is_deleted, sync_status',
      breeding_purposes: 'id, &code, name, updated_at, is_deleted, sync_status',
      app_settings: 'id, &key, updated_at, is_deleted, sync_status',
      import_snapshots: 'id, created_at, updated_at, is_deleted, sync_status',
      legal_update_batches: 'id, scope, effective_date, status, updated_at, is_deleted, sync_status',
      legal_documents: 'id, code, domain, effective_date, status, updated_at, is_deleted, sync_status',
      legal_update_proposals: 'id, doc_code, domain, effective_date, status, updated_at, is_deleted, sync_status',
      pending_uploads: 'id, entity_type, entity_id, facility_id, status, created_at',
      local_sync_meta: 'id, kind, drive_file_id, local_rel_path, synced_at',
      offline_preview_cache: 'drive_file_id, last_accessed_at, size_bytes'
    });

    // Version 6: Add local-only `cites_index_cache` and synced `custom_species_overrides`
    this.version(6).stores({
      facilities: 'id, facility_code, facility_name, activity_status, code_status, management_unit, violation_status, updated_at, is_deleted, sync_status',
      facility_owner_history: 'id, facility_id, owner_name, updated_at, is_deleted, sync_status',
      facility_code_history: 'id, facility_id, code_type, code_number, event_date, updated_at, is_deleted, sync_status',
      species: 'id, species_code, vietnamese_name, scientific_name, vn_classification, cites_appendix, updated_at, is_deleted, sync_status',
      facility_species: 'id, facility_id, species_id, [facility_id+species_id], updated_at, is_deleted, sync_status',
      inventory: 'id, facility_species_id, facility_id, species_id, updated_at, is_deleted, sync_status',
      transactions: 'id, tx_code, tx_date, facility_id, species_id, tx_type, status, updated_at, is_deleted, sync_status',
      violations: 'id, facility_id, decision_number, decision_date, status, updated_at, is_deleted, sync_status',
      documents: 'id, facility_id, related_id, doc_type, doc_category, drive_file_id, updated_at, is_deleted, sync_status',
      reports: 'id, template_id, period_label, status, due_date, updated_at, is_deleted, sync_status',
      report_templates: 'id, template_code, period_type, updated_at, is_deleted, sync_status',
      field_registry: 'id, [entity_type+key], entity_type, key, group_l1, order, is_system_locked, updated_at, is_deleted, sync_status',
      audit_logs: 'id, entity_table, entity_id, action, created_at, updated_at, is_deleted, sync_status',
      data_warnings: 'id, rule_code, category, severity, entity_table, entity_id, status, updated_at, is_deleted, sync_status',
      sync_metadata: 'id, &key, updated_at, is_deleted, sync_status',
      locations: 'id, province, commune, village, updated_at, is_deleted, sync_status',
      management_units: 'id, name, area, updated_at, is_deleted, sync_status',
      classification_refs: 'id, vietnamese_name, scientific_name, vn_group, cites_appendix, updated_at, is_deleted, sync_status',
      breeding_purposes: 'id, &code, name, updated_at, is_deleted, sync_status',
      app_settings: 'id, &key, updated_at, is_deleted, sync_status',
      import_snapshots: 'id, created_at, updated_at, is_deleted, sync_status',
      legal_update_batches: 'id, scope, effective_date, status, updated_at, is_deleted, sync_status',
      legal_documents: 'id, code, domain, effective_date, status, updated_at, is_deleted, sync_status',
      legal_update_proposals: 'id, doc_code, domain, effective_date, status, updated_at, is_deleted, sync_status',
      custom_species_overrides: 'id, scientific_name, updated_at, is_deleted, sync_status',
      pending_uploads: 'id, entity_type, entity_id, facility_id, status, created_at',
      local_sync_meta: 'id, kind, drive_file_id, local_rel_path, synced_at',
      offline_preview_cache: 'drive_file_id, last_accessed_at, size_bytes',
      cites_index_cache: 'id, updated_at'
    });
  }
}

export const db = new WildlifeManagementDB();

export function createBaseMeta(overrides?: Partial<BaseEntity>): BaseEntity {
  const now = new Date().toISOString();
  return {
    id: overrides?.id || crypto.randomUUID(),
    created_at: overrides?.created_at || now,
    updated_at: overrides?.updated_at || now,
    version: overrides?.version ?? 1,
    is_deleted: overrides?.is_deleted ?? false,
    sync_status: overrides?.sync_status ?? 'pending'
  };
}

export function computeInventoryTotal(inv: Pick<Inventory, 'bm_duc' | 'bm_cai' | 'k_duc' | 'k_cai' | 'k_cxd'>): number {
  return (
    (Number(inv.bm_duc) || 0) +
    (Number(inv.bm_cai) || 0) +
    (Number(inv.k_duc) || 0) +
    (Number(inv.k_cai) || 0) +
    (Number(inv.k_cxd) || 0)
  );
}

export const DEPRECATED_SEED_REPORT_TEMPLATE_IDS = new Set([
  'tpl-quarterly-general',
  'tpl-biannual-cites',
  'tpl-annual-summary'
]);

export const DEPRECATED_SEED_REPORT_TEMPLATE_CODES = new Set([
  'BC-QUY-01',
  'BC-6TH-CITES',
  'BC-NAM-TH'
]);

export function isDeprecatedSeedReportTemplate(
  rec?: { id?: string; template_code?: string } | null
): boolean {
  if (!rec) return false;
  const id = String(rec.id || '').trim().toLowerCase();
  const code = String(rec.template_code || '').trim().toUpperCase();
  return DEPRECATED_SEED_REPORT_TEMPLATE_IDS.has(id) || DEPRECATED_SEED_REPORT_TEMPLATE_CODES.has(code);
}

export async function logAudit(action: string, entityTable: string, entityId: string, summary: string): Promise<void> {
  const customDevName = typeof localStorage !== 'undefined' ? localStorage.getItem('wf_device_name') : '';
  await db.audit_logs.put({
    ...createBaseMeta({ sync_status: 'pending' }),
    action,
    entity_table: entityTable,
    entity_id: entityId,
    summary,
    actor_device: customDevName?.trim() || (navigator.userAgent.includes('Mobile') ? 'Điện thoại' : 'Máy tính Windows'),
    exported_to_excel: false
  });
  // Trigger non-blocking rotation & auto-export check (dynamic import avoids circular dependency)
  if (typeof window !== 'undefined') {
    void import('../engines/auditLogRotation').then((m) => m.checkAndRotateAuditLogs());
  }
}
