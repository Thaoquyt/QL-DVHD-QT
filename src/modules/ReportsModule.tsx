import React, { useMemo, useState } from 'react';
import { useConfirm } from '../components/ConfirmProvider';
import { useLiveQuery } from 'dexie-react-hooks';
import * as XLSX from 'xlsx';
import {
  Document,
  Packer,
  Paragraph,
  Table,
  TableRow,
  TableCell,
  TextRun,
  WidthType,
  AlignmentType,
  PageOrientation,
  VerticalMergeType,
  VerticalAlign,
  HeightRule
} from 'docx';
import pdfMake from 'pdfmake/build/pdfmake';
import pdfFonts from 'pdfmake/build/vfs_fonts';
import {
  Plus,
  Download,
  CalendarClock,
  ShieldCheck,
  FileText,
  FileType2,
  Pencil,
  Trash2,
  Upload,
  AlertTriangle,
  ExternalLink,
  RotateCcw,
  X
} from 'lucide-react';
import { db, createBaseMeta, isDeprecatedSeedReportTemplate, logAudit, type ReportTemplate } from '../db/database';
import {
  buildStyledWorksheet,
  writeStyledWorkbook
} from '../utils/excelStyleHelper';
import { buildMatchingUnderline } from '../utils/excelCanvasMeasure';
import {
  formatDateVN,
  formatDateForFilename,
  normalizeDateIfISO,
  getEffectiveFacilityCode,
  getEffectiveCitesCode,
  hasActiveFacilityCode,
  hasActiveCitesCode
} from '../utils/formatters';
import { DateInputVN } from '../components/DateInputVN';
import {
  buildPeriodicFactualDraftFromDb,
  formatReportDateLine,
  type PeriodicDraftHeaderFooter,
  type SignerRole
} from '../engines/reportDataEngine';
import { isSpeciesPriorityForDoc } from '../engines/legalUpdateEngine';
import { useCoreData } from '../hooks/useCoreData';
import { Mau40PreviewEditor } from './Mau40PreviewEditor';
import { Mau41PreviewEditor } from './Mau41PreviewEditor';

const vfsSource = (pdfFonts as any)?.pdfMake?.vfs || (pdfFonts as any)?.vfs || pdfFonts;
if (vfsSource) {
  (pdfMake as any).vfs = vfsSource;
}

const CORE_REPORT_FIELDS: Array<{ key: string; label: string }> = [
  { key: 'facility_name', label: 'Tên cơ sở nuôi' },
  { key: 'facility_code', label: 'Mã cơ sở' },
  { key: 'owner_name', label: 'Chủ sở hữu' },
  { key: 'owner_phone', label: 'Điện thoại' },
  { key: 'management_unit', label: 'Đơn vị quản lý' },
  { key: 'species_vietnamese_name', label: 'Tên loài (Tiếng Việt)' },
  { key: 'species_scientific_name', label: 'Tên khoa học' },
  { key: 'vn_classification', label: 'Phân loại Việt Nam' },
  { key: 'cites_appendix', label: 'Phân loại CITES' },
  { key: 'bm_duc', label: 'BM Đực' },
  { key: 'bm_cai', label: 'BM Cái' },
  { key: 'k_duc', label: 'Khác Đực' },
  { key: 'k_cai', label: 'Khác Cái' },
  { key: 'k_cxd', label: 'Chưa xác định' },
  { key: 'species_total', label: 'Tổng cá thể' },
  { key: 'activity_status', label: 'Trạng thái hoạt động' },
  { key: 'note', label: 'Ghi chú' }
];

const DEFAULT_COLUMNS: Array<{ header: string; field_key: string }> = [
  { header: 'Tên cơ sở nuôi', field_key: 'facility_name' },
  { header: 'Mã cơ sở', field_key: 'facility_code' },
  { header: 'Chủ sở hữu', field_key: 'owner_name' },
  { header: 'Tên loài', field_key: 'species_vietnamese_name' },
  { header: 'Tên khoa học', field_key: 'species_scientific_name' },
  { header: 'Nhóm VN', field_key: 'vn_classification' },
  { header: 'CITES', field_key: 'cites_appendix' },
  { header: 'Tổng cá thể', field_key: 'species_total' },
  { header: 'Trạng thái', field_key: 'activity_status' },
  { header: 'Ghi chú', field_key: 'note' }
];

function toRoman(num: number): string {
  const map: Array<[number, string]> = [
    [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']
  ];
  let n = num;
  let out = '';
  for (const [v, sym] of map) {
    while (n >= v) {
      out += sym;
      n -= v;
    }
  }
  return out || String(num);
}

function toAlpha(index: number): string {
  let n = index;
  let out = '';
  do {
    out = String.fromCharCode(65 + (n % 26)) + out;
    n = Math.floor(n / 26) - 1;
  } while (n >= 0);
  return out;
}

const SPECIES_REPORT_KEYS = new Set([
  'species_vietnamese_name',
  'species_scientific_name',
  'vn_classification',
  'vn_priority',
  'vn_priority_label',
  'cites_appendix',
  'cites_classification',
  'breeding_purpose',
  'purpose',
  'bm_duc',
  'bm_cai',
  'k_duc',
  'k_cai',
  'k_cxd',
  'species_total',
  'quantity_parent_male',
  'quantity_parent_female',
  'quantity_other_male',
  'quantity_other_female',
  'quantity_other_unknown',
  'quantity_total'
]);

function isTemplatePlaceholderFooterLine(line: string): boolean {
  const clean = String(line || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[đĐ]/g, 'd')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
  if (!clean) return true;
  if (/^[a-z]\.?\s+.*(xa\s*\/?\s*phuong|phuong\s*\/?\s*xa|thi tran)/.test(clean)) return true;
  if (/^[ivxlcdm]+\.?\s+.*(to\s*\/?\s*thon|thon\s*\/?\s*to|thon\s*\/?\s*pho|to\s*dan\s*pho|khu\s*pho)/.test(clean)) {
    return true;
  }
  if (/^(xa\s*\/?\s*phuong|to\s*\/?\s*thon|thon\s*\/?\s*to|thon\s*\/?\s*pho)/.test(clean)) return true;
  if (/^([a-z]|[ivxlcdm]+|\d+)\.?\s*[.…\-_\s]*$/.test(clean)) return true;
  return false;
}

interface HierarchicalRow {
  rowId: string;
  kind: 'commune' | 'village' | 'facility';
  stt: string;
  title?: string;
  facilitySpan?: number; // >0 on first species row of a facility, 0 on subsequent species rows of same facility
  cells: string[];
}

interface Props {
  onOpenFacility?: (facilityId: string) => void;
  showToast: (msg: string) => void;
}

export const ReportsModule: React.FC<Props> = ({ onOpenFacility, showToast }) => {
  const confirm = useConfirm();
  const [selectedTemplateId, setSelectedTemplateId] = useState<string>('mau-40');
  const [unitFilter, setUnitFilter] = useState<string>('');
  const [periodFromDate, setPeriodFromDate] = useState<string>('');
  const [periodToDate, setPeriodToDate] = useState<string>('');
  const [periodicReportDate, setPeriodicReportDate] = useState<string>(() => new Date().toISOString().slice(0, 10));
  const [periodicSignerRole, setPeriodicSignerRole] = useState<SignerRole>('head');
  const [periodicDraft, setPeriodicDraft] = useState<PeriodicDraftHeaderFooter | null>(null);
  const [extraRows, setExtraRows] = useState<HierarchicalRow[]>([]);
  const [deletedRowIds, setDeletedRowIds] = useState<Set<string>>(new Set());

  // Local editable overrides for preview cells & header/footer notes ONLY (never mutates core IndexedDB!)
  const [cellOverrides, setCellOverrides] = useState<Record<string, string>>({});
  const [headerNoteOverrides, setHeaderNoteOverrides] = useState<Record<string, string>>({});
  const [footerNoteOverrides, setFooterNoteOverrides] = useState<Record<string, string>>({});
  const [exportConfirmFormat, setExportConfirmFormat] = useState<'excel' | 'word' | 'pdf' | null>(null);

  // Edit / Create Template Card Modal
  const [tplModal, setTplModal] = useState<Partial<ReportTemplate> | null>(null);

  const data = useLiveQuery(async () => {
    const [templates, facilities, species, facilitySpecies, inventories, units, registry, purposes] = await Promise.all([
      db.report_templates.filter((t) => !t.is_deleted).toArray(),
      db.facilities.filter((f) => !f.is_deleted).toArray(),
      db.species.filter((s) => !s.is_deleted).toArray(),
      db.facility_species.filter((fs) => !fs.is_deleted).toArray(),
      db.inventory.filter((i) => !i.is_deleted).toArray(),
      db.management_units.filter((u) => !u.is_deleted).toArray(),
      db.field_registry.filter((r) => !r.is_deleted).toArray(),
      db.breeding_purposes.filter((p) => !p.is_deleted).toArray()
    ]);
    return { templates, facilities, species, facilitySpecies, inventories, units, registry, purposes };
  }, []);

  // Dynamically combine base report fields with ALL core fields in Field Registry (WITH full parent tier labels!)
  const allCoreReportFields = useMemo(() => {
    const baseMap = new Map<string, { key: string; label: string; fullLabel: string }>(
      CORE_REPORT_FIELDS.map((f) => [f.key, { key: f.key, label: f.label, fullLabel: f.label }])
    );
    const reg = (data?.registry || []).filter(
      (r) => (r.entity_type || 'facility') === 'facility' || r.entity_type === 'species'
    );
    for (const r of reg) {
      const tiers = [r.group_l1, r.group_l2, r.label].filter(Boolean).join(' › ');
      baseMap.set(r.key, { key: r.key, label: r.label, fullLabel: tiers || r.label });
    }
    return [...baseMap.values()];
  }, [data?.registry]);

  const activeTemplate = useMemo(() => {
    if (!data?.templates.length) return null;
    return data.templates.find((t) => t.id === selectedTemplateId) || data.templates[0];
  }, [data, selectedTemplateId]);

  const activeColumns: Array<{ header: string; field_key: string; group_l1?: string | null; group_l2?: string | null }> = useMemo(() => {
    if (activeTemplate?.mapped_columns && activeTemplate.mapped_columns.length > 0) {
      return activeTemplate.mapped_columns;
    }
    return DEFAULT_COLUMNS;
  }, [activeTemplate]);

  // Multi-tier header builder for BOTH Preview Table & Excel Export (preserves parent groups!)
  const reportHeaderMeta = useMemo(() => {
    const colPaths = activeColumns.map((c) => [c.group_l1, c.group_l2, c.header].filter(Boolean) as string[]);
    const depth = Math.max(1, ...colPaths.map((p) => p.length));
    const grid: string[][] = Array.from({ length: depth }, () => Array(activeColumns.length).fill(''));
    const excelMerges: Array<{ r1: number; c1: number; r2: number; c2: number }> = [];

    colPaths.forEach((p, ci) => {
      p.forEach((txt, ri) => (grid[ri][ci] = txt));
      if (p.length < depth) {
        excelMerges.push({ r1: p.length - 1, c1: ci, r2: depth - 1, c2: ci });
      }
    });

    for (let r = 0; r < depth - 1; r++) {
      let s = 0;
      for (let c = 1; c <= activeColumns.length; c++) {
        const same =
          c < activeColumns.length &&
          colPaths[c].length > r + 1 &&
          colPaths[s].length > r + 1 &&
          grid[r][c] === grid[r][s] &&
          (r === 0 || grid[0][c] === grid[0][s]);
        if (!same) {
          if (c - 1 > s && colPaths[s].length > r + 1) {
            excelMerges.push({ r1: r, c1: s, r2: r, c2: c - 1 });
          }
          s = c;
        }
      }
    }

    // Build HTML <thead> rows with exact colSpan & rowSpan
    const covered = new Set<string>();
    const htmlRows: Array<Array<{ label: string; colSpan: number; rowSpan: number }>> = [];
    for (let r = 0; r < depth; r++) {
      const rowCells: Array<{ label: string; colSpan: number; rowSpan: number }> = [];
      for (let c = 0; c < activeColumns.length; c++) {
        if (covered.has(`${r}:${c}`)) continue;
        const m = excelMerges.find((x) => x.r1 === r && x.c1 === c);
        const colSpan = m ? m.c2 - m.c1 + 1 : 1;
        const rowSpan = m ? m.r2 - m.r1 + 1 : 1;
        for (let rr = r; rr < r + rowSpan; rr++) {
          for (let cc = c; cc < c + colSpan; cc++) {
            covered.add(`${rr}:${cc}`);
          }
        }
        rowCells.push({ label: grid[r][c] || '', colSpan, rowSpan });
      }
      htmlRows.push(rowCells);
    }

    return { depth, grid, excelMerges, htmlRows };
  }, [activeColumns]);

  const core = useCoreData();
  const activeVnDocCode = core?.activeVnDocCode || '85/2025/TT-BNNMT';

  const activeLayoutMode = activeTemplate?.layout_mode || 'horizontal_hierarchy';

  // Build Report Table supporting BOTH per-template layouts, live core data (including Mục đích nuôi),
  // AND strictly excluding facilities missing Tên cơ sở OR missing Chủ sở hữu / Người quản lý!
  const { hierarchicalRows, skippedFacilities } = useMemo(() => {
    if (!data) return { hierarchicalRows: [] as HierarchicalRow[], skippedFacilities: [] as Array<{ id: string; code: string; name: string; reasons: string[] }> };
    const spMap = new Map(data.species.map((s) => [s.id, s]));
    const fsById = new Map(data.facilitySpecies.map((fs) => [fs.id, fs]));
    const purposeByCode = new Map(data.purposes.map((p) => [p.code.trim().toUpperCase(), p.name]));

    const unitFacs = data.facilities.filter((f) => !unitFilter || f.management_unit === unitFilter);

    const validFacs: typeof unitFacs = [];
    const skipped: Array<{ id: string; code: string; name: string; reasons: string[] }> = [];

    for (const f of unitFacs) {
      const reasons: string[] = [];
      if (!f.facility_name?.trim()) reasons.push('Thiếu Tên cơ sở');
      if (!f.owner_name?.trim() && !f.manager_name?.trim()) reasons.push('Thiếu Tên chủ sở hữu / người quản lý');
      if (reasons.length > 0) {
        skipped.push({
          id: f.id,
          code: f.facility_code || f.id.slice(0, 8),
          name: f.facility_name || '(Chưa có tên cơ sở)',
          reasons
        });
      } else {
        validFacs.push(f);
      }
    }

    const pushFacilityRows = (rows: HierarchicalRow[], f: (typeof validFacs)[number], sttNum: number) => {
      const invs = data.inventories.filter((i) => i.facility_id === f.id);
      const list = invs.length ? invs : [null];
      const hasSpeciesCol = activeColumns.some((c) => SPECIES_REPORT_KEYS.has(c.field_key));
      const effectiveList = hasSpeciesCol ? list : [list[0]];

      effectiveList.forEach((inv, spIdx) => {
        const sp = inv ? spMap.get(inv.species_id) : undefined;
        const fsRec = inv ? fsById.get(inv.facility_species_id) : undefined;
        const rawPurpose = fsRec?.purpose?.trim() || '';
        const livePurposeName = rawPurpose
          ? purposeByCode.get(rawPurpose.toUpperCase()) || rawPurpose
          : '';

        const rowObj: Record<string, any> = {
          ...f,
          facility_name: f.facility_name || '',
          facility_code: getEffectiveFacilityCode(f),
          cites_code: getEffectiveCitesCode(f),
          code_issue_date: hasActiveFacilityCode(f) ? formatDateVN(f.code_issue_date) : '',
          cites_code_issue_date: hasActiveCitesCode(f) ? formatDateVN(f.cites_code_issue_date) : '',
          business_reg_issue_date: formatDateVN(f.business_reg_issue_date),
          tax_code_issue_date: formatDateVN(f.tax_code_issue_date),
          owner_cccd_issue_date: formatDateVN(f.owner_cccd_issue_date),
          manager_cccd_issue_date: formatDateVN(f.manager_cccd_issue_date),
          breeding_code_number: getEffectiveFacilityCode(f),
          breeding_code_issue_date: hasActiveFacilityCode(f) ? formatDateVN(f.code_issue_date) : '',
          owner_name: f.owner_name || '',
          owner_phone: f.owner_phone || '',
          owner_id_number: f.owner_cccd || '',
          facility_commune: f.commune || '',
          facility_village: f.village || '',
          facility_province: f.province || '',
          management_unit: f.management_unit || '',
          species_vietnamese_name: sp?.vietnamese_name || '',
          species_scientific_name: sp?.scientific_name || '',
          vn_classification: sp?.vn_classification || '',
          vn_priority: isSpeciesPriorityForDoc(sp, activeVnDocCode) ? 'Có' : 'Không',
          vn_priority_label: isSpeciesPriorityForDoc(sp, activeVnDocCode) ? 'Có' : 'Không',
          cites_appendix: sp?.cites_appendix || '',
          cites_classification: sp?.cites_appendix || '',
          breeding_purpose: livePurposeName,
          purpose: livePurposeName,
          bm_duc: inv ? String(inv.bm_duc ?? 0) : '',
          bm_cai: inv ? String(inv.bm_cai ?? 0) : '',
          k_duc: inv ? String(inv.k_duc ?? 0) : '',
          k_cai: inv ? String(inv.k_cai ?? 0) : '',
          k_cxd: inv ? String(inv.k_cxd ?? 0) : '',
          species_total: inv ? String(inv.total ?? 0) : '',
          quantity_parent_male: inv ? String(inv.bm_duc ?? 0) : '',
          quantity_parent_female: inv ? String(inv.bm_cai ?? 0) : '',
          quantity_other_male: inv ? String(inv.k_duc ?? 0) : '',
          quantity_other_female: inv ? String(inv.k_cai ?? 0) : '',
          quantity_other_unknown: inv ? String(inv.k_cxd ?? 0) : '',
          quantity_total: inv ? String(inv.total ?? 0) : '',
          activity_status: f.activity_status || '',
          note: f.note || ''
        };

        rows.push({
          rowId: `fac-${f.id}-${inv?.id || spIdx}`,
          kind: 'facility',
          stt: spIdx === 0 ? String(sttNum) : '',
          facilitySpan: spIdx === 0 ? effectiveList.length : 0,
          cells: activeColumns.map((col) => {
            if (!col.field_key) return '';
            const rawVal = rowObj[col.field_key];
            if (rawVal === undefined || rawVal === null) return '';
            // Universal dd/mm/yyyy normalization so NO yyyy-mm-dd can ever leak into Preview/Excel/Word/PDF!
            return normalizeDateIfISO(rawVal);
          })
        });
      });
    };

    const rows: HierarchicalRow[] = [];

    if (activeLayoutMode === 'standard_table') {
      validFacs.forEach((f, idx) => pushFacilityRows(rows, f, idx + 1));
      return { hierarchicalRows: rows, skippedFacilities: skipped };
    }

    // Horizontal Hierarchy mode: Xã/Phường (A, B...) -> Thôn/TDP (I., II....) -> Cơ sở (1, 2, 3...)
    const communeMap = new Map<string, Map<string, typeof validFacs>>();
    for (const f of validFacs) {
      const comm = f.commune?.trim() || '';
      const vill = f.village?.trim() || '';
      const commKey = comm || '(Chưa khai báo Xã/Phường)';
      const villKey = vill || '(Chưa khai báo Thôn/TDP)';
      if (!communeMap.has(commKey)) communeMap.set(commKey, new Map());
      const vMap = communeMap.get(commKey)!;
      if (!vMap.has(villKey)) vMap.set(villKey, []);
      vMap.get(villKey)!.push(f);
    }

    let commIdx = 0;
    for (const [commName, vMap] of communeMap.entries()) {
      const alpha = toAlpha(commIdx++);
      rows.push({ rowId: `comm-${alpha}`, kind: 'commune', stt: alpha, title: commName, cells: [] });

      let villIdx = 1;
      for (const [villName, villFacs] of vMap.entries()) {
        const roman = `${toRoman(villIdx++)}.`;
        rows.push({ rowId: `vill-${alpha}-${roman}`, kind: 'village', stt: roman, title: villName, cells: [] });

        let sttCounter = 1;
        for (const f of villFacs) {
          pushFacilityRows(rows, f, sttCounter++);
        }
      }
    }

    return { hierarchicalRows: rows, skippedFacilities: skipped };
  }, [data, unitFilter, activeColumns, activeLayoutMode, activeVnDocCode]);

  const getCellVal = (rowId: string, colIdx: number, fallback: string): string => {
    const key = `${rowId}:${colIdx}`;
    return key in cellOverrides ? cellOverrides[key] : fallback;
  };

  // Import Excel template -> FULL multi-tier header extractor (captures ALL 14+ columns + parent group_l1 & group_l2!)
  const handleImportTemplateExcel = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const refRange = XLSX.utils.decode_range(ws['!ref'] || 'A1:A1');
    const merges = ws['!merges'] || [];

    // Resolve any merged cell value back to its top-left origin cell
    const getCellText = (r: number, c: number): string => {
      let rr = r;
      let cc = c;
      for (const m of merges) {
        if (r >= m.s.r && r <= m.e.r && c >= m.s.c && c <= m.e.c) {
          rr = m.s.r;
          cc = m.s.c;
          break;
        }
      }
      const addr = XLSX.utils.encode_cell({ r: rr, c: cc });
      const cellObj = ws[addr];
      return cellObj && cellObj.v !== undefined && cellObj.v !== null ? String(cellObj.v).trim() : '';
    };

    const maxCols = refRange.e.c - refRange.s.c + 1;
    const maxRows = Math.min(refRange.e.r, 40);

    // Detect start of table header block (first row with >= 2 distinct non-empty cells across columns)
    let headerStart = 0;
    for (let r = refRange.s.r; r <= maxRows; r++) {
      const distinct = new Set<string>();
      for (let c = refRange.s.c; c <= refRange.e.c; c++) {
        const v = getCellText(r, c);
        if (v) distinct.add(v);
      }
      if (distinct.size >= 2) {
        headerStart = r;
        break;
      }
    }

    // Preserve accompanying notes above the table header
    const headerNotes: string[] = [];
    for (let r = refRange.s.r; r < headerStart; r++) {
      const seen = new Set<string>();
      const parts: string[] = [];
      for (let c = refRange.s.c; c <= refRange.e.c; c++) {
        const v = getCellText(r, c);
        if (v && !seen.has(v)) {
          seen.add(v);
          parts.push(v);
        }
      }
      if (parts.length) headerNotes.push(parts.join(' '));
    }

    // Detect depth of stacked multi-tier header (1 to 3 rows) using vertical merges & non-data rows
    let headerEnd = headerStart;
    for (const m of merges) {
      if (m.s.r >= headerStart && m.s.r <= headerStart + 2 && m.e.r <= headerStart + 2) {
        if (m.e.r > headerEnd) headerEnd = m.e.r;
      }
    }
    // Also check if next row after headerStart still looks like sub-headers (no numeric STT in col 0 and not A./I.)
    for (let extra = headerEnd + 1; extra <= Math.min(headerStart + 2, refRange.e.r); extra++) {
      const col0 = getCellText(extra, refRange.s.c);
      const looksLikeData =
        /^\d+$/.test(col0) || /^[A-Z]\.?$/.test(col0) || /^I+\.$/.test(col0);
      if (looksLikeData) break;
      let nonEmpty = 0;
      let hasParentAbove = false;
      for (let c = refRange.s.c; c <= refRange.e.c; c++) {
        const cur = getCellText(extra, c);
        const prev = getCellText(extra - 1, c);
        if (cur) nonEmpty++;
        if (cur && prev && cur !== prev) hasParentAbove = true;
      }
      if (nonEmpty >= 2 && hasParentAbove) {
        headerEnd = extra;
      } else {
        break;
      }
    }

    // Detect if sheet uses horizontal address rows (A, B... / I., II....)
    let hasHorizontalAddr = false;
    for (let r = headerEnd + 1; r <= Math.min(refRange.e.r, headerEnd + 40); r++) {
      const c0 = getCellText(r, refRange.s.c);
      if (/^[A-Z]\.?$/.test(c0) || /^I+\.$/.test(c0)) {
        hasHorizontalAddr = true;
        break;
      }
    }

    // Extract EVERY leaf column across ALL columns (refRange.s.c .. refRange.e.c) with its parent tiers!
    const norm = (s: string) =>
      s
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .replace(/đ/g, 'd')
        .replace(/Đ/g, 'd')
        .toLowerCase()
        .trim();

    const extractedCols: Array<{ header: string; group_l1: string | null; group_l2: string | null; field_key: string }> = [];
    for (let c = refRange.s.c; c <= refRange.e.c; c++) {
      const stack: string[] = [];
      for (let r = headerStart; r <= headerEnd; r++) {
        const txt = getCellText(r, c);
        if (txt && stack[stack.length - 1] !== txt) {
          stack.push(txt);
        }
      }
      if (stack.length === 0) continue;
      const leaf = stack[stack.length - 1];
      if (norm(leaf) === 'stt' || norm(leaf) === 'tt') continue;

      const group_l1 = stack.length >= 2 ? stack[0] : null;
      const group_l2 = stack.length >= 3 ? stack[1] : null;
      const fullNorm = norm(stack.join(' '));
      const leafNorm = norm(leaf);

      const matched =
        allCoreReportFields.find((f) => norm(f.fullLabel) === fullNorm)?.key ||
        allCoreReportFields.find((f) => norm(f.label) === leafNorm)?.key ||
        allCoreReportFields.find((f) => fullNorm.includes(norm(f.label)) && norm(f.label).length >= 3)?.key ||
        (fullNorm.includes('co so')
          ? 'facility_name'
          : fullNorm.includes('khoa hoc')
            ? 'species_scientific_name'
            : fullNorm.includes('loai')
              ? 'species_vietnamese_name'
              : fullNorm.includes('chu')
                ? 'owner_name'
                : fullNorm.includes('bo me') && fullNorm.includes('duc')
                  ? 'bm_duc'
                  : fullNorm.includes('bo me') && fullNorm.includes('cai')
                    ? 'bm_cai'
                    : fullNorm.includes('khac') && fullNorm.includes('duc')
                      ? 'k_duc'
                      : fullNorm.includes('khac') && fullNorm.includes('cai')
                        ? 'k_cai'
                        : fullNorm.includes('chua xac dinh') || fullNorm.includes('cxd')
                          ? 'k_cxd'
                          : fullNorm.includes('tong')
                            ? 'species_total'
                            : 'note');

      extractedCols.push({ header: leaf, group_l1, group_l2, field_key: matched });
    }

    // Extract footer notes BELOW the table data (e.g. ghi chú, nơi nhận, chữ ký...)
    const footerNotes: string[] = [];
    let lastTableRow = headerEnd;
    for (let r = headerEnd + 1; r <= refRange.e.r; r++) {
      let filled = 0;
      for (let c = refRange.s.c; c <= refRange.e.c; c++) {
        if (getCellText(r, c)) filled++;
      }
      if (filled >= 3) lastTableRow = r;
    }
    for (let r = lastTableRow + 1; r <= refRange.e.r; r++) {
      const seen = new Set<string>();
      const parts: string[] = [];
      for (let c = refRange.s.c; c <= refRange.e.c; c++) {
        const v = getCellText(r, c);
        if (v && !seen.has(v)) {
          seen.add(v);
          parts.push(v);
        }
      }
      if (parts.length) {
        const joined = parts.join('   ');
        if (!isTemplatePlaceholderFooterLine(joined)) {
          footerNotes.push(joined);
        }
      }
    }

    const cleanTitle = file.name.replace(/\.[^.]+$/, '');
    setTplModal({
      template_code: `BC-${Math.floor(100 + Math.random() * 900)}`,
      name: cleanTitle,
      source_file_name: file.name,
      layout_mode: hasHorizontalAddr ? 'horizontal_hierarchy' : 'standard_table',
      header_notes: headerNotes,
      footer_notes: footerNotes,
      period_type: 'Quý',
      due_day_note: 'Trước ngày 25 cuối kỳ',
      description: `Khởi tạo từ biểu mẫu Excel "${file.name}" (${extractedCols.length}/${maxCols} cột, ${headerEnd - headerStart + 1} tầng tiêu đề)`,
      mapped_columns: extractedCols.length ? extractedCols : [...DEFAULT_COLUMNS],
      selected_metrics: []
    });
    showToast(
      `Đã đọc chính xác ${extractedCols.length} cột, ${headerEnd - headerStart + 1} tầng tiêu đề, ${headerNotes.length} dòng đầu & ${footerNotes.length} dòng cuối từ "${file.name}"!`
    );
    e.target.value = '';
  };

  const activeHeaderNotes = useMemo(() => {
    const rawNotes = activeTemplate?.header_notes || [];
    const tplId = activeTemplate?.id || 'default';
    return rawNotes.map((line, idx) => {
      const k = `${tplId}:${idx}`;
      return k in headerNoteOverrides ? headerNoteOverrides[k] : line;
    });
  }, [activeTemplate, headerNoteOverrides]);

  const activeFooterNotes = useMemo(() => {
    const rawNotes = (activeTemplate?.footer_notes || []).filter(
      (line) => !isTemplatePlaceholderFooterLine(line)
    );
    const tplId = activeTemplate?.id || 'default';
    return rawNotes
      .map((line, idx) => {
        const k = `${tplId}:${idx}`;
        return k in footerNoteOverrides ? footerNoteOverrides[k] : line;
      })
      .filter((line) => line.trim() !== '');
  }, [activeTemplate, footerNoteOverrides]);

  const effectiveRows = useMemo(() => {
    const base = hierarchicalRows.filter((r) => !deletedRowIds.has(r.rowId));
    return [...base, ...extraRows];
  }, [hierarchicalRows, deletedRowIds, extraRows]);

  const reloadPeriodicDraft = async (silent = true) => {
    if (!activeTemplate || selectedTemplateId === 'mau-40') return;
    const { draft } = await buildPeriodicFactualDraftFromDb({
      unitName: unitFilter,
      reportTitle: activeTemplate.name,
      reportDate: periodicReportDate,
      fromDate: periodFromDate || undefined,
      toDate: periodToDate || undefined,
      signerRole: periodicSignerRole
    });
    setPeriodicDraft(draft);
    setCellOverrides({});
    setHeaderNoteOverrides({});
    setFooterNoteOverrides({});
    setExtraRows([]);
    setDeletedRowIds(new Set());
    if (!silent) {
      showToast('Đã tải lại toàn bộ số liệu và nội dung thật mới nhất từ IndexedDB!');
    }
  };

  React.useEffect(() => {
    if (selectedTemplateId === 'mau-40' || !activeTemplate) return;
    void reloadPeriodicDraft(true);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [selectedTemplateId, activeTemplate?.id, unitFilter, periodFromDate, periodToDate]);

  const handlePeriodicDateChange = (nextDate: string) => {
    setPeriodicReportDate(nextDate);
    setPeriodicDraft((prev) => {
      if (!prev) return prev;
      const { dateLine } = formatReportDateLine(nextDate);
      return { ...prev, date_line: dateLine };
    });
  };

  const handlePeriodicSignerRoleChange = (nextRole: SignerRole) => {
    setPeriodicSignerRole(nextRole);
    const matchedUnit = (data?.units || []).find((u) => u.name.trim() === unitFilter.trim());
    const autoName = matchedUnit
      ? nextRole === 'head'
        ? matchedUnit.head_name || ''
        : matchedUnit.deputy_head_name || ''
      : '';
    setPeriodicDraft((prev) =>
      prev ? { ...prev, signer_role: nextRole, signer_name: autoName || prev.signer_name } : prev
    );
  };

  const addExtraTableRow = () => {
    const newRow: HierarchicalRow = {
      rowId: `extra-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      kind: 'facility',
      stt: String(effectiveRows.filter((r) => r.kind === 'facility').length + 1),
      facilitySpan: 1,
      cells: activeColumns.map(() => '')
    };
    setExtraRows((prev) => [...prev, newRow]);
  };

  const deletePreviewRow = (rowId: string) => {
    if (rowId.startsWith('extra-')) {
      setExtraRows((prev) => prev.filter((r) => r.rowId !== rowId));
    } else {
      setDeletedRowIds((prev) => {
        const next = new Set(prev);
        next.add(rowId);
        return next;
      });
    }
  };

  const requestExport = (fmt: 'excel' | 'word' | 'pdf') => {
    if (skippedFacilities.length > 0) {
      setExportConfirmFormat(fmt);
      return;
    }
    if (fmt === 'excel') void handleExportExcel();
    else if (fmt === 'word') void handleExportWord();
    else handleExportPdf();
  };

  // Export Report to Excel (.xlsx via ExcelJS): ONLY original template header/footer notes + multi-tier merged header + A4 narrow margins!
  const handleExportExcel = async () => {
    if (!activeTemplate) return;
    const totalCols = activeColumns.length + 1;
    const aoa: any[][] = [];
    const merges: XLSX.Range[] = [];
    const titleRows: number[] = [];
    const noteRows: number[] = [];

    // Preserve original header text from imported template; otherwise use edited periodicDraft header!
    const origHeaders = activeHeaderNotes;
    if (origHeaders.length > 0) {
      origHeaders.forEach((hNote, idx) => {
        const rIdx = aoa.length;
        aoa.push([hNote]);
        merges.push({ s: { r: rIdx, c: 0 }, e: { r: rIdx, c: totalCols - 1 } });
        if (idx <= 1) titleRows.push(rIdx);
        else noteRows.push(rIdx);
      });
      aoa.push([]);
    } else if (periodicDraft) {
      const hdrLines = [
        `${periodicDraft.governing_agency} — ${periodicDraft.unit_name}`,
        periodicDraft.report_title.toUpperCase(),
        periodicDraft.date_line,
        periodicDraft.recipient
      ].filter((x) => x.trim() !== '');
      hdrLines.forEach((line, idx) => {
        const rIdx = aoa.length;
        aoa.push([line]);
        merges.push({ s: { r: rIdx, c: 0 }, e: { r: rIdx, c: totalCols - 1 } });
        if (idx <= 1) titleRows.push(rIdx);
        else noteRows.push(rIdx);
      });
      if (periodicDraft.narrative_factual.trim()) {
        const rIdx = aoa.length;
        aoa.push([periodicDraft.narrative_factual.trim()]);
        merges.push({ s: { r: rIdx, c: 0 }, e: { r: rIdx, c: totalCols - 1 } });
        noteRows.push(rIdx);
      }
      aoa.push([]);
    }

    const headerRowIndex = aoa.length;
    const hDepth = reportHeaderMeta.depth;

    for (let r = 0; r < hDepth; r++) {
      aoa.push([r === 0 ? 'STT' : '', ...reportHeaderMeta.grid[r]]);
    }
    if (hDepth > 1) {
      merges.push({ s: { r: headerRowIndex, c: 0 }, e: { r: headerRowIndex + hDepth - 1, c: 0 } });
    }
    for (const m of reportHeaderMeta.excelMerges) {
      merges.push({
        s: { r: headerRowIndex + m.r1, c: m.c1 + 1 },
        e: { r: headerRowIndex + m.r2, c: m.c2 + 1 }
      });
    }

    const dataStartRow = aoa.length;
    const groupL1Rows: number[] = [];
    const groupL2Rows: number[] = [];

    for (const r of effectiveRows) {
      const curRow = aoa.length;
      if (r.kind === 'commune') {
        aoa.push([r.stt, r.title, ...Array(Math.max(0, totalCols - 2)).fill('')]);
        merges.push({ s: { r: curRow, c: 1 }, e: { r: curRow, c: totalCols - 1 } });
        groupL1Rows.push(curRow);
      } else if (r.kind === 'village') {
        aoa.push([r.stt, r.title, ...Array(Math.max(0, totalCols - 2)).fill('')]);
        merges.push({ s: { r: curRow, c: 1 }, e: { r: curRow, c: totalCols - 1 } });
        groupL2Rows.push(curRow);
      } else {
        const isFirstOfFac = (r.facilitySpan ?? 1) > 0;
        const line = [
          isFirstOfFac ? r.stt : '',
          ...r.cells.map((v, idx) => {
            const isSpeciesCol = SPECIES_REPORT_KEYS.has(activeColumns[idx].field_key);
            if (!isFirstOfFac && !isSpeciesCol) return '';
            return getCellVal(r.rowId, idx, v);
          })
        ];
        aoa.push(line);

        if ((r.facilitySpan ?? 1) > 1) {
          const span = r.facilitySpan!;
          merges.push({ s: { r: curRow, c: 0 }, e: { r: curRow + span - 1, c: 0 } });
          activeColumns.forEach((col, cIdx) => {
            if (!SPECIES_REPORT_KEYS.has(col.field_key)) {
              merges.push({ s: { r: curRow, c: cIdx + 1 }, e: { r: curRow + span - 1, c: cIdx + 1 } });
            }
          });
        }
      }
    }

    const dataEndRow = aoa.length - 1;

    // Preserve original footer text from imported template, or periodicDraft notes + signature
    const origFooters = activeFooterNotes;
    if (origFooters.length > 0) {
      aoa.push([]);
      for (const fNote of origFooters) {
        const rIdx = aoa.length;
        aoa.push([fNote]);
        merges.push({ s: { r: rIdx, c: 0 }, e: { r: rIdx, c: totalCols - 1 } });
        noteRows.push(rIdx);
      }
    } else if (periodicDraft) {
      const extraFooters: string[] = [];
      if (periodicDraft.difficulties_notes.trim()) {
        extraFooters.push(`Khó khăn, vướng mắc: ${periodicDraft.difficulties_notes.trim()}`);
      }
      if (periodicDraft.recommendations_notes.trim()) {
        extraFooters.push(`Đề xuất, kiến nghị: ${periodicDraft.recommendations_notes.trim()}`);
      }
      if (extraFooters.length > 0) {
        aoa.push([]);
        for (const fNote of extraFooters) {
          const rIdx = aoa.length;
          aoa.push([fNote]);
          merges.push({ s: { r: rIdx, c: 0 }, e: { r: rIdx, c: totalCols - 1 } });
          noteRows.push(rIdx);
        }
      }
      // Signature block without "(Ký, ghi rõ họ tên và đóng dấu)"
      aoa.push([]);
      const sigTitle =
        periodicDraft.signer_role === 'head'
          ? 'HẠT TRƯỞNG'
          : 'KT. HẠT TRƯỞNG — PHÓ HẠT TRƯỞNG';
      const sigRow1 = aoa.length;
      aoa.push([sigTitle]);
      merges.push({ s: { r: sigRow1, c: 0 }, e: { r: sigRow1, c: totalCols - 1 } });
      titleRows.push(sigRow1);
      if (periodicDraft.signer_name.trim()) {
        aoa.push([]);
        aoa.push([]);
        const sigRowName = aoa.length;
        aoa.push([periodicDraft.signer_name.trim()]);
        merges.push({ s: { r: sigRowName, c: 0 }, e: { r: sigRowName, c: totalCols - 1 } });
        titleRows.push(sigRowName);
      }
    }

    const ws = buildStyledWorksheet({
      aoa,
      merges,
      headerStartRow: headerRowIndex,
      headerRowCount: hDepth,
      dataStartRow,
      dataEndRow,
      colCount: totalCols,
      centerColIndices: [0],
      groupL1Rows,
      groupL2Rows,
      titleRows,
      noteRows
    });

    await writeStyledWorkbook(
      [{ name: 'BaoCao', ws }],
      `${activeTemplate.name.replace(/[^a-zA-Z0-9\u00C0-\u1EF9]+/g, '_')}_${formatDateForFilename()}.xlsx`
    );
    showToast('Đã xuất Báo cáo Excel (.xlsx) chuẩn A4 (ExcelJS), giữ nguyên tiêu đề gộp tầng & văn bản gốc!');
  };

  // Export Report to Word (.docx): preserves original header/footer notes + MULTI-TIER MERGED HEADERS + vertical facility merges!
  const handleExportWord = async () => {
    if (!activeTemplate) return;
    const totalCols = activeColumns.length + 1;
    const isLandscape = totalCols >= 7;

    const cellMargins = { top: 55, bottom: 55, left: 75, right: 75 };
    const uniformRowHeight = { value: 360, rule: HeightRule.ATLEAST }; // 18pt uniform baseline for all 1-line rows
    const tightSpacing = { before: 0, after: 0, line: 240 };
    const SHORT_NUM_WORD = new Set([
      'bm_duc', 'bm_cai', 'k_duc', 'k_cai', 'k_cxd', 'species_total',
      'quantity_parent_male', 'quantity_parent_female', 'quantity_other_male',
      'quantity_other_female', 'quantity_other_unknown', 'quantity_total'
    ]);

    // Build exact multi-tier merged TableRows for Word header with VerticalAlign.CENTER!
    const headerTableRows: TableRow[] = reportHeaderMeta.htmlRows.map((hRow, rIdx) => {
      const cells: TableCell[] = [];
      if (rIdx === 0) {
        cells.push(
          new TableCell({
            rowSpan: reportHeaderMeta.depth,
            verticalAlign: VerticalAlign.CENTER,
            margins: cellMargins,
            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: 'STT', bold: true, size: 18 })] })]
          })
        );
      }
      for (const hc of hRow) {
        cells.push(
          new TableCell({
            columnSpan: hc.colSpan > 1 ? hc.colSpan : undefined,
            rowSpan: hc.rowSpan > 1 ? hc.rowSpan : undefined,
            verticalAlign: VerticalAlign.CENTER,
            margins: cellMargins,
            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: hc.label, bold: true, size: 18 })] })]
          })
        );
      }
      return new TableRow({ tableHeader: true, children: cells });
    });

    const bodyRows: TableRow[] = effectiveRows.map((r) => {
      if (r.kind === 'commune' || r.kind === 'village') {
        return new TableRow({
          height: uniformRowHeight,
          children: [
            new TableCell({
              verticalAlign: VerticalAlign.CENTER,
              margins: cellMargins,
              children: [new Paragraph({ alignment: AlignmentType.CENTER, spacing: tightSpacing, children: [new TextRun({ text: r.stt, bold: true, size: 18 })] })]
            }),
            new TableCell({
              columnSpan: activeColumns.length,
              verticalAlign: VerticalAlign.CENTER,
              margins: cellMargins,
              children: [new Paragraph({ spacing: tightSpacing, children: [new TextRun({ text: r.title || '', bold: true, italics: r.kind === 'village', size: 18 })] })]
            })
          ]
        });
      }
      const isFirstOfFac = (r.facilitySpan ?? 1) > 0;
      const isMergedMulti = (r.facilitySpan ?? 1) > 1;
      const rowCells: TableCell[] = [
        new TableCell({
          verticalAlign: VerticalAlign.CENTER,
          margins: cellMargins,
          verticalMerge: isMergedMulti
            ? VerticalMergeType.RESTART
            : !isFirstOfFac
              ? VerticalMergeType.CONTINUE
              : undefined,
          children: [new Paragraph({ alignment: AlignmentType.CENTER, spacing: tightSpacing, children: [new TextRun({ text: isFirstOfFac ? r.stt : '', size: 16 })] })]
        }),
        ...r.cells.map((v, idx) => {
          const fieldKey = activeColumns[idx].field_key;
          const isSpeciesCol = SPECIES_REPORT_KEYS.has(fieldKey);
          const vMerge = !isSpeciesCol
            ? isMergedMulti
              ? VerticalMergeType.RESTART
              : !isFirstOfFac
                ? VerticalMergeType.CONTINUE
                : undefined
            : undefined;
          const textVal = !isSpeciesCol && !isFirstOfFac ? '' : normalizeDateIfISO(getCellVal(r.rowId, idx, v));
          const isSciCol = fieldKey === 'species_scientific_name' || activeColumns[idx].header.toLowerCase().includes('khoa học');
          const isDateCol = fieldKey.endsWith('_date') || activeColumns[idx].header.toLowerCase().includes('ngày');
          return new TableCell({
            verticalAlign: VerticalAlign.CENTER,
            margins: cellMargins,
            verticalMerge: vMerge,
            children: [
              new Paragraph({
                alignment: SHORT_NUM_WORD.has(fieldKey) || isDateCol ? AlignmentType.CENTER : AlignmentType.LEFT,
                spacing: tightSpacing,
                children: [new TextRun({ text: textVal, italics: isSciCol, size: 16 })]
              })
            ]
          });
        })
      ];
      return new TableRow({ height: uniformRowHeight, children: rowCells });
    });

    // Export WYSIWYG Header + Narrative + Table + Footer/Signature (NO "(Ký, ghi rõ họ tên và đóng dấu)"!)
    const children: any[] = [];
    if (activeHeaderNotes.length > 0) {
      for (const hNote of activeHeaderNotes) {
        children.push(new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: hNote, bold: true, size: 20 })] }));
      }
      children.push(new Paragraph({ text: '' }));
    } else if (periodicDraft) {
      children.push(
        new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [new TextRun({ text: periodicDraft.governing_agency, size: 20 })]
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [new TextRun({ text: periodicDraft.unit_name, bold: true, size: 22 })]
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [new TextRun({ text: '──────────', size: 18, color: '000000' })]
        })
      );
      if (periodicDraft.doc_number.trim()) {
        children.push(
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [new TextRun({ text: periodicDraft.doc_number.trim(), size: 18 })]
          })
        );
      }
      children.push(
        new Paragraph({
          alignment: AlignmentType.RIGHT,
          children: [new TextRun({ text: periodicDraft.date_line, italics: true, size: 20 })]
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 120, after: 60 },
          children: [new TextRun({ text: periodicDraft.report_title.toUpperCase(), bold: true, size: 24 })]
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 120 },
          children: [new TextRun({ text: periodicDraft.recipient, bold: true, size: 20 })]
        })
      );
      if (periodicDraft.narrative_factual.trim()) {
        children.push(
          new Paragraph({
            spacing: { after: 120 },
            children: [new TextRun({ text: periodicDraft.narrative_factual.trim(), size: 20 })]
          })
        );
      }
    }

    children.push(
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [...headerTableRows, ...bodyRows]
      })
    );

    if (activeFooterNotes.length > 0) {
      children.push(new Paragraph({ text: '' }));
      for (const fNote of activeFooterNotes) {
        children.push(new Paragraph({ children: [new TextRun({ text: fNote, italics: true, size: 18 })] }));
      }
    } else if (periodicDraft) {
      if (periodicDraft.difficulties_notes.trim()) {
        children.push(
          new Paragraph({
            spacing: { before: 140 },
            children: [
              new TextRun({ text: 'Khó khăn, vướng mắc: ', bold: true, size: 20 }),
              new TextRun({ text: periodicDraft.difficulties_notes.trim(), size: 20 })
            ]
          })
        );
      }
      if (periodicDraft.recommendations_notes.trim()) {
        children.push(
          new Paragraph({
            spacing: { before: 80 },
            children: [
              new TextRun({ text: 'Đề xuất, kiến nghị: ', bold: true, size: 20 }),
              new TextRun({ text: periodicDraft.recommendations_notes.trim(), size: 20 })
            ]
          })
        );
      }
      // Signature block without "(Ký, ghi rõ họ tên và đóng dấu)"
      children.push(new Paragraph({ text: '' }));
      if (periodicDraft.signer_role === 'head') {
        children.push(
          new Paragraph({
            alignment: AlignmentType.RIGHT,
            children: [new TextRun({ text: 'HẠT TRƯỞNG', bold: true, size: 20 })]
          })
        );
      } else {
        children.push(
          new Paragraph({
            alignment: AlignmentType.RIGHT,
            children: [new TextRun({ text: 'KT. HẠT TRƯỞNG', bold: true, size: 20 })]
          }),
          new Paragraph({
            alignment: AlignmentType.RIGHT,
            children: [new TextRun({ text: 'PHÓ HẠT TRƯỞNG', bold: true, size: 20 })]
          })
        );
      }
      children.push(new Paragraph({ text: '' }), new Paragraph({ text: '' }), new Paragraph({ text: '' }));
      if (periodicDraft.signer_name.trim()) {
        children.push(
          new Paragraph({
            alignment: AlignmentType.RIGHT,
            children: [new TextRun({ text: periodicDraft.signer_name.trim(), bold: true, size: 20 })]
          })
        );
      }
    }

    const doc = new Document({
      sections: [
        {
          properties: {
            page: {
              size: {
                orientation: isLandscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT
              },
              margin: { top: 450, bottom: 450, left: 450, right: 450 }
            }
          },
          children
        }
      ]
    });

    const blob = await Packer.toBlob(doc);
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `BaoCao_${formatDateForFilename()}.docx`;
    a.click();
    URL.revokeObjectURL(url);
    showToast('Đã xuất Báo cáo Word (.docx) giữ nguyên tiêu đề đa tầng gộp ô & văn bản gốc chuẩn A4!');
  };

  const handleExportPdf = () => {
    if (!activeTemplate) return;
    const totalCols = activeColumns.length + 1;
    const isLandscape = totalCols >= 7;
    const bodyFontSize = totalCols >= 12 ? 6.8 : totalCols >= 9 ? 7.5 : 8.2;

    const SHORT_NUM_KEYS = new Set([
      'bm_duc', 'bm_cai', 'k_duc', 'k_cai', 'k_cxd', 'species_total',
      'quantity_parent_male', 'quantity_parent_female', 'quantity_other_male',
      'quantity_other_female', 'quantity_other_unknown', 'quantity_total'
    ]);
    const MEDIUM_KEYS = new Set([
      'facility_code', 'breeding_code_number', 'vn_classification', 'cites_appendix',
      'cites_classification', 'activity_status', 'owner_phone'
    ]);
    const DATE_KEYS = new Set([
      'code_issue_date', 'breeding_code_issue_date', 'cites_code_issue_date',
      'business_reg_issue_date', 'tax_code_issue_date', 'owner_cccd_issue_date', 'manager_cccd_issue_date'
    ]);

    const pdfWidths: Array<number | string> = [
      18, // STT ultra-compact
      ...activeColumns.map((col) => {
        const hLow = col.header.toLowerCase();
        if (DATE_KEYS.has(col.field_key) || hLow.includes('ngày')) return 46; // dd/mm/yyyy on 1 single line!
        if (SHORT_NUM_KEYS.has(col.field_key)) {
          if (col.header.length >= 16) return 38; // "Chưa xác định được giới tính" -> max 3 compact lines
          if (hLow.includes('tổng')) return 24;
          return 21; // Đực / Cái
        }
        if (MEDIUM_KEYS.has(col.field_key)) return totalCols >= 12 ? 42 : 48;
        return '*'; // Tên tiếng Việt, Mục đích nuôi, Tên khoa học, Họ tên & địa chỉ share all saved width!
      })
    ];

    // Build exact MULTI-TIER MERGED HEADER rows for pdfmake with verticalAlignment: 'middle'!
    const hDepth = reportHeaderMeta.depth;
    const pdfHeaderRows: any[][] = Array.from({ length: hDepth }, () => Array(totalCols).fill({}));
    pdfHeaderRows[0][0] = {
      text: 'STT',
      rowSpan: hDepth,
      bold: true,
      alignment: 'center',
      verticalAlignment: 'middle',
      fillColor: '#e1f1e4',
      fontSize: bodyFontSize
    };
    const headerCovered = new Set<string>();
    for (let r = 0; r < hDepth; r++) {
      for (let c = 0; c < activeColumns.length; c++) {
        if (headerCovered.has(`${r}:${c}`)) continue;
        const m = reportHeaderMeta.excelMerges.find((x) => x.r1 === r && x.c1 === c);
        const colSpan = m ? m.c2 - m.c1 + 1 : 1;
        const rowSpan = m ? m.r2 - m.r1 + 1 : 1;
        for (let rr = r; rr < r + rowSpan; rr++) {
          for (let cc = c; cc < c + colSpan; cc++) {
            headerCovered.add(`${rr}:${cc}`);
          }
        }
        pdfHeaderRows[r][c + 1] = {
          text: reportHeaderMeta.grid[r][c] || '',
          ...(colSpan > 1 ? { colSpan } : {}),
          ...(rowSpan > 1 ? { rowSpan } : {}),
          bold: true,
          alignment: 'center',
          verticalAlignment: 'middle',
          fillColor: '#e1f1e4',
          fontSize: bodyFontSize
        };
      }
    }

    const pdfBodyRows = effectiveRows.map((r) => {
      if (r.kind === 'commune' || r.kind === 'village') {
        return [
          {
            text: r.stt,
            bold: true,
            alignment: 'center',
            verticalAlignment: 'middle',
            fillColor: r.kind === 'commune' ? '#dcfce7' : '#f0fdf4',
            fontSize: bodyFontSize
          },
          {
            text: r.title || '',
            bold: true,
            italics: r.kind === 'village',
            colSpan: activeColumns.length,
            verticalAlignment: 'middle',
            fillColor: r.kind === 'commune' ? '#dcfce7' : '#f0fdf4',
            fontSize: bodyFontSize
          },
          ...Array(Math.max(0, activeColumns.length - 1)).fill({})
        ];
      }

      const isFirstOfFac = (r.facilitySpan ?? 1) > 0;
      const span = r.facilitySpan ?? 1;

      const sttCell = isFirstOfFac
        ? {
            text: r.stt,
            ...(span > 1 ? { rowSpan: span } : {}),
            alignment: 'center',
            verticalAlignment: 'middle',
            fontSize: bodyFontSize
          }
        : {};

      const dataCells = r.cells.map((v, idx) => {
        const fk = activeColumns[idx].field_key;
        const isSpeciesCol = SPECIES_REPORT_KEYS.has(fk);
        if (!isSpeciesCol && !isFirstOfFac) return {};
        const isDateCol = DATE_KEYS.has(fk) || activeColumns[idx].header.toLowerCase().includes('ngày');
        const isSciCol = fk === 'species_scientific_name' || activeColumns[idx].header.toLowerCase().includes('khoa học');
        return {
          text: normalizeDateIfISO(getCellVal(r.rowId, idx, v)),
          ...(!isSpeciesCol && span > 1 ? { rowSpan: span } : {}),
          alignment: SHORT_NUM_KEYS.has(fk) || isDateCol ? 'center' : 'left',
          italics: isSciCol,
          noWrap: isDateCol,
          verticalAlignment: 'middle',
          fontSize: bodyFontSize
        };
      });

      return [sttCell, ...dataCells];
    });

    const body = [...pdfHeaderRows, ...pdfBodyRows];

    const content: any[] = [];
    if (activeHeaderNotes.length > 0) {
      for (const hNote of activeHeaderNotes) {
        content.push({ text: hNote, bold: true, fontSize: 10, alignment: 'center', margin: [0, 0, 0, 3] });
      }
    } else if (periodicDraft) {
      content.push({
        columns: [
          {
            width: '45%',
            alignment: 'center',
            stack: [
              { text: periodicDraft.governing_agency, fontSize: 8.5 },
              { text: periodicDraft.unit_name, bold: true, fontSize: 9 },
              { text: '──────────', fontSize: 8, color: '#000000' },
              ...(periodicDraft.doc_number.trim() ? [{ text: periodicDraft.doc_number.trim(), fontSize: 8 }] : [])
            ]
          },
          {
            width: '55%',
            alignment: 'center',
            stack: [
              { text: 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', bold: true, fontSize: 8.5 },
              { text: 'Độc lập - Tự do - Hạnh phúc', bold: true, fontSize: 8.5 },
              {
                text: buildMatchingUnderline('Độc lập - Tự do - Hạnh phúc', {
                  fontName: 'Times New Roman',
                  fontSizePt: 8.5,
                  bold: true
                }),
                fontSize: 8.5
              },
              { text: periodicDraft.date_line, italics: true, fontSize: 8.5, margin: [0, 2, 0, 0] }
            ]
          }
        ],
        margin: [0, 0, 0, 6]
      });
      content.push(
        { text: periodicDraft.report_title.toUpperCase(), bold: true, fontSize: 11, alignment: 'center', margin: [0, 2, 0, 2] },
        { text: periodicDraft.recipient, bold: true, fontSize: 9, alignment: 'center', margin: [0, 0, 0, 6] }
      );
      if (periodicDraft.narrative_factual.trim()) {
        content.push({ text: periodicDraft.narrative_factual.trim(), fontSize: 8.5, margin: [0, 0, 0, 6] });
      }
    }

    content.push({
      table: {
        headerRows: hDepth,
        widths: pdfWidths,
        heights: (rowIndex: number) => (rowIndex >= hDepth ? 16 : 'auto'),
        body
      },
      layout: {
        hLineWidth: () => 0.5,
        vLineWidth: () => 0.5,
        hLineColor: () => '#94a3b8',
        vLineColor: () => '#94a3b8',
        paddingLeft: () => 3,
        paddingRight: () => 3,
        paddingTop: () => 2.5,
        paddingBottom: () => 2.5
      }
    });

    if (activeFooterNotes.length > 0) {
      for (const fNote of activeFooterNotes) {
        content.push({ text: fNote, italics: true, fontSize: 8.5, margin: [0, 6, 0, 0] });
      }
    } else if (periodicDraft) {
      if (periodicDraft.difficulties_notes.trim()) {
        content.push({
          text: [{ text: 'Khó khăn, vướng mắc: ', bold: true }, periodicDraft.difficulties_notes.trim()],
          fontSize: 8.5,
          margin: [0, 6, 0, 0]
        });
      }
      if (periodicDraft.recommendations_notes.trim()) {
        content.push({
          text: [{ text: 'Đề xuất, kiến nghị: ', bold: true }, periodicDraft.recommendations_notes.trim()],
          fontSize: 8.5,
          margin: [0, 3, 0, 0]
        });
      }
      content.push({
        columns: [
          {
            width: '55%',
            stack: periodicDraft.recipients_lines.map((line, i) => ({
              text: line,
              bold: i === 0,
              italics: i === 0,
              fontSize: 8
            }))
          },
          {
            width: '45%',
            alignment: 'center',
            stack: [
              ...(periodicDraft.signer_role === 'head'
                ? [{ text: 'HẠT TRƯỞNG', bold: true, fontSize: 9 }]
                : [
                    { text: 'KT. HẠT TRƯỞNG', bold: true, fontSize: 9 },
                    { text: 'PHÓ HẠT TRƯỞNG', bold: true, fontSize: 9 }
                  ]),
              { text: ' ', margin: [0, 26, 0, 0] },
              ...(periodicDraft.signer_name.trim()
                ? [{ text: periodicDraft.signer_name.trim(), bold: true, fontSize: 9 }]
                : [])
            ]
          }
        ],
        margin: [0, 10, 0, 0]
      });
    }

    const docDefinition: any = {
      pageSize: 'A4',
      pageOrientation: isLandscape ? 'landscape' : 'portrait',
      pageMargins: [16, 18, 16, 18],
      content,
      defaultStyle: { font: 'Roboto', fontSize: bodyFontSize, lineHeight: 1.15, verticalAlignment: 'middle' }
    };

    pdfMake.createPdf(docDefinition).download(`BaoCao_${formatDateForFilename()}.pdf`);
    showToast(`Đã xuất Báo cáo PDF đa tầng chuẩn A4 ${isLandscape ? 'Ngang' : 'Dọc'} lề nhỏ!`);
  };

  if (!data) return <div className="p-6 text-sm text-slate-500">Đang tải phân hệ báo cáo định kỳ...</div>;

  const isMau40Active = selectedTemplateId === 'mau-40';
  const isMau41Active = selectedTemplateId === 'mau-41';

  return (
    <div className="space-y-4">
      {/* Header & Actions */}
      <div className="bg-white rounded-xl border border-forest-200 p-4 flex flex-wrap items-center justify-between gap-3">
        <div>
          <h2 className="font-semibold text-forest-900">
            Phân hệ Báo cáo định kỳ — Tổng hợp dữ liệu thật → Xem trước &amp; Chỉnh sửa → Xuất chuẩn
          </h2>
          <p className="text-xs text-slate-500 flex items-center gap-1 mt-0.5">
            <ShieldCheck className="w-4 h-4 text-forest-600" />
            100% số liệu tổng hợp trực tiếp từ IndexedDB (không bịa số liệu). Mọi chỉnh sửa trên bản xem trước chỉ áp dụng cho bản báo cáo xuất ra.
          </p>
        </div>
        <div className="flex flex-wrap gap-2">
          <label className="h-9 px-3 rounded-lg border border-forest-300 bg-forest-50 hover:bg-forest-100 text-forest-800 text-xs font-medium inline-flex items-center gap-1.5 cursor-pointer">
            <Upload className="w-4 h-4" /> Nhập biểu mẫu Excel tạo báo cáo
            <input type="file" accept=".xlsx,.xls" onChange={handleImportTemplateExcel} className="hidden" />
          </label>
          <button
            onClick={() =>
              setTplModal({
                template_code: `BC-${Math.floor(100 + Math.random() * 900)}`,
                name: 'Báo cáo tổng hợp cơ sở nuôi mới',
                period_type: 'Quý',
                due_day_note: 'Trước ngày 25 cuối Quý',
                description: '',
                mapped_columns: [...DEFAULT_COLUMNS],
                selected_metrics: []
              })
            }
            className="h-9 px-3 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-xs font-medium inline-flex items-center gap-1.5"
          >
            <Plus className="w-4 h-4" /> Thêm thẻ báo cáo mới
          </button>
        </div>
      </div>

      {/* Banner xác nhận dọn 3 mẫu báo cáo seed cũ (BC-QUY-01, BC-6TH-CITES, BC-NAM-TH) nếu còn lưu trong IndexedDB */}
      {(() => {
        const legacyTemplates = data.templates.filter((t) => isDeprecatedSeedReportTemplate(t));
        if (legacyTemplates.length === 0) return null;
        const codesLabel = legacyTemplates.map((t) => t.template_code).join(', ');
        return (
          <div className="p-3 rounded-xl bg-amber-50 border border-amber-300 flex flex-wrap items-center justify-between gap-2 text-xs text-amber-950">
            <div className="flex items-center gap-2 flex-1 min-w-[240px]">
              <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0" />
              <span>
                Phát hiện <b>{legacyTemplates.length} mẫu báo cáo khởi tạo cũ</b> ({codesLabel}) còn lưu trong dữ liệu. Bạn có muốn dọn sạch vĩnh viễn và đồng bộ xóa sang Google Drive không?
              </span>
            </div>
            <button
              type="button"
              onClick={async () => {
                const detailList = legacyTemplates
                  .map((t) => `• ${t.template_code}: ${t.name}`)
                  .join('\n');
                const ok = await confirm({
                  title: `Xác nhận dọn sạch ${legacyTemplates.length} mẫu báo cáo cũ`,
                  message: `Đánh dấu xóa vĩnh viễn ${legacyTemplates.length} mẫu báo cáo mẫu khởi tạo (${codesLabel}) khỏi IndexedDB và đồng bộ lên Google Drive?`,
                  detail: `${detailList}\n\nThao tác KHÔNG ảnh hưởng đến Báo cáo Mẫu số 40, Báo cáo Mẫu số 41 hay dữ liệu cơ sở nuôi.`,
                  confirmLabel: `Dọn sạch (${legacyTemplates.length} mẫu)`,
                  cancelLabel: 'Hủy',
                  tone: 'warning'
                });
                if (!ok) return;
                const nowIso = new Date().toISOString();
                for (const lt of legacyTemplates) {
                  await db.report_templates.update(lt.id, {
                    is_deleted: true,
                    updated_at: nowIso,
                    version: Math.max(10, (lt.version || 1) + 1),
                    sync_status: 'pending'
                  });
                }
                if (legacyTemplates.some((lt) => lt.id === selectedTemplateId)) {
                  setSelectedTemplateId('mau-40');
                }
                await logAudit(
                  'CLEANUP_LEGACY_REPORT_TEMPLATES',
                  'report_templates',
                  codesLabel,
                  `Dọn sạch ${legacyTemplates.length} mẫu báo cáo khởi tạo cũ (${codesLabel}) và đánh dấu đồng bộ Drive`
                );
                showToast(`Đã dọn sạch ${legacyTemplates.length} mẫu báo cáo cũ (${codesLabel}) — sẽ đồng bộ xóa lên Google Drive!`);
              }}
              className="h-8 px-3 rounded-lg bg-amber-600 hover:bg-amber-700 text-white font-semibold inline-flex items-center gap-1.5 shrink-0"
            >
              <Trash2 className="w-3.5 h-3.5" /> Dọn sạch {legacyTemplates.length} mẫu cũ
            </button>
          </div>
        );
      })()}

      {/* Report Cards Grid (Mẫu số 40 + all periodic templates) */}
      <div className="grid md:grid-cols-2 lg:grid-cols-4 gap-3">
        {/* Featured Card: Báo cáo Mẫu số 40 */}
        <div
          onClick={() => setSelectedTemplateId('mau-40')}
          className={`rounded-xl border p-3.5 space-y-2 cursor-pointer transition ${
            isMau40Active
              ? 'bg-emerald-50 border-emerald-600 ring-1 ring-emerald-500 shadow-sm'
              : 'bg-white border-emerald-200 hover:border-emerald-400'
          }`}
        >
          <div className="flex items-center justify-between gap-2">
            <span className="text-[11px] font-mono font-bold text-emerald-800 bg-emerald-100 px-2 py-0.5 rounded">
              MẪU SỐ 40 · TT 65/2026/TT-BNNMT
            </span>
            <span className="text-[10px] font-semibold text-emerald-700 bg-white border border-emerald-200 px-1.5 py-0.5 rounded">
              15 cột A4
            </span>
          </div>
          <div className="font-semibold text-sm text-emerald-950 leading-snug">
            Báo cáo Mẫu số 40 — Hoạt động nuôi, trồng &amp; khai thác ĐVHD
          </div>
          <div className="text-xs text-emerald-700 flex items-center gap-1 font-medium">
            <CalendarClock className="w-3.5 h-3.5 shrink-0" /> Báo cáo định kỳ năm / theo yêu cầu
          </div>
          <p className="text-xs text-slate-600 line-clamp-2">
            Đầy đủ Mục I (Bảng 1.1 công thức động &amp; 1.2), Mục II, Mục III &amp; chữ ký Hạt trưởng / Phó Hạt trưởng.
          </p>
        </div>

        {/* Featured Card: Báo cáo Mẫu số 41 */}
        <div
          onClick={() => setSelectedTemplateId('mau-41')}
          className={`rounded-xl border p-3.5 space-y-2 cursor-pointer transition ${
            isMau41Active
              ? 'bg-emerald-50 border-emerald-600 ring-1 ring-emerald-500 shadow-sm'
              : 'bg-white border-emerald-200 hover:border-emerald-400'
          }`}
        >
          <div className="flex items-center justify-between gap-2">
            <span className="text-[11px] font-mono font-bold text-emerald-800 bg-emerald-100 px-2 py-0.5 rounded">
              MẪU SỐ 41 · TT 65/2026/TT-BNNMT
            </span>
            <span className="text-[10px] font-semibold text-emerald-700 bg-white border border-emerald-200 px-1.5 py-0.5 rounded">
              Excel &amp; Word
            </span>
          </div>
          <div className="font-semibold text-sm text-emerald-950 leading-snug">
            Báo cáo Mẫu số 41 — Báo cáo hoạt động của từng Cơ sở nuôi, trồng
          </div>
          <div className="text-xs text-emerald-700 flex items-center gap-1 font-medium">
            <CalendarClock className="w-3.5 h-3.5 shrink-0" /> Lập theo Đơn vị quản lý hoặc từng Cơ sở
          </div>
          <p className="text-xs text-slate-600 line-clamp-2">
            Tự điền thông tin chủ cơ sở, hình thức nuôi, bảng động vật (công thức động), thực vật &amp; tự cập nhật Nơi nhận.
          </p>
        </div>

        {/* All Periodic Templates */}
        {data.templates.map((t) => {
          const isSelected = !isMau40Active && !isMau41Active && activeTemplate?.id === t.id;
          return (
            <div
              key={t.id}
              onClick={() => {
                setSelectedTemplateId(t.id);
                setCellOverrides({});
                setExtraRows([]);
                setDeletedRowIds(new Set());
              }}
              className={`rounded-xl border p-3.5 space-y-2 cursor-pointer transition ${
                isSelected ? 'bg-forest-50/70 border-forest-500 ring-1 ring-forest-400' : 'bg-white border-forest-200 hover:border-forest-400'
              }`}
            >
              <div className="flex items-center justify-between gap-2">
                <span className="text-[11px] font-mono font-semibold text-forest-700 bg-forest-100 px-2 py-0.5 rounded">
                  {t.template_code} · {t.period_type}
                </span>
                <div className="flex items-center gap-1" onClick={(e) => e.stopPropagation()}>
                  <button onClick={() => setTplModal({ ...t, mapped_columns: t.mapped_columns || [...DEFAULT_COLUMNS] })} className="w-7 h-7 grid place-items-center rounded hover:bg-forest-200/70 text-forest-700" title="Sửa thẻ & lịch nộp / ánh xạ cột">
                    <Pencil className="w-3.5 h-3.5" />
                  </button>
                  <button
                    onClick={async () => {
                      if (!(await confirm(`Xóa mềm thẻ báo cáo "${t.name}"?`))) return;
                      await db.report_templates.update(t.id, {
                        is_deleted: true,
                        updated_at: new Date().toISOString(),
                        version: (t.version || 1) + 1,
                        sync_status: 'pending'
                      });
                      showToast(`Đã xóa thẻ báo cáo "${t.name}"`);
                    }}
                    className="w-7 h-7 grid place-items-center rounded hover:bg-red-50 text-red-600"
                    title="Xóa thẻ báo cáo"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                  </button>
                </div>
              </div>
              <div className="font-semibold text-sm text-forest-900 leading-snug">{t.name}</div>
              <div className="text-xs text-amber-700 flex items-center gap-1 font-medium">
                <CalendarClock className="w-3.5 h-3.5 shrink-0" /> Lịch nộp: {t.due_day_note}
              </div>
              {t.description && <p className="text-xs text-slate-500 line-clamp-2">{t.description}</p>}
            </div>
          );
        })}
      </div>

      {/* MODE 1: Báo cáo Mẫu số 40 / Mẫu số 41 Full WYSIWYG Preview & Editor */}
      {isMau40Active ? (
        <Mau40PreviewEditor units={data.units} showToast={showToast} />
      ) : isMau41Active ? (
        <Mau41PreviewEditor
          units={data.units}
          facilities={data.facilities}
          showToast={showToast}
          onOpenFacility={onOpenFacility}
        />
      ) : (
        <>
          {/* MODE 2: Periodic Report Filter & Export Bar */}
          <div className="bg-white rounded-xl border border-forest-200 p-4 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="text-xs text-slate-600">
                Đang xem trước &amp; chỉnh sửa: <b className="text-forest-900">{activeTemplate?.name}</b> (
                {effectiveRows.filter((r) => r.kind === 'facility').length} dòng dữ liệu)
              </div>
              <div className="flex flex-wrap gap-2">
                <button
                  type="button"
                  onClick={() => void reloadPeriodicDraft(false)}
                  className="h-9 px-3 rounded-lg border border-forest-300 bg-forest-50 hover:bg-forest-100 text-forest-800 text-xs font-medium inline-flex items-center gap-1.5"
                >
                  <RotateCcw className="w-3.5 h-3.5" /> Tải lại từ dữ liệu gốc
                </button>
                <button onClick={() => requestExport('excel')} className="h-9 px-3.5 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-xs font-medium inline-flex items-center gap-1.5">
                  <Download className="w-4 h-4" /> Xuất Excel (.xlsx)
                </button>
                <button onClick={() => requestExport('word')} className="h-9 px-3.5 rounded-lg bg-blue-600 hover:bg-blue-700 text-white text-xs font-medium inline-flex items-center gap-1.5">
                  <FileText className="w-4 h-4" /> Xuất Word (.docx)
                </button>
                <button onClick={() => requestExport('pdf')} className="h-9 px-3.5 rounded-lg bg-red-600 hover:bg-red-700 text-white text-xs font-medium inline-flex items-center gap-1.5">
                  <FileType2 className="w-4 h-4" /> Xuất PDF (.pdf)
                </button>
              </div>
            </div>

            <div className="grid sm:grid-cols-2 lg:grid-cols-5 gap-2.5 text-xs">
              <div>
                <label className="block font-medium text-slate-700 mb-1">Đơn vị quản lý</label>
                <select value={unitFilter} onChange={(e) => setUnitFilter(e.target.value)} className="w-full h-9 rounded-lg border border-forest-300 bg-forest-50/40 px-2.5 font-medium">
                  <option value="">Tất cả đơn vị (Toàn chi cục)</option>
                  {data.units.map((u) => <option key={u.id} value={u.name}>{u.name}</option>)}
                </select>
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Kỳ báo cáo — Từ ngày</label>
                <DateInputVN
                  value={periodFromDate}
                  onChange={setPeriodFromDate}
                  placeholder="dd/mm/yyyy"
                  className="w-full h-9 rounded-lg border border-forest-300 bg-white px-2.5 text-xs"
                />
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Kỳ báo cáo — Đến ngày</label>
                <DateInputVN
                  value={periodToDate}
                  onChange={setPeriodToDate}
                  placeholder="dd/mm/yyyy"
                  className="w-full h-9 rounded-lg border border-forest-300 bg-white px-2.5 text-xs"
                />
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Ngày báo cáo</label>
                <DateInputVN
                  value={periodicReportDate}
                  onChange={handlePeriodicDateChange}
                  placeholder="Để trống nếu chưa điền..."
                  className="w-full h-9 rounded-lg border border-forest-300 bg-white px-2.5 text-xs"
                />
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">Người ký</label>
                <select
                  value={periodicSignerRole}
                  onChange={(e) => handlePeriodicSignerRoleChange(e.target.value as SignerRole)}
                  className="w-full h-9 rounded-lg border border-forest-300 bg-white px-2.5"
                >
                  <option value="head">Hạt trưởng</option>
                  <option value="deputy">Phó Hạt trưởng</option>
                </select>
              </div>
            </div>
          </div>

          {/* Warning Banner for Facilities Excluded due to missing Tên cơ sở or Chủ sở hữu / Người quản lý */}
          {skippedFacilities.length > 0 && (
            <div className="bg-amber-50 border border-amber-300 rounded-xl p-3.5 space-y-2 text-xs">
              <div className="font-semibold text-amber-950 flex items-center gap-1.5">
                <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0" />
                Đã loại trừ {skippedFacilities.length} cơ sở thiếu thông tin định danh khỏi bảng báo cáo (cần bổ sung trước khi tổng hợp):
              </div>
              <div className="space-y-1.5 max-h-40 overflow-y-auto">
                {skippedFacilities.map((sf) => (
                  <div
                    key={sf.id}
                    className="flex flex-wrap items-center justify-between gap-2 bg-white/80 border border-amber-200 rounded-lg px-3 py-1.5"
                  >
                    <div>
                      <span className="font-mono font-semibold text-amber-900">[{sf.code}]</span>{' '}
                      <span className="font-medium text-slate-800">{sf.name}</span> —{' '}
                      <span className="text-red-700 font-medium">{sf.reasons.join(', ')}</span>
                    </div>
                    {onOpenFacility && (
                      <button
                        type="button"
                        onClick={() => onOpenFacility(sf.id)}
                        className="h-7 px-2.5 rounded bg-forest-600 hover:bg-forest-700 text-white font-medium inline-flex items-center gap-1"
                      >
                        <ExternalLink className="w-3 h-3" /> Mở hồ sơ bổ sung
                      </button>
                    )}
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* LIVE EDITABLE HIERARCHICAL PREVIEW DOCUMENT + TABLE */}
          <div className="bg-white rounded-xl border border-forest-200 overflow-hidden">
            <div className="px-4 py-2.5 bg-forest-100 border-b border-forest-200 font-semibold text-forest-900 text-sm flex flex-wrap items-center justify-between gap-2">
              <span>Bảng xem trước &amp; chỉnh sửa trực tiếp — Xuất Excel / Word / PDF khớp 100%</span>
              <button
                type="button"
                onClick={addExtraTableRow}
                className="h-7 px-2.5 rounded bg-forest-600 hover:bg-forest-700 text-white text-[11px] font-medium inline-flex items-center gap-1"
              >
                <Plus className="w-3.5 h-3.5" /> Thêm dòng vào bảng
              </button>
            </div>

            {/* Editable Document Header Block */}
            <div className="px-6 pt-4 pb-3 border-b border-forest-100 bg-slate-50/40 space-y-2">
              {activeHeaderNotes.length > 0 ? (
                activeHeaderNotes.map((line, idx) => {
                  const tplId = activeTemplate?.id || 'default';
                  return (
                    <input
                      key={`${tplId}-hdr-${idx}`}
                      value={line}
                      onChange={(e) =>
                        setHeaderNoteOverrides((prev) => ({
                          ...prev,
                          [`${tplId}:${idx}`]: e.target.value
                        }))
                      }
                      className={`w-full text-center bg-transparent border border-transparent hover:border-forest-200 focus:border-forest-400 focus:bg-white rounded px-2 py-0.5 outline-none ${
                        idx <= 1
                          ? 'text-sm font-bold text-slate-900 uppercase tracking-wide'
                          : 'text-xs italic text-slate-700'
                      }`}
                    />
                  );
                })
              ) : periodicDraft ? (
                <div className="space-y-3">
                  <div className="grid md:grid-cols-2 gap-4 items-start">
                    <div className="text-center space-y-1">
                      <input
                        value={periodicDraft.governing_agency}
                        onChange={(e) => setPeriodicDraft({ ...periodicDraft, governing_agency: e.target.value })}
                        className="w-full text-center text-xs font-medium text-slate-800 bg-transparent border border-transparent hover:border-forest-200 focus:border-forest-400 focus:bg-white rounded px-2 py-0.5 outline-none"
                      />
                      <input
                        value={periodicDraft.unit_name}
                        onChange={(e) => setPeriodicDraft({ ...periodicDraft, unit_name: e.target.value })}
                        className="w-full text-center text-xs font-bold uppercase text-slate-950 bg-transparent border border-transparent hover:border-forest-200 focus:border-forest-400 focus:bg-white rounded px-2 py-0.5 outline-none"
                      />
                      <div className="w-36 mx-auto border-b border-black pt-0.5" />
                      <input
                        value={periodicDraft.doc_number}
                        onChange={(e) => setPeriodicDraft({ ...periodicDraft, doc_number: e.target.value })}
                        placeholder="Số: .../BC-..."
                        className="w-full text-center text-xs text-slate-700 bg-transparent border border-dashed border-slate-200 hover:border-forest-300 focus:border-forest-400 focus:bg-white rounded px-2 py-0.5 outline-none"
                      />
                    </div>
                    <div className="text-center space-y-1">
                      <div className="text-xs font-bold text-slate-900">CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</div>
                      <div>
                        <span className="inline-block text-xs font-bold text-slate-900 border-b border-black pb-0.5">
                          Độc lập - Tự do - Hạnh phúc
                        </span>
                      </div>
                      <input
                        value={periodicDraft.date_line}
                        onChange={(e) => setPeriodicDraft({ ...periodicDraft, date_line: e.target.value })}
                        className="w-full text-center text-xs italic text-slate-800 bg-transparent border border-transparent hover:border-forest-200 focus:border-forest-400 focus:bg-white rounded px-2 py-0.5 outline-none"
                      />
                    </div>
                  </div>
                  <div className="text-center space-y-1">
                    <input
                      value={periodicDraft.report_title}
                      onChange={(e) => setPeriodicDraft({ ...periodicDraft, report_title: e.target.value })}
                      className="w-full text-center text-sm font-bold uppercase text-forest-950 bg-transparent border border-transparent hover:border-forest-200 focus:border-forest-400 focus:bg-white rounded px-2 py-0.5 outline-none"
                    />
                    <input
                      value={periodicDraft.recipient}
                      onChange={(e) => setPeriodicDraft({ ...periodicDraft, recipient: e.target.value })}
                      className="w-full text-center text-xs font-semibold text-slate-800 bg-transparent border border-transparent hover:border-forest-200 focus:border-forest-400 focus:bg-white rounded px-2 py-0.5 outline-none"
                    />
                  </div>
                  {/* Factual Narrative Auto-assembled from IndexedDB */}
                  <div>
                    <label className="block text-[11px] font-semibold text-forest-800 mb-1">
                      Tình hình tổng hợp thực tế (tự động đếm từ IndexedDB — có thể chỉnh sửa trước khi xuất):
                    </label>
                    <textarea
                      rows={3}
                      value={periodicDraft.narrative_factual}
                      onChange={(e) => setPeriodicDraft({ ...periodicDraft, narrative_factual: e.target.value })}
                      className="w-full text-xs text-slate-800 bg-white border border-forest-200 rounded-lg p-2 focus:border-forest-400 outline-none leading-relaxed"
                    />
                  </div>
                </div>
              ) : null}
            </div>

            <div className="overflow-x-auto scroll-thin">
              <table className="min-w-full text-xs border-collapse">
                <thead>
                  {reportHeaderMeta.htmlRows.map((hRow, rIdx) => (
                    <tr key={rIdx} className="bg-forest-100/90 text-forest-900">
                      {rIdx === 0 && (
                        <th
                          rowSpan={reportHeaderMeta.depth}
                          className="border border-forest-200 px-3 py-2 font-semibold w-14 text-center align-middle"
                        >
                          STT
                        </th>
                      )}
                      {hRow.map((cell, cIdx) => (
                        <th
                          key={cIdx}
                          colSpan={cell.colSpan}
                          rowSpan={cell.rowSpan}
                          className="border border-forest-200 px-3 py-2 font-semibold text-center align-middle whitespace-normal min-w-[110px]"
                        >
                          {cell.label}
                        </th>
                      ))}
                      {rIdx === 0 && (
                        <th
                          rowSpan={reportHeaderMeta.depth}
                          className="border border-forest-200 px-2 py-2 font-semibold w-10 text-center align-middle"
                        >
                          Xóa
                        </th>
                      )}
                    </tr>
                  ))}
                </thead>
                <tbody>
                  {effectiveRows.map((row) => {
                    if (row.kind === 'commune') {
                      return (
                        <tr key={row.rowId} className="bg-forest-100/80 font-bold text-forest-950">
                          <td className="border border-forest-200 px-2.5 py-2 text-center">{row.stt}</td>
                          <td colSpan={activeColumns.length + 1} className="border border-forest-200 px-3 py-2">
                            {row.title}
                          </td>
                        </tr>
                      );
                    }
                    if (row.kind === 'village') {
                      return (
                        <tr key={row.rowId} className="bg-forest-50/70 font-semibold text-forest-900">
                          <td className="border border-forest-200 px-2.5 py-1.5 text-center">{row.stt}</td>
                          <td colSpan={activeColumns.length + 1} className="border border-forest-200 px-3 py-1.5 italic">
                            {row.title}
                          </td>
                        </tr>
                      );
                    }
                    const isFirstOfFac = (row.facilitySpan ?? 1) > 0;
                    const span = row.facilitySpan ?? 1;
                    return (
                      <tr key={row.rowId} className="hover:bg-forest-50/40">
                        {isFirstOfFac && (
                          <td
                            rowSpan={span}
                            className="border border-forest-200 px-2.5 py-1.5 text-center text-slate-700 font-semibold align-middle"
                          >
                            {row.stt}
                          </td>
                        )}
                        {row.cells.map((val, cIdx) => {
                          const isSpeciesCol = SPECIES_REPORT_KEYS.has(activeColumns[cIdx].field_key);
                          if (!isFirstOfFac && !isSpeciesCol) return null;
                          const displayVal = getCellVal(row.rowId, cIdx, val);
                          const isOverridden = `${row.rowId}:${cIdx}` in cellOverrides;
                          return (
                            <td
                              key={cIdx}
                              rowSpan={!isSpeciesCol ? span : 1}
                              className={`border border-forest-200 p-1 align-middle ${isOverridden ? 'bg-amber-50' : ''}`}
                            >
                              <textarea
                                rows={1}
                                value={displayVal}
                                onChange={(e) =>
                                  setCellOverrides((prev) => ({
                                    ...prev,
                                    [`${row.rowId}:${cIdx}`]: e.target.value
                                  }))
                                }
                                style={{
                                  minWidth: [
                                    'facility_name',
                                    'owner_name',
                                    'species_vietnamese_name',
                                    'species_scientific_name',
                                    'note'
                                  ].includes(activeColumns[cIdx].field_key)
                                    ? '185px'
                                    : ['bm_duc', 'bm_cai', 'k_duc', 'k_cai', 'k_cxd', 'species_total'].includes(
                                          activeColumns[cIdx].field_key
                                        )
                                      ? '72px'
                                      : '130px'
                                }}
                                className="w-full px-2 py-1 bg-transparent outline-none focus:bg-white focus:ring-1 focus:ring-forest-400 rounded resize-y leading-snug"
                              />
                            </td>
                          );
                        })}
                        <td className="border border-forest-200 p-1 text-center align-middle">
                          <button
                            type="button"
                            onClick={async () => {
                              if (!(await confirm('Xác nhận bỏ dòng này khỏi bản báo cáo (không ảnh hưởng dữ liệu gốc)?'))) return;
                              deletePreviewRow(row.rowId);
                            }}
                            className="text-red-500 hover:text-red-700 p-0.5"
                            title="Bỏ dòng này khỏi bản báo cáo (không xóa dữ liệu gốc)"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </td>
                      </tr>
                    );
                  })}
                  {effectiveRows.length === 0 && (
                    <tr>
                      <td colSpan={activeColumns.length + 2} className="p-8 text-center text-slate-500 italic">
                        Không phát sinh dữ liệu cơ sở nuôi phù hợp với bộ lọc hiện tại.
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>

            {/* Editable Document Footer, Subjective Notes (blank by default) & Signature Block */}
            {activeFooterNotes.length > 0 ? (
              <div className="px-6 py-3 border-t border-forest-100 bg-slate-50/40 space-y-1">
                {activeFooterNotes.map((line, idx) => {
                  const tplId = activeTemplate?.id || 'default';
                  return (
                    <input
                      key={`${tplId}-ftr-${idx}`}
                      value={line}
                      onChange={(e) =>
                        setFooterNoteOverrides((prev) => ({
                          ...prev,
                          [`${tplId}:${idx}`]: e.target.value
                        }))
                      }
                      className="w-full text-xs italic text-slate-700 bg-transparent border border-transparent hover:border-forest-200 focus:border-forest-400 focus:bg-white rounded px-2 py-0.5 outline-none"
                    />
                  );
                })}
              </div>
            ) : periodicDraft ? (
              <div className="px-6 py-4 border-t border-forest-100 bg-slate-50/40 space-y-4">
                <div className="grid md:grid-cols-2 gap-3 text-xs">
                  <div>
                    <label className="block font-semibold text-slate-700 mb-1">
                      Khó khăn, vướng mắc (để trống mặc định — cán bộ tự nhập nếu có):
                    </label>
                    <textarea
                      rows={2}
                      value={periodicDraft.difficulties_notes}
                      onChange={(e) => setPeriodicDraft({ ...periodicDraft, difficulties_notes: e.target.value })}
                      placeholder="Nhập nhận xét khó khăn, vướng mắc thực tế..."
                      className="w-full bg-white border border-slate-200 rounded-lg p-2 focus:border-forest-400 outline-none"
                    />
                  </div>
                  <div>
                    <label className="block font-semibold text-slate-700 mb-1">
                      Đề xuất, kiến nghị (để trống mặc định — cán bộ tự nhập nếu có):
                    </label>
                    <textarea
                      rows={2}
                      value={periodicDraft.recommendations_notes}
                      onChange={(e) => setPeriodicDraft({ ...periodicDraft, recommendations_notes: e.target.value })}
                      placeholder="Nhập đề xuất, kiến nghị thực tế..."
                      className="w-full bg-white border border-slate-200 rounded-lg p-2 focus:border-forest-400 outline-none"
                    />
                  </div>
                </div>

                <div className="grid md:grid-cols-2 gap-6 pt-2 border-t border-slate-200 items-start">
                  <div>
                    <label className="block text-[11px] font-semibold text-slate-600 mb-1">Nơi nhận</label>
                    <textarea
                      rows={3}
                      value={periodicDraft.recipients_lines.join('\n')}
                      onChange={(e) =>
                        setPeriodicDraft({ ...periodicDraft, recipients_lines: e.target.value.split('\n') })
                      }
                      className="w-full text-xs text-slate-800 bg-white border border-slate-200 rounded-lg p-2 focus:border-forest-400 outline-none"
                    />
                  </div>
                  <div className="text-center space-y-1">
                    {periodicDraft.signer_role === 'head' ? (
                      <div className="text-xs font-bold uppercase text-slate-900">HẠT TRƯỞNG</div>
                    ) : (
                      <>
                        <div className="text-xs font-bold uppercase text-slate-900">KT. HẠT TRƯỞNG</div>
                        <div className="text-xs font-bold uppercase text-slate-900">PHÓ HẠT TRƯỞNG</div>
                      </>
                    )}
                    <div className="h-12 flex items-center justify-center text-[11px] text-slate-400 italic select-none">
                      (Khoảng trống ký &amp; đóng dấu)
                    </div>
                    <input
                      value={periodicDraft.signer_name}
                      onChange={(e) => setPeriodicDraft({ ...periodicDraft, signer_name: e.target.value })}
                      placeholder="Nhập họ tên người ký..."
                      className="w-full max-w-xs mx-auto text-center text-xs font-bold text-slate-950 bg-white border border-dashed border-slate-300 hover:border-forest-400 focus:border-forest-500 rounded px-2 py-1 outline-none"
                    />
                  </div>
                </div>
              </div>
            ) : null}
          </div>
        </>
      )}

      {/* Edit / Create Template & Column Mapping Modal */}
      {tplModal && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center overflow-y-auto">
          <form
            onSubmit={async (e) => {
              e.preventDefault();
              if (!tplModal.name?.trim()) return;
              const rec: ReportTemplate = {
                ...createBaseMeta({ id: tplModal.id }),
                template_code: tplModal.template_code || 'BC-01',
                name: tplModal.name.trim(),
                period_type: tplModal.period_type || 'Quý',
                due_day_note: tplModal.due_day_note || '',
                description: tplModal.description || '',
                selected_metrics: tplModal.selected_metrics || [],
                mapped_columns: tplModal.mapped_columns || [...DEFAULT_COLUMNS],
                source_file_name: tplModal.source_file_name,
                layout_mode: tplModal.layout_mode || 'horizontal_hierarchy',
                header_notes: tplModal.header_notes || [],
                footer_notes: tplModal.footer_notes || []
              };
              await db.report_templates.put(rec);
              await logAudit('SAVE_REPORT_TEMPLATE', 'report_templates', rec.id, `Lưu thẻ báo cáo định kỳ "${rec.name}"`);
              setSelectedTemplateId(rec.id);
              setTplModal(null);
              showToast(`Đã lưu thẻ báo cáo "${rec.name}"!`);
            }}
            className="w-full max-w-4xl bg-white rounded-xl shadow-2xl border border-forest-200 overflow-hidden"
          >
            <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
              <h3 className="font-semibold text-forest-900 text-sm">Cấu hình Thẻ báo cáo, Lịch nộp &amp; Ánh xạ cột dữ liệu lõi</h3>
              <button type="button" onClick={() => setTplModal(null)}><X className="w-5 h-5 text-slate-500" /></button>
            </div>
            <div className="p-4 space-y-3 text-xs max-h-[74vh] overflow-y-auto">
              <div className="grid sm:grid-cols-3 gap-2">
                <div className="sm:col-span-2">
                  <label className="block font-medium text-slate-700 mb-1">Tên báo cáo *</label>
                  <input required value={tplModal.name || ''} onChange={(e) => setTplModal({ ...tplModal, name: e.target.value })} className="w-full h-9 rounded border border-slate-300 px-2.5" />
                </div>
                <div>
                  <label className="block font-medium text-slate-700 mb-1">Chu kỳ nộp</label>
                  <select value={tplModal.period_type || 'Quý'} onChange={(e) => setTplModal({ ...tplModal, period_type: e.target.value as any })} className="w-full h-9 rounded border border-slate-300 px-2 bg-white">
                    <option value="Tháng">Tháng</option>
                    <option value="Quý">Quý</option>
                    <option value="6 tháng">6 tháng</option>
                    <option value="Năm">Năm</option>
                  </select>
                </div>
              </div>
              <div className="grid sm:grid-cols-3 gap-2">
                <div>
                  <label className="block font-medium text-slate-700 mb-1">Cấu trúc bảng biểu mẫu</label>
                  <select
                    value={tplModal.layout_mode || 'horizontal_hierarchy'}
                    onChange={(e) => setTplModal({ ...tplModal, layout_mode: e.target.value as any })}
                    className="w-full h-9 rounded border border-slate-300 px-2 bg-white"
                  >
                    <option value="horizontal_hierarchy">Địa chỉ phân tầng ngang (A → I. → 1, 2, 3)</option>
                    <option value="standard_table">Bảng danh sách chuẩn (gộp ô cơ sở)</option>
                  </select>
                </div>
                <div>
                  <label className="block font-medium text-slate-700 mb-1">Lịch nhắc nộp báo cáo</label>
                  <input value={tplModal.due_day_note || ''} onChange={(e) => setTplModal({ ...tplModal, due_day_note: e.target.value })} placeholder="VD: Trước ngày 25 cuối Quý" className="w-full h-9 rounded border border-slate-300 px-2.5" />
                </div>
                <div>
                  <label className="block font-medium text-slate-700 mb-1">Mô tả ngắn</label>
                  <input value={tplModal.description || ''} onChange={(e) => setTplModal({ ...tplModal, description: e.target.value })} className="w-full h-9 rounded border border-slate-300 px-2.5" />
                </div>
              </div>

              <div className="pt-2 border-t border-forest-100 space-y-2">
                <div className="flex items-center justify-between">
                  <span className="font-semibold text-forest-900">
                    Ánh xạ cột biểu mẫu (kèm đầy đủ tầng nhóm trên) ↔ Trường dữ liệu lõi ({(tplModal.mapped_columns || []).length} cột)
                  </span>
                  <button
                    type="button"
                    onClick={() =>
                      setTplModal({
                        ...tplModal,
                        mapped_columns: [
                          ...(tplModal.mapped_columns || []),
                          { header: 'Cột mới', group_l1: null, group_l2: null, field_key: 'note' }
                        ]
                      })
                    }
                    className="text-forest-700 hover:underline font-medium"
                  >
                    + Thêm cột
                  </button>
                </div>
                <div className="grid grid-cols-[1fr_1fr_1fr_1.4fr_32px] gap-1.5 text-[11px] font-semibold text-slate-500 px-0.5">
                  <span>Tầng nhóm 1 (Biểu mẫu)</span>
                  <span>Tầng nhóm 2 (Biểu mẫu)</span>
                  <span>Tên cột biểu mẫu</span>
                  <span>Trường dữ liệu lõi (đầy đủ tầng nhóm trên)</span>
                  <span />
                </div>
                {(tplModal.mapped_columns || []).map((col, idx) => (
                  <div key={idx} className="grid grid-cols-[1fr_1fr_1fr_1.4fr_32px] gap-1.5 items-center">
                    <input
                      value={col.group_l1 || ''}
                      onChange={(e) => {
                        const next = [...(tplModal.mapped_columns || [])];
                        next[idx] = { ...next[idx], group_l1: e.target.value || null };
                        setTplModal({ ...tplModal, mapped_columns: next });
                      }}
                      className="h-8 rounded border border-slate-300 px-2 text-xs"
                      placeholder="Tầng 1 (nếu có)"
                    />
                    <input
                      value={col.group_l2 || ''}
                      onChange={(e) => {
                        const next = [...(tplModal.mapped_columns || [])];
                        next[idx] = { ...next[idx], group_l2: e.target.value || null };
                        setTplModal({ ...tplModal, mapped_columns: next });
                      }}
                      className="h-8 rounded border border-slate-300 px-2 text-xs"
                      placeholder="Tầng 2 (nếu có)"
                    />
                    <input
                      value={col.header}
                      onChange={(e) => {
                        const next = [...(tplModal.mapped_columns || [])];
                        next[idx] = { ...next[idx], header: e.target.value };
                        setTplModal({ ...tplModal, mapped_columns: next });
                      }}
                      className="h-8 rounded border border-slate-300 px-2 text-xs font-medium"
                      placeholder="Tên cột biểu mẫu"
                    />
                    <select
                      value={col.field_key}
                      onChange={(e) => {
                        const next = [...(tplModal.mapped_columns || [])];
                        next[idx] = { ...next[idx], field_key: e.target.value };
                        setTplModal({ ...tplModal, mapped_columns: next });
                      }}
                      className="h-8 rounded border border-slate-300 px-2 bg-white text-xs"
                    >
                      <option value="">(Để trống — không ánh xạ)</option>
                      {allCoreReportFields.map((f) => (
                        <option key={f.key} value={f.key}>
                          {f.fullLabel}
                        </option>
                      ))}
                    </select>
                    <button
                      type="button"
                      onClick={() =>
                        setTplModal({
                          ...tplModal,
                          mapped_columns: (tplModal.mapped_columns || []).filter((_, i) => i !== idx)
                        })
                      }
                      className="h-8 w-8 grid place-items-center rounded border border-red-200 text-red-600"
                    >
                      <X className="w-3.5 h-3.5" />
                    </button>
                  </div>
                ))}
              </div>
            </div>
            <div className="p-3 bg-forest-50 border-t border-forest-200 flex justify-end gap-2">
              <button type="button" onClick={() => setTplModal(null)} className="h-9 px-3 rounded-lg border border-slate-300 bg-white text-xs">Hủy</button>
              <button type="submit" className="h-9 px-4 rounded-lg bg-forest-600 text-white text-xs font-medium">Lưu thẻ báo cáo</button>
            </div>
          </form>
        </div>
      )}

      {/* Pre-Export Warning Modal when facilities are missing Tên cơ sở or Tên Chủ cơ sở */}
      {exportConfirmFormat && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center overflow-y-auto">
          <div className="w-full max-w-2xl bg-white rounded-xl shadow-2xl border border-amber-300 overflow-hidden my-6">
            <div className="px-4 py-3 bg-amber-50 border-b border-amber-200 flex items-center justify-between gap-2">
              <div className="flex items-center gap-2 font-semibold text-amber-950 text-sm">
                <AlertTriangle className="w-5 h-5 text-amber-600 shrink-0" />
                Phát hiện {skippedFacilities.length} cơ sở thiếu thông tin định danh trước khi xuất
              </div>
              <button type="button" onClick={() => setExportConfirmFormat(null)}>
                <X className="w-5 h-5 text-slate-500" />
              </button>
            </div>
            <div className="p-4 space-y-3 text-xs">
              <p className="text-slate-700 leading-relaxed">
                Hệ thống phát hiện <b>{skippedFacilities.length} cơ sở</b> chưa có <b>Tên cơ sở nuôi</b> hoặc chưa có{' '}
                <b>Tên Chủ sở hữu / Người quản lý</b>. Các cơ sở này hiện đang được loại trừ khỏi bảng báo cáo. Bạn nên
                mở hồ sơ để bổ sung trước khi xuất file:
              </p>
              <div className="space-y-1.5 max-h-60 overflow-y-auto pr-1">
                {skippedFacilities.map((sf) => (
                  <div
                    key={sf.id}
                    className="flex flex-wrap items-center justify-between gap-2 bg-amber-50/70 border border-amber-200 rounded-lg px-3 py-2"
                  >
                    <div>
                      <span className="font-mono font-semibold text-amber-900">[{sf.code}]</span>{' '}
                      <span className="font-medium text-slate-800">{sf.name}</span> —{' '}
                      <span className="text-red-700 font-semibold">{sf.reasons.join(', ')}</span>
                    </div>
                    {onOpenFacility && (
                      <button
                        type="button"
                        onClick={() => {
                          setExportConfirmFormat(null);
                          onOpenFacility(sf.id);
                        }}
                        className="h-7 px-2.5 rounded bg-forest-600 hover:bg-forest-700 text-white font-medium inline-flex items-center gap-1"
                      >
                        <ExternalLink className="w-3 h-3" /> Mở hồ sơ xử lý ngay
                      </button>
                    )}
                  </div>
                ))}
              </div>
            </div>
            <div className="p-3 bg-slate-50 border-t border-slate-200 flex flex-wrap items-center justify-end gap-2">
              <button
                type="button"
                onClick={() => setExportConfirmFormat(null)}
                className="h-9 px-4 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-xs font-medium"
              >
                Đóng để bổ sung trước
              </button>
              <button
                type="button"
                onClick={() => {
                  const fmt = exportConfirmFormat;
                  setExportConfirmFormat(null);
                  if (fmt === 'excel') void handleExportExcel();
                  else if (fmt === 'word') void handleExportWord();
                  else handleExportPdf();
                }}
                className="h-9 px-3.5 rounded-lg border border-amber-400 bg-amber-50 hover:bg-amber-100 text-amber-950 text-xs font-semibold"
              >
                Vẫn xuất {exportConfirmFormat === 'excel' ? 'Excel' : exportConfirmFormat === 'word' ? 'Word' : 'PDF'} (bỏ qua {skippedFacilities.length} cơ sở thiếu)
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
