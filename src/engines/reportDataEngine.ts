import { db } from '../db/database';
import { getActiveVnDocCodeFromDb, isHighestVnProtectionSpecies } from './legalUpdateEngine';
import { sortFacilitiesABC } from '../utils/facilitySort';
import {
  formatDateVN,
  normalizeDateIfISO,
  getEffectiveFacilityCode,
  getEffectiveCitesCode,
  hasActiveFacilityCode,
  hasActiveCitesCode
} from '../utils/formatters';

export type SignerRole = 'head' | 'deputy';

export interface Mau40Table11Row {
  id: string;
  commune: string;
  village: string;
  facility_id: string;
  owner_and_address: string;
  vietnamese_name: string;
  scientific_name: string;
  is_endangered_or_cites: boolean;
  is_growth_only: boolean;
  bm_duc: string; // '' when growth-only or blank, numeric string otherwise
  bm_cai: string;
  k_duc: string;
  k_cai: string;
  k_cxd: string;
  facility_code: string;
  cites_code: string;
  issue_date: string; // dd/mm/yyyy
  purpose_symbol: string; // (T), (Z)...
  note: string;
}

export interface Mau40Table12Row {
  id: string;
  group: 'I' | 'II';
  vietnamese_name: string;
  scientific_name: string;
  total_individuals: number;
  total_facilities: number;
  note: string;
}

export interface Mau40Section2Row {
  id: string;
  owner_name: string;
  common_name: string;
  scientific_name: string;
  quantity: string;
  unit: string;
  area_ha: string;
  plant_year: string;
  facility_code: string;
  cites_code: string;
  issue_date: string;
  purpose: string;
  note: string;
}

export interface Mau40Section3Row {
  id: string;
  org_name: string;
  org_address: string;
  common_name: string;
  scientific_name: string;
  specimen_type: string;
  quantity: string;
  unit: string;
  location: string;
  note: string;
}

export interface Mau40DraftState {
  // Header
  governing_agency: string; // CHI CỤC KIỂM LÂM THÀNH PHỐ HẢI PHÒNG
  unit_name: string;        // ĐƠN VỊ QUẢN LÝ (uppercase)
  include_doc_number: boolean; // Tick chọn thêm / không thêm số báo cáo
  doc_number: string;       // Số báo cáo (chỉ phần số, VD: 12)
  doc_suffix: string;       // Đuôi tự động theo đơn vị, VD: /BC-HKLKVI, /BC-ĐKLCĐ
  date_line: string;        // Hải Phòng, ngày ... tháng ... năm ...
  report_title: string;     // BÁO CÁO
  report_subtitle: string;  // Hoạt động nuôi, trồng và khai thác..., năm ...
  recipient: string;        // Kính gửi: Chi cục Kiểm lâm thành phố Hải Phòng
  // Section I
  section1_title: string;
  table11_title: string;
  table11_rows: Mau40Table11Row[];
  table12_title: string;
  table12_notes: Record<string, string>; // key -> note override
  table12_total_note?: string; // optional override for Total row Ghi chú (M:O)
  // Section II (Planting - editable blank frame by default)
  section2_title: string;
  section2_rows: Mau40Section2Row[];
  // Section III (Wild harvest - editable blank frame by default)
  section3_title: string;
  section3_rows: Mau40Section3Row[];
  // Footer & Signature (NO "(Ký, ghi rõ họ tên và đóng dấu)" line!)
  recipients_lines: string[];
  signer_role: SignerRole;
  signer_title_text: string;
  signer_name: string;
  // Pending formatting patch control (true = preview/export with pending patch; false = revert to previous approved baseline)
  pending_patch_enabled?: boolean;
  // *Thử nghiệm: dùng canvas.measureText() căn sát độ rộng & chiều cao ô khi xuất Excel
  canvas_measure_enabled?: boolean;
  // *Test v3: Thu gọn Ghi chú & Mục đích nuôi (Bảng 1.1), Ngày cấp CITES BTĐDSH, Bảng 1.2 cỡ 11 & căn giữa Ghi chú, không tách 1 cơ sở qua 2 trang
  test_v3_enabled?: boolean;
}

export interface Mau40UnitProfile {
  kind: 'chicuc' | 'doi' | 'hat';
  governing_agency: string;
  unit_name: string;
  recipient: string;
  headLabel: string;
  deputyLabel: string;
  getSignerTitleText: (role: SignerRole) => string;
}

export function getMau40UnitProfile(unitId: string, unitName?: string): Mau40UnitProfile {
  const norm = (unitName || '')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd');

  if (unitId === '__ALL__' || norm.includes('chi cuc') || norm.includes('toan chi cuc')) {
    return {
      kind: 'chicuc',
      governing_agency: 'SỞ NÔNG NGHIỆP VÀ MÔI TRƯỜNG THÀNH PHỐ HẢI PHÒNG',
      unit_name: 'CHI CỤC KIỂM LÂM',
      recipient:
        'Kính gửi:  - Cục Lâm nghiệp và Kiểm lâm;\n           - Sở Nông nghiệp và Môi trường thành phố Hải Phòng.',
      headLabel: 'Chi cục trưởng',
      deputyLabel: 'Phó Chi cục trưởng',
      getSignerTitleText: (role) =>
        role === 'head' ? 'CHI CỤC TRƯỞNG' : 'KT. CHI CỤC TRƯỞNG\nPHÓ CHI CỤC TRƯỞNG'
    };
  }

  if (norm.includes('doi kiem lam') || norm.includes('co dong') || norm.includes('pcccr')) {
    return {
      kind: 'doi',
      governing_agency: 'CHI CỤC KIỂM LÂM THÀNH PHỐ HẢI PHÒNG',
      unit_name: (unitName || 'ĐỘI KIỂM LÂM CƠ ĐỘNG & PCCCR').toUpperCase(),
      recipient: 'Kính gửi: Chi cục Kiểm lâm thành phố Hải Phòng',
      headLabel: 'Đội trưởng',
      deputyLabel: 'Phó Đội trưởng',
      getSignerTitleText: (role) =>
        role === 'head' ? 'ĐỘI TRƯỞNG' : 'KT. ĐỘI TRƯỞNG\nPHÓ ĐỘI TRƯỞNG'
    };
  }

  return {
    kind: 'hat',
    governing_agency: 'CHI CỤC KIỂM LÂM THÀNH PHỐ HẢI PHÒNG',
    unit_name: (unitName || 'HẠT KIỂM LÂM').toUpperCase(),
    recipient: 'Kính gửi: Chi cục Kiểm lâm thành phố Hải Phòng',
    headLabel: 'Hạt trưởng',
    deputyLabel: 'Phó Hạt trưởng',
    getSignerTitleText: (role) =>
      role === 'head' ? 'HẠT TRƯỞNG' : 'KT. HẠT TRƯỞNG\nPHÓ HẠT TRƯỞNG'
  };
}

export interface PeriodicNarrativeStats {
  active_facilities: number;
  coded_facilities: number;
  total_species: number;
  total_individuals: number;
  ib_individuals: number;
  iib_individuals: number;
  cites_individuals: number;
  common_individuals: number;
  tx_count: number;
  tx_increase_total: number;
  tx_decrease_total: number;
  violations_count: number;
}

export interface PeriodicDraftHeaderFooter {
  governing_agency: string;
  unit_name: string;
  doc_number: string;
  date_line: string;
  report_title: string;
  recipient: string;
  narrative_factual: string;     // 100% factual counts from IndexedDB
  difficulties_notes: string;    // Blank by default for officer to type
  recommendations_notes: string; // Blank by default for officer to type
  recipients_lines: string[];
  signer_role: SignerRole;
  signer_name: string;
}

export function mapPurposeToMau40Symbol(raw: string): string {
  const s = String(raw || '').trim();
  if (!s) return '';
  if (/^\([TZQRSC EO]\)$/i.test(s)) return s.toUpperCase();
  const codeOnly = s.replace(/[()]/g, '').trim().toUpperCase();
  if (['T', 'Z', 'Q', 'R', 'S', 'C', 'E', 'O'].includes(codeOnly)) {
    return `(${codeOnly})`;
  }
  const low = s.toLowerCase();
  const symbols: string[] = [];
  if (low.includes('thương mại') || low.includes('thuong mai')) symbols.push('(T)');
  if (low.includes('vườn thú') || low.includes('trưng bày') || low.includes('vuon thu')) symbols.push('(Z)');
  if (low.includes('xiếc') || low.includes('xiec') || low.includes('biểu diễn')) symbols.push('(Q)');
  if (low.includes('cứu hộ') || low.includes('cuu ho')) symbols.push('(R)');
  if (low.includes('nghiên cứu') || low.includes('nghien cuu')) symbols.push('(S)');
  if (low.includes('bảo tồn') || low.includes('bao ton')) symbols.push('(C)');
  if (low.includes('du lịch') || low.includes('sinh thái') || low.includes('giáo dục')) symbols.push('(E)');
  if (low.includes('khác') || low.includes('cảnh') || low.includes('khac')) symbols.push('(O)');
  return symbols.length ? [...new Set(symbols)].join(', ') : '(O)';
}

export function getDocSuffixForUnit(unitName: string): string {
  const raw = String(unitName || '').trim();
  if (!raw) return '/BC-CCKL';
  const norm = raw
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[đĐ]/g, 'd')
    .toLowerCase()
    .replace(/\s+/g, ' ');

  if (norm.includes('co dong') || norm.includes('pcccr') || norm.includes('doi kiem lam')) {
    return '/BC-ĐKLCĐ';
  }
  const kvMatch = norm.match(/khu vuc\s*([ivx]+|\d+)/i);
  if (kvMatch) {
    const token = kvMatch[1].toUpperCase();
    const numToRoman: Record<string, string> = {
      '1': 'I',
      '2': 'II',
      '3': 'III',
      '4': 'IV',
      '5': 'V',
      '6': 'VI',
      '7': 'VII',
      '8': 'VIII',
      '9': 'IX',
      '10': 'X'
    };
    const roman = numToRoman[token] || token;
    return `/BC-HKLKV${roman}`;
  }
  if (norm.includes('hat kiem lam')) {
    return '/BC-HKL';
  }
  return '/BC-CCKL';
}

export function formatReportDateLine(reportDate: string): { dateLine: string; yearText: string } {
  const norm = normalizeDateIfISO(reportDate || '').trim();
  const m = norm.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (!m) {
    return {
      dateLine: 'Hải Phòng, ngày ... tháng ... năm ...',
      yearText: '...'
    };
  }
  return {
    dateLine: `Hải Phòng, ngày ${m[1]} tháng ${m[2]} năm ${m[3]}`,
    yearText: m[3]
  };
}

export function computeRowTotal(row: Pick<Mau40Table11Row, 'is_growth_only' | 'bm_duc' | 'bm_cai' | 'k_duc' | 'k_cai' | 'k_cxd'>): number {
  const n = (v: string) => {
    const num = Number(String(v ?? '').trim());
    return Number.isFinite(num) && num > 0 ? num : 0;
  };
  return (
    (row.is_growth_only ? 0 : n(row.bm_duc) + n(row.bm_cai)) +
    n(row.k_duc) +
    n(row.k_cai) +
    n(row.k_cxd)
  );
}

/**
 * Dynamically aggregates Table 1.2 from the current (possibly user-edited!) Table 1.1 draft rows.
 */
export function computeMau40Table12FromDraft(
  table11Rows: Mau40Table11Row[],
  noteOverrides: Record<string, string> = {}
): {
  groupI: Mau40Table12Row[];
  groupII: Mau40Table12Row[];
  totalIndividuals: number;
  totalFacilities: number;
  multiSpeciesFacilityCount: number;
  autoTotalNote: string;
} {
  const agg = new Map<
    string,
    {
      group: 'I' | 'II';
      vietnamese_name: string;
      scientific_name: string;
      total_individuals: number;
      facilityKeys: Set<string>;
    }
  >();

  // Track unique facilities and how many distinct species each facility raises
  const facilitySpeciesSets = new Map<string, Set<string>>();

  for (const r of table11Rows) {
    const vn = r.vietnamese_name.trim();
    const sci = r.scientific_name.trim();
    if (!vn && !sci) continue;
    const key = `${sci.toLowerCase()}::${vn.toLowerCase()}`;
    const total = computeRowTotal(r);
    const facKey = r.facility_id || r.owner_and_address.trim() || r.id;

    if (!facilitySpeciesSets.has(facKey)) facilitySpeciesSets.set(facKey, new Set());
    facilitySpeciesSets.get(facKey)!.add(key);

    const prev = agg.get(key);
    if (prev) {
      prev.total_individuals += total;
      prev.facilityKeys.add(facKey);
      // Group I takes precedence if any row marks the species as endangered/CITES (no duplicate across groups)
      if (r.is_endangered_or_cites) prev.group = 'I';
    } else {
      agg.set(key, {
        group: r.is_endangered_or_cites ? 'I' : 'II',
        vietnamese_name: vn,
        scientific_name: sci,
        total_individuals: total,
        facilityKeys: new Set([facKey])
      });
    }
  }

  const groupI: Mau40Table12Row[] = [];
  const groupII: Mau40Table12Row[] = [];
  for (const [key, item] of agg.entries()) {
    const entry: Mau40Table12Row = {
      id: key,
      group: item.group,
      vietnamese_name: item.vietnamese_name,
      scientific_name: item.scientific_name,
      total_individuals: item.total_individuals,
      total_facilities: item.facilityKeys.size,
      note: noteOverrides[key] || ''
    };
    if (item.group === 'I') groupI.push(entry);
    else groupII.push(entry);
  }

  groupI.sort((a, b) => a.vietnamese_name.localeCompare(b.vietnamese_name, 'vi'));
  groupII.sort((a, b) => a.vietnamese_name.localeCompare(b.vietnamese_name, 'vi'));

  const totalIndividuals =
    groupI.reduce((s, x) => s + x.total_individuals, 0) +
    groupII.reduce((s, x) => s + x.total_individuals, 0);

  // DISTINCT facility count (not SUM of per-species counts)
  const totalFacilities = facilitySpeciesSets.size;
  let multiSpeciesFacilityCount = 0;
  for (const spSet of facilitySpeciesSets.values()) {
    if (spSet.size >= 2) multiSpeciesFacilityCount++;
  }

  const autoTotalNote =
    multiSpeciesFacilityCount > 0
      ? `Số cơ sở thực tế (có ${multiSpeciesFacilityCount} cơ sở nuôi nhiều loài)`
      : '';

  return {
    groupI,
    groupII,
    totalIndividuals,
    totalFacilities,
    multiSpeciesFacilityCount,
    autoTotalNote
  };
}

export function createEmptyMau40Section2Row(): Mau40Section2Row {
  return {
    id: crypto.randomUUID(),
    owner_name: '',
    common_name: '',
    scientific_name: '',
    quantity: '',
    unit: '',
    area_ha: '',
    plant_year: '',
    facility_code: '',
    cites_code: '',
    issue_date: '',
    purpose: '',
    note: ''
  };
}

export function createEmptyMau40Section3Row(): Mau40Section3Row {
  return {
    id: crypto.randomUUID(),
    org_name: '',
    org_address: '',
    common_name: '',
    scientific_name: '',
    specimen_type: '',
    quantity: '',
    unit: '',
    location: '',
    note: ''
  };
}

/**
 * Builds a 100% factual Báo cáo Mẫu số 40 draft directly from live IndexedDB tables.
 * Zero fabricated or hardcoded sample data.
 */
export async function buildMau40DraftFromDb(params: {
  unitId: string; // '__ALL__' or management_units.id
  reportDate: string;
  signerRole: SignerRole;
}): Promise<Mau40DraftState> {
  const [facilities, species, facilitySpecies, inventories, units] = await Promise.all([
    db.facilities.filter((f) => !f.is_deleted).toArray(),
    db.species.filter((s) => !s.is_deleted).toArray(),
    db.facility_species.filter((fs) => !fs.is_deleted).toArray(),
    db.inventory.filter((i) => !i.is_deleted).toArray(),
    db.management_units.filter((u) => !u.is_deleted).toArray()
  ]);

  const selectedUnit = units.find((u) => u.id === params.unitId);
  const unitDisplay = selectedUnit ? selectedUnit.name : 'CHI CỤC KIỂM LÂM THÀNH PHỐ HẢI PHÒNG';
  const signerName = selectedUnit
    ? params.signerRole === 'head'
      ? selectedUnit.head_name || ''
      : selectedUnit.deputy_head_name || ''
    : '';

  const scopedFacs = sortFacilitiesABC(
    facilities.filter((f) => {
      if (selectedUnit && (f.management_unit || '').trim() !== selectedUnit.name.trim()) {
        return false;
      }
      return Boolean(f.facility_name?.trim()) && Boolean(f.owner_name?.trim() || f.manager_name?.trim());
    })
  );

  const spMap = new Map(species.map((s) => [s.id, s]));
  const fsMap = new Map<string, string>();
  for (const fs of facilitySpecies) {
    fsMap.set(`${fs.facility_id}::${fs.species_id}`, fs.purpose || '');
  }

  const rows: Mau40Table11Row[] = [];
  for (const f of scopedFacs) {
    const invs = inventories.filter((i) => i.facility_id === f.id);
    // Chỉ điền tên chủ cơ sở (không ghép địa chỉ vì Xã/Phường và Thôn/TDP đã hiển thị ở các hàng phân tầng ngang phía trên)
    const ownerAndAddress = f.owner_name?.trim() || f.facility_name?.trim() || '';

    const lowNoteAndType = `${f.note || ''} ${f.breeding_type || ''}`.toLowerCase();
    const isGrowthOnly =
      lowNoteAndType.includes('sinh trưởng') && !lowNoteAndType.includes('sinh sản');

    const activeFacCode = getEffectiveFacilityCode(f);
    const activeCitesCode = getEffectiveCitesCode(f);
    // Lấy chính xác Ngày cấp từ trường CITES cấp mã BTĐDSH (KHÔNG lấy nhầm ngày cấp của Mã số cơ sở nuôi, trồng!)
    const activeIssueDateRaw = hasActiveCitesCode(f) ? f.cites_code_issue_date : '';
    const activeIssueDate = activeIssueDateRaw ? formatDateVN(activeIssueDateRaw) : '';

    if (invs.length === 0) {
      rows.push({
        id: `${f.id}::empty`,
        commune: f.commune?.trim() || 'Chưa phân Xã/Phường',
        village: f.village?.trim() || 'Chưa phân Tổ/Thôn/Phố',
        facility_id: f.id,
        owner_and_address: ownerAndAddress,
        vietnamese_name: '',
        scientific_name: '',
        is_endangered_or_cites: false,
        is_growth_only: isGrowthOnly,
        bm_duc: '',
        bm_cai: '',
        k_duc: '',
        k_cai: '',
        k_cxd: '',
        facility_code: activeFacCode,
        cites_code: activeCitesCode,
        issue_date: activeIssueDate,
        purpose_symbol: '',
        note: ''
      });
    } else {
      for (const inv of invs) {
        const sp = spMap.get(inv.species_id);
        const vnCls = (sp?.vn_classification || 'Thông thường').trim();
        const cites = (sp?.cites_appendix || 'Không').trim();
        const vnLow = vnCls.toLowerCase();
        const citesLow = cites.toLowerCase();
        const isEndangeredOrCites =
          Boolean(sp?.vn_priority) ||
          (vnLow !== '' && vnLow !== 'thông thường' && vnLow !== 'không' && vnLow !== 'none') ||
          (citesLow !== '' && citesLow !== 'không' && citesLow !== 'none');

        rows.push({
          id: `${f.id}::${inv.id}`,
          commune: f.commune?.trim() || 'Chưa phân Xã/Phường',
          village: f.village?.trim() || 'Chưa phân Tổ/Thôn/Phố',
          facility_id: f.id,
          owner_and_address: ownerAndAddress,
          vietnamese_name: sp?.vietnamese_name || '',
          scientific_name: sp?.scientific_name || '',
          is_endangered_or_cites: isEndangeredOrCites,
          is_growth_only: isGrowthOnly,
          bm_duc: isGrowthOnly ? '' : String(inv.bm_duc ?? 0),
          bm_cai: isGrowthOnly ? '' : String(inv.bm_cai ?? 0),
          k_duc: String(inv.k_duc ?? 0),
          k_cai: String(inv.k_cai ?? 0),
          k_cxd: String(inv.k_cxd ?? 0),
          facility_code: activeFacCode,
          cites_code: activeCitesCode,
          issue_date: activeIssueDate,
          purpose_symbol: (() => {
            const facList = Array.isArray(f.breeding_purposes) && f.breeding_purposes.length > 0
              ? f.breeding_purposes
              : (fsMap.get(`${f.id}::${inv.species_id}`) || '').split(/[,;/]+/);
            return [...new Set(facList.map((x) => mapPurposeToMau40Symbol(String(x || ''))).filter(Boolean))].join(', ');
          })(),
          note: ''
        });
      }
    }
  }

  const { dateLine, yearText } = formatReportDateLine(params.reportDate);
  const unitProfile = getMau40UnitProfile(params.unitId, selectedUnit?.name);

  return {
    governing_agency: unitProfile.governing_agency,
    unit_name: unitProfile.unit_name,
    include_doc_number: false,
    doc_number: '',
    doc_suffix: getDocSuffixForUnit(unitDisplay),
    date_line: dateLine,
    report_title: 'BÁO CÁO',
    report_subtitle: `Hoạt động nuôi, trồng và khai thác động vật, thực vật thuộc Danh mục loài nguy cấp, quý, hiếm, loài thuộc Phụ lục CITES,\nđộng vật rừng thông thường, năm ${yearText}`,
    recipient: unitProfile.recipient,
    section1_title:
      'I. NUÔI ĐỘNG VẬT THUỘC DANH MỤC LOÀI NGUY CẤP, QUÝ, HIẾM; ĐỘNG VẬT THUỘC PHỤ LỤC CITES VÀ ĐỘNG VẬT RỪNG THÔNG THƯỜNG',
    table11_title:
      '1.1. Danh sách cơ sở nuôi động vật thuộc Danh mục loài nguy cấp, quý, hiếm, động vật thuộc Phụ lục CITES, động vật rừng thông thường; cơ sở bảo tồn đa dạng sinh học (cơ sở BTĐDSH)',
    table11_rows: rows,
    table12_title:
      '1.2. Số liệu tổng hợp về các loài động vật nguy cấp, quý, hiếm; động vật thuộc Phụ lục CITES và động vật rừng thông thường nuôi trên địa bàn',
    table12_notes: {},
    section2_title: 'II. TRỒNG LOÀI THỰC VẬT NGUY CẤP, QUÝ, HIẾM, LOÀI THUỘC PHỤ LỤC CITES',
    section2_rows: [createEmptyMau40Section2Row(), createEmptyMau40Section2Row(), createEmptyMau40Section2Row()],
    section3_title:
      'III. KHAI THÁC TỪ TỰ NHIÊN ĐỘNG VẬT, THỰC VẬT THUỘC DANH MỤC LOÀI NGUY CẤP, QUÝ, HIẾM, THUỘC PHỤ LỤC CITES VÀ ĐỘNG VẬT RỪNG THÔNG THƯỜNG',
    section3_rows: [createEmptyMau40Section3Row(), createEmptyMau40Section3Row(), createEmptyMau40Section3Row()],
    recipients_lines: ['Nơi nhận:', '- Như trên;', '- Lưu: VT.'],
    signer_role: params.signerRole,
    signer_title_text: unitProfile.getSignerTitleText(params.signerRole),
    signer_name: signerName,
    pending_patch_enabled: true
  };
}

/**
 * Computes 100% factual narrative statistics from IndexedDB for periodic Word/PDF/Excel reports.
 * Subjective sections (difficulties, recommendations) are strictly left blank for officer input.
 */
export async function buildPeriodicFactualDraftFromDb(params: {
  unitName: string; // '' = all units
  reportTitle: string;
  reportDate: string;
  fromDate?: string;
  toDate?: string;
  signerRole: SignerRole;
}): Promise<{ stats: PeriodicNarrativeStats; draft: PeriodicDraftHeaderFooter }> {
  const [facilities, species, inventories, transactions, violations, units, activeVnDocCode] = await Promise.all([
    db.facilities.filter((f) => !f.is_deleted).toArray(),
    db.species.filter((s) => !s.is_deleted).toArray(),
    db.inventory.filter((i) => !i.is_deleted).toArray(),
    db.transactions.filter((t) => !t.is_deleted && t.status !== 'cancelled').toArray(),
    db.violations.filter((v) => !v.is_deleted).toArray(),
    db.management_units.filter((u) => !u.is_deleted).toArray(),
    getActiveVnDocCodeFromDb()
  ]);

  const scopedFacs = params.unitName
    ? facilities.filter((f) => (f.management_unit || '').trim() === params.unitName.trim())
    : facilities;
  const facIds = new Set(scopedFacs.map((f) => f.id));
  const spMap = new Map(species.map((s) => [s.id, s]));

  const scopedInvs = inventories.filter((i) => facIds.has(i.facility_id));
  const activeSpeciesIds = new Set(scopedInvs.map((i) => i.species_id));

  let totalInd = 0;
  let ibInd = 0;
  let iibInd = 0;
  let citesInd = 0;
  let commonInd = 0;

  for (const inv of scopedInvs) {
    const qty = inv.total || 0;
    totalInd += qty;
    const sp = spMap.get(inv.species_id);
    const vn = (sp?.vn_classification || 'Thông thường').trim();
    const cites = (sp?.cites_appendix || 'Không').trim();
    if (isHighestVnProtectionSpecies(sp, activeVnDocCode)) ibInd += qty;
    else if (vn === 'IIB') iibInd += qty;
    else commonInd += qty;
    if (cites && cites !== 'Không') citesInd += qty;
  }

  const inPeriod = (d?: string) => {
    const iso = (d || '').slice(0, 10);
    if (params.fromDate && iso && iso < params.fromDate) return false;
    if (params.toDate && iso && iso > params.toDate) return false;
    return true;
  };

  const scopedTxs = transactions.filter(
    (t) =>
      (facIds.has(t.facility_id) ||
        (t.increase_facility_id && facIds.has(t.increase_facility_id)) ||
        (t.decrease_facility_id && facIds.has(t.decrease_facility_id))) &&
      inPeriod(t.tx_date)
  );

  let txInc = 0;
  let txDec = 0;
  for (const t of scopedTxs) {
    if ((t.quantity_change || 0) >= 0) txInc += Math.abs(t.quantity_change || 0);
    else txDec += Math.abs(t.quantity_change || 0);
  }

  const scopedVios = violations.filter((v) => facIds.has(v.facility_id) && inPeriod(v.decision_date));

  const stats: PeriodicNarrativeStats = {
    active_facilities: scopedFacs.filter((f) => f.activity_status === 'Đang hoạt động').length,
    coded_facilities: scopedFacs.filter((f) => hasActiveFacilityCode(f) || hasActiveCitesCode(f)).length,
    total_species: activeSpeciesIds.size,
    total_individuals: totalInd,
    ib_individuals: ibInd,
    iib_individuals: iibInd,
    cites_individuals: citesInd,
    common_individuals: commonInd,
    tx_count: scopedTxs.length,
    tx_increase_total: txInc,
    tx_decrease_total: txDec,
    violations_count: scopedVios.length
  };

  const selectedUnit = units.find((u) => u.name.trim() === params.unitName.trim());
  const signerName = selectedUnit
    ? params.signerRole === 'head'
      ? selectedUnit.head_name || ''
      : selectedUnit.deputy_head_name || ''
    : '';
  const { dateLine } = formatReportDateLine(params.reportDate);
  const periodStr =
    params.fromDate || params.toDate
      ? ` (từ ${params.fromDate ? formatDateVN(params.fromDate) : '...'} đến ${params.toDate ? formatDateVN(params.toDate) : '...'})`
      : '';

  const narrativeFactual =
    `Tổng hợp số liệu thực tế trên địa bàn${periodStr}: có ${stats.active_facilities} cơ sở đang hoạt động ` +
    `(${stats.coded_facilities} cơ sở đã cấp mã số), nuôi ${stats.total_species} loài với tổng tồn kho ${stats.total_individuals.toLocaleString('vi-VN')} cá thể ` +
    `(Nhóm IB/Ưu tiên: ${stats.ib_individuals.toLocaleString('vi-VN')}; Nhóm IIB: ${stats.iib_individuals.toLocaleString('vi-VN')}; ` +
    `Thuộc Phụ lục CITES: ${stats.cites_individuals.toLocaleString('vi-VN')}; Thông thường: ${stats.common_individuals.toLocaleString('vi-VN')}). ` +
    `Trong kỳ ghi nhận ${stats.tx_count} giao dịch biến động đàn (tăng ${stats.tx_increase_total.toLocaleString('vi-VN')} cá thể, giảm ${stats.tx_decrease_total.toLocaleString('vi-VN')} cá thể) ` +
    `và ${stats.violations_count} quyết định xử phạt vi phạm.`;

  return {
    stats,
    draft: {
      governing_agency: 'CHI CỤC KIỂM LÂM THÀNH PHỐ HẢI PHÒNG',
      unit_name: (params.unitName || 'CHI CỤC KIỂM LÂM THÀNH PHỐ HẢI PHÒNG').toUpperCase(),
      doc_number: '',
      date_line: dateLine,
      report_title: params.reportTitle,
      recipient: 'Kính gửi: Chi cục Kiểm lâm thành phố Hải Phòng',
      narrative_factual: narrativeFactual,
      difficulties_notes: '',
      recommendations_notes: '',
      recipients_lines: ['Nơi nhận:', '- Chi cục Kiểm lâm;', '- Lưu: VT.'],
      signer_role: params.signerRole,
      signer_name: signerName
    }
  };
}

// ============================================================================
// BÁO CÁO MẪU SỐ 41 (THÔNG TƯ 65/2026/TT-BNNMT)
// Báo cáo hoạt động nuôi, trồng động vật, thực vật của từng Cơ sở nuôi
// ============================================================================

export interface Mau41AnimalRow {
  id: string;
  species_id: string;
  vietnamese_name: string;
  scientific_name: string;
  bm_duc: string;
  bm_cai: string;
  k_duc: string;
  k_cai: string;
  k_cxd: string;
  purpose: string;
  note: string;
}

export interface Mau41PlantRow {
  id: string;
  common_name: string;
  scientific_name: string;
  quantity: string;
  unit: string;
  area_ha: string;
  planting_year: string;
  purpose: string;
  note: string;
}

export interface Mau41FacilityReportDraft {
  facility_id: string;
  facility_name: string;
  facility_code: string;
  management_unit: string;
  location_date_line: string;
  report_year: string;
  report_subtitle: string;
  kinh_gui: string;
  org_or_person_name: string;
  id_or_tax_number: string;
  owner_permanent_address: string;
  facility_address: string;
  form_nuoi_sinh_san: boolean;
  form_nuoi_sinh_truong: boolean;
  form_trong_cay_nhan_tao: boolean;
  form_co_so_btddsh: boolean;
  facility_code_info: string;
  btddsh_cert_info: string;
  cites_secretariat_code_info: string;
  animals: Mau41AnimalRow[];
  plants: Mau41PlantRow[];
  recipients: string[];
  signer_title: string;
  signer_subtitle: string;
  signer_name: string;
}

export function formatMau41DateLine(isoDate?: string, locationName = 'Hải Phòng'): {
  dateLine: string;
  year: string;
} {
  const loc = (locationName || '').trim() || '... (địa danh)';
  if (!isoDate || !isoDate.trim()) {
    return {
      dateLine: `${loc}, ngày ... tháng ... năm ....`,
      year: '...'
    };
  }
  const vn = formatDateVN(isoDate);
  const m = vn.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (!m) {
    return {
      dateLine: `${loc}, ngày ... tháng ... năm ....`,
      year: '...'
    };
  }
  return {
    dateLine: `${loc}, ngày ${m[1]} tháng ${m[2]} năm ${m[3]}`,
    year: m[3]
  };
}

function joinCleanAddressParts(parts: Array<string | undefined | null>): string {
  const seen = new Set<string>();
  const out: string[] = [];
  for (const raw of parts) {
    for (const seg of String(raw || '').split(',')) {
      const t = seg.trim();
      if (!t) continue;
      const key = t.toLowerCase();
      if (seen.has(key)) continue;
      seen.add(key);
      out.push(t);
    }
  }
  return out.join(', ');
}

/**
 * Builds truthful Báo cáo Mẫu số 41 drafts directly from IndexedDB:
 * - mode === 'unit': generates 1 report per facility managed by the selected unit (or all units if unitId === '__ALL__').
 * - mode === 'facility': generates 1 report for the selected facility and auto-detects its management unit.
 */
export async function buildMau41ReportsFromDb(params: {
  mode: 'unit' | 'facility';
  unitId?: string;
  facilityId?: string;
  facilityIds?: string[];
  reportDateISO?: string;
  reportYear?: string;
  locationName?: string;
}): Promise<{
  reports: Mau41FacilityReportDraft[];
  skippedFacilities: Array<{ id: string; code: string; name: string; reasons: string[] }>;
  resolvedUnitName: string;
}> {
  const [facilities, species, facilitySpecies, inventories, units, purposes] = await Promise.all([
    db.facilities.filter((f) => !f.is_deleted).toArray(),
    db.species.filter((s) => !s.is_deleted).toArray(),
    db.facility_species.filter((fs) => !fs.is_deleted).toArray(),
    db.inventory.filter((i) => !i.is_deleted).toArray(),
    db.management_units.filter((u) => !u.is_deleted).toArray(),
    db.breeding_purposes.filter((p) => !p.is_deleted).toArray()
  ]);

  const spMap = new Map(species.map((s) => [s.id, s]));
  const purposeByCode = new Map(purposes.map((p) => [p.code.trim().toUpperCase(), p.name]));

  let targetFacs = [...facilities];
  let resolvedUnitName = 'Chi cục Kiểm lâm thành phố Hải Phòng';

  if (params.mode === 'facility') {
    const idList =
      params.facilityIds && params.facilityIds.length > 0
        ? params.facilityIds
        : params.facilityId
          ? [params.facilityId]
          : [];
    const idSet = new Set(idList);
    targetFacs = facilities.filter((f) => idSet.has(f.id));
    const distinctUnits = [...new Set(targetFacs.map((f) => f.management_unit?.trim()).filter(Boolean) as string[])];
    if (distinctUnits.length === 1) {
      resolvedUnitName = distinctUnits[0];
    }
  } else {
    const selectedUnit =
      params.unitId && params.unitId !== '__ALL__'
        ? units.find((u) => u.id === params.unitId)
        : undefined;
    if (selectedUnit) {
      resolvedUnitName = selectedUnit.name;
      const targetNorm = selectedUnit.name.trim().toLowerCase();
      targetFacs = facilities.filter((f) => (f.management_unit || '').trim().toLowerCase() === targetNorm);
    } else {
      resolvedUnitName = 'Toàn chi cục (Chi cục Kiểm lâm thành phố Hải Phòng)';
    }
  }

  targetFacs = sortFacilitiesABC(targetFacs);

  const { dateLine, year: parsedYear } = formatMau41DateLine(
    params.reportDateISO,
    params.locationName ?? 'Hải Phòng'
  );
  const reportYear = (params.reportYear || '').trim() || (parsedYear !== '...' ? parsedYear : String(new Date().getFullYear()));

  const reports: Mau41FacilityReportDraft[] = [];
  const skippedFacilities: Array<{ id: string; code: string; name: string; reasons: string[] }> = [];

  for (const f of targetFacs) {
    const reasons: string[] = [];
    if (!f.facility_name?.trim()) reasons.push('Thiếu Tên cơ sở');
    if (!f.owner_name?.trim() && !f.manager_name?.trim()) reasons.push('Thiếu Tên chủ cơ sở / người quản lý');
    if (reasons.length > 0) {
      skippedFacilities.push({
        id: f.id,
        code: getEffectiveFacilityCode(f) || f.id.slice(0, 8),
        name: f.facility_name || '(Chưa có tên cơ sở)',
        reasons
      });
      continue;
    }

    const facUnit = (f.management_unit || '').trim() || 'Chi cục Kiểm lâm thành phố Hải Phòng';
    const isOrg = ['Tổ chức', 'Doanh nghiệp'].includes((f.owner_type || '').trim());

    const orgOrPersonName = isOrg
      ? f.facility_name.trim() || f.owner_name.trim()
      : (f.owner_name || f.manager_name || f.facility_name).trim();

    const taxOrBizCode = (f.owner_tax_code || f.business_reg_number || '').trim();
    const cccdNum = (f.owner_cccd || '').trim();
    const idOrTaxNumber = isOrg
      ? taxOrBizCode
        ? `Mã số thuế: ${taxOrBizCode}`
        : cccdNum
          ? `Số định danh cá nhân: ${cccdNum}`
          : ''
      : cccdNum
        ? `Số định danh cá nhân: ${cccdNum}`
        : taxOrBizCode
          ? `Mã số thuế: ${taxOrBizCode}`
          : '';

    const ownerPermanentAddress =
      joinCleanAddressParts([
        f.owner_address_detail,
        f.owner_village,
        f.owner_commune,
        f.owner_province
      ]) || (f.owner_address || '').trim();

    const facilityAddress = joinCleanAddressParts([
      f.address_full,
      f.village,
      f.commune,
      f.province
    ]);

    // Build animal rows directly from IndexedDB inventory + facility_species
    const facInvs = inventories.filter((i) => i.facility_id === f.id);
    const facFsList = facilitySpecies.filter((fs) => fs.facility_id === f.id);
    const fsBySpId = new Map(facFsList.map((fs) => [fs.species_id, fs]));
    const spIdsSet = new Set<string>([
      ...facInvs.map((i) => i.species_id),
      ...facFsList.map((fs) => fs.species_id)
    ]);

    const animals: Mau41AnimalRow[] = [];

    for (const spId of spIdsSet) {
      const sp = spMap.get(spId);
      const inv = facInvs.find((i) => i.species_id === spId);
      const fs = fsBySpId.get(spId);
      const bmDuc = inv?.bm_duc || 0;
      const bmCai = inv?.bm_cai || 0;
      const kDuc = inv?.k_duc || 0;
      const kCai = inv?.k_cai || 0;
      const kCxd = inv?.k_cxd || 0;

      const rawTokens =
        Array.isArray(f.breeding_purposes) && f.breeding_purposes.length > 0
          ? f.breeding_purposes.map((x) => String(x || '').trim()).filter(Boolean)
          : (fs?.purpose || '')
              .split(/[,;/]+/)
              .map((tok) => tok.trim())
              .filter(Boolean);
      const livePurpose = [...new Set(rawTokens.map((tok) => purposeByCode.get(tok.toUpperCase()) || tok))].join(', ');

      animals.push({
        id: inv?.id || fs?.id || `${f.id}-${spId}`,
        species_id: spId,
        vietnamese_name: sp?.vietnamese_name || '',
        scientific_name: sp?.scientific_name || '',
        bm_duc: String(bmDuc),
        bm_cai: String(bmCai),
        k_duc: String(kDuc),
        k_cai: String(kCai),
        k_cxd: String(kCxd),
        purpose: livePurpose,
        note: ''
      });
    }

    animals.sort((a, b) => a.vietnamese_name.localeCompare(b.vietnamese_name, 'vi'));

    // Respect revoked code rule: revoked codes do NOT count as active codes!
    // Rule: For "(nếu có)" fields with no data, explicitly output "Không có"
    const activeFacCode = hasActiveFacilityCode(f) ? getEffectiveFacilityCode(f) : '';
    const activeFacCodeDate = activeFacCode && f.code_issue_date ? formatDateVN(f.code_issue_date) : '';
    const facilityCodeInfo = activeFacCode
      ? activeFacCodeDate
        ? `${activeFacCode} (ngày cấp: ${activeFacCodeDate})`
        : activeFacCode
      : 'Không có';

    const activeCitesCode = hasActiveCitesCode(f) ? getEffectiveCitesCode(f) : '';
    const activeCitesDate = activeCitesCode && f.cites_code_issue_date ? formatDateVN(f.cites_code_issue_date) : '';
    const btddshCertInfo = activeCitesCode
      ? activeCitesDate
        ? `${activeCitesCode} (ngày cấp: ${activeCitesDate})`
        : activeCitesCode
      : 'Không có';

    const secCitesCode = (f.cites_secretariat_code || '').trim();
    const secCitesDate = secCitesCode && f.cites_secretariat_issue_date ? formatDateVN(f.cites_secretariat_issue_date) : '';
    const citesSecretariatInfo = secCitesCode
      ? secCitesDate
        ? `${secCitesCode} (ngày cấp: ${secCitesDate})`
        : secCitesCode
      : 'Không có';

    // Derive facility farming forms directly from per-species `facility_species.farming_form`
    const perSpeciesForms = [
      ...new Set(facFsList.map((fs) => fs.farming_form?.trim()).filter(Boolean) as string[])
    ];
    const savedForms = perSpeciesForms;

    const defaultPlants: Mau41PlantRow[] = [
      { id: `${f.id}-pl-1`, common_name: '', scientific_name: '', quantity: '', unit: '', area_ha: '', planting_year: '', purpose: '', note: '' },
      { id: `${f.id}-pl-2`, common_name: '', scientific_name: '', quantity: '', unit: '', area_ha: '', planting_year: '', purpose: '', note: '' }
    ];

    reports.push({
      facility_id: f.id,
      facility_name: f.facility_name.trim(),
      facility_code: activeFacCode,
      management_unit: facUnit,
      location_date_line: dateLine,
      report_year: parsedYear,
      report_subtitle: `Hoạt động nuôi, trồng động vật, thực vật thuộc Danh mục loài nguy cấp, quý, hiếm, loài thuộc Phụ lục CITES,\nđộng vật rừng thông thường, năm ${parsedYear || '...'}`,
      kinh_gui: facUnit,
      org_or_person_name: orgOrPersonName,
      id_or_tax_number: idOrTaxNumber,
      owner_permanent_address: ownerPermanentAddress,
      facility_address: facilityAddress,
      // Read 100% directly from per-species `facility_species.farming_form` (NO guessing!)
      form_nuoi_sinh_san: savedForms.includes('Nuôi sinh sản'),
      form_nuoi_sinh_truong: savedForms.includes('Nuôi sinh trưởng'),
      form_trong_cay_nhan_tao: savedForms.includes('Trồng cấy nhân tạo'),
      form_co_so_btddsh: savedForms.includes('Cơ sở BTĐDSH') || savedForms.includes('Cơ sở bảo tồn đa dạng sinh học'),
      facility_code_info: facilityCodeInfo,
      btddsh_cert_info: btddshCertInfo,
      cites_secretariat_code_info: citesSecretariatInfo,
      animals,
      plants: defaultPlants,
      recipients: ['- Như trên;', '- Lưu: VT.'],
      signer_title: 'CHỦ CƠ SỞ',
      signer_subtitle: '',
      signer_name: ''
    });
  }

  return {
    reports,
    skippedFacilities,
    resolvedUnitName
  };
}
