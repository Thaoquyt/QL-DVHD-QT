import ExcelJS from 'exceljs';
import { applyCanvasAutoFitToWorksheet, buildMatchingUnderline } from './excelCanvasMeasure';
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
  VerticalAlign,
  BorderStyle,
  Footer,
  PageNumber
} from 'docx';
import type { Mau41FacilityReportDraft } from '../engines/reportDataEngine';

const FONT_NAME = 'Times New Roman';

const THIN_BORDER: Partial<ExcelJS.Borders> = {
  top: { style: 'thin', color: { argb: 'FF000000' } },
  bottom: { style: 'thin', color: { argb: 'FF000000' } },
  left: { style: 'thin', color: { argb: 'FF000000' } },
  right: { style: 'thin', color: { argb: 'FF000000' } }
};

function estimateWrappedLines(text: string, colWidthChars: number, fontSizePt = 12): number {
  const s = String(text ?? '');
  if (!s.trim()) return 1;
  // Scale effective char capacity by font size (Times New Roman 12pt baseline)
  const effectiveChars = Math.max(4, Math.floor((colWidthChars * 11.2) / Math.max(8, fontSizePt)));
  let total = 0;
  for (const para of s.split(/\r?\n/)) {
    if (!para.length) {
      total += 1;
      continue;
    }
    const words = para.split(/\s+/);
    let lineLen = 0;
    let lines = 1;
    for (const w of words) {
      if (lineLen === 0) {
        if (w.length > effectiveChars) {
          lines += Math.floor((w.length - 1) / effectiveChars);
          lineLen = w.length % effectiveChars || effectiveChars;
        } else {
          lineLen = w.length;
        }
      } else if (lineLen + 1 + w.length <= effectiveChars) {
        lineLen += 1 + w.length;
      } else {
        lines += 1;
        if (w.length > effectiveChars) {
          lines += Math.floor((w.length - 1) / effectiveChars);
          lineLen = w.length % effectiveChars || effectiveChars;
        } else {
          lineLen = w.length;
        }
      }
    }
    total += lines;
  }
  return Math.max(1, total);
}

function sanitizeSheetName(raw: string, used: Set<string>, idx: number): string {
  const cleaned = String(raw || `CoSo_${idx + 1}`)
    .replace(/[\\/?*[\]:]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, 28);
  let candidate = cleaned || `CoSo_${idx + 1}`;
  let suffix = 2;
  while (used.has(candidate.toLowerCase())) {
    const tag = ` (${suffix++})`;
    candidate = `${cleaned.slice(0, 31 - tag.length)}${tag}`;
  }
  used.add(candidate.toLowerCase());
  return candidate;
}

function parseNumOrEmpty(val: string): number | '' {
  const t = String(val ?? '').trim();
  if (!t) return '';
  const n = Number(t);
  return Number.isFinite(n) ? n : '';
}

function triggerDownload(blob: Blob, fileName: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}

export interface Mau41ExportOptions {
  /** *Thử nghiệm: cỡ chữ 13 cho mọi ô ngoài bảng biểu và ngoài khối Nơi nhận */
  expFont13?: boolean;
  /** *Thử nghiệm: dùng canvas.measureText() căn sát độ rộng & chiều cao ô */
  useCanvasMeasure?: boolean;
  /** *Test v3: Trừ cột Tên loài nuôi giữ nguyên, các cột khác căn giữa trên dưới & trái phải; 1 cơ sở không tách qua 2 trang */
  testV3?: boolean;
  /** *Test: đánh số trang cỡ nhỏ (trừ trang đầu) nằm trong lề dưới không ảnh hưởng bố cục nội dung */
  testPageNum?: boolean;
}

/**
 * Exports 1 or many Báo cáo Mẫu số 41 (TT 65/2026/TT-BNNMT) to a single ExcelJS workbook (.xlsx):
 * - 1 sheet per facility, A4 Landscape, narrow margins, fitToWidth = 1.
 * - 100% cells vertical-middle + wrapText, uniform 1-line row height, dynamic =SUM(E:I) formulas.
 */
export async function exportMau41Excel(
  reports: Mau41FacilityReportDraft[],
  fileName: string,
  options: Mau41ExportOptions = {}
): Promise<void> {
  if (!reports.length) return;
  const exp13 = options.expFont13 !== false;
  const testV3On = options.testV3 !== false;
  const bodySize = exp13 ? 13 : 12;
  const titleSize = exp13 ? 13 : 14;
  const dividerSize = exp13 ? 13 : 11;

  const wb = new ExcelJS.Workbook();
  wb.creator = 'QL_DVHD';
  wb.created = new Date();

  // 11 columns A..K proportioned for crisp A4 landscape fit (col D wide enough for "4=5+6+7+8+9" on 1 line)
  const COL_WIDTHS = [5, 22, 23, 12, 6.5, 6.5, 6.5, 6.5, 12.5, 18.5, 16];
  const TOTAL_WIDTH = COL_WIDTHS.reduce((a, b) => a + b, 0);
  const usedNames = new Set<string>();

  for (let rIdx = 0; rIdx < reports.length; rIdx++) {
    const rep = reports[rIdx];
    const sheetName =
      reports.length === 1
        ? 'Báo cáo Mẫu 41'
        : sanitizeSheetName(rep.facility_name, usedNames, rIdx);

    const ws = wb.addWorksheet(sheetName, {
      pageSetup: {
        paperSize: 9, // A4
        orientation: 'landscape',
        fitToPage: true,
        fitToWidth: 1,
        fitToHeight: testV3On && rep.animals.length <= 14 && rep.plants.length <= 6 ? 1 : 0,
        horizontalCentered: true,
        margins: {
          left: 0.25,
          right: 0.25,
          top: 0.25,
          bottom: 0.25,
          header: 0.15,
          footer: 0.15
        }
      },
      views: [{ showGridLines: true }]
    });

    COL_WIDTHS.forEach((w, i) => {
      ws.getColumn(i + 1).width = w;
    });

    let r = 1;

    const addFullRow = (
      text: string,
      opts: {
        size?: number;
        bold?: boolean;
        italic?: boolean;
        align?: 'left' | 'center' | 'right';
        indent?: number;
        minHeight?: number;
      } = {}
    ) => {
      ws.mergeCells(r, 1, r, 11);
      const cell = ws.getCell(r, 1);
      cell.value = text;
      cell.font = {
        name: FONT_NAME,
        size: opts.size ?? 12,
        bold: Boolean(opts.bold),
        italic: Boolean(opts.italic)
      };
      cell.alignment = {
        horizontal: opts.align ?? 'left',
        vertical: 'middle',
        wrapText: true,
        indent: opts.indent
      };
      const lines = estimateWrappedLines(text, TOTAL_WIDTH - 4, opts.size ?? 12);
      const lineH = (opts.size ?? 12) >= 13 ? 17 : 15;
      ws.getRow(r).height = Math.max(opts.minHeight ?? 19, lines * lineH + 4);
      r++;
    };

    // --- HEADER ---
    addFullRow('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', { size: 13, bold: true, align: 'center', minHeight: 20 });
    addFullRow('Độc lập - Tự do - Hạnh phúc', { size: 13, bold: true, align: 'center', minHeight: 19 });
    addFullRow(
      buildMatchingUnderline('Độc lập - Tự do - Hạnh phúc', { fontName: FONT_NAME, fontSizePt: 13, bold: true }),
      { size: 13, align: 'center', minHeight: 14 }
    );
    // Shift location/date line 5 characters to the left using 5 trailing non-breaking spaces
    addFullRow(`${rep.location_date_line}\u00A0\u00A0\u00A0\u00A0\u00A0`, { size: bodySize, italic: true, align: 'right', minHeight: 19 });

    addFullRow('BÁO CÁO', { size: titleSize, bold: true, align: 'center', minHeight: 22 });
    addFullRow(
      rep.report_subtitle ||
        `Hoạt động nuôi, trồng động vật, thực vật thuộc Danh mục loài nguy cấp, quý, hiếm, loài thuộc Phụ lục CITES,\nđộng vật rừng thông thường, năm ${rep.report_year || '...'}`,
      { size: 13, bold: true, align: 'center', minHeight: 36 }
    );
    const dividerRowIdx = r;
    addFullRow('──────────────', { size: dividerSize, align: 'center', minHeight: 20 });
    const kinhGuiRowIdx = r;
    addFullRow(`Kính gửi: ${rep.kinh_gui || '........................................'}`, {
      size: bodySize,
      bold: false,
      align: 'center',
      minHeight: 24
    });
    ws.getCell(kinhGuiRowIdx, 1).alignment = { horizontal: 'center', vertical: 'bottom', wrapText: true };

    // --- SECTION I ---
    addFullRow('I. THÔNG TIN TỔ CHỨC, CÁ NHÂN BÁO CÁO', { size: bodySize, bold: true, minHeight: 21 });
    addFullRow('1. Tên và địa chỉ:', { size: bodySize, bold: true, minHeight: 19 });
    addFullRow(`- Tên tổ chức/ Họ và tên cá nhân: ${rep.org_or_person_name || '........................................'}`, {
      size: bodySize
    });
    addFullRow(
      `- Số định danh cá nhân/Hộ chiếu (đối với cá nhân)/ Mã số thuế/ Mã số doanh nghiệp (đối với tổ chức): ${rep.id_or_tax_number || '........................................'}`,
      { size: bodySize }
    );
    addFullRow(
      `- Địa chỉ trụ sở chính (đối với tổ chức)/ địa chỉ thường trú (đối với cá nhân): ${rep.owner_permanent_address || '........................................'}`,
      { size: bodySize }
    );
    addFullRow(`2. Địa chỉ cơ sở nuôi, cơ sở trồng: ${rep.facility_address || '........................................'}`, {
      size: bodySize,
      bold: false
    });
    const cb = (v: boolean) => (v ? '☑' : '☐');
    addFullRow(
      `3. Hình thức nuôi, trồng:   ${cb(rep.form_nuoi_sinh_san)} Nuôi sinh sản      ${cb(rep.form_nuoi_sinh_truong)} Nuôi sinh trưởng      ${cb(rep.form_trong_cay_nhan_tao)} Trồng cấy nhân tạo      ${cb(rep.form_co_so_btddsh)} Cơ sở bảo tồn đa dạng sinh học`,
      { size: bodySize }
    );
    addFullRow('4. Mã số cơ sở nuôi, trồng/ Giấy chứng nhận cơ sở bảo tồn:', { size: bodySize, bold: true, minHeight: 19 });
    addFullRow(
      `- Mã số cơ sở nuôi, trồng và ngày cấp (nếu có): ${rep.facility_code_info?.trim() || 'Không có'}`,
      { size: bodySize }
    );
    addFullRow(
      `- Số Giấy chứng nhận cơ sở bảo tồn đa dạng sinh học và ngày cấp đối với cơ sở bảo tồn đa dạng sinh học (nếu có): ${rep.btddsh_cert_info?.trim() || 'Không có'}`,
      { size: bodySize }
    );
    addFullRow(
      `- Mã số do Ban Thư ký CITES cấp cho cơ sở nuôi, cơ sở trồng loài thuộc Phụ lục I CITES để xuất khẩu vì mục đích thương mại và ngày cấp (nếu có): ${rep.cites_secretariat_code_info?.trim() || 'Không có'}`,
      { size: bodySize }
    );

    ws.getRow(r).height = 8;
    r++;

    // --- SECTION II: ANIMALS TABLE (11 columns A..K) ---
    if (exp13) {
      addFullRow(
        'II. SỐ LƯỢNG ĐỘNG VẬT NGUY CẤP, QUÝ, HIẾM, PHỤ LỤC CITES, ĐỘNG VẬT RỪNG THÔNG THƯỜNG HIỆN ĐANG NUÔI TẠI CƠ SỞ',
        { size: 13, bold: true, minHeight: 22 }
      );
    } else {
      ws.mergeCells(r, 1, r, 11);
      const sec2Cell = ws.getCell(r, 1);
      sec2Cell.value =
        'II. SỐ LƯỢNG ĐỘNG VẬT NGUY CẤP, QUÝ, HIẾM, PHỤ LỤC CITES, ĐỘNG VẬT RỪNG THÔNG THƯỜNG HIỆN ĐANG NUÔI TẠI CƠ SỞ';
      sec2Cell.font = { name: FONT_NAME, size: 10, bold: true };
      sec2Cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: false };
      ws.getRow(r).height = 20;
      r++;
    }

    const h1Row = r;
    const h2Row = r + 1;
    const numRow = r + 2;

    ws.mergeCells(h1Row, 1, h2Row, 1); // TT
    ws.mergeCells(h1Row, 2, h1Row, 3); // Tên loài nuôi
    ws.mergeCells(h1Row, 4, h2Row, 4); // Tổng
    ws.mergeCells(h1Row, 5, h1Row, 6); // Bố mẹ
    ws.mergeCells(h1Row, 7, h1Row, 9); // Các cá thể khác
    ws.mergeCells(h1Row, 10, h2Row, 10); // Mục đích nuôi
    ws.mergeCells(h1Row, 11, h2Row, 11); // Ghi chú

    const h1Values: Array<[number, string]> = [
      [1, 'TT'],
      [2, 'Tên loài nuôi'],
      [4, 'Tổng'],
      [5, 'Bố mẹ'],
      [7, 'Các cá thể khác'],
      [10, 'Mục đích nuôi'],
      [11, 'Ghi chú']
    ];
    for (const [col, val] of h1Values) {
      ws.getCell(h1Row, col).value = val;
    }

    const h2Values: Array<[number, string]> = [
      [2, 'Tên tiếng Việt'],
      [3, 'Tên khoa học'],
      [5, 'Đực'],
      [6, 'Cái'],
      [7, 'Đực'],
      [8, 'Cái'],
      [9, 'Chưa xác định được giới tính']
    ];
    for (const [col, val] of h2Values) {
      ws.getCell(h2Row, col).value = val;
    }

    const colNumLabels = ['1', '2', '3', '4=5+6+7+8+9', '5', '6', '7', '8', '9', '10', '11'];
    colNumLabels.forEach((lbl, idx) => {
      const c = ws.getCell(numRow, idx + 1);
      c.value = lbl;
      c.font = { name: FONT_NAME, size: idx === 3 ? 9 : 11, italic: true };
      c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: idx !== 3 };
      c.border = THIN_BORDER;
    });

    for (let rr = h1Row; rr <= h2Row; rr++) {
      for (let cc = 1; cc <= 11; cc++) {
        const c = ws.getCell(rr, cc);
        c.font = { name: FONT_NAME, size: 12, bold: true };
        c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        c.border = THIN_BORDER;
      }
    }
    ws.getRow(h1Row).height = 20;
    ws.getRow(h2Row).height = Math.max(24, estimateWrappedLines('Chưa xác định được giới tính', COL_WIDTHS[8], 12) * 14 + 4);
    ws.getRow(numRow).height = 18;
    r += 3;

    const animalRows = rep.animals.length > 0 ? rep.animals : [
      { id: 'empty-1', species_id: '', vietnamese_name: '', scientific_name: '', bm_duc: '', bm_cai: '', k_duc: '', k_cai: '', k_cxd: '', purpose: '', note: '' }
    ];

    const SINGLE_LINE_ROW_HEIGHT = 19;

    animalRows.forEach((row, idx) => {
      const isEmptyPlaceholder = !row.vietnamese_name.trim() && !row.scientific_name.trim();
      const bmD = parseNumOrEmpty(row.bm_duc);
      const bmC = parseNumOrEmpty(row.bm_cai);
      const kD = parseNumOrEmpty(row.k_duc);
      const kC = parseNumOrEmpty(row.k_cai);
      const kU = parseNumOrEmpty(row.k_cxd);
      const numericTotal =
        (typeof bmD === 'number' ? bmD : 0) +
        (typeof bmC === 'number' ? bmC : 0) +
        (typeof kD === 'number' ? kD : 0) +
        (typeof kC === 'number' ? kC : 0) +
        (typeof kU === 'number' ? kU : 0);

      ws.getCell(r, 1).value = isEmptyPlaceholder ? '' : idx + 1;
      ws.getCell(r, 2).value = row.vietnamese_name;
      ws.getCell(r, 3).value = row.scientific_name;
      ws.getCell(r, 4).value = isEmptyPlaceholder ? '' : { formula: `SUM(E${r}:I${r})`, result: numericTotal };
      ws.getCell(r, 5).value = isEmptyPlaceholder ? '' : bmD;
      ws.getCell(r, 6).value = isEmptyPlaceholder ? '' : bmC;
      ws.getCell(r, 7).value = isEmptyPlaceholder ? '' : kD;
      ws.getCell(r, 8).value = isEmptyPlaceholder ? '' : kC;
      ws.getCell(r, 9).value = isEmptyPlaceholder ? '' : kU;
      ws.getCell(r, 10).value = row.purpose;
      ws.getCell(r, 11).value = row.note;

      let maxLines = 1;
      const textChecks: Array<[number, string]> = [
        [1, row.vietnamese_name],
        [2, row.scientific_name],
        [9, row.purpose],
        [10, row.note]
      ];
      for (const [colIdx, txt] of textChecks) {
        const l = estimateWrappedLines(txt, COL_WIDTHS[colIdx], 12);
        if (l > maxLines) maxLines = l;
      }

      for (let cc = 1; cc <= 11; cc++) {
        const c = ws.getCell(r, cc);
        const isNumCol = cc === 1 || (cc >= 4 && cc <= 9);
        const isSpeciesNameCol = cc === 2 || cc === 3;
        c.font = {
          name: FONT_NAME,
          size: 12,
          italic: cc === 3,
          bold: cc === 4
        };
        c.alignment = {
          horizontal: testV3On ? (isSpeciesNameCol ? 'left' : 'center') : (isNumCol ? 'center' : 'left'),
          vertical: 'middle',
          wrapText: true
        };
        if (isNumCol && cc !== 1 && typeof c.value === 'number') {
          c.numFmt = '#,##0';
        } else if (cc === 4 && typeof c.value === 'object' && c.value !== null) {
          c.numFmt = '#,##0';
        }
        c.border = THIN_BORDER;
      }

      ws.getRow(r).height = maxLines <= 1 ? SINGLE_LINE_ROW_HEIGHT : maxLines * 14.5 + 5;
      r++;
    });

    ws.getRow(r).height = 10;
    r++;

    // --- SECTION III: PLANTS TABLE (9 logical columns mapped across A..K to align edge-to-edge!) ---
    addFullRow('III. SỐ LƯỢNG THỰC VẬT NGUY CẤP, QUÝ, HIẾM, PHỤ LỤC CITES ĐANG TRỒNG TẠI CƠ SỞ', {
      size: bodySize,
      bold: true,
      minHeight: 21
    });

    const ph1 = r;
    const ph2 = r + 1;
    const pnum = r + 2;

    ws.mergeCells(ph1, 1, ph2, 1); // TT (col 1)
    ws.mergeCells(ph1, 2, ph1, 3); // Loài thực vật trồng (cols 2-3)
    ws.mergeCells(ph1, 4, ph1, 8); // Số lượng trồng hiện tại (cols 4-8)
    ws.mergeCells(ph2, 5, ph2, 6); // Đơn vị tính (cols 5-6)
    ws.mergeCells(ph2, 7, ph2, 8); // Diện tích (ha) (cols 7-8)
    ws.mergeCells(ph1, 9, ph2, 9); // Năm trồng (col 9)
    ws.mergeCells(ph1, 10, ph2, 10); // Mục đích trồng (col 10)
    ws.mergeCells(ph1, 11, ph2, 11); // Ghi chú (col 11)

    ws.getCell(ph1, 1).value = 'TT';
    ws.getCell(ph1, 2).value = 'Loài thực vật trồng';
    ws.getCell(ph1, 4).value = 'Số lượng trồng hiện tại';
    ws.getCell(ph1, 9).value = 'Năm trồng';
    ws.getCell(ph1, 10).value = 'Mục đích trồng';
    ws.getCell(ph1, 11).value = 'Ghi chú';

    ws.getCell(ph2, 2).value = 'Tên phổ thông';
    ws.getCell(ph2, 3).value = 'Tên khoa học';
    ws.getCell(ph2, 4).value = 'Số lượng';
    ws.getCell(ph2, 5).value = 'Đơn vị tính';
    ws.getCell(ph2, 7).value = 'Diện tích (ha)';

    ws.mergeCells(pnum, 5, pnum, 6);
    ws.mergeCells(pnum, 7, pnum, 8);
    const pNumCols: Array<[number, string]> = [
      [1, '1'],
      [2, '2'],
      [3, '3'],
      [4, '4'],
      [5, '5'],
      [7, '6'],
      [9, '7'],
      [10, '8'],
      [11, '9']
    ];
    for (const [col, lbl] of pNumCols) {
      ws.getCell(pnum, col).value = lbl;
    }

    for (let rr = ph1; rr <= ph2; rr++) {
      for (let cc = 1; cc <= 11; cc++) {
        const c = ws.getCell(rr, cc);
        c.font = { name: FONT_NAME, size: 12, bold: true };
        c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        c.border = THIN_BORDER;
      }
    }
    for (let cc = 1; cc <= 11; cc++) {
      const c = ws.getCell(pnum, cc);
      c.font = { name: FONT_NAME, size: 11, italic: true };
      c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      c.border = THIN_BORDER;
    }
    ws.getRow(ph1).height = 20;
    ws.getRow(ph2).height = 22;
    ws.getRow(pnum).height = 18;
    r += 3;

    const plantRows = rep.plants.length > 0 ? rep.plants : [
      { id: 'p-1', common_name: '', scientific_name: '', quantity: '', unit: '', area_ha: '', planting_year: '', purpose: '', note: '' },
      { id: 'p-2', common_name: '', scientific_name: '', quantity: '', unit: '', area_ha: '', planting_year: '', purpose: '', note: '' }
    ];

    plantRows.forEach((prow, idx) => {
      const hasData = Boolean(prow.common_name.trim() || prow.scientific_name.trim() || prow.quantity.trim());
      ws.mergeCells(r, 5, r, 6);
      ws.mergeCells(r, 7, r, 8);

      ws.getCell(r, 1).value = hasData ? idx + 1 : '';
      ws.getCell(r, 2).value = prow.common_name;
      ws.getCell(r, 3).value = prow.scientific_name;
      ws.getCell(r, 4).value = hasData ? parseNumOrEmpty(prow.quantity) : '';
      ws.getCell(r, 5).value = prow.unit;
      ws.getCell(r, 7).value = prow.area_ha;
      ws.getCell(r, 9).value = prow.planting_year;
      ws.getCell(r, 10).value = prow.purpose;
      ws.getCell(r, 11).value = prow.note;

      let maxLines = 1;
      for (const [colIdx, txt] of [
        [1, prow.common_name],
        [2, prow.scientific_name],
        [9, prow.purpose],
        [10, prow.note]
      ] as Array<[number, string]>) {
        const l = estimateWrappedLines(txt, COL_WIDTHS[colIdx], 12);
        if (l > maxLines) maxLines = l;
      }

      for (let cc = 1; cc <= 11; cc++) {
        const c = ws.getCell(r, cc);
        const isCenter = testV3On
          ? cc !== 2 && cc !== 3
          : cc === 1 || cc === 4 || cc === 5 || cc === 7 || cc === 9;
        c.font = { name: FONT_NAME, size: 12, italic: cc === 3 };
        c.alignment = { horizontal: isCenter ? 'center' : 'left', vertical: 'middle', wrapText: true };
        c.border = THIN_BORDER;
      }

      ws.getRow(r).height = maxLines <= 1 ? SINGLE_LINE_ROW_HEIGHT : maxLines * 14.5 + 5;
      r++;
    });

    ws.getRow(r).height = 12;
    r++;

    // --- FOOTER: Nơi nhận lùi về bên trái 5 ký tự (gộp A:B, căn giữa lùi trái 5 ký tự), CHỦ CƠ SỞ ---
    const footerStart = r;
    ws.mergeCells(footerStart, 1, footerStart, 2);
    const nrTitle = ws.getCell(footerStart, 1);
    nrTitle.value = 'Nơi nhận:\u00A0\u00A0\u00A0\u00A0\u00A0';
    nrTitle.font = { name: FONT_NAME, size: 12, bold: true, italic: true };
    nrTitle.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };

    ws.mergeCells(footerStart, 7, footerStart, 11);
    const sigTitle = ws.getCell(footerStart, 7);
    sigTitle.value = (rep.signer_title || 'CHỦ CƠ SỞ').toUpperCase();
    sigTitle.font = { name: FONT_NAME, size: 13, bold: true };
    sigTitle.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    ws.getRow(footerStart).height = 20;

    const recipients = rep.recipients.length ? rep.recipients : ['- Như trên;', '- Lưu: VT.'];
    recipients.forEach((line, idx) => {
      const rr = footerStart + 1 + idx;
      ws.mergeCells(rr, 1, rr, 2);
      const rc = ws.getCell(rr, 1);
      rc.value = `${line}\u00A0\u00A0\u00A0\u00A0\u00A0`;
      rc.font = { name: FONT_NAME, size: 11 };
      rc.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      ws.getRow(rr).height = 17;
    });

    // Always refine row heights & compact col widths with real canvas.measureText()
    applyCanvasAutoFitToWorksheet(ws, {
      colCount: 11,
      singleLineRowHeight: 19,
      preserveRows: new Set([dividerRowIdx, kinhGuiRowIdx]),
      maxColWidthBoost: 3
    });
  }

  const buf = await wb.xlsx.writeBuffer();
  triggerDownload(
    new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
    fileName
  );
}

const DOCX_BORDER = {
  top: { style: BorderStyle.SINGLE, size: 4, color: '000000' },
  bottom: { style: BorderStyle.SINGLE, size: 4, color: '000000' },
  left: { style: BorderStyle.SINGLE, size: 4, color: '000000' },
  right: { style: BorderStyle.SINGLE, size: 4, color: '000000' }
};

const DOCX_NO_BORDER = {
  top: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  bottom: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  left: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  right: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' }
};

function makeCell(
  text: string,
  opts: {
    bold?: boolean;
    italic?: boolean;
    size?: number; // half-points (e.g. 22 = 11pt, 24 = 12pt)
    align?: (typeof AlignmentType)[keyof typeof AlignmentType];
    colSpan?: number;
    rowSpan?: number;
    widthPct?: number;
  } = {}
): TableCell {
  return new TableCell({
    columnSpan: opts.colSpan,
    rowSpan: opts.rowSpan,
    verticalAlign: VerticalAlign.CENTER,
    borders: DOCX_BORDER,
    width: opts.widthPct ? { size: opts.widthPct, type: WidthType.PERCENTAGE } : undefined,
    margins: { top: 60, bottom: 60, left: 70, right: 70 },
    children: [
      new Paragraph({
        alignment: opts.align ?? AlignmentType.CENTER,
        spacing: { before: 0, after: 0 },
        children: [
          new TextRun({
            text,
            font: FONT_NAME,
            size: opts.size ?? 22,
            bold: Boolean(opts.bold),
            italics: Boolean(opts.italic)
          })
        ]
      })
    ]
  });
}

/**
 * Exports 1 or many Báo cáo Mẫu số 41 (TT 65/2026/TT-BNNMT) to a Word (.docx) document.
 * Each facility starts on a clean new page (landscape A4, narrow margins, Times New Roman).
 */
export async function exportMau41Word(
  reports: Mau41FacilityReportDraft[],
  fileName: string,
  options: Mau41ExportOptions = {}
): Promise<void> {
  if (!reports.length) return;
  const exp13 = options.expFont13 !== false;
  const testV3On = options.testV3 !== false;
  const testPageNum = options.testPageNum !== false;
  const bodyHalfPt = exp13 ? 26 : 24; // 13pt vs 12pt
  const titleHalfPt = exp13 ? 26 : 28; // 13pt vs 14pt

  const sections = reports.map((rep) => {
    const cb = (v: boolean) => (v ? '☑' : '☐');
    const children: Array<Paragraph | Table> = [
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 40 },
        children: [new TextRun({ text: 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', font: FONT_NAME, bold: true, size: 26 })]
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 20 },
        children: [new TextRun({ text: 'Độc lập - Tự do - Hạnh phúc', font: FONT_NAME, bold: true, size: 26 })]
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 80 },
        children: [
          new TextRun({
            text: buildMatchingUnderline('Độc lập - Tự do - Hạnh phúc', {
              fontName: FONT_NAME,
              fontSizePt: 13,
              bold: true
            }),
            font: FONT_NAME,
            size: 26
          })
        ]
      }),
      new Paragraph({
        alignment: AlignmentType.RIGHT,
        indent: { right: 500 },
        spacing: { after: 120 },
        children: [new TextRun({ text: rep.location_date_line, font: FONT_NAME, italics: true, size: bodyHalfPt })]
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 40 },
        children: [new TextRun({ text: 'BÁO CÁO', font: FONT_NAME, bold: true, size: titleHalfPt })]
      }),
      ...(
        rep.report_subtitle ||
        `Hoạt động nuôi, trồng động vật, thực vật thuộc Danh mục loài nguy cấp, quý, hiếm, loài thuộc Phụ lục CITES,\nđộng vật rừng thông thường, năm ${rep.report_year || '...'}`
      )
        .split(/\r?\n/)
        .map(
          (line, idx, arr) =>
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { after: idx === arr.length - 1 ? 40 : 20 },
              children: [
                new TextRun({
                  text: line,
                  font: FONT_NAME,
                  bold: true,
                  size: 26
                })
              ]
            })
        ),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 220 },
        children: [new TextRun({ text: '──────────────', font: FONT_NAME, size: exp13 ? 26 : 20, color: '000000' })]
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 140 },
        children: [new TextRun({ text: `Kính gửi: ${rep.kinh_gui || '........................................'}`, font: FONT_NAME, size: bodyHalfPt })]
      }),
      // Section I
      new Paragraph({
        spacing: { before: 60, after: 60 },
        children: [new TextRun({ text: 'I. THÔNG TIN TỔ CHỨC, CÁ NHÂN BÁO CÁO', font: FONT_NAME, bold: true, size: bodyHalfPt })]
      }),
      new Paragraph({
        spacing: { after: 40 },
        children: [new TextRun({ text: '1. Tên và địa chỉ:', font: FONT_NAME, bold: true, size: bodyHalfPt })]
      }),
      new Paragraph({
        alignment: AlignmentType.JUSTIFIED,
        spacing: { after: 40 },
        children: [new TextRun({ text: `- Tên tổ chức/ Họ và tên cá nhân: ${rep.org_or_person_name || '........................................'}`, font: FONT_NAME, size: bodyHalfPt })]
      }),
      new Paragraph({
        alignment: AlignmentType.JUSTIFIED,
        spacing: { after: 40 },
        children: [
          new TextRun({
            text: `- Số định danh cá nhân/Hộ chiếu (đối với cá nhân)/ Mã số thuế/ Mã số doanh nghiệp (đối với tổ chức): ${rep.id_or_tax_number || '........................................'}`,
            font: FONT_NAME,
            size: bodyHalfPt
          })
        ]
      }),
      new Paragraph({
        alignment: AlignmentType.JUSTIFIED,
        spacing: { after: 60 },
        children: [
          new TextRun({
            text: `- Địa chỉ trụ sở chính (đối với tổ chức)/ địa chỉ thường trú (đối với cá nhân): ${rep.owner_permanent_address || '........................................'}`,
            font: FONT_NAME,
            size: bodyHalfPt
          })
        ]
      }),
      new Paragraph({
        alignment: AlignmentType.JUSTIFIED,
        spacing: { after: 60 },
        children: [
          new TextRun({ text: '2. Địa chỉ cơ sở nuôi, cơ sở trồng: ', font: FONT_NAME, bold: true, size: bodyHalfPt }),
          new TextRun({ text: rep.facility_address || '........................................', font: FONT_NAME, size: bodyHalfPt })
        ]
      }),
      new Paragraph({
        spacing: { after: 60 },
        children: [
          new TextRun({ text: '3. Hình thức nuôi, trồng:   ', font: FONT_NAME, bold: true, size: bodyHalfPt }),
          new TextRun({
            text: `${cb(rep.form_nuoi_sinh_san)} Nuôi sinh sản      ${cb(rep.form_nuoi_sinh_truong)} Nuôi sinh trưởng      ${cb(rep.form_trong_cay_nhan_tao)} Trồng cấy nhân tạo      ${cb(rep.form_co_so_btddsh)} Cơ sở bảo tồn đa dạng sinh học`,
            font: FONT_NAME,
            size: bodyHalfPt
          })
        ]
      }),
      new Paragraph({
        spacing: { after: 40 },
        children: [new TextRun({ text: '4. Mã số cơ sở nuôi, trồng/ Giấy chứng nhận cơ sở bảo tồn:', font: FONT_NAME, bold: true, size: bodyHalfPt })]
      }),
      new Paragraph({
        alignment: AlignmentType.JUSTIFIED,
        spacing: { after: 40 },
        children: [
          new TextRun({
            text: `- Mã số cơ sở nuôi, trồng và ngày cấp (nếu có): ${rep.facility_code_info?.trim() || 'Không có'}`,
            font: FONT_NAME,
            size: bodyHalfPt
          })
        ]
      }),
      new Paragraph({
        alignment: AlignmentType.JUSTIFIED,
        spacing: { after: 40 },
        children: [
          new TextRun({
            text: `- Số Giấy chứng nhận cơ sở bảo tồn đa dạng sinh học và ngày cấp đối với cơ sở bảo tồn đa dạng sinh học (nếu có): ${rep.btddsh_cert_info?.trim() || 'Không có'}`,
            font: FONT_NAME,
            size: bodyHalfPt
          })
        ]
      }),
      new Paragraph({
        alignment: AlignmentType.JUSTIFIED,
        spacing: { after: 140 },
        children: [
          new TextRun({
            text: `- Mã số do Ban Thư ký CITES cấp cho cơ sở nuôi, cơ sở trồng loài thuộc Phụ lục I CITES để xuất khẩu vì mục đích thương mại và ngày cấp (nếu có): ${rep.cites_secretariat_code_info?.trim() || 'Không có'}`,
            font: FONT_NAME,
            size: bodyHalfPt
          })
        ]
      }),

      // Section II - Animals
      new Paragraph({
        spacing: { before: 100, after: 80 },
        children: [
          new TextRun({
            text: 'II. SỐ LƯỢNG ĐỘNG VẬT NGUY CẤP, QUÝ, HIẾM, PHỤ LỤC CITES, ĐỘNG VẬT RỪNG THÔNG THƯỜNG HIỆN ĐANG NUÔI TẠI CƠ SỞ',
            font: FONT_NAME,
            bold: true,
            size: bodyHalfPt
          })
        ]
      })
    ];

    const animalData = rep.animals.length
      ? rep.animals
      : [{ id: 'e1', species_id: '', vietnamese_name: '', scientific_name: '', bm_duc: '', bm_cai: '', k_duc: '', k_cai: '', k_cxd: '', purpose: '', note: '' }];

    const animalTable = new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({
          tableHeader: true,
          children: [
            makeCell('TT', { bold: true, rowSpan: 2, widthPct: 4 }),
            makeCell('Tên loài nuôi', { bold: true, colSpan: 2, widthPct: 32 }),
            makeCell('Tổng', { bold: true, rowSpan: 2, widthPct: 8 }),
            makeCell('Bố mẹ', { bold: true, colSpan: 2, widthPct: 10 }),
            makeCell('Các cá thể khác', { bold: true, colSpan: 3, widthPct: 20 }),
            makeCell('Mục đích nuôi', { bold: true, rowSpan: 2, widthPct: 14 }),
            makeCell('Ghi chú', { bold: true, rowSpan: 2, widthPct: 12 })
          ]
        }),
        new TableRow({
          tableHeader: true,
          children: [
            makeCell('Tên tiếng Việt', { bold: true, widthPct: 16 }),
            makeCell('Tên khoa học', { bold: true, widthPct: 16 }),
            makeCell('Đực', { bold: true, widthPct: 5 }),
            makeCell('Cái', { bold: true, widthPct: 5 }),
            makeCell('Đực', { bold: true, widthPct: 5 }),
            makeCell('Cái', { bold: true, widthPct: 5 }),
            makeCell('Chưa xác định được giới tính', { bold: true, widthPct: 10 })
          ]
        }),
        new TableRow({
          tableHeader: true,
          children: ['1', '2', '3', '4=5+6+7+8+9', '5', '6', '7', '8', '9', '10', '11'].map((n, i) =>
            makeCell(n, { italic: true, size: i === 3 ? 18 : 20 })
          )
        }),
        ...animalData.map((row, idx) => {
          const isEmpty = !row.vietnamese_name.trim() && !row.scientific_name.trim();
          const sum =
            (Number(row.bm_duc) || 0) +
            (Number(row.bm_cai) || 0) +
            (Number(row.k_duc) || 0) +
            (Number(row.k_cai) || 0) +
            (Number(row.k_cxd) || 0);
          return new TableRow({
            cantSplit: testV3On,
            children: [
              makeCell(isEmpty ? '' : String(idx + 1)),
              makeCell(row.vietnamese_name, { align: AlignmentType.LEFT }),
              makeCell(row.scientific_name, { italic: true, align: AlignmentType.LEFT }),
              makeCell(isEmpty ? '' : sum.toLocaleString('vi-VN'), { bold: true }),
              makeCell(isEmpty ? '' : row.bm_duc),
              makeCell(isEmpty ? '' : row.bm_cai),
              makeCell(isEmpty ? '' : row.k_duc),
              makeCell(isEmpty ? '' : row.k_cai),
              makeCell(isEmpty ? '' : row.k_cxd),
              makeCell(row.purpose, { align: testV3On ? AlignmentType.CENTER : AlignmentType.LEFT }),
              makeCell(row.note, { align: testV3On ? AlignmentType.CENTER : AlignmentType.LEFT })
            ]
          });
        })
      ]
    });
    children.push(animalTable);

    // Section III - Plants
    children.push(
      new Paragraph({
        spacing: { before: 180, after: 80 },
        children: [
          new TextRun({
            text: 'III. SỐ LƯỢNG THỰC VẬT NGUY CẤP, QUÝ, HIẾM, PHỤ LỤC CITES ĐANG TRỒNG TẠI CƠ SỞ',
            font: FONT_NAME,
            bold: true,
            size: bodyHalfPt
          })
        ]
      })
    );

    const plantData = rep.plants.length
      ? rep.plants
      : [
          { id: 'p1', common_name: '', scientific_name: '', quantity: '', unit: '', area_ha: '', planting_year: '', purpose: '', note: '' },
          { id: 'p2', common_name: '', scientific_name: '', quantity: '', unit: '', area_ha: '', planting_year: '', purpose: '', note: '' }
        ];

    const plantTable = new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({
          tableHeader: true,
          children: [
            makeCell('TT', { bold: true, rowSpan: 2, widthPct: 4 }),
            makeCell('Loài thực vật trồng', { bold: true, colSpan: 2, widthPct: 32 }),
            makeCell('Số lượng trồng hiện tại', { bold: true, colSpan: 3, widthPct: 28 }),
            makeCell('Năm trồng', { bold: true, rowSpan: 2, widthPct: 10 }),
            makeCell('Mục đích trồng', { bold: true, rowSpan: 2, widthPct: 14 }),
            makeCell('Ghi chú', { bold: true, rowSpan: 2, widthPct: 12 })
          ]
        }),
        new TableRow({
          tableHeader: true,
          children: [
            makeCell('Tên phổ thông', { bold: true, widthPct: 16 }),
            makeCell('Tên khoa học', { bold: true, widthPct: 16 }),
            makeCell('Số lượng', { bold: true, widthPct: 9 }),
            makeCell('Đơn vị tính', { bold: true, widthPct: 9 }),
            makeCell('Diện tích (ha)', { bold: true, widthPct: 10 })
          ]
        }),
        new TableRow({
          tableHeader: true,
          children: ['1', '2', '3', '4', '5', '6', '7', '8', '9'].map((n) => makeCell(n, { italic: true, size: 20 }))
        }),
        ...plantData.map((prow, idx) => {
          const hasData = Boolean(prow.common_name.trim() || prow.scientific_name.trim() || prow.quantity.trim());
          return new TableRow({
            cantSplit: testV3On,
            children: [
              makeCell(hasData ? String(idx + 1) : ''),
              makeCell(prow.common_name, { align: AlignmentType.LEFT }),
              makeCell(prow.scientific_name, { italic: true, align: AlignmentType.LEFT }),
              makeCell(prow.quantity),
              makeCell(prow.unit),
              makeCell(prow.area_ha),
              makeCell(prow.planting_year),
              makeCell(prow.purpose, { align: testV3On ? AlignmentType.CENTER : AlignmentType.LEFT }),
              makeCell(prow.note, { align: testV3On ? AlignmentType.CENTER : AlignmentType.LEFT })
            ]
          });
        })
      ]
    });
    children.push(plantTable);

    // Footer table (borderless layout: Nơi nhận lùi về bên trái 5 ký tự, CHỦ CƠ SỞ on right without subtitle/name)
    const recipients = rep.recipients.length ? rep.recipients : ['- Như trên;', '- Lưu: VT.'];
    children.push(new Paragraph({ spacing: { before: 140, after: 0 }, children: [] }));
    const footerTable = new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({
          children: [
            new TableCell({
              borders: DOCX_NO_BORDER,
              width: { size: 20, type: WidthType.PERCENTAGE },
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { after: 30 },
                  children: [new TextRun({ text: 'Nơi nhận:', font: FONT_NAME, bold: true, italics: true, size: 24 })]
                }),
                ...recipients.map(
                  (line) =>
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      spacing: { after: 20 },
                      children: [new TextRun({ text: line, font: FONT_NAME, size: 22 })]
                    })
                )
              ]
            }),
            new TableCell({
              borders: DOCX_NO_BORDER,
              width: { size: 30, type: WidthType.PERCENTAGE },
              children: [new Paragraph({ children: [] })]
            }),
            new TableCell({
              borders: DOCX_NO_BORDER,
              width: { size: 50, type: WidthType.PERCENTAGE },
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { after: 20 },
                  children: [
                    new TextRun({
                      text: (rep.signer_title || 'CHỦ CƠ SỞ').toUpperCase(),
                      font: FONT_NAME,
                      bold: true,
                      size: 26
                    })
                  ]
                })
              ]
            })
          ]
        })
      ]
    });
    children.push(footerTable);

    return {
      properties: {
        titlePage: testPageNum,
        page: {
          size: { orientation: PageOrientation.LANDSCAPE },
          margin: { top: 680, bottom: 680, left: 680, right: 680, footer: 240 }
        }
      },
      footers: testPageNum
        ? {
            first: new Footer({ children: [] }),
            default: new Footer({
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 0 },
                  children: [
                    new TextRun({
                      children: [PageNumber.CURRENT],
                      font: FONT_NAME,
                      size: 17,
                      color: '333333'
                    })
                  ]
                })
              ]
            })
          }
        : undefined,
      children
    };
  });

  const doc = new Document({ sections });
  const blob = await Packer.toBlob(doc);
  triggerDownload(blob, fileName);
}
