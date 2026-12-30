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
  VerticalMergeType,
  BorderStyle,
  Footer,
  PageNumber
} from 'docx';
import {
  computeMau40Table12FromDraft,
  type Mau40DraftState
} from '../engines/reportDataEngine';
import { buildMatchingUnderline } from './excelCanvasMeasure';
import { sortFacilitiesABC } from './facilitySort';

const FONT = 'Times New Roman';

const BORDER = {
  top: { style: BorderStyle.SINGLE, size: 4, color: '000000' },
  bottom: { style: BorderStyle.SINGLE, size: 4, color: '000000' },
  left: { style: BorderStyle.SINGLE, size: 4, color: '000000' },
  right: { style: BorderStyle.SINGLE, size: 4, color: '000000' }
};

const NO_BORDER = {
  top: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  bottom: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  left: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  right: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' }
};

function cell(
  text: string,
  opts: {
    bold?: boolean;
    italic?: boolean;
    size?: number;
    characterSpacing?: number;
    align?: (typeof AlignmentType)[keyof typeof AlignmentType];
    colSpan?: number;
    rowSpan?: number;
    verticalMerge?: (typeof VerticalMergeType)[keyof typeof VerticalMergeType];
    widthPct?: number;
    keepNext?: boolean;
  } = {}
): TableCell {
  return new TableCell({
    columnSpan: opts.colSpan,
    rowSpan: opts.rowSpan,
    verticalMerge: opts.verticalMerge,
    verticalAlign: VerticalAlign.CENTER,
    borders: BORDER,
    width: opts.widthPct ? { size: opts.widthPct, type: WidthType.PERCENTAGE } : undefined,
    margins: { top: 45, bottom: 45, left: 45, right: 45 },
    children: [
      new Paragraph({
        alignment: opts.align ?? AlignmentType.CENTER,
        keepNext: Boolean(opts.keepNext),
        spacing: { before: 0, after: 0 },
        children: [
          new TextRun({
            text,
            font: FONT,
            size: opts.size ?? 19, // 9.5pt fits 15 columns cleanly on A4 landscape without clipping
            bold: Boolean(opts.bold),
            italics: Boolean(opts.italic),
            characterSpacing: opts.characterSpacing
          })
        ]
      })
    ]
  });
}

function toRoman(n: number): string {
  const map: Array<[number, string]> = [
    [10, 'X'],
    [9, 'IX'],
    [5, 'V'],
    [4, 'IV'],
    [1, 'I']
  ];
  let rem = n;
  let out = '';
  for (const [v, sym] of map) {
    while (rem >= v) {
      out += sym;
      rem -= v;
    }
  }
  return out || String(n);
}

export interface Mau40WordOptions {
  /** *Test: cỡ chữ 13 cho mọi chữ ngoài bảng & Nơi nhận + Biểu 1.2 Ghi chú dòng Tổng 1 hàng */
  testWord13AndT12?: boolean;
  /** *Test v3: Thu gọn Ghi chú & Mục đích nuôi (Bảng 1.1), Bảng 1.2 cỡ 11 & căn giữa Ghi chú, không tách cơ sở qua 2 trang */
  testV3?: boolean;
  /** *Test: đánh số trang cỡ nhỏ (trừ trang đầu) nằm trong lề dưới không ảnh hưởng bố cục nội dung */
  testPageNum?: boolean;
}

/**
 * Exports the exact WYSIWYG Báo cáo Mẫu số 40 draft to Word (.docx), A4 Landscape, narrow margins,
 * Times New Roman, vertical-middle centered tables, and dynamic Hạt trưởng / Phó Hạt trưởng signature.
 */
export async function exportMau40Word(
  draft: Mau40DraftState,
  fileName: string,
  options: Mau40WordOptions = {}
): Promise<void> {
  const testOn = options.testWord13AndT12 !== false;
  const testV3On = options.testV3 ?? (draft.test_v3_enabled !== false);
  const testPageNum = options.testPageNum !== false;
  const hdrSize = testOn ? 26 : 22; // 13pt vs 11pt
  const titleSize = testOn ? 26 : 28; // 13pt vs 14pt
  const subSize = testOn ? 26 : 24; // 13pt vs 12pt
  const secSize = testOn ? 26 : 23; // 13pt vs 11.5pt
  const tblTitleSize = testOn ? 26 : 22; // 13pt vs 11pt
  const sigSize = testOn ? 26 : 24; // 13pt vs 12pt

  const t12 = computeMau40Table12FromDraft(draft.table11_rows, draft.table12_notes);
  const docNumText = draft.include_doc_number
    ? `Số: ${draft.doc_number?.trim() ? `${draft.doc_number.trim()}` : '          '}${draft.doc_suffix || '/BC-HKL'}`
    : '';

  // Header 2-column borderless table (Left: Governing agency + Unit + Doc number; Right: Motto + Date)
  const headerTable = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        children: [
          new TableCell({
            borders: NO_BORDER,
            width: { size: 49, type: WidthType.PERCENTAGE },
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { after: 20 },
                children: [
                  new TextRun({
                    text: draft.governing_agency,
                    font: FONT,
                    size: hdrSize,
                    characterSpacing: (draft.governing_agency || '').length >= 38 ? -10 : undefined
                  })
                ]
              }),
              new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { after: 20 },
                children: [new TextRun({ text: draft.unit_name, font: FONT, bold: true, size: hdrSize })]
              }),
              new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { after: 30 },
                children: [new TextRun({ text: '──────────', font: FONT, size: 18, color: '000000' })]
              }),
              ...(docNumText
                ? [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: docNumText, font: FONT, size: hdrSize })]
                    })
                  ]
                : [])
            ]
          }),
          new TableCell({
            borders: NO_BORDER,
            width: { size: 51, type: WidthType.PERCENTAGE },
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { after: 20 },
                children: [new TextRun({ text: 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', font: FONT, bold: true, size: hdrSize })]
              }),
              new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { after: 20 },
                children: [new TextRun({ text: 'Độc lập - Tự do - Hạnh phúc', font: FONT, bold: true, size: hdrSize })]
              }),
              new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { after: 30 },
                children: [
                  new TextRun({
                    text: buildMatchingUnderline('Độc lập - Tự do - Hạnh phúc', {
                      fontName: FONT,
                      fontSizePt: hdrSize / 2,
                      bold: true
                    }),
                    font: FONT,
                    size: hdrSize,
                    color: '000000'
                  })
                ]
              }),
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [new TextRun({ text: draft.date_line, font: FONT, italics: true, size: hdrSize })]
              })
            ]
          })
        ]
      })
    ]
  });

  // Build Table 1.1 — EXACT 3-tier header matching Excel Mẫu 40 (cols 12 & 13 share parent header "Cơ sở được Ban Thư ký CITES cấp mã số, cơ sở BTĐDSH")
  // *Test v3: tighten Mục đích nuôi (5.5%) & Ghi chú (5.5%) to widen Mã số cơ sở nuôi, trồng (9.5%, no wrap) & Mã số/GCN BTĐDSH (10%, 2 lines)
  const wCol11 = testV3On ? 9.5 : 7;
  const wCol12 = testV3On ? 10 : 8.5;
  const wCol13 = testV3On ? 6.5 : 7.5;
  const wCol14 = testV3On ? 5.5 : 7;
  const wCol15 = testV3On ? 5.5 : 7;

  const t11Rows: TableRow[] = [
    new TableRow({
      tableHeader: true,
      cantSplit: true,
      children: [
        cell('TT', { bold: true, rowSpan: 3, widthPct: 3 }),
        cell('Họ tên và địa chỉ của chủ nuôi', { bold: true, rowSpan: 3, widthPct: 11 }),
        cell('Tên loài nuôi', { bold: true, colSpan: 2, widthPct: 21 }),
        cell('Tổng', { bold: true, rowSpan: 3, widthPct: 6 }),
        cell('Bố mẹ', { bold: true, colSpan: 2, widthPct: 8 }),
        cell('Các cá thể khác', { bold: true, colSpan: 3, widthPct: 14 }),
        cell('Mã số cơ sở nuôi, trồng (1)', { bold: true, rowSpan: 3, widthPct: wCol11 }),
        cell('Cơ sở được Ban Thư ký CITES cấp mã số, cơ sở BTĐDSH', { bold: true, colSpan: 2, rowSpan: 2, widthPct: wCol12 + wCol13 }),
        cell('Mục đích nuôi (2)', { bold: true, rowSpan: 3, widthPct: wCol14 }),
        cell('Ghi chú', { bold: true, rowSpan: 3, widthPct: wCol15 })
      ]
    }),
    new TableRow({
      tableHeader: true,
      cantSplit: true,
      children: [
        cell('Tên tiếng Việt', { bold: true, rowSpan: 2, widthPct: 10.5 }),
        cell('Tên khoa học', { bold: true, rowSpan: 2, widthPct: 10.5 }),
        cell('Đực', { bold: true, rowSpan: 2, widthPct: 4 }),
        cell('Cái', { bold: true, rowSpan: 2, widthPct: 4 }),
        cell('Đực', { bold: true, rowSpan: 2, widthPct: 4 }),
        cell('Cái', { bold: true, rowSpan: 2, widthPct: 4 }),
        cell('Chưa xác định được giới tính', { bold: true, rowSpan: 2, widthPct: 6 })
      ]
    }),
    new TableRow({
      tableHeader: true,
      cantSplit: true,
      children: [
        cell('Mã số/ GCN cơ sở BTĐDSH số', { bold: true, widthPct: wCol12 }),
        cell('Ngày cấp', { bold: true, widthPct: wCol13 })
      ]
    }),
    new TableRow({
      tableHeader: true,
      cantSplit: true,
      children: ['1', '2', '3', '4', '5=6+7+8+9+10', '6', '7', '8', '9', '10', '11', '12', '13', '14', '15'].map(
        (lbl, i) => cell(lbl, { italic: true, size: i === 4 ? 14 : 18 })
      )
    })
  ];

  // Group Table 1.1 by Commune -> Village
  const commMap = new Map<string, Map<string, typeof draft.table11_rows>>();
  for (const row of draft.table11_rows) {
    const c = row.commune || '(Chưa có Xã/Phường)';
    const v = row.village || '(Chưa có Thôn/TDP)';
    if (!commMap.has(c)) commMap.set(c, new Map());
    const vMap = commMap.get(c)!;
    if (!vMap.has(v)) vMap.set(v, []);
    vMap.get(v)!.push(row);
  }

  let commIdx = 0;
  if (draft.table11_rows.length === 0) {
    t11Rows.push(
      new TableRow({
        children: [cell('Không phát sinh', { italic: true, colSpan: 15 })]
      })
    );
  } else {
    for (const [commName, vMap] of commMap.entries()) {
      const commLetter = `${String.fromCharCode(65 + (commIdx % 26))}.`;
      commIdx++;
      t11Rows.push(
        new TableRow({
          cantSplit: true,
          children: [
            cell(commLetter, { bold: true }),
            cell(commName, { bold: true, align: AlignmentType.LEFT, colSpan: 14 })
          ]
        })
      );
      let villIdx = 0;
      for (const [villName, rows] of vMap.entries()) {
        villIdx++;
        t11Rows.push(
          new TableRow({
            cantSplit: true,
            children: [
              cell(`${toRoman(villIdx)}.`, { bold: true, italic: true }),
              cell(villName, { bold: true, italic: true, align: AlignmentType.LEFT, colSpan: 14 })
            ]
          })
        );
        // Group rows of same facility & sort identically with PDF/Excel via sortFacilitiesABC
        const byFac = new Map<string, typeof rows>();
        for (const r of rows) {
          const fid = r.facility_id || r.id;
          if (!byFac.has(fid)) byFac.set(fid, []);
          byFac.get(fid)!.push(r);
        }
        const sortedFacGroups = sortFacilitiesABC(
          [...byFac.values()].map((facRows) => ({
            owner_name: facRows[0]?.owner_and_address || '',
            facility_name: facRows[0]?.owner_and_address || '',
            facRows
          }))
        );
        let facStt = 0;
        for (const { facRows } of sortedFacGroups) {
          facStt++;
          const first = facRows[0];
          const isMulti = facRows.length > 1;
          facRows.forEach((r, idx) => {
            const vMerge = isMulti
              ? idx === 0
                ? VerticalMergeType.RESTART
                : VerticalMergeType.CONTINUE
              : undefined;
            const bmD = r.is_growth_only ? '' : r.bm_duc;
            const bmC = r.is_growth_only ? '' : r.bm_cai;
            const sum =
              (Number(bmD) || 0) +
              (Number(bmC) || 0) +
              (Number(r.k_duc) || 0) +
              (Number(r.k_cai) || 0) +
              (Number(r.k_cxd) || 0);
            const hasAnyNum = [bmD, bmC, r.k_duc, r.k_cai, r.k_cxd].some((x) => String(x || '').trim() !== '');
            const keepWithNext = testV3On && isMulti && idx < facRows.length - 1;
            t11Rows.push(
              new TableRow({
                cantSplit: true,
                children: [
                  cell(idx === 0 ? String(facStt) : '', { verticalMerge: vMerge, keepNext: keepWithNext }),
                  cell(idx === 0 ? first.owner_and_address : '', { align: AlignmentType.LEFT, verticalMerge: vMerge, keepNext: keepWithNext }),
                  cell(r.vietnamese_name, { align: AlignmentType.LEFT, keepNext: keepWithNext }),
                  cell(r.scientific_name, { italic: true, align: AlignmentType.LEFT, keepNext: keepWithNext }),
                  cell(hasAnyNum ? sum.toLocaleString('vi-VN') : '', { bold: true, keepNext: keepWithNext }),
                  cell(bmD, { keepNext: keepWithNext }),
                  cell(bmC, { keepNext: keepWithNext }),
                  cell(r.k_duc, { keepNext: keepWithNext }),
                  cell(r.k_cai, { keepNext: keepWithNext }),
                  cell(r.k_cxd, { keepNext: keepWithNext }),
                  cell(idx === 0 ? first.facility_code : '', { verticalMerge: vMerge, keepNext: keepWithNext }),
                  cell(idx === 0 ? first.cites_code : '', { verticalMerge: vMerge, keepNext: keepWithNext }),
                  cell(idx === 0 ? first.issue_date : '', { verticalMerge: vMerge, keepNext: keepWithNext }),
                  cell(r.purpose_symbol, { keepNext: keepWithNext }),
                  cell(idx === 0 ? first.note : '', { align: AlignmentType.LEFT, verticalMerge: vMerge, keepNext: keepWithNext })
                ]
              })
            );
          });
        }
      }
    }
  }

  // Table 1.2: *Test v3 -> entire table font size 11pt (22 half-pt) + Ghi chú centered horizontally & vertically!
  const t12Widths = testOn ? [4.5, 23.5, 23.5, 12, 12.5, 24] : [5, 24, 24, 14, 14, 19];
  const t12Size = testV3On ? 22 : 19; // 11pt vs 9.5pt
  const t12NoteAlign = testV3On ? AlignmentType.CENTER : AlignmentType.LEFT;
  const rawTotalNote = draft.table12_total_note ?? t12.autoTotalNote;
  const finalTotalNote = testOn
    ? rawTotalNote.replace(/\(\s*có\s+/gi, '(')
    : rawTotalNote;

  const t12Rows: TableRow[] = [
    new TableRow({
      tableHeader: true,
      cantSplit: true,
      children: [
        cell('TT', { bold: true, size: t12Size, widthPct: t12Widths[0] }),
        cell('Tên tiếng Việt', { bold: true, size: t12Size, widthPct: t12Widths[1] }),
        cell('Tên khoa học', { bold: true, size: t12Size, widthPct: t12Widths[2] }),
        cell('Tổng số cá thể', { bold: true, size: t12Size, widthPct: t12Widths[3] }),
        cell('Tổng số cơ sở nuôi', { bold: true, size: t12Size, widthPct: t12Widths[4] }),
        cell('Ghi chú', { bold: true, size: t12Size, widthPct: t12Widths[5] })
      ]
    }),
    new TableRow({
      tableHeader: true,
      cantSplit: true,
      children: ['1', '2', '3', '4', '5', '6'].map((n) => cell(n, { italic: true, size: t12Size }))
    }),
    new TableRow({
      cantSplit: true,
      children: [
        cell('I', { bold: true, size: t12Size }),
        cell('Loài thuộc Danh mục nguy cấp, quý, hiếm / Phụ lục CITES', { bold: true, size: t12Size, align: AlignmentType.LEFT, colSpan: 5 })
      ]
    }),
    ...t12.groupI.map((row, idx) =>
      new TableRow({
        cantSplit: true,
        children: [
          cell(String(idx + 1), { size: t12Size }),
          cell(row.vietnamese_name, { align: AlignmentType.LEFT, size: t12Size }),
          cell(row.scientific_name, { italic: true, align: AlignmentType.LEFT, size: t12Size }),
          cell(row.total_individuals.toLocaleString('vi-VN'), { size: t12Size }),
          cell(row.total_facilities.toLocaleString('vi-VN'), { size: t12Size }),
          cell(row.note, { align: t12NoteAlign, size: t12Size })
        ]
      })
    ),
    new TableRow({
      cantSplit: true,
      children: [
        cell('II', { bold: true, size: t12Size }),
        cell('Động vật rừng thông thường', { bold: true, size: t12Size, align: AlignmentType.LEFT, colSpan: 5 })
      ]
    }),
    ...t12.groupII.map((row, idx) =>
      new TableRow({
        cantSplit: true,
        children: [
          cell(String(idx + 1), { size: t12Size }),
          cell(row.vietnamese_name, { align: AlignmentType.LEFT, size: t12Size }),
          cell(row.scientific_name, { italic: true, align: AlignmentType.LEFT, size: t12Size }),
          cell(row.total_individuals.toLocaleString('vi-VN'), { size: t12Size }),
          cell(row.total_facilities.toLocaleString('vi-VN'), { size: t12Size }),
          cell(row.note, { align: t12NoteAlign, size: t12Size })
        ]
      })
    ),
    new TableRow({
      cantSplit: true,
      children: [
        cell('Tổng', { bold: true, size: t12Size, colSpan: 3 }),
        cell(t12.totalIndividuals.toLocaleString('vi-VN'), { bold: true, size: t12Size }),
        cell(t12.totalFacilities.toLocaleString('vi-VN'), { bold: true, size: t12Size }),
        cell(finalTotalNote, {
          align: t12NoteAlign,
          italic: true,
          size: 21, // 10.5pt ưu tiên riêng cho ô Ghi chú dòng Tổng để gọn 1 dòng (toàn bảng 1.2 vẫn 11pt = 22)
          characterSpacing: testOn ? -8 : undefined
        })
      ]
    })
  ];

  // Section II (Planting)
  const sec2Table = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        tableHeader: true,
        children: [
          cell('TT', { bold: true }),
          cell('Họ tên, địa chỉ chủ trồng', { bold: true }),
          cell('Tên phổ thông', { bold: true }),
          cell('Tên khoa học', { bold: true }),
          cell('Số lượng', { bold: true }),
          cell('Đơn vị tính', { bold: true }),
          cell('Diện tích (ha)', { bold: true }),
          cell('Năm trồng', { bold: true }),
          cell('Mã số cơ sở', { bold: true }),
          cell('Mã CITES / BTĐDSH', { bold: true }),
          cell('Ngày cấp', { bold: true }),
          cell('Mục đích', { bold: true }),
          cell('Ghi chú', { bold: true })
        ]
      }),
      ...(draft.section2_rows.length
        ? draft.section2_rows.map((r, i) => {
            const has = Boolean(r.owner_name.trim() || r.common_name.trim());
            return new TableRow({
              children: [
                cell(has ? String(i + 1) : ''),
                cell(r.owner_name, { align: AlignmentType.LEFT }),
                cell(r.common_name, { align: AlignmentType.LEFT }),
                cell(r.scientific_name, { italic: true, align: AlignmentType.LEFT }),
                cell(r.quantity),
                cell(r.unit),
                cell(r.area_ha),
                cell(r.plant_year),
                cell(r.facility_code),
                cell(r.cites_code),
                cell(r.issue_date),
                cell(r.purpose),
                cell(r.note, { align: AlignmentType.LEFT })
              ]
            });
          })
        : [new TableRow({ children: [cell('Không phát sinh', { italic: true, colSpan: 13 })] })])
    ]
  });

  // Section III (Wild harvest)
  const sec3Table = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        tableHeader: true,
        children: [
          cell('TT', { bold: true }),
          cell('Tên tổ chức, cá nhân', { bold: true }),
          cell('Địa chỉ', { bold: true }),
          cell('Tên phổ thông', { bold: true }),
          cell('Tên khoa học', { bold: true }),
          cell('Loại mẫu vật', { bold: true }),
          cell('Số lượng', { bold: true }),
          cell('Đơn vị tính', { bold: true }),
          cell('Địa điểm khai thác', { bold: true }),
          cell('Ghi chú', { bold: true })
        ]
      }),
      ...(draft.section3_rows.length
        ? draft.section3_rows.map((r, i) => {
            const has = Boolean(r.org_name.trim() || r.common_name.trim());
            return new TableRow({
              children: [
                cell(has ? String(i + 1) : ''),
                cell(r.org_name, { align: AlignmentType.LEFT }),
                cell(r.org_address, { align: AlignmentType.LEFT }),
                cell(r.common_name, { align: AlignmentType.LEFT }),
                cell(r.scientific_name, { italic: true, align: AlignmentType.LEFT }),
                cell(r.specimen_type),
                cell(r.quantity),
                cell(r.unit),
                cell(r.location, { align: AlignmentType.LEFT }),
                cell(r.note, { align: AlignmentType.LEFT })
              ]
            });
          })
        : [new TableRow({ children: [cell('Không phát sinh', { italic: true, colSpan: 10 })] })])
    ]
  });

  // Footer (Nơi nhận tiến sang phải 5 ký tự + Dynamic Hạt trưởng / Phó Hạt trưởng cách tên 6 dòng trống để ký)
  const sixBlankSignLines = Array.from({ length: 6 }, () =>
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 0, after: 0 },
      children: [new TextRun({ text: '', font: FONT, size: sigSize })]
    })
  );

  const sigTitleLines = (
    draft.signer_title_text ||
    (draft.signer_role === 'deputy' ? 'KT. HẠT TRƯỞNG\nPHÓ HẠT TRƯỞNG' : 'HẠT TRƯỞNG')
  )
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);

  const sigChildren: Paragraph[] = [
    ...sigTitleLines.map(
      (line, idx) =>
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: idx === sigTitleLines.length - 1 ? 0 : 20 },
          children: [new TextRun({ text: line, font: FONT, bold: true, size: sigSize })]
        })
    ),
    ...sixBlankSignLines,
    new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [new TextRun({ text: draft.signer_name || '', font: FONT, bold: true, size: sigSize })]
    })
  ];

  const footerTable = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        children: [
          new TableCell({
            borders: NO_BORDER,
            width: { size: 50, type: WidthType.PERCENTAGE },
            children: (draft.recipients_lines || ['Nơi nhận:', '- Như trên;', '- Lưu: VT.']).map(
              (line, idx) =>
                new Paragraph({
                  indent: { left: 860 },
                  spacing: { after: 20 },
                  children: [
                    new TextRun({
                      text: line,
                      font: FONT,
                      bold: idx === 0,
                      italics: idx === 0,
                      size: idx === 0 ? 22 : 20
                    })
                  ]
                })
            )
          }),
          new TableCell({
            borders: NO_BORDER,
            width: { size: 50, type: WidthType.PERCENTAGE },
            children: sigChildren
          })
        ]
      })
    ]
  });

  const doc = new Document({
    sections: [
      {
        properties: {
          titlePage: testPageNum,
          page: {
            size: { orientation: PageOrientation.LANDSCAPE },
            margin: { top: 560, bottom: 560, left: 500, right: 500, footer: 200 }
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
                        font: FONT,
                        size: 17,
                        color: '333333'
                      })
                    ]
                  })
                ]
              })
            }
          : undefined,
        children: [
          headerTable,
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { before: 120, after: 40 },
            children: [new TextRun({ text: draft.report_title || 'BÁO CÁO', font: FONT, bold: true, size: titleSize })]
          }),
          ...(draft.report_subtitle || '').split(/\r?\n/).map(
            (subLine, idx, arr) =>
              new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { after: idx === arr.length - 1 ? 30 : 15 },
                children: [new TextRun({ text: subLine, font: FONT, bold: true, size: subSize })]
              })
          ),
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 200 },
            children: [new TextRun({ text: '──────────────', font: FONT, size: 18, color: '000000' })]
          }),
          ...(() => {
            const rawLines = (draft.recipient || '').split(/\r?\n/).filter((l) => l.trim());
            if (rawLines.length > 1 && /^kính gửi\s*:/i.test(rawLines[0].trim())) {
              const firstRight = rawLines[0].replace(/^kính gửi\s*:\s*/i, '').trim();
              const restRight = rawLines.slice(1).map((l) => l.trim());
              return [
                new Table({
                  alignment: AlignmentType.CENTER,
                  width: { size: 68, type: WidthType.PERCENTAGE },
                  rows: [
                    new TableRow({
                      children: [
                        new TableCell({
                          borders: NO_BORDER,
                          width: { size: 18, type: WidthType.PERCENTAGE },
                          children: [
                            new Paragraph({
                              alignment: AlignmentType.RIGHT,
                              spacing: { after: 20 },
                              children: [new TextRun({ text: 'Kính gửi:\u00A0\u00A0', font: FONT, size: subSize })]
                            })
                          ]
                        }),
                        new TableCell({
                          borders: NO_BORDER,
                          width: { size: 82, type: WidthType.PERCENTAGE },
                          children: [firstRight, ...restRight].map(
                            (line, idx, arr) =>
                              new Paragraph({
                                alignment: AlignmentType.LEFT,
                                spacing: { after: idx === arr.length - 1 ? 120 : 20 },
                                children: [new TextRun({ text: line, font: FONT, size: subSize })]
                              })
                          )
                        })
                      ]
                    })
                  ]
                })
              ];
            }
            return [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { after: 120 },
                children: [new TextRun({ text: draft.recipient, font: FONT, size: subSize })]
              })
            ];
          })(),
          new Paragraph({
            alignment: AlignmentType.JUSTIFIED,
            spacing: { before: 60, after: 40 },
            children: [new TextRun({ text: draft.section1_title, font: FONT, bold: true, size: secSize })]
          }),
          new Paragraph({
            alignment: AlignmentType.JUSTIFIED,
            spacing: { after: 60 },
            children: [new TextRun({ text: draft.table11_title, font: FONT, bold: true, size: tblTitleSize })]
          }),
          new Table({ width: { size: 100, type: WidthType.PERCENTAGE }, rows: t11Rows }),
          new Paragraph({
            alignment: AlignmentType.JUSTIFIED,
            spacing: { before: 140, after: 60 },
            children: [new TextRun({ text: draft.table12_title, font: FONT, bold: true, size: tblTitleSize })]
          }),
          new Table({ width: { size: 100, type: WidthType.PERCENTAGE }, rows: t12Rows }),
          new Paragraph({
            alignment: AlignmentType.JUSTIFIED,
            spacing: { before: 140, after: 60 },
            children: [new TextRun({ text: draft.section2_title, font: FONT, bold: true, size: secSize })]
          }),
          sec2Table,
          new Paragraph({
            alignment: AlignmentType.JUSTIFIED,
            spacing: { before: 140, after: 60 },
            children: [new TextRun({ text: draft.section3_title, font: FONT, bold: true, size: secSize })]
          }),
          sec3Table,
          new Paragraph({ spacing: { before: 140, after: 0 }, children: [] }),
          footerTable
        ]
      }
    ]
  });

  const blob = await Packer.toBlob(doc);
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}
