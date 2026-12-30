import pdfMake from 'pdfmake/build/pdfmake';
import type { Content, TDocumentDefinitions, TableCell } from 'pdfmake/interfaces';
import {
  computeMau40Table12FromDraft,
  type Mau40DraftState,
  type Mau41FacilityReportDraft
} from '../engines/reportDataEngine';
import { sortFacilitiesABC } from './facilitySort';
import { resolvePublicUrl } from './publicUrl';

const FONT_NAME = 'Tinos';
const FONT_FILES = {
  normal: 'Tinos-Regular.ttf',
  bold: 'Tinos-Bold.ttf',
  italics: 'Tinos-Italic.ttf',
  bolditalics: 'Tinos-BoldItalic.ttf'
} as const;

let tinosLoadedPromise: Promise<void> | null = null;

function arrayBufferToBase64(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer);
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const slice = bytes.subarray(i, Math.min(i + chunkSize, bytes.length));
    binary += String.fromCharCode.apply(null, Array.from(slice));
  }
  return btoa(binary);
}

/**
 * Loads the 4 local Vietnamese Unicode Tinos TTF files from `public/fonts/` once and registers
 * them into pdfMake's virtual filesystem (100% offline, 0 VND, works on Windows/tablet/mobile & GitHub Pages).
 */
async function ensureTinosPdfFonts(): Promise<void> {
  if (tinosLoadedPromise) return tinosLoadedPromise;
  tinosLoadedPromise = (async () => {
    const vfs: Record<string, string> = { ...((pdfMake as any).vfs || {}) };
    const entries = Object.values(FONT_FILES);

    await Promise.all(
      entries.map(async (fileName) => {
        if (vfs[fileName]) return;
        const res = await fetch(resolvePublicUrl(`fonts/${fileName}`));
        if (!res.ok) {
          throw new Error(`Không thể tải font PDF "${fileName}" (HTTP ${res.status})`);
        }
        const buf = await res.arrayBuffer();
        vfs[fileName] = arrayBufferToBase64(buf);
      })
    );

    if (typeof (pdfMake as any).addVirtualFileSystem === 'function') {
      (pdfMake as any).addVirtualFileSystem(vfs);
    } else {
      (pdfMake as any).vfs = vfs;
    }

    const tinosFontDef = {
      [FONT_NAME]: {
        normal: FONT_FILES.normal,
        bold: FONT_FILES.bold,
        italics: FONT_FILES.italics,
        bolditalics: FONT_FILES.bolditalics
      }
    };
    if (typeof (pdfMake as any).addFonts === 'function') {
      (pdfMake as any).addFonts(tinosFontDef);
    } else {
      (pdfMake as any).fonts = {
        ...((pdfMake as any).fonts || {}),
        ...tinosFontDef
      };
    }
  })().catch((err) => {
    tinosLoadedPromise = null;
    throw err;
  });
  return tinosLoadedPromise;
}

async function downloadPdfDoc(docDefinition: TDocumentDefinitions, fileName: string): Promise<void> {
  const pdfDoc = pdfMake.createPdf(docDefinition) as any;
  const blob: Blob = await pdfDoc.getBlob();
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 2000);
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

const BORDERED_TABLE_LAYOUT = {
  hLineWidth: () => 0.6,
  vLineWidth: () => 0.6,
  hLineColor: () => '#000000',
  vLineColor: () => '#000000',
  paddingLeft: () => 2.5,
  paddingRight: () => 2.5,
  paddingTop: () => 2.5,
  paddingBottom: () => 2.5
};

const NO_BORDER_LAYOUT = {
  hLineWidth: () => 0,
  vLineWidth: () => 0,
  paddingLeft: () => 0,
  paddingRight: () => 0,
  paddingTop: () => 0,
  paddingBottom: () => 0
};

function makeCell(
  text: string,
  opts: {
    bold?: boolean;
    italics?: boolean;
    fontSize?: number;
    alignment?: 'left' | 'center' | 'right' | 'justify';
    colSpan?: number;
    rowSpan?: number;
    fillColor?: string;
    margin?: [number, number, number, number];
  } = {}
): TableCell {
  const c: any = {
    text,
    bold: Boolean(opts.bold),
    italics: Boolean(opts.italics),
    fontSize: opts.fontSize ?? 9,
    alignment: opts.alignment ?? 'center',
    verticalAlignment: 'middle'
  };
  if (opts.colSpan && opts.colSpan > 1) c.colSpan = opts.colSpan;
  if (opts.rowSpan && opts.rowSpan > 1) c.rowSpan = opts.rowSpan;
  if (opts.fillColor) c.fillColor = opts.fillColor;
  if (opts.margin) c.margin = opts.margin;
  return c;
}

/**
 * Renders "Kính gửi:" using a centered 2-column borderless table when there are multiple lines
 * so the two leading "-" dashes align 100% vertically identical to Word!
 */
function buildKinhGuiBlock(rawRecipient: string, fontSize: number): Content {
  const lines = String(rawRecipient || '')
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);

  if (lines.length <= 1) {
    return {
      text: lines[0] || 'Kính gửi: ........................................',
      fontSize,
      alignment: 'center',
      margin: [0, 3, 0, 8]
    };
  }

  const firstClean = lines[0].replace(/^kính\s*gửi\s*:\s*/i, '').trim();
  const restLines = [firstClean, ...lines.slice(1)].filter(Boolean);

  return {
    margin: [0, 3, 0, 8],
    columns: [
      { width: '*', text: '' },
      {
        width: 'auto',
        layout: NO_BORDER_LAYOUT,
        table: {
          widths: ['auto', 'auto'],
          body: [
            [
              {
                text: 'Kính gửi:',
                fontSize,
                alignment: 'left',
                margin: [0, 0, 6, 0]
              },
              {
                stack: restLines.map((line) => ({
                  text: line,
                  fontSize,
                  alignment: 'left',
                  margin: [0, 0, 0, 1.5]
                }))
              }
            ]
          ]
        }
      },
      { width: '*', text: '' }
    ]
  };
}

function buildCenterRule(widthPt: number, marginTop = 2, marginBottom = 4): Content {
  return {
    alignment: 'center',
    margin: [0, marginTop, 0, marginBottom],
    canvas: [
      {
        type: 'line',
        x1: 0,
        y1: 0,
        x2: widthPt,
        y2: 0,
        lineWidth: 0.9,
        lineColor: '#000000'
      }
    ]
  };
}

function buildVectorCheckbox(checked: boolean): any {
  const shapes: any[] = [
    {
      type: 'rect',
      x: 0,
      y: 1.5,
      w: 8.5,
      h: 8.5,
      lineWidth: 0.8,
      lineColor: '#000000'
    }
  ];
  if (checked) {
    shapes.push(
      { type: 'line', x1: 1.8, y1: 6.0, x2: 3.8, y2: 8.3, lineWidth: 1.2, lineColor: '#000000' },
      { type: 'line', x1: 3.8, y1: 8.3, x2: 7.2, y2: 3.0, lineWidth: 1.2, lineColor: '#000000' }
    );
  }
  return {
    width: 11,
    stack: [{ canvas: shapes }]
  };
}

/**
 * Generates and directly downloads vector PDF for Báo cáo Mẫu số 40 (.pdf),
 * matching Word (.docx) layout 100%, A4 landscape, Tinos Vietnamese Unicode serif,
 * repeating 3-tier headers, centered column numbers, exact 2-col Kính gửi alignment,
 * and unbreakable signature block.
 */
export async function exportMau40Pdf(
  draft: Mau40DraftState,
  fileName: string,
  options: { testWord13AndT12?: boolean; testV3?: boolean; testPageNum?: boolean } = {}
): Promise<void> {
  await ensureTinosPdfFonts();

  const testOn = options.testWord13AndT12 !== false;
  const testV3On = options.testV3 ?? (draft.test_v3_enabled !== false);
  const testPageNum = options.testPageNum !== false;
  const hdrPt = testOn ? 12.5 : 11;
  const titlePt = testOn ? 13 : 14;
  const subPt = testOn ? 12.5 : 11.5;
  const secPt = testOn ? 12.5 : 11.5;
  const t12Pt = testV3On ? 11 : 9.5;
  const t12NoteAlign: 'center' | 'left' = testV3On ? 'center' : 'left';

  const docNumText = draft.include_doc_number
    ? `Số: ${draft.doc_number?.trim() ? draft.doc_number.trim() : '          '}${draft.doc_suffix || '/BC-HKL'}`
    : '';

  // Printable width on A4 landscape with [24, 24] margins = 793.89 pt.
  // 15 columns overhead = 15 * 5pt padding + 16 * 0.6pt border = 84.6pt -> 709.29pt content width.
  // Trimming last 2 cols slightly & using '*' on Col 15 makes Table 1.1 right edge 100% flush (0.00pt diff) with Table 1.2!
  const t11Widths: Array<number | string> = testV3On
    ? [20, 74, 73, 75, 48, 25, 25, 25, 25, 42, 72, 80, 50, 38, '*']
    : [20, 74, 73, 75, 48, 25, 25, 25, 25, 42, 62, 74, 50, 42, '*'];

  const emptyCell = (): TableCell => ({ text: '' });

  const t11Body: TableCell[][] = [
    // Row 1 (L1 header)
    [
      makeCell('TT', { bold: true, rowSpan: 3 }),
      makeCell('Họ tên và địa chỉ của chủ nuôi', { bold: true, rowSpan: 3 }),
      makeCell('Tên loài nuôi', { bold: true, colSpan: 2 }),
      emptyCell(),
      makeCell('Tổng', { bold: true, rowSpan: 3 }),
      makeCell('Bố mẹ', { bold: true, colSpan: 2 }),
      emptyCell(),
      makeCell('Các cá thể khác', { bold: true, colSpan: 3 }),
      emptyCell(),
      emptyCell(),
      makeCell('Mã số cơ sở nuôi, trồng (1)', { bold: true, rowSpan: 3 }),
      makeCell('Cơ sở được Ban Thư ký CITES cấp mã số, cơ sở BTĐDSH', { bold: true, colSpan: 2, rowSpan: 2 }),
      emptyCell(),
      makeCell('Mục đích nuôi (2)', { bold: true, rowSpan: 3 }),
      makeCell('Ghi chú', { bold: true, rowSpan: 3 })
    ],
    // Row 2 (L2 header)
    [
      emptyCell(),
      emptyCell(),
      makeCell('Tên tiếng Việt', { bold: true, rowSpan: 2 }),
      makeCell('Tên khoa học', { bold: true, rowSpan: 2 }),
      emptyCell(),
      makeCell('Đực', { bold: true, rowSpan: 2 }),
      makeCell('Cái', { bold: true, rowSpan: 2 }),
      makeCell('Đực', { bold: true, rowSpan: 2 }),
      makeCell('Cái', { bold: true, rowSpan: 2 }),
      makeCell('Chưa xác định được giới tính', { bold: true, rowSpan: 2 }),
      emptyCell(),
      emptyCell(),
      emptyCell(),
      emptyCell(),
      emptyCell()
    ],
    // Row 3 (L3 header)
    [
      emptyCell(),
      emptyCell(),
      emptyCell(),
      emptyCell(),
      emptyCell(),
      emptyCell(),
      emptyCell(),
      emptyCell(),
      emptyCell(),
      emptyCell(),
      emptyCell(),
      makeCell('Mã số/ GCN cơ sở BTĐDSH số', { bold: true }),
      makeCell('Ngày cấp', { bold: true }),
      emptyCell(),
      emptyCell()
    ],
    // Row 4 (Column numbering row — centered horizontally & vertically, col 5 neatly wrapped inside boundary!)
    [
      '1',
      '2',
      '3',
      '4',
      '5=6+7+8\n+9+10',
      '6',
      '7',
      '8',
      '9',
      '10',
      '11',
      '12',
      '13',
      '14',
      '15'
    ].map((lbl, i) =>
      makeCell(lbl, {
        italics: true,
        fontSize: i === 4 ? 7.5 : 8.5,
        alignment: 'center'
      })
    )
  ];

  // Group Table 1.1 by Commune -> Village -> Facility (sorted by Vietnamese Tên -> Tên đệm -> Họ!)
  const commMap = new Map<string, Map<string, typeof draft.table11_rows>>();
  for (const row of draft.table11_rows) {
    const c = row.commune || '(Chưa có Xã/Phường)';
    const v = row.village || '(Chưa có Thôn/TDP)';
    if (!commMap.has(c)) commMap.set(c, new Map());
    const vMap = commMap.get(c)!;
    if (!vMap.has(v)) vMap.set(v, []);
    vMap.get(v)!.push(row);
  }

  if (draft.table11_rows.length === 0) {
    t11Body.push([
      makeCell('Không phát sinh', { italics: true, colSpan: 15, alignment: 'center' }),
      ...Array.from({ length: 14 }, emptyCell)
    ]);
  } else {
    let commIdx = 0;
    for (const [commName, vMap] of commMap.entries()) {
      const commLetter = `${String.fromCharCode(65 + (commIdx % 26))}.`;
      commIdx++;
      t11Body.push([
        makeCell(commLetter, { bold: true }),
        makeCell(commName, { bold: true, alignment: 'left', colSpan: 14 }),
        ...Array.from({ length: 13 }, emptyCell)
      ]);
      let villIdx = 0;
      for (const [villName, rows] of vMap.entries()) {
        villIdx++;
        t11Body.push([
          makeCell(`${toRoman(villIdx)}.`, { bold: true, italics: true }),
          makeCell(villName, { bold: true, italics: true, alignment: 'left', colSpan: 14 }),
          ...Array.from({ length: 13 }, emptyCell)
        ]);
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
          const rs = facRows.length;
          facRows.forEach((r, idx) => {
            const bmD = r.is_growth_only ? '' : r.bm_duc;
            const bmC = r.is_growth_only ? '' : r.bm_cai;
            const sum =
              (Number(bmD) || 0) +
              (Number(bmC) || 0) +
              (Number(r.k_duc) || 0) +
              (Number(r.k_cai) || 0) +
              (Number(r.k_cxd) || 0);
            const hasAnyNum = [bmD, bmC, r.k_duc, r.k_cai, r.k_cxd].some((x) => String(x || '').trim() !== '');
            t11Body.push([
              idx === 0 ? makeCell(String(facStt), { rowSpan: rs }) : emptyCell(),
              idx === 0 ? makeCell(first.owner_and_address, { alignment: 'left', rowSpan: rs }) : emptyCell(),
              makeCell(r.vietnamese_name, { alignment: 'left' }),
              makeCell(r.scientific_name, { italics: true, alignment: 'left' }),
              makeCell(hasAnyNum ? sum.toLocaleString('vi-VN') : '', { bold: true }),
              makeCell(bmD),
              makeCell(bmC),
              makeCell(r.k_duc),
              makeCell(r.k_cai),
              makeCell(r.k_cxd),
              idx === 0 ? makeCell(first.facility_code, { rowSpan: rs }) : emptyCell(),
              idx === 0 ? makeCell(first.cites_code, { rowSpan: rs }) : emptyCell(),
              idx === 0 ? makeCell(first.issue_date, { rowSpan: rs }) : emptyCell(),
              makeCell(r.purpose_symbol),
              idx === 0 ? makeCell(first.note, { alignment: 'left', rowSpan: rs }) : emptyCell()
            ]);
          });
        }
      }
    }
  }

  // Table 1.2
  const t12 = computeMau40Table12FromDraft(draft.table11_rows, draft.table12_notes);
  const rawTotalNote = draft.table12_total_note ?? t12.autoTotalNote;
  const finalTotalNote = testOn ? rawTotalNote.replace(/\(\s*có\s+/gi, '(') : rawTotalNote;
  const t12Body: TableCell[][] = [
    [
      makeCell('TT', { bold: true, fontSize: t12Pt }),
      makeCell('Tên tiếng Việt', { bold: true, fontSize: t12Pt }),
      makeCell('Tên khoa học', { bold: true, fontSize: t12Pt }),
      makeCell('Tổng số cá thể', { bold: true, fontSize: t12Pt }),
      makeCell('Tổng số cơ sở nuôi', { bold: true, fontSize: t12Pt }),
      makeCell('Ghi chú', { bold: true, fontSize: t12Pt })
    ],
    ['1', '2', '3', '4', '5', '6'].map((n) => makeCell(n, { italics: true, fontSize: t12Pt, alignment: 'center' })),
    [
      makeCell('I', { bold: true, fontSize: t12Pt }),
      makeCell('Loài thuộc Danh mục nguy cấp, quý, hiếm / Phụ lục CITES', { bold: true, fontSize: t12Pt, alignment: 'left', colSpan: 5 }),
      emptyCell(),
      emptyCell(),
      emptyCell(),
      emptyCell()
    ],
    ...t12.groupI.map((row, idx) => [
      makeCell(String(idx + 1), { fontSize: t12Pt }),
      makeCell(row.vietnamese_name, { alignment: 'left', fontSize: t12Pt }),
      makeCell(row.scientific_name, { italics: true, alignment: 'left', fontSize: t12Pt }),
      makeCell(row.total_individuals.toLocaleString('vi-VN'), { fontSize: t12Pt }),
      makeCell(row.total_facilities.toLocaleString('vi-VN'), { fontSize: t12Pt }),
      makeCell(row.note || '', { alignment: t12NoteAlign, fontSize: t12Pt })
    ]),
    [
      makeCell('II', { bold: true, fontSize: t12Pt }),
      makeCell('Động vật rừng thông thường', { bold: true, fontSize: t12Pt, alignment: 'left', colSpan: 5 }),
      emptyCell(),
      emptyCell(),
      emptyCell(),
      emptyCell()
    ],
    ...t12.groupII.map((row, idx) => [
      makeCell(String(idx + 1), { fontSize: t12Pt }),
      makeCell(row.vietnamese_name, { alignment: 'left', fontSize: t12Pt }),
      makeCell(row.scientific_name, { italics: true, alignment: 'left', fontSize: t12Pt }),
      makeCell(row.total_individuals.toLocaleString('vi-VN'), { fontSize: t12Pt }),
      makeCell(row.total_facilities.toLocaleString('vi-VN'), { fontSize: t12Pt }),
      makeCell(row.note || '', { alignment: t12NoteAlign, fontSize: t12Pt })
    ]),
    [
      makeCell('Tổng', { bold: true, fontSize: t12Pt, colSpan: 3 }),
      emptyCell(),
      emptyCell(),
      makeCell(t12.totalIndividuals.toLocaleString('vi-VN'), { bold: true, fontSize: t12Pt }),
      makeCell(t12.totalFacilities.toLocaleString('vi-VN'), { bold: true, fontSize: t12Pt }),
      makeCell(finalTotalNote, { italics: true, alignment: t12NoteAlign, fontSize: t12Pt })
    ]
  ];

  // Section II (Planting)
  const sec2Body: TableCell[][] = [
    [
      makeCell('TT', { bold: true }),
      makeCell('Họ và tên chủ cơ sở trồng', { bold: true }),
      makeCell('Tên phổ thông', { bold: true }),
      makeCell('Tên khoa học', { bold: true }),
      makeCell('Số lượng', { bold: true }),
      makeCell('ĐVT', { bold: true }),
      makeCell('Diện tích (ha)', { bold: true }),
      makeCell('Năm trồng', { bold: true }),
      makeCell('Mã số cơ sở', { bold: true }),
      makeCell('Mã CITES', { bold: true }),
      makeCell('Mục đích', { bold: true }),
      makeCell('Ghi chú', { bold: true })
    ],
    ...(draft.section2_rows.length === 0
      ? [[makeCell('Không phát sinh', { italics: true, colSpan: 12 }), ...Array.from({ length: 11 }, emptyCell)]]
      : draft.section2_rows.map((r, i) => [
          makeCell(String(i + 1)),
          makeCell(r.owner_name, { alignment: 'left' }),
          makeCell(r.common_name, { alignment: 'left' }),
          makeCell(r.scientific_name, { italics: true, alignment: 'left' }),
          makeCell(r.quantity),
          makeCell(r.unit),
          makeCell(r.area_ha),
          makeCell(r.plant_year),
          makeCell(r.facility_code),
          makeCell(r.cites_code),
          makeCell(r.purpose),
          makeCell(r.note, { alignment: 'left' })
        ]))
  ];

  // Section III (Wild harvest)
  const sec3Body: TableCell[][] = [
    [
      makeCell('TT', { bold: true }),
      makeCell('Tổ chức, cá nhân khai thác', { bold: true }),
      makeCell('Địa chỉ', { bold: true }),
      makeCell('Tên phổ thông', { bold: true }),
      makeCell('Tên khoa học', { bold: true }),
      makeCell('Loại mẫu vật', { bold: true }),
      makeCell('Số lượng/ĐVT', { bold: true }),
      makeCell('Địa điểm khai thác', { bold: true }),
      makeCell('Ghi chú', { bold: true })
    ],
    ...(draft.section3_rows.length === 0
      ? [[makeCell('Không phát sinh', { italics: true, colSpan: 9 }), ...Array.from({ length: 8 }, emptyCell)]]
      : draft.section3_rows.map((r, i) => [
          makeCell(String(i + 1)),
          makeCell(r.org_name, { alignment: 'left' }),
          makeCell(r.org_address, { alignment: 'left' }),
          makeCell(r.common_name, { alignment: 'left' }),
          makeCell(r.scientific_name, { italics: true, alignment: 'left' }),
          makeCell(r.specimen_type),
          makeCell(`${r.quantity} ${r.unit}`.trim()),
          makeCell(r.location, { alignment: 'left' }),
          makeCell(r.note, { alignment: 'left' })
        ]))
  ];

  const rawRecipients = draft.recipients_lines.length ? draft.recipients_lines : ['- Như trên;', '- Lưu: VT.'];
  // Loại bỏ dòng "Nơi nhận" / "Nơi nhận:" bị lặp thừa (không in đậm) vì tiêu đề "Nơi nhận:" đã được dựng chuẩn ở dưới
  const recipients = rawRecipients.filter((line) => !/^nơi\s*nhận\s*:?$/i.test(String(line || '').trim()));
  const signerTitleLines = (draft.signer_title_text || 'HẠT TRƯỞNG').split(/\r?\n/);

  const docDefinition: TDocumentDefinitions = {
    pageSize: 'A4',
    pageOrientation: 'landscape',
    pageMargins: [24, 22, 24, 22],
    footer: testPageNum
      ? (currentPage: number) =>
          currentPage <= 1
            ? null
            : {
                text: String(currentPage),
                alignment: 'center',
                fontSize: 8.5,
                color: '#333333',
                margin: [0, 4, 0, 0]
              }
      : undefined,
    defaultStyle: {
      font: FONT_NAME,
      fontSize: 10
    },
    content: [
      // Header 2-column table
      {
        layout: NO_BORDER_LAYOUT,
        table: {
          widths: ['49%', '51%'],
          body: [
            [
              {
                stack: [
                  {
                    text: draft.governing_agency,
                    fontSize: (draft.governing_agency || '').length >= 38 ? hdrPt - 0.8 : hdrPt,
                    alignment: 'center'
                  },
                  { text: draft.unit_name, fontSize: hdrPt, bold: true, alignment: 'center', margin: [0, 1, 0, 0] },
                  buildCenterRule(85, 2, 3),
                  ...(docNumText ? [{ text: docNumText, fontSize: hdrPt, alignment: 'center' as const }] : [])
                ]
              },
              {
                stack: [
                  { text: 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', fontSize: hdrPt, bold: true, alignment: 'center' },
                  { text: 'Độc lập - Tự do - Hạnh phúc', fontSize: hdrPt, bold: true, alignment: 'center', margin: [0, 1, 0, 0] },
                  buildCenterRule(152, 2, 5),
                  { text: draft.date_line, fontSize: hdrPt, italics: true, alignment: 'center' }
                ]
              }
            ]
          ]
        }
      },
      { text: draft.report_title, fontSize: titlePt, bold: true, alignment: 'center', margin: [0, 6, 0, 2] },
      ...(draft.report_subtitle || '').split(/\r?\n/).map((line) => ({
        text: line,
        fontSize: subPt,
        bold: true,
        alignment: 'center' as const,
        margin: [0, 0, 0, 1] as [number, number, number, number]
      })),
      buildCenterRule(110, 3, 5),
      buildKinhGuiBlock(draft.recipient, subPt),

      { text: draft.section1_title, fontSize: secPt, bold: true, alignment: 'justify', margin: [0, 4, 0, 2] },
      { text: draft.table11_title, fontSize: secPt, bold: true, italics: true, alignment: 'justify', margin: [0, 0, 0, 4] },
      {
        layout: BORDERED_TABLE_LAYOUT,
        table: {
          headerRows: 4,
          dontBreakRows: true,
          keepWithHeaderRows: 1,
          widths: t11Widths,
          body: t11Body
        }
      },

      { text: draft.table12_title, fontSize: secPt, bold: true, italics: true, alignment: 'justify', margin: [0, 10, 0, 4] },
      {
        layout: BORDERED_TABLE_LAYOUT,
        table: {
          headerRows: 2,
          dontBreakRows: true,
          widths: ['5%', '23%', '23%', '12%', '13%', '24%'],
          body: t12Body
        }
      },

      { text: draft.section2_title, fontSize: secPt, bold: true, alignment: 'justify', margin: [0, 10, 0, 4] },
      {
        layout: BORDERED_TABLE_LAYOUT,
        table: {
          headerRows: 1,
          dontBreakRows: true,
          widths: ['3%', '13%', '11%', '11%', '6%', '6%', '7%', '6%', '9%', '9%', '9%', '10%'],
          body: sec2Body
        }
      },

      { text: draft.section3_title, fontSize: secPt, bold: true, alignment: 'justify', margin: [0, 10, 0, 4] },
      {
        layout: BORDERED_TABLE_LAYOUT,
        table: {
          headerRows: 1,
          dontBreakRows: true,
          widths: ['3%', '14%', '13%', '12%', '12%', '11%', '10%', '13%', '12%'],
          body: sec3Body
        }
      },

      // Unbreakable Footer & Signature block
      {
        unbreakable: true,
        margin: [0, 14, 0, 0],
        layout: NO_BORDER_LAYOUT,
        table: {
          widths: ['50%', '50%'],
          body: [
            [
              {
                margin: [22, 0, 0, 0],
                stack: [
                  { text: 'Nơi nhận:', fontSize: 12, bold: true, italics: true, margin: [0, 0, 0, 2] },
                  ...recipients.map((line) => ({ text: line, fontSize: 11, margin: [0, 0, 0, 1] as [number, number, number, number] }))
                ]
              },
              {
                stack: [
                  ...signerTitleLines.map((l) => ({
                    text: l,
                    fontSize: hdrPt,
                    bold: true,
                    alignment: 'center' as const
                  })),
                  { text: ' ', fontSize: 12, margin: [0, 46, 0, 0] },
                  { text: draft.signer_name || '', fontSize: hdrPt, bold: true, alignment: 'center' }
                ]
              }
            ]
          ]
        }
      }
    ]
  };

  await downloadPdfDoc(docDefinition, fileName);
}

/**
 * Generates and directly downloads vector PDF for 1 or many Báo cáo Mẫu số 41 (.pdf),
 * matching Word (.docx) 100%, A4 landscape, Tinos Vietnamese Unicode serif,
 * each facility on a separate page, centered column numbers, and unbreakable signature block.
 */
export async function exportMau41Pdf(
  reports: Mau41FacilityReportDraft[],
  fileName: string,
  options: { expFont13?: boolean; testV3?: boolean; testPageNum?: boolean } = {}
): Promise<void> {
  if (!reports.length) return;
  await ensureTinosPdfFonts();

  const exp13 = options.expFont13 !== false;
  const testV3On = options.testV3 !== false;
  const testPageNum = options.testPageNum !== false;
  const bodyPt = exp13 ? 12.5 : 11.5;
  const titlePt = exp13 ? 13 : 14;
  const otherAlign: 'center' | 'left' = testV3On ? 'center' : 'left';
  const emptyCell = (): TableCell => ({ text: '' });

  const content: Content[] = [];

  reports.forEach((rep, rIdx) => {
    const animalData = rep.animals.length
      ? rep.animals
      : [{ id: 'e1', species_id: '', vietnamese_name: '', scientific_name: '', bm_duc: '', bm_cai: '', k_duc: '', k_cai: '', k_cxd: '', purpose: '', note: '' }];

    const animalBody: TableCell[][] = [
      [
        makeCell('TT', { bold: true, rowSpan: 2, fontSize: 10.5 }),
        makeCell('Tên loài nuôi', { bold: true, colSpan: 2, fontSize: 10.5 }),
        emptyCell(),
        makeCell('Tổng', { bold: true, rowSpan: 2, fontSize: 10.5 }),
        makeCell('Bố mẹ', { bold: true, colSpan: 2, fontSize: 10.5 }),
        emptyCell(),
        makeCell('Các cá thể khác', { bold: true, colSpan: 3, fontSize: 10.5 }),
        emptyCell(),
        emptyCell(),
        makeCell('Mục đích nuôi', { bold: true, rowSpan: 2, fontSize: 10.5 }),
        makeCell('Ghi chú', { bold: true, rowSpan: 2, fontSize: 10.5 })
      ],
      [
        emptyCell(),
        makeCell('Tên tiếng Việt', { bold: true, fontSize: 10.5 }),
        makeCell('Tên khoa học', { bold: true, fontSize: 10.5 }),
        emptyCell(),
        makeCell('Đực', { bold: true, fontSize: 10.5 }),
        makeCell('Cái', { bold: true, fontSize: 10.5 }),
        makeCell('Đực', { bold: true, fontSize: 10.5 }),
        makeCell('Cái', { bold: true, fontSize: 10.5 }),
        makeCell('Chưa xác định được giới tính', { bold: true, fontSize: 10.5 }),
        emptyCell(),
        emptyCell()
      ],
      ['1', '2', '3', '4=5+6+7+8+9', '5', '6', '7', '8', '9', '10', '11'].map((n, i) =>
        makeCell(n, { italics: true, fontSize: i === 3 ? 8.5 : 9.5, alignment: 'center' })
      ),
      ...animalData.map((row, idx) => {
        const isEmpty = !row.vietnamese_name.trim() && !row.scientific_name.trim();
        const sum =
          (Number(row.bm_duc) || 0) +
          (Number(row.bm_cai) || 0) +
          (Number(row.k_duc) || 0) +
          (Number(row.k_cai) || 0) +
          (Number(row.k_cxd) || 0);
        return [
          makeCell(isEmpty ? '' : String(idx + 1), { fontSize: 10.5 }),
          makeCell(row.vietnamese_name, { alignment: 'left', fontSize: 10.5 }),
          makeCell(row.scientific_name, { italics: true, alignment: 'left', fontSize: 10.5 }),
          makeCell(isEmpty ? '' : sum.toLocaleString('vi-VN'), { bold: true, fontSize: 10.5 }),
          makeCell(isEmpty ? '' : row.bm_duc, { fontSize: 10.5 }),
          makeCell(isEmpty ? '' : row.bm_cai, { fontSize: 10.5 }),
          makeCell(isEmpty ? '' : row.k_duc, { fontSize: 10.5 }),
          makeCell(isEmpty ? '' : row.k_cai, { fontSize: 10.5 }),
          makeCell(isEmpty ? '' : row.k_cxd, { fontSize: 10.5 }),
          makeCell(row.purpose, { alignment: otherAlign, fontSize: 10.5 }),
          makeCell(row.note, { alignment: otherAlign, fontSize: 10.5 })
        ];
      })
    ];

    const plantData = rep.plants.length
      ? rep.plants
      : [
          { id: 'p1', common_name: '', scientific_name: '', quantity: '', unit: '', area_ha: '', planting_year: '', purpose: '', note: '' },
          { id: 'p2', common_name: '', scientific_name: '', quantity: '', unit: '', area_ha: '', planting_year: '', purpose: '', note: '' }
        ];

    const plantBody: TableCell[][] = [
      [
        makeCell('TT', { bold: true, rowSpan: 2, fontSize: 10.5 }),
        makeCell('Loài thực vật trồng', { bold: true, colSpan: 2, fontSize: 10.5 }),
        emptyCell(),
        makeCell('Số lượng trồng hiện tại', { bold: true, colSpan: 3, fontSize: 10.5 }),
        emptyCell(),
        emptyCell(),
        makeCell('Năm trồng', { bold: true, rowSpan: 2, fontSize: 10.5 }),
        makeCell('Mục đích trồng', { bold: true, rowSpan: 2, fontSize: 10.5 }),
        makeCell('Ghi chú', { bold: true, rowSpan: 2, fontSize: 10.5 })
      ],
      [
        emptyCell(),
        makeCell('Tên phổ thông', { bold: true, fontSize: 10.5 }),
        makeCell('Tên khoa học', { bold: true, fontSize: 10.5 }),
        makeCell('Số lượng', { bold: true, fontSize: 10.5 }),
        makeCell('Đơn vị tính', { bold: true, fontSize: 10.5 }),
        makeCell('Diện tích (ha)', { bold: true, fontSize: 10.5 }),
        emptyCell(),
        emptyCell(),
        emptyCell()
      ],
      ['1', '2', '3', '4', '5', '6', '7', '8', '9'].map((n) =>
        makeCell(n, { italics: true, fontSize: 9.5, alignment: 'center' })
      ),
      ...plantData.map((prow, idx) => {
        const hasData = Boolean(prow.common_name.trim() || prow.scientific_name.trim() || prow.quantity.trim());
        return [
          makeCell(hasData ? String(idx + 1) : '', { fontSize: 10.5 }),
          makeCell(prow.common_name, { alignment: 'left', fontSize: 10.5 }),
          makeCell(prow.scientific_name, { italics: true, alignment: 'left', fontSize: 10.5 }),
          makeCell(prow.quantity, { fontSize: 10.5 }),
          makeCell(prow.unit, { fontSize: 10.5 }),
          makeCell(prow.area_ha, { fontSize: 10.5 }),
          makeCell(prow.planting_year, { fontSize: 10.5 }),
          makeCell(prow.purpose, { alignment: otherAlign, fontSize: 10.5 }),
          makeCell(prow.note, { alignment: otherAlign, fontSize: 10.5 })
        ];
      })
    ];

    const subtitleLines = (
      rep.report_subtitle ||
      `Hoạt động nuôi, trồng động vật, thực vật thuộc Danh mục loài nguy cấp, quý, hiếm, loài thuộc Phụ lục CITES,\nđộng vật rừng thông thường, năm ${rep.report_year || '...'}`
    ).split(/\r?\n/);

    const rawRecipients = rep.recipients.length ? rep.recipients : ['- Như trên;', '- Lưu: VT.'];
    const recipients = rawRecipients.filter((line) => !/^nơi\s*nhận\s*:?$/i.test(String(line || '').trim()));

    content.push({
      pageBreak: rIdx > 0 ? 'before' : undefined,
      stack: [
        { text: 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', fontSize: 13, bold: true, alignment: 'center' },
        { text: 'Độc lập - Tự do - Hạnh phúc', fontSize: 13, bold: true, alignment: 'center', margin: [0, 1, 0, 0] },
        buildCenterRule(158, 2, 4),
        { text: rep.location_date_line, fontSize: bodyPt, italics: true, alignment: 'right', margin: [0, 0, 26, 4] },
        { text: 'BÁO CÁO', fontSize: titlePt, bold: true, alignment: 'center', margin: [0, 2, 0, 2] },
        ...subtitleLines.map((line) => ({
          text: line,
          fontSize: 12.5,
          bold: true,
          alignment: 'center' as const,
          margin: [0, 0, 0, 1] as [number, number, number, number]
        })),
        buildCenterRule(110, 3, 5),
        buildKinhGuiBlock(`Kính gửi: ${rep.kinh_gui || '........................................'}`, bodyPt),

        { text: 'I. THÔNG TIN TỔ CHỨC, CÁ NHÂN BÁO CÁO', fontSize: bodyPt, bold: true, margin: [0, 2, 0, 2] },
        { text: '1. Tên và địa chỉ:', fontSize: bodyPt, bold: true, margin: [0, 0, 0, 1.5] },
        { text: `- Tên tổ chức/ Họ và tên cá nhân: ${rep.org_or_person_name || '........................................'}`, fontSize: bodyPt, alignment: 'justify', margin: [0, 0, 0, 1.5] },
        { text: `- Số định danh cá nhân/Hộ chiếu (đối với cá nhân)/ Mã số thuế/ Mã số doanh nghiệp (đối với tổ chức): ${rep.id_or_tax_number || '........................................'}`, fontSize: bodyPt, alignment: 'justify', margin: [0, 0, 0, 1.5] },
        { text: `- Địa chỉ trụ sở chính (đối với tổ chức)/ địa chỉ thường trú (đối với cá nhân): ${rep.owner_permanent_address || '........................................'}`, fontSize: bodyPt, alignment: 'justify', margin: [0, 0, 0, 2] },
        {
          text: [
            { text: '2. Địa chỉ cơ sở nuôi, cơ sở trồng: ', bold: true },
            { text: rep.facility_address || '........................................' }
          ],
          fontSize: bodyPt,
          alignment: 'justify',
          margin: [0, 0, 0, 2]
        },
        {
          margin: [0, 0, 0, 2],
          columns: [
            { width: 'auto', text: '3. Hình thức nuôi, trồng:   ', fontSize: bodyPt, bold: true },
            buildVectorCheckbox(rep.form_nuoi_sinh_san),
            { width: 'auto', text: ' Nuôi sinh sản     ', fontSize: bodyPt },
            buildVectorCheckbox(rep.form_nuoi_sinh_truong),
            { width: 'auto', text: ' Nuôi sinh trưởng     ', fontSize: bodyPt },
            buildVectorCheckbox(rep.form_trong_cay_nhan_tao),
            { width: 'auto', text: ' Trồng cấy nhân tạo     ', fontSize: bodyPt },
            buildVectorCheckbox(rep.form_co_so_btddsh),
            { width: '*', text: ' Cơ sở bảo tồn đa dạng sinh học', fontSize: bodyPt }
          ]
        },
        { text: '4. Mã số cơ sở nuôi, trồng/ Giấy chứng nhận cơ sở bảo tồn:', fontSize: bodyPt, bold: true, margin: [0, 0, 0, 1.5] },
        { text: `- Mã số cơ sở nuôi, trồng và ngày cấp (nếu có): ${rep.facility_code_info?.trim() || 'Không có'}`, fontSize: bodyPt, alignment: 'justify', margin: [0, 0, 0, 1.5] },
        { text: `- Số Giấy chứng nhận cơ sở bảo tồn đa dạng sinh học và ngày cấp đối với cơ sở bảo tồn đa dạng sinh học (nếu có): ${rep.btddsh_cert_info?.trim() || 'Không có'}`, fontSize: bodyPt, alignment: 'justify', margin: [0, 0, 0, 1.5] },
        { text: `- Mã số do Ban Thư ký CITES cấp cho cơ sở nuôi, cơ sở trồng loài thuộc Phụ lục I CITES để xuất khẩu vì mục đích thương mại và ngày cấp (nếu có): ${rep.cites_secretariat_code_info?.trim() || 'Không có'}`, fontSize: bodyPt, alignment: 'justify', margin: [0, 0, 0, 6] },

        {
          text: 'II. SỐ LƯỢNG ĐỘNG VẬT NGUY CẤP, QUÝ, HIẾM, PHỤ LỤC CITES, ĐỘNG VẬT RỪNG THÔNG THƯỜNG HIỆN ĐANG NUÔI TẠI CƠ SỞ',
          fontSize: bodyPt,
          bold: true,
          margin: [0, 2, 0, 4]
        },
        {
          layout: BORDERED_TABLE_LAYOUT,
          table: {
            headerRows: 3,
            dontBreakRows: true,
            widths: ['4%', '16%', '16%', '9%', '5%', '5%', '5%', '5%', '9%', '14%', '12%'],
            body: animalBody
          }
        },

        {
          text: 'III. SỐ LƯỢNG THỰC VẬT NGUY CẤP, QUÝ, HIẾM, PHỤ LỤC CITES ĐANG TRỒNG TẠI CƠ SỞ',
          fontSize: bodyPt,
          bold: true,
          margin: [0, 8, 0, 4]
        },
        {
          layout: BORDERED_TABLE_LAYOUT,
          table: {
            headerRows: 3,
            dontBreakRows: true,
            widths: ['4%', '16%', '16%', '9%', '9%', '10%', '10%', '14%', '12%'],
            body: plantBody
          }
        },

        {
          unbreakable: true,
          margin: [0, 10, 0, 0],
          layout: NO_BORDER_LAYOUT,
          table: {
            widths: ['24%', '36%', '40%'],
            body: [
              [
                {
                  stack: [
                    { text: 'Nơi nhận:', fontSize: 12, bold: true, italics: true, alignment: 'center', margin: [0, 0, 0, 2] },
                    ...recipients.map((line) => ({
                      text: line,
                      fontSize: 11,
                      alignment: 'center' as const,
                      margin: [0, 0, 0, 1] as [number, number, number, number]
                    }))
                  ]
                },
                { text: '' },
                {
                  text: rep.signer_title || 'CHỦ CƠ SỞ',
                  fontSize: bodyPt,
                  bold: true,
                  alignment: 'center'
                }
              ]
            ]
          }
        }
      ]
    });
  });

  const docDefinition: TDocumentDefinitions = {
    pageSize: 'A4',
    pageOrientation: 'landscape',
    pageMargins: [20, 20, 20, 20],
    footer: testPageNum
      ? (currentPage: number) =>
          currentPage <= 1
            ? null
            : {
                text: String(currentPage),
                alignment: 'center',
                fontSize: 8.5,
                color: '#333333',
                margin: [0, 4, 0, 0]
              }
      : undefined,
    defaultStyle: {
      font: FONT_NAME,
      fontSize: 11
    },
    content
  };

  await downloadPdfDoc(docDefinition, fileName);
}
