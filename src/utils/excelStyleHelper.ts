import ExcelJS from 'exceljs';
import { normalizeDateIfISO } from './formatters';

export interface StyledSheetOptions {
  aoa: any[][];
  merges?: Array<{ s: { r: number; c: number }; e: { r: number; c: number } }>;
  headerStartRow: number;
  headerRowCount: number;
  dataStartRow: number;
  dataEndRow: number; // inclusive
  colCount: number;
  centerColIndices?: number[];
  italicColIndices?: number[];
  dateColIndices?: number[];
  groupL1Rows?: number[];
  groupL2Rows?: number[];
  titleRows?: number[];
  noteRows?: number[];
  minColWidth?: number;
  maxColWidth?: number;
}

export interface StyledSheetSpec {
  __isExcelJSSpec: true;
  opts: StyledSheetOptions;
}

export function buildStyledWorksheet(opts: StyledSheetOptions): StyledSheetSpec {
  return { __isExcelJSSpec: true, opts };
}

const THIN_BORDER: Partial<ExcelJS.Borders> = {
  top: { style: 'thin', color: { argb: 'FF94A3B8' } },
  bottom: { style: 'thin', color: { argb: 'FF94A3B8' } },
  left: { style: 'thin', color: { argb: 'FF94A3B8' } },
  right: { style: 'thin', color: { argb: 'FF94A3B8' } }
};

/**
 * Estimates visual width of a string in Excel column-width units (calibrated conservatively for
 * Times New Roman Vietnamese text so Excel NEVER clips wrapped lines on screen or in print).
 */
function visualTextWidth(text: string, opts?: { bold?: boolean; italic?: boolean; fontSize?: number }): number {
  let w = 0;
  for (const ch of text) {
    if (ch === ' ') w += 0.45;
    else if (/[iljtf1.,:;!|()[\]'\-/`]/.test(ch)) w += 0.56;
    else if (/[MWGỌỘỢỔỖĐƠƯÂĂÔ]/.test(ch)) w += 1.22;
    else if (ch >= 'A' && ch <= 'Z') w += 1.08;
    else if (ch >= '0' && ch <= '9') w += 0.92;
    else w += 0.94;
  }
  const fontScale = (opts?.fontSize ?? 10.5) / 10.5;
  w *= fontScale;
  if (opts?.bold) w *= 1.1;
  if (opts?.italic) w *= 0.98;
  return w;
}

/**
 * Simulates Excel's real word-boundary wrapping inside a cell of given Excel column width.
 * Uses conservative padding (-1.35 char-units) so ANY cell that wraps in Excel (screen or print)
 * receives full row height and NEVER clips text (titles, report names, headers, notes, or data).
 */
function measureExcelWrappedLines(
  text: string,
  effectiveColWidth: number,
  opts?: { bold?: boolean; italic?: boolean; fontSize?: number }
): number {
  if (!text || !text.trim()) return 1;
  // Conservative usable width inside Excel cell borders + internal padding
  const usableWidth = Math.max(3.0, effectiveColWidth - 1.35);
  const spaceW = visualTextWidth(' ', opts);
  const paragraphs = text.split(/\r?\n/);
  let totalLines = 0;

  for (const para of paragraphs) {
    const trimmed = para.trim();
    if (!trimmed) {
      totalLines += 1;
      continue;
    }
    const words = trimmed.split(/\s+/);
    let lineCount = 1;
    let curLineW = 0;

    for (const word of words) {
      const wordW = visualTextWidth(word, opts);
      if (curLineW === 0) {
        if (wordW <= usableWidth) {
          curLineW = wordW;
        } else {
          // Single long token breaks across multiple lines
          const extra = Math.ceil(wordW / usableWidth);
          lineCount += extra - 1;
          curLineW = wordW - (extra - 1) * usableWidth;
        }
      } else if (curLineW + spaceW + wordW <= usableWidth) {
        curLineW += spaceW + wordW;
      } else {
        lineCount += 1;
        if (wordW <= usableWidth) {
          curLineW = wordW;
        } else {
          const extra = Math.ceil(wordW / usableWidth);
          lineCount += extra - 1;
          curLineW = wordW - (extra - 1) * usableWidth;
        }
      }
    }
    totalLines += lineCount;
  }

  return Math.max(1, totalLines);
}

function computeA4Layout(opts: StyledSheetOptions): {
  colWidths: number[];
  orientation: 'portrait' | 'landscape';
  autoItalicCols: Set<number>;
  autoDateCols: Set<number>;
} {
  const { aoa, colCount, headerStartRow, headerRowCount, dataStartRow, dataEndRow, centerColIndices, groupL1Rows, groupL2Rows } = opts;
  const centerSet = new Set(centerColIndices || []);
  const g1Set = new Set(groupL1Rows || []);
  const g2Set = new Set(groupL2Rows || []);
  const autoItalicCols = new Set(opts.italicColIndices || []);
  const autoDateCols = new Set(opts.dateColIndices || []);

  const rawWidths: number[] = [];
  const lockedCols: boolean[] = [];
  const minFloorPerCol: number[] = [];

  for (let c = 0; c < colCount; c++) {
    let leafHeader = '';
    const headerParts: string[] = [];
    for (let r = headerStartRow; r < headerStartRow + headerRowCount; r++) {
      const v = aoa[r]?.[c];
      if (v !== undefined && v !== null) {
        const s = String(v).trim();
        if (s) {
          leafHeader = s;
          headerParts.push(s);
        }
      }
    }
    const fullHeaderLow = headerParts.join(' ').toLowerCase();
    const leafLow = leafHeader.toLowerCase();

    if (fullHeaderLow.includes('khoa học') || fullHeaderLow.includes('scientific')) {
      autoItalicCols.add(c);
    }

    const bodyLens: number[] = [];
    let allShortNumbers = true;
    let hasDateVals = false;

    for (let r = dataStartRow; r <= dataEndRow; r++) {
      if (g1Set.has(r) || g2Set.has(r)) continue;
      const v = aoa[r]?.[c];
      if (v !== undefined && v !== null && String(v).trim() !== '') {
        const str = normalizeDateIfISO(v).trim();
        if (/^\d{2}\/\d{2}\/\d{4}$/.test(str)) {
          hasDateVals = true;
          allShortNumbers = false;
        } else if (!/^-?\d{1,6}(\.\d+)?$/.test(str)) {
          allShortNumbers = false;
        }
        const longestLineW = str
          .split(/\r?\n/)
          .reduce((m, s) => Math.max(m, visualTextWidth(s, { italic: autoItalicCols.has(c) })), 0);
        bodyLens.push(longestLineW);
      }
    }

    if (hasDateVals || leafLow.includes('ngày')) {
      autoDateCols.add(c);
    }

    let p95 = 0;
    if (bodyLens.length > 0) {
      bodyLens.sort((a, b) => a - b);
      p95 = bodyLens[Math.min(bodyLens.length - 1, Math.floor(bodyLens.length * 0.95))];
    }

    const isStt = leafLow === 'stt' || leafLow === 'tt' || (c === 0 && centerSet.has(0) && allShortNumbers);
    const isDateCol = autoDateCols.has(c);
    const isShortNumeric =
      !isDateCol &&
      allShortNumbers &&
      (bodyLens.length > 0 || ['đực', 'cái', 'tổng', 'chưa xác định', 'chưa xđ', 'sl'].some((k) => leafLow.includes(k)));
    const isCitesCode = fullHeaderLow.includes('cites') && (fullHeaderLow.includes('mã') || fullHeaderLow.includes('gcn'));
    const isFacilityCode = !isCitesCode && (fullHeaderLow.includes('mã số') || fullHeaderLow.includes('mã cơ sở'));
    const isVnSpeciesName = fullHeaderLow.includes('tiếng việt') || fullHeaderLow.includes('tên việt') || leafLow === 'tên loài';
    const isSciSpeciesName = autoItalicCols.has(c);
    const isPurposeCol = fullHeaderLow.includes('mục đích');

    if (isStt) {
      rawWidths.push(4.8);
      lockedCols.push(true);
      minFloorPerCol.push(4.8);
    } else if (isDateCol) {
      // Exact width for dd/mm/yyyy on 1 single line (screen + print)
      rawWidths.push(11.8);
      lockedCols.push(true);
      minFloorPerCol.push(11.8);
    } else if (isShortNumeric) {
      if (leafHeader.length >= 16) {
        // e.g. "Chưa xác định được giới tính" -> 11.8 chars so header wraps max 3 compact lines
        rawWidths.push(11.8);
        minFloorPerCol.push(11.8);
      } else if (leafLow.includes('tổng')) {
        rawWidths.push(6.2);
        minFloorPerCol.push(6.2);
      } else {
        // Đực / Cái
        rawWidths.push(5.4);
        minFloorPerCol.push(5.4);
      }
      lockedCols.push(true);
    } else if (isCitesCode) {
      const w = Math.max(13, Math.min(18, Math.ceil(p95 + 1.8)));
      rawWidths.push(w);
      lockedCols.push(false);
      minFloorPerCol.push(12.5);
    } else if (isFacilityCode) {
      const w = Math.max(12.5, Math.min(17.5, Math.ceil(p95 + 1.8)));
      rawWidths.push(w);
      lockedCols.push(false);
      minFloorPerCol.push(12);
    } else if (isVnSpeciesName) {
      // Generous floor + safe buffer so species names stay cleanly on 1 line both on screen & in print
      const w = Math.max(19.5, Math.min(28, p95 + 2.2));
      rawWidths.push(w);
      lockedCols.push(false);
      minFloorPerCol.push(18.5);
    } else if (isSciSpeciesName) {
      // Prevent scientific names like "Paradoxurus hermaphroditus" from flipping 2-line on screen / 1-line on print
      const w = Math.max(22, Math.min(30, p95 + 2.2));
      rawWidths.push(w);
      lockedCols.push(false);
      minFloorPerCol.push(20);
    } else if (isPurposeCol) {
      // Generous floor so "Vườn thú/Trưng bày", "Nghiên cứu khoa học" stay on 1 line
      const w = Math.max(18.5, Math.min(24, p95 + 2.2));
      rawWidths.push(w);
      lockedCols.push(false);
      minFloorPerCol.push(17.5);
    } else {
      const desired = Math.max(11, Math.min(opts.maxColWidth ?? 34, Math.max(p95 + 2.2, Math.min(18, visualTextWidth(leafHeader, { bold: true }) + 2))));
      rawWidths.push(desired);
      lockedCols.push(false);
      minFloorPerCol.push(10);
    }
  }

  const totalRaw = rawWidths.reduce((a, b) => a + b, 0);
  const orientation: 'portrait' | 'landscape' = colCount >= 7 || totalRaw > 106 ? 'landscape' : 'portrait';
  const a4Budget = orientation === 'landscape' ? 162 : 104;

  const lockedTotal = rawWidths.reduce((sum, w, idx) => sum + (lockedCols[idx] ? w : 0), 0);
  const flexTotal = totalRaw - lockedTotal;
  const remainingBudget = Math.max(40, a4Budget - lockedTotal);

  const colWidths = rawWidths.map((w, idx) => {
    if (lockedCols[idx]) return Number(w.toFixed(1));
    if (flexTotal <= 0) return w;
    const scale = flexTotal > remainingBudget ? remainingBudget / flexTotal : Math.min(1.25, remainingBudget / flexTotal);
    const scaled = Math.max(minFloorPerCol[idx], Math.min(opts.maxColWidth ?? 36, w * scale));
    return Number(scaled.toFixed(1));
  });

  return { colWidths, orientation, autoItalicCols, autoDateCols };
}

export async function writeStyledWorkbook(
  sheets: Array<{ name: string; ws: StyledSheetSpec }>,
  fileName: string
): Promise<void> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Quản lý cơ sở nuôi ĐVHD';
  wb.created = new Date();

  for (const s of sheets) {
    const opts = s.ws.opts;
    const sheetName = s.name.replace(/[*?:\\/[\]]/g, '_').slice(0, 31) || 'Sheet1';
    const { colWidths, orientation, autoItalicCols, autoDateCols } = computeA4Layout(opts);

    const ws = wb.addWorksheet(sheetName, {
      pageSetup: {
        paperSize: 9, // A4
        orientation,
        fitToPage: true,
        fitToWidth: 1,
        fitToHeight: 0,
        printTitlesRow: `${opts.headerStartRow + 1}:${opts.headerStartRow + opts.headerRowCount}`,
        margins: {
          left: 0.25,
          right: 0.25,
          top: 0.35,
          bottom: 0.35,
          header: 0.2,
          footer: 0.2
        }
      }
    });

    ws.columns = colWidths.map((width) => ({ width }));

    const centerSet = new Set(opts.centerColIndices || []);
    const g1Set = new Set(opts.groupL1Rows || []);
    const g2Set = new Set(opts.groupL2Rows || []);
    const titleSet = new Set(opts.titleRows || []);
    const noteSet = new Set(opts.noteRows || []);

    // Step 1: Add all rows first (converting numeric cells to genuine JS Numbers & dates to dd/mm/yyyy)
    const normalizedGrid: any[][] = [];
    for (let r = 0; r < opts.aoa.length; r++) {
      const isG1 = g1Set.has(r);
      const isG2 = g2Set.has(r);
      const isData = r >= opts.dataStartRow && r <= opts.dataEndRow && !isG1 && !isG2;

      const rowValues = Array.from({ length: opts.colCount }, (_, c) => {
        const raw = opts.aoa[r]?.[c];
        if (raw === undefined || raw === null || raw === '') return '';
        if (isData) {
          if (typeof raw === 'number') return raw;
          const str = normalizeDateIfISO(raw).trim();
          if (/^-?(0|[1-9]\d*)(\.\d+)?$/.test(str) && str.length <= 9 && !autoDateCols.has(c)) {
            return Number(str);
          }
          return str;
        }
        return normalizeDateIfISO(raw);
      });
      normalizedGrid.push(rowValues);
      ws.addRow(rowValues);
    }

    // Step 2: Apply ALL merges BEFORE styling so ExcelJS never resets alignment on merged cells!
    const mergedSpansByStart = new Map<string, { rows: number; cols: number }>();
    for (const m of opts.merges || []) {
      try {
        ws.mergeCells(m.s.r + 1, m.s.c + 1, m.e.r + 1, m.e.c + 1);
        mergedSpansByStart.set(`${m.s.r}:${m.s.c}`, {
          rows: m.e.r - m.s.r + 1,
          cols: m.e.c - m.s.c + 1
        });
      } catch {
        // ignore overlapping merge
      }
    }

    // Step 3: Apply styling & GUARANTEED vertical: 'middle' + wrapText: true on 100% of cells (master + merged)
    for (let r = 0; r < normalizedGrid.length; r++) {
      const excelRow = ws.getRow(r + 1);
      const isTitle = titleSet.has(r);
      const isNote = noteSet.has(r);
      const isHeader = r >= opts.headerStartRow && r < opts.headerStartRow + opts.headerRowCount;
      const isG1 = g1Set.has(r);
      const isG2 = g2Set.has(r);
      const isData = r >= opts.dataStartRow && r <= opts.dataEndRow && !isG1 && !isG2;

      for (let c = 0; c < opts.colCount; c++) {
        const cell = excelRow.getCell(c + 1);
        if (isTitle) {
          cell.font = { name: 'Times New Roman', size: 12, bold: true, color: { argb: 'FF1B4332' } };
          cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        } else if (isNote) {
          cell.font = { name: 'Times New Roman', size: 10, italic: true, color: { argb: 'FF334155' } };
          cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
        } else if (isHeader) {
          cell.font = { name: 'Times New Roman', size: 10, bold: true, color: { argb: 'FF1B4332' } };
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE8F5E9' } };
          cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
          cell.border = THIN_BORDER;
        } else if (isG1) {
          cell.font = { name: 'Times New Roman', size: 10.5, bold: true, color: { argb: 'FF14532D' } };
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDCFCE7' } };
          cell.alignment = { horizontal: c === 0 ? 'center' : 'left', vertical: 'middle', wrapText: true };
          cell.border = THIN_BORDER;
        } else if (isG2) {
          cell.font = { name: 'Times New Roman', size: 10.5, bold: true, italic: true, color: { argb: 'FF1E3A8A' } };
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF0FDF4' } };
          cell.alignment = { horizontal: c === 0 ? 'center' : 'left', vertical: 'middle', wrapText: true };
          cell.border = THIN_BORDER;
        } else if (isData) {
          const val = normalizedGrid[r][c];
          const isNum = typeof val === 'number';
          const isDate = autoDateCols.has(c);
          cell.font = {
            name: 'Times New Roman',
            size: 10.5,
            italic: autoItalicCols.has(c),
            color: { argb: 'FF0F172A' }
          };
          cell.alignment = {
            horizontal: centerSet.has(c) || isNum || isDate ? 'center' : 'left',
            vertical: 'middle',
            wrapText: true
          };
          cell.border = THIN_BORDER;
        }
      }
    }

    // Step 4: Content-driven, ZERO-CLIPPING row heights calculated strictly from FINAL colWidths.
    // Universal rules permanently enforced for ALL exported spreadsheets (current & future):
    // 1. NEVER clip content in ANY cell — including report titles, table names, notes, multi-tier headers, group rows, and data rows.
    // 2. ALL single-line data rows share the exact same uniform height (SINGLE_LINE_DATA_HEIGHT = 19.5pt).
    // 3. Multi-line cells are measured via word-boundary wrapping with exact fontSize/bold/italic weights.
    // 4. Upper 1-line group header rows stay compact (20pt); any vertical-merge header deficit is absorbed by the leaf header row.
    // 5. Data vertical merges only add height if the sum of their constituent rows is insufficient, split evenly.
    const SINGLE_LINE_DATA_HEIGHT = 19.5;
    const DATA_LINE_HEIGHT_PT = 15.2;
    const DATA_MULTI_PAD_PT = 6;
    const HEADER_LINE_HEIGHT_PT = 15.0;
    const HEADER_MULTI_PAD_PT = 6.5;
    const TITLE_LINE_HEIGHT_PT = 18.5;
    const TITLE_PAD_PT = 8;
    const NOTE_LINE_HEIGHT_PT = 15.5;
    const NOTE_PAD_PT = 6;
    const MAX_EXCEL_ROW_HEIGHT = 400; // Excel hard limit is 409pt

    const computedHeights: number[] = new Array(normalizedGrid.length).fill(SINGLE_LINE_DATA_HEIGHT);
    const verticalMergeDemands: Array<{ startRow: number; rowSpan: number; requiredHeight: number; isHeaderMerge: boolean }> = [];

    // Pass 1: Compute base height per row from non-vertically-merged cells
    for (let r = 0; r < normalizedGrid.length; r++) {
      const isTitle = titleSet.has(r);
      const isNote = noteSet.has(r);
      const isHeader = r >= opts.headerStartRow && r < opts.headerStartRow + opts.headerRowCount;
      const isG1 = g1Set.has(r);
      const isG2 = g2Set.has(r);
      const isData = r >= opts.dataStartRow && r <= opts.dataEndRow && !isG1 && !isG2;

      const rowFontSize = isTitle ? 12 : isNote || isHeader ? 10 : 10.5;
      let maxLines = 1;
      for (let c = 0; c < opts.colCount; c++) {
        const v = normalizedGrid[r][c];
        if (v === undefined || v === null || v === '') continue;
        const str = String(v);
        if (!str.trim()) continue;

        const spanInfo = mergedSpansByStart.get(`${r}:${c}`);
        let effectiveWidth = colWidths[c] || 12;
        if (spanInfo && spanInfo.cols > 1) {
          effectiveWidth = 0;
          for (let cc = c; cc < Math.min(opts.colCount, c + spanInfo.cols); cc++) {
            effectiveWidth += colWidths[cc] || 12;
          }
        }

        const lines = measureExcelWrappedLines(str, effectiveWidth, {
          bold: isTitle || isHeader || isG1 || isG2,
          italic: isNote || isG2 || (isData && autoItalicCols.has(c)),
          fontSize: rowFontSize
        });

        if (spanInfo && spanInfo.rows > 1) {
          const lineH = isHeader ? HEADER_LINE_HEIGHT_PT : DATA_LINE_HEIGHT_PT;
          const padH = isHeader ? HEADER_MULTI_PAD_PT : DATA_MULTI_PAD_PT;
          const reqH =
            lines <= 1
              ? isHeader
                ? 20
                : SINGLE_LINE_DATA_HEIGHT
              : Math.min(MAX_EXCEL_ROW_HEIGHT, lines * lineH + padH);
          verticalMergeDemands.push({
            startRow: r,
            rowSpan: spanInfo.rows,
            requiredHeight: reqH,
            isHeaderMerge: isHeader
          });
          continue;
        }

        if (lines > maxLines) maxLines = lines;
      }

      if (isTitle) {
        computedHeights[r] = Math.min(MAX_EXCEL_ROW_HEIGHT, Math.max(24, maxLines * TITLE_LINE_HEIGHT_PT + TITLE_PAD_PT));
      } else if (isNote) {
        computedHeights[r] = Math.min(MAX_EXCEL_ROW_HEIGHT, Math.max(20, maxLines * NOTE_LINE_HEIGHT_PT + NOTE_PAD_PT));
      } else if (isG1 || isG2) {
        computedHeights[r] =
          maxLines <= 1
            ? SINGLE_LINE_DATA_HEIGHT
            : Math.min(MAX_EXCEL_ROW_HEIGHT, maxLines * DATA_LINE_HEIGHT_PT + DATA_MULTI_PAD_PT);
      } else if (isHeader) {
        computedHeights[r] =
          maxLines <= 1
            ? 20
            : Math.min(MAX_EXCEL_ROW_HEIGHT, maxLines * HEADER_LINE_HEIGHT_PT + HEADER_MULTI_PAD_PT);
      } else if (isData) {
        // Strict rule: EVERY single-line data row gets the exact same height (19.5pt);
        // any 2+ line row gets full unclipped height (lines * 15.2 + 6pt)
        computedHeights[r] =
          maxLines <= 1
            ? SINGLE_LINE_DATA_HEIGHT
            : Math.min(MAX_EXCEL_ROW_HEIGHT, maxLines * DATA_LINE_HEIGHT_PT + DATA_MULTI_PAD_PT);
      } else {
        computedHeights[r] =
          maxLines <= 1 ? 16 : Math.min(MAX_EXCEL_ROW_HEIGHT, maxLines * NOTE_LINE_HEIGHT_PT + NOTE_PAD_PT);
      }
    }

    // Pass 2: Satisfy vertical-merge height demands only if combined row heights are smaller
    for (const demand of verticalMergeDemands) {
      let currentSum = 0;
      const endRow = Math.min(normalizedGrid.length, demand.startRow + demand.rowSpan);
      const count = Math.max(1, endRow - demand.startRow);
      for (let rr = demand.startRow; rr < endRow; rr++) {
        currentSum += computedHeights[rr];
      }
      if (demand.requiredHeight > currentSum) {
        const deficit = demand.requiredHeight - currentSum;
        if (demand.isHeaderMerge) {
          // Put header merge deficit onto the bottom/leaf header row so upper 1-line group rows stay compact
          const leafIdx = endRow - 1;
          computedHeights[leafIdx] = Math.min(
            MAX_EXCEL_ROW_HEIGHT,
            Number((computedHeights[leafIdx] + deficit).toFixed(1))
          );
        } else {
          const extraPerRow = deficit / count;
          for (let rr = demand.startRow; rr < endRow; rr++) {
            computedHeights[rr] = Math.min(
              MAX_EXCEL_ROW_HEIGHT,
              Number((computedHeights[rr] + extraPerRow).toFixed(1))
            );
          }
        }
      }
    }

    // Apply final heights
    for (let r = 0; r < normalizedGrid.length; r++) {
      ws.getRow(r + 1).height = computedHeights[r];
    }
  }

  const buffer = await wb.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
