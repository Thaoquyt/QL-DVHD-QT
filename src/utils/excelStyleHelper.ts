import ExcelJS from 'exceljs';
import { applyCanvasAutoFitToWorksheet, buildMatchingUnderline } from './excelCanvasMeasure';
import { sortFacilitiesABC } from './facilitySort';
import { normalizeDateIfISO } from './formatters';
import {
  computeMau40Table12FromDraft,
  computeRowTotal,
  type Mau40DraftState,
  type Mau40Table11Row
} from '../engines/reportDataEngine';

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
  // Usable width inside Excel cell borders + internal padding (tight & accurate for Times New Roman)
  const usableWidth = Math.max(3.0, effectiveColWidth - 0.9);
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

export interface ExcelColumnDropdown {
  colIndex: number; // 0-based column index on the target sheet
  startRow: number; // 1-based Excel row (e.g. 4)
  endRow: number;   // 1-based Excel row (e.g. 300)
  label: string;
  options: string[];
  allowCustomMulti?: boolean; // true for multi-value fields like Mục đích nuôi (allows comma-separated values)
}

export async function writeStyledWorkbook(
  sheets: Array<{
    name: string;
    ws: StyledSheetSpec;
    dropdowns?: ExcelColumnDropdown[];
    forceLandscape?: boolean;
    narrowMargins?: boolean;
    keepTogetherBlocks?: Array<{ startRow: number; endRow: number }>; // 1-based Excel row ranges
  }>,
  fileName: string
): Promise<void> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Quản lý cơ sở nuôi ĐVHD';
  wb.created = new Date();

  for (const s of sheets) {
    const opts = s.ws.opts;
    const sheetName = s.name.replace(/[*?:\\/[\]]/g, '_').slice(0, 31) || 'Sheet1';
    const { colWidths, orientation: autoOrientation, autoItalicCols, autoDateCols } = computeA4Layout(opts);
    const orientation = s.forceLandscape ? 'landscape' : autoOrientation;

    const ws = wb.addWorksheet(sheetName, {
      pageSetup: {
        paperSize: 9, // A4
        orientation,
        fitToPage: true,
        fitToWidth: 1,
        fitToHeight: 0,
        horizontalCentered: true,
        printTitlesRow: `${opts.headerStartRow + 1}:${opts.headerStartRow + opts.headerRowCount}`,
        margins: s.narrowMargins
          ? { left: 0.2, right: 0.2, top: 0.25, bottom: 0.25, header: 0.15, footer: 0.15 }
          : { left: 0.25, right: 0.25, top: 0.35, bottom: 0.35, header: 0.2, footer: 0.2 }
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
    const SINGLE_LINE_DATA_HEIGHT = 20;
    const DATA_LINE_HEIGHT_PT = 15.2;
    const DATA_MULTI_PAD_PT = 8.5;
    const HEADER_LINE_HEIGHT_PT = 15.2;
    const HEADER_MULTI_PAD_PT = 9;
    const TITLE_LINE_HEIGHT_PT = 18.5;
    const TITLE_PAD_PT = 9.5;
    const NOTE_LINE_HEIGHT_PT = 15.5;
    const NOTE_PAD_PT = 8.5;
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

    // Apply final heights, then always refine with real canvas.measureText() across ALL Excel exports
    for (let r = 0; r < normalizedGrid.length; r++) {
      ws.getRow(r + 1).height = computedHeights[r];
    }

    applyCanvasAutoFitToWorksheet(ws, {
      colCount: ws.columnCount || 10,
      singleLineRowHeight: 19,
      maxColWidthBoost: 3
    });

    // Rule #3: Prevent any multi-row facility block from splitting across 2 printed A4 landscape pages
    if (s.keepTogetherBlocks && s.keepTogetherBlocks.length > 0) {
      const totalWidthChars = colWidths.reduce((a, b) => a + b, 0);
      // Printable width on A4 landscape with 0.2" margins ~ 154 chars; compute fitToWidth scale factor
      const pageWidthChars = orientation === 'landscape' ? 154 : 105;
      const scale = Math.min(1, pageWidthChars / Math.max(1, totalWidthChars));
      const printableHeightPt = orientation === 'landscape' ? 540 : 760;
      const effectivePageBudgetPt = printableHeightPt / Math.max(0.35, scale);

      let headerHeightPt = 0;
      for (let hr = opts.headerStartRow + 1; hr <= opts.headerStartRow + opts.headerRowCount; hr++) {
        headerHeightPt += ws.getRow(hr).height || 20;
      }
      let usedOnPage = headerHeightPt;

      for (const blk of s.keepTogetherBlocks) {
        let blockH = 0;
        for (let rr = blk.startRow; rr <= blk.endRow; rr++) {
          blockH += ws.getRow(rr).height || 19.5;
        }
        if (usedOnPage > headerHeightPt && usedOnPage + blockH > effectivePageBudgetPt) {
          if (blk.startRow > opts.headerStartRow + opts.headerRowCount + 1) {
            ws.getRow(blk.startRow - 1).addPageBreak();
          }
          usedOnPage = headerHeightPt + blockH;
        } else {
          usedOnPage += blockH;
        }
      }
    }

    // Attach Excel Data Validation dropdown lists via hidden sheet `_DanhMucChon` (avoids 255-char Excel limit)
    const validDropdowns = (s.dropdowns || []).filter((d) => d.options && d.options.length > 0);
    if (validDropdowns.length > 0) {
      const refSheetName = '_DanhMucChon';
      const refWs =
        wb.getWorksheet(refSheetName) ||
        wb.addWorksheet(refSheetName, { state: 'hidden' });
      let nextRefCol = (refWs.columnCount || 0) + 1;
      for (const dd of validDropdowns) {
        const cleanOpts = [...new Set(dd.options.map((x) => String(x || '').trim()).filter(Boolean))];
        if (!cleanOpts.length) continue;
        const refCol = nextRefCol++;
        const colLetter = toAlphaLetter(refCol - 1);
        refWs.getCell(1, refCol).value = dd.label || `Col_${refCol}`;
        cleanOpts.forEach((opt, i) => {
          refWs.getCell(i + 2, refCol).value = opt;
        });
        const formula = `'${refSheetName}'!$${colLetter}$2:$${colLetter}$${cleanOpts.length + 1}`;
        for (let rr = dd.startRow; rr <= dd.endRow; rr++) {
          ws.getCell(rr, dd.colIndex + 1).dataValidation = {
            type: 'list',
            allowBlank: true,
            showInputMessage: true,
            showErrorMessage: !dd.allowCustomMulti,
            errorStyle: dd.allowCustomMulti ? 'information' : 'error',
            promptTitle: dd.label || 'Chọn giá trị',
            prompt: dd.allowCustomMulti
              ? 'Bấm mũi tên để chọn 1 mục đích, hoặc nhập nhiều mục đích cách nhau bằng dấu phẩy (,)'
              : 'Bấm mũi tên để chọn giá trị hợp lệ từ danh mục',
            formulae: [formula]
          };
        }
      }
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

// ============================================================================
// BÁO CÁO MẪU SỐ 40 (.xlsx) — 100% WYSIWYG from Mau40DraftState, 1 sheet, 15 cols A..O
// ============================================================================

function toRomanNumeral(num: number): string {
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

function toAlphaLetter(idx: number): string {
  let n = idx;
  let out = '';
  do {
    out = String.fromCharCode(65 + (n % 26)) + out;
    n = Math.floor(n / 26) - 1;
  } while (n >= 0);
  return out;
}

function parseA1Col(colLetters: string): number {
  let num = 0;
  for (let i = 0; i < colLetters.length; i++) {
    num = num * 26 + (colLetters.charCodeAt(i) - 64);
  }
  return num;
}

function parseA1Range(ref: string): { r1: number; c1: number; r2: number; c2: number } | null {
  const m = ref.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i);
  if (!m) return null;
  return {
    c1: parseA1Col(m[1].toUpperCase()),
    r1: Number(m[2]),
    c2: parseA1Col(m[3].toUpperCase()),
    r2: Number(m[4])
  };
}

function extractCellDisplayText(val: ExcelJS.CellValue): string {
  if (val === null || val === undefined) return '';
  if (typeof val === 'string') return val;
  if (typeof val === 'number') return Number.isFinite(val) ? val.toLocaleString('en-US') : '';
  if (typeof val === 'boolean') return val ? 'TRUE' : 'FALSE';
  if (val instanceof Date) return val.toISOString().slice(0, 10);
  if (typeof val === 'object') {
    if ('result' in val && val.result !== undefined && val.result !== null) {
      return extractCellDisplayText(val.result as ExcelJS.CellValue);
    }
    if ('richText' in val && Array.isArray((val as any).richText)) {
      return (val as any).richText.map((rt: any) => rt.text || '').join('');
    }
  }
  return '';
}

/**
 * Automatically computes and applies zero-clipping row heights for ALL rows of an ExcelJS worksheet,
 * accurately accounting for horizontal & vertical merged cells, font size (Times New Roman),
 * explicit newlines, and +9pt safety padding.
 */
export function autoFitRowHeight(
  ws: ExcelJS.Worksheet,
  colWidths: number[],
  opts?: {
    preserveRows?: Set<number>; // 1-based row numbers whose explicit spacer/signature heights should be preserved
    headerRows?: Set<number>;   // 1-based row numbers belonging to table headers
    minDataRowHeight?: number;
  }
): void {
  const preserveRows = opts?.preserveRows || new Set<number>();
  const headerRows = opts?.headerRows || new Set<number>();
  const minDataRowHeight = opts?.minDataRowHeight ?? 18;
  const SAFE_PAD_PT = 4.5;
  const MAX_HEIGHT = 400;

  const mergesRaw: string[] = Array.isArray((ws.model as any)?.merges)
    ? ((ws.model as any).merges as string[])
    : [];
  const mergeByStart = new Map<string, { r1: number; c1: number; r2: number; c2: number }>();
  const mergedNonOrigin = new Set<string>();

  for (const ref of mergesRaw) {
    const parsed = parseA1Range(ref);
    if (!parsed) continue;
    mergeByStart.set(`${parsed.r1}:${parsed.c1}`, parsed);
    for (let rr = parsed.r1; rr <= parsed.r2; rr++) {
      for (let cc = parsed.c1; cc <= parsed.c2; cc++) {
        if (rr !== parsed.r1 || cc !== parsed.c1) {
          mergedNonOrigin.add(`${rr}:${cc}`);
        }
      }
    }
  }

  const rowCount = ws.rowCount;
  const heights = new Map<number, number>();
  const verticalDemands: Array<{ r1: number; r2: number; reqHeight: number; isHeader: boolean }> = [];

  for (let r = 1; r <= rowCount; r++) {
    const row = ws.getRow(r);
    if (preserveRows.has(r)) {
      heights.set(r, row.height || 18);
      continue;
    }

    let maxReq = 0;
    let hasAnyBorder = false;

    for (let c = 1; c <= colWidths.length; c++) {
      if (mergedNonOrigin.has(`${r}:${c}`)) continue;
      const cell = ws.getCell(r, c);
      if (cell.border && (cell.border.top || cell.border.bottom || cell.border.left || cell.border.right)) {
        hasAnyBorder = true;
      }

      const text = extractCellDisplayText(cell.value);
      if (!text.trim()) continue;

      const fontSize = cell.font?.size || 10.5;
      const bold = Boolean(cell.font?.bold);
      const italic = Boolean(cell.font?.italic);

      const m = mergeByStart.get(`${r}:${c}`);
      const c1 = m ? m.c1 : c;
      const c2 = m ? m.c2 : c;
      let effWidth = 0;
      for (let cc = c1; cc <= c2; cc++) {
        effWidth += colWidths[cc - 1] ?? 12;
      }

      const lines = measureExcelWrappedLines(text, effWidth, { bold, italic, fontSize });
      const linePt = fontSize * 1.33;
      const req =
        lines <= 1
          ? Math.max(hasAnyBorder ? minDataRowHeight : 16, Math.ceil(linePt + 3.5))
          : Math.min(MAX_HEIGHT, Math.ceil(lines * linePt + SAFE_PAD_PT));

      if (m && m.r2 > m.r1) {
        verticalDemands.push({
          r1: m.r1,
          r2: m.r2,
          reqHeight: req,
          isHeader: headerRows.has(m.r1)
        });
      } else if (req > maxReq) {
        maxReq = req;
      }
    }

    if (maxReq === 0) {
      heights.set(r, hasAnyBorder ? minDataRowHeight : row.height || 14);
    } else {
      heights.set(r, maxReq);
    }
  }

  // Pass 2: Ensure vertically merged cells NEVER clip text
  for (const d of verticalDemands) {
    let sumH = 0;
    for (let rr = d.r1; rr <= d.r2; rr++) {
      sumH += heights.get(rr) ?? minDataRowHeight;
    }
    if (d.reqHeight > sumH) {
      const deficit = d.reqHeight - sumH;
      if (d.isHeader) {
        // Put header deficit onto the bottom/leaf header row so upper group rows stay crisp
        const prev = heights.get(d.r2) ?? minDataRowHeight;
        heights.set(d.r2, Math.min(MAX_HEIGHT, Number((prev + deficit).toFixed(1))));
      } else {
        const span = Math.max(1, d.r2 - d.r1 + 1);
        const addEach = deficit / span;
        for (let rr = d.r1; rr <= d.r2; rr++) {
          const prev = heights.get(rr) ?? minDataRowHeight;
          heights.set(rr, Math.min(MAX_HEIGHT, Number((prev + addEach).toFixed(1))));
        }
      }
    }
  }

  for (let r = 1; r <= rowCount; r++) {
    const h = heights.get(r);
    if (h && h > 0) {
      ws.getRow(r).height = h;
    }
  }
}

function fitSingleLineFontSize(
  text: string,
  effectiveColWidth: number,
  preferredSize: number,
  opts?: { bold?: boolean; italic?: boolean; minSize?: number }
): number {
  const minSize = opts?.minSize ?? 9.5;
  const paragraphs = String(text || '').split(/\r?\n/);
  let size = preferredSize;
  while (size > minSize) {
    const allSingle = paragraphs.every(
      (p) => !p.trim() || measureExcelWrappedLines(p, effectiveColWidth, { bold: opts?.bold, italic: opts?.italic, fontSize: size }) <= 1
    );
    if (allSingle) return size;
    size = Number((size - 0.5).toFixed(1));
  }
  return minSize;
}

export async function exportMau40ReportExcel(
  draft: Mau40DraftState,
  fileName?: string
): Promise<void> {
  // Previous approved layout is now the permanent baseline; pending_patch_enabled toggles the latest 3 refinements
  const useCustomFmt = true;
  const applyPatchV2 = draft.pending_patch_enabled !== false;

  const wb = new ExcelJS.Workbook();
  wb.creator = 'Quản lý cơ sở nuôi ĐVHD';
  wb.created = new Date();

  const ws = wb.addWorksheet('Báo cáo Mẫu 40', {
    pageSetup: {
      paperSize: 9, // A4
      orientation: 'landscape',
      horizontalCentered: true,
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      margins: {
        left: 0.2,
        right: 0.2,
        top: 0.25,
        bottom: 0.25,
        header: 0.15,
        footer: 0.15
      }
    }
  });

  // Compute tight column B width from actual owner names
  const testV3On = draft.test_v3_enabled !== false;
  const maxOwnerW = draft.table11_rows.reduce(
    (m, row) => Math.max(m, visualTextWidth(row.owner_and_address || '', { fontSize: 12 })),
    15
  );
  const tightColB = Math.max(18, Math.min(23.5, Number((maxOwnerW + 2.2).toFixed(1))));
  // *Test v3: Measure max facility_code width so col 11 NEVER wraps codes to line 2; widen col 12 to 21.5 (2 lines); tighten col 14 & 15!
  const maxFacCodeW = draft.table11_rows.reduce(
    (m, row) => Math.max(m, visualTextWidth(row.facility_code || '', { fontSize: 12 })),
    12
  );
  const col11W = testV3On ? Math.max(17.5, Math.min(24, Number((maxFacCodeW + 2.6).toFixed(1)))) : 14.5;
  const col12W = testV3On ? 21.5 : 18.5;
  const col14W = testV3On ? 8.8 : 10.5;
  const col15W = testV3On ? 14.5 : (applyPatchV2 ? 19.5 : 15.5);

  // Patch v2 widens col O slightly (19.5) so Table 1.2 Total row Ghi chú (M:O = 43.5) stays cleanly on 1 line at 10.5pt
  const colWidths = applyPatchV2
    ? [5.2, tightColB, 20, 23, 13.5, 6.5, 6.5, 6.5, 6.5, 13, col11W, col12W, 13.5, col14W, col15W]
    : [5.2, tightColB, 20, 23, 12.8, 6.5, 6.5, 6.5, 6.5, 13, col11W, col12W, 13.5, col14W, col15W];
  ws.columns = colWidths.map((width) => ({ width }));
  const preserveRows = new Set<number>();
  const headerRows = new Set<number>();

  const sumColW = (c1: number, c2: number) => {
    let s = 0;
    for (let c = c1; c <= c2; c++) s += colWidths[c - 1] ?? 12;
    return s;
  };
  const totalTableW = sumColW(1, 15);
  const tblFont = useCustomFmt ? 12 : 10.5;
  const tblHeaderFont = useCustomFmt ? 12 : 10;
  const subNumFont = useCustomFmt ? 11 : 9.5;

  const BORDER_THIN: Partial<ExcelJS.Borders> = {
    top: { style: 'thin', color: { argb: 'FF334155' } },
    bottom: { style: 'thin', color: { argb: 'FF334155' } },
    left: { style: 'thin', color: { argb: 'FF334155' } },
    right: { style: 'thin', color: { argb: 'FF334155' } }
  };
  const FILL_HEADER: ExcelJS.Fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE8EEF5' } };
  const FILL_SUBNUM: ExcelJS.Fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF5F7FA' } };
  const FILL_GROUP: ExcelJS.Fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF9FAFB' } };
  const FILL_TOTAL: ExcelJS.Fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEEF2F7' } };

  const styleRange = (
    r1: number,
    c1: number,
    r2: number,
    c2: number,
    style: {
      font?: Partial<ExcelJS.Font>;
      alignment?: Partial<ExcelJS.Alignment>;
      fill?: ExcelJS.Fill;
      border?: Partial<ExcelJS.Borders>;
      numFmt?: string;
    }
  ) => {
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const cell = ws.getCell(r, c);
        if (style.font) cell.font = { name: 'Times New Roman', size: 10.5, ...style.font };
        if (style.alignment) cell.alignment = { vertical: 'middle', wrapText: true, ...style.alignment };
        if (style.fill) cell.fill = style.fill;
        if (style.border) cell.border = style.border;
        if (style.numFmt) cell.numFmt = style.numFmt;
      }
    }
  };

  // ======================== PHẦN ĐẦU TRANG (Rows 1..9) ========================
  const leftHdrW = sumColW(1, 5);
  const rightHdrW = sumColW(8, 15);

  const govText = draft.governing_agency || 'CHI CỤC KIỂM LÂM THÀNH PHỐ HẢI PHÒNG';
  ws.mergeCells('A1:E1');
  ws.getCell('A1').value = govText;
  styleRange(1, 1, 1, 5, {
    font: { size: useCustomFmt ? fitSingleLineFontSize(govText, leftHdrW, 13) : 11 },
    alignment: { horizontal: 'center' }
  });

  const nationText = 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM';
  ws.mergeCells('H1:O1');
  ws.getCell('H1').value = nationText;
  styleRange(1, 8, 1, 15, {
    font: { size: useCustomFmt ? fitSingleLineFontSize(nationText, rightHdrW, 13, { bold: true }) : 11, bold: true },
    alignment: { horizontal: 'center' }
  });
  ws.getRow(1).height = useCustomFmt ? 19 : 20;
  if (useCustomFmt) preserveRows.add(1);

  const unitText = (draft.unit_name || 'ĐƠN VỊ QUẢN LÝ').toUpperCase();
  ws.mergeCells('A2:E2');
  ws.getCell('A2').value = unitText;
  styleRange(2, 1, 2, 5, {
    font: { size: useCustomFmt ? fitSingleLineFontSize(unitText, leftHdrW, 13, { bold: true }) : 11, bold: true },
    alignment: { horizontal: 'center' }
  });

  const mottoText = 'Độc lập - Tự do - Hạnh phúc';
  const mottoFontSize = useCustomFmt ? fitSingleLineFontSize(mottoText, rightHdrW, 13, { bold: true }) : 11;
  ws.mergeCells('H2:O2');
  ws.getCell('H2').value = mottoText;
  styleRange(2, 8, 2, 15, {
    font: { size: mottoFontSize, bold: true },
    alignment: { horizontal: 'center' }
  });
  ws.getRow(2).height = useCustomFmt ? 19 : 20;
  if (useCustomFmt) preserveRows.add(2);

  ws.mergeCells('A3:E3');
  ws.getCell('A3').value = '──────────';
  styleRange(3, 1, 3, 5, {
    font: { size: useCustomFmt ? 11 : 10, color: { argb: 'FF000000' } },
    alignment: { horizontal: 'center' }
  });

  ws.mergeCells('H3:O3');
  ws.getCell('H3').value = buildMatchingUnderline(mottoText, {
    fontName: 'Times New Roman',
    fontSizePt: mottoFontSize,
    bold: true
  });
  styleRange(3, 8, 3, 15, {
    font: { size: mottoFontSize, color: { argb: 'FF000000' } },
    alignment: { horizontal: 'center' }
  });
  ws.getRow(3).height = useCustomFmt ? 12 : 15;
  preserveRows.add(3);

  if (draft.include_doc_number) {
    ws.mergeCells('A4:E4');
    const rawNum = (draft.doc_number || '').trim();
    const rawSuffix = (draft.doc_suffix || '').trim();
    // Custom format: gap between ':' and '/' is 1/3 longer (9 spaces vs 6 spaces)
    const blankGap = useCustomFmt ? '         ' : '      ';
    const formattedDocNo = rawNum.includes('/')
      ? rawNum
      : rawNum
        ? `${rawNum}${rawSuffix}`
        : `${blankGap}${rawSuffix}`;
    const docNoText = `Số: ${formattedDocNo}`;
    ws.getCell('A4').value = docNoText;
    styleRange(4, 1, 4, 5, {
      font: { size: useCustomFmt ? fitSingleLineFontSize(docNoText, leftHdrW, 13) : 10.5 },
      alignment: { horizontal: 'center' }
    });
  }
  const dateLineText = draft.date_line || 'Hải Phòng, ngày ... tháng ... năm ...';
  ws.mergeCells('H4:O4');
  ws.getCell('H4').value = dateLineText;
  styleRange(4, 8, 4, 15, {
    font: { size: useCustomFmt ? fitSingleLineFontSize(dateLineText, rightHdrW, 13, { italic: true }) : 11, italic: true },
    alignment: { horizontal: 'center' }
  });
  ws.getRow(4).height = useCustomFmt ? 18.5 : 20;
  if (useCustomFmt) preserveRows.add(4);
  ws.getRow(5).height = useCustomFmt ? 5 : 8;
  preserveRows.add(5);

  ws.mergeCells('A6:O6');
  ws.getCell('A6').value = draft.report_title || 'BÁO CÁO';
  styleRange(6, 1, 6, 15, { font: { size: 13, bold: true }, alignment: { horizontal: 'center' } });
  ws.getRow(6).height = useCustomFmt ? 20 : 24;
  if (useCustomFmt) preserveRows.add(6);

  ws.mergeCells('A7:O7');
  ws.getCell('A7').value = draft.report_subtitle;
  const longestSubLine = (draft.report_subtitle || '')
    .split(/\r?\n/)
    .reduce((a, b) => (b.length > a.length ? b : a), '');
  styleRange(7, 1, 7, 15, {
    font: {
      size: useCustomFmt ? fitSingleLineFontSize(longestSubLine, totalTableW, 13, { bold: true }) : 11.5,
      bold: true
    },
    alignment: { horizontal: 'center' }
  });
  ws.getRow(7).height = 38;

  // Merge full table width A8:O8 so the solid black divider line is centered identically to "BÁO CÁO" & "Kính gửi"
  ws.mergeCells('A8:O8');
  ws.getCell('A8').value = '──────────────';
  styleRange(8, 1, 8, 15, {
    font: { size: useCustomFmt ? 11 : 10, color: { argb: 'FF000000' } },
    alignment: { horizontal: 'center', vertical: 'middle' }
  });
  ws.getRow(8).height = useCustomFmt ? 18 : 20;
  preserveRows.add(8);

  const recipientText = draft.recipient || 'Kính gửi: Chi cục Kiểm lâm thành phố Hải Phòng';
  const recipientLines = recipientText.split(/\r?\n/);
  const longestRecipLine = recipientLines.reduce((a, b) => (b.length > a.length ? b : a), '');
  ws.mergeCells('A9:O9');
  ws.getCell('A9').value = recipientText;
  styleRange(9, 1, 9, 15, {
    font: { size: useCustomFmt ? fitSingleLineFontSize(longestRecipLine, totalTableW, 13) : 11 },
    alignment: { horizontal: 'center', vertical: 'bottom', wrapText: true }
  });
  ws.getRow(9).height = recipientLines.length > 1 ? Math.max(38, recipientLines.length * 18 + 6) : 25;
  preserveRows.add(9);
  ws.getRow(10).height = useCustomFmt ? 6 : 8;
  preserveRows.add(10);

  // ======================== MỤC I: BẢNG 1.1 ========================
  let r = 11;
  ws.mergeCells(r, 1, r, 15);
  ws.getCell(r, 1).value = draft.section1_title;
  styleRange(r, 1, r, 15, {
    font: {
      size: useCustomFmt ? fitSingleLineFontSize(draft.section1_title, totalTableW, 13, { bold: true }) : 11,
      bold: true
    },
    alignment: { horizontal: 'left' }
  });
  ws.getRow(r).height = 22;
  r++;

  ws.mergeCells(r, 1, r, 15);
  ws.getCell(r, 1).value = draft.table11_title;
  styleRange(r, 1, r, 15, {
    font: {
      size: useCustomFmt ? fitSingleLineFontSize(draft.table11_title, totalTableW, 13, { bold: true, italic: true }) : 10.5,
      bold: true,
      italic: true
    },
    alignment: { horizontal: 'left' }
  });
  ws.getRow(r).height = 24;
  r++;

  const t11H1 = r;
  const t11H2 = r + 1;
  const t11H3 = r + 2;
  const t11Num = r + 3;

  ws.mergeCells(t11H1, 1, t11H3, 1); ws.getCell(t11H1, 1).value = 'TT';
  ws.mergeCells(t11H1, 2, t11H3, 2); ws.getCell(t11H1, 2).value = 'Họ tên và địa chỉ\ncủa chủ nuôi';
  ws.mergeCells(t11H1, 3, t11H1, 4); ws.getCell(t11H1, 3).value = 'Tên loài nuôi';
  ws.mergeCells(t11H1, 5, t11H3, 5); ws.getCell(t11H1, 5).value = 'Tổng';
  ws.mergeCells(t11H1, 6, t11H1, 7); ws.getCell(t11H1, 6).value = 'Bố mẹ';
  ws.mergeCells(t11H1, 8, t11H1, 10); ws.getCell(t11H1, 8).value = 'Các cá thể khác';
  ws.mergeCells(t11H1, 11, t11H3, 11); ws.getCell(t11H1, 11).value = 'Mã số cơ sở\nnuôi, trồng (1)';
  ws.mergeCells(t11H1, 12, t11H2, 13);
  ws.getCell(t11H1, 12).value = useCustomFmt
    ? 'Cơ sở được Ban Thư ký CITES cấp mã số, cơ sở BTĐDSH'
    : 'Cơ sở được Ban Thư ký\nCITES cấp mã số,\ncơ sở BTĐDSH';
  ws.mergeCells(t11H1, 14, t11H3, 14); ws.getCell(t11H1, 14).value = 'Mục đích\nnuôi (2)';
  ws.mergeCells(t11H1, 15, t11H3, 15); ws.getCell(t11H1, 15).value = 'Ghi chú';

  ws.mergeCells(t11H2, 3, t11H3, 3); ws.getCell(t11H2, 3).value = 'Tên tiếng Việt';
  ws.mergeCells(t11H2, 4, t11H3, 4); ws.getCell(t11H2, 4).value = 'Tên khoa học';
  ws.mergeCells(t11H2, 6, t11H3, 6); ws.getCell(t11H2, 6).value = 'Đực';
  ws.mergeCells(t11H2, 7, t11H3, 7); ws.getCell(t11H2, 7).value = 'Cái';
  ws.mergeCells(t11H2, 8, t11H3, 8); ws.getCell(t11H2, 8).value = 'Đực';
  ws.mergeCells(t11H2, 9, t11H3, 9); ws.getCell(t11H2, 9).value = 'Cái';
  ws.mergeCells(t11H2, 10, t11H3, 10); ws.getCell(t11H2, 10).value = 'Chưa xác định\nđược giới tính';

  ws.getCell(t11H3, 12).value = useCustomFmt
    ? 'Mã số/ GCN cơ sở BTĐDSH số'
    : 'Mã số/ GCN cơ sở\nBTĐDSH số';
  ws.getCell(t11H3, 13).value = 'Ngày cấp';

  styleRange(t11H1, 1, t11H3, 15, {
    font: { size: tblHeaderFont, bold: true },
    alignment: { horizontal: 'center' },
    fill: FILL_HEADER,
    border: BORDER_THIN
  });
  ws.getRow(t11H1).height = 21;
  ws.getRow(t11H2).height = 24;
  ws.getRow(t11H3).height = 34;
  headerRows.add(t11H1);
  headerRows.add(t11H2);
  headerRows.add(t11H3);

  [1, 2, 3, 4, '5=6+7+8+9+10', 6, 7, 8, 9, 10, 11, 12, 13, 14, 15].forEach((v, idx) => {
    ws.getCell(t11Num, idx + 1).value = v;
  });
  styleRange(t11Num, 1, t11Num, 15, {
    font: { size: subNumFont, italic: true },
    alignment: { horizontal: 'center' },
    fill: FILL_SUBNUM,
    border: BORDER_THIN
  });
  // Patch v2: E16 ("5=6+7+8+9+10") font size 9pt (vs 9.5pt) so it stays strictly on 1 unclipped line
  ws.getCell(t11Num, 5).font = { name: 'Times New Roman', size: applyPatchV2 ? 9 : 9.5, italic: true };
  if (applyPatchV2) {
    ws.getCell(t11Num, 5).alignment = { horizontal: 'center', vertical: 'middle', wrapText: false };
  }
  ws.getRow(t11Num).height = 18;
  r = t11Num + 1;

  // Group draft.table11_rows by Commune -> Village -> Facility
  const communeMap = new Map<string, Map<string, Map<string, Mau40Table11Row[]>>>();
  for (const row of draft.table11_rows) {
    const comm = row.commune?.trim() || 'Chưa phân Xã/Phường';
    const vill = row.village?.trim() || 'Chưa phân Tổ/Thôn/Phố';
    const facKey = row.facility_id || row.owner_and_address?.trim() || row.id;
    if (!communeMap.has(comm)) communeMap.set(comm, new Map());
    const vMap = communeMap.get(comm)!;
    if (!vMap.has(vill)) vMap.set(vill, new Map());
    const fMap = vMap.get(vill)!;
    if (!fMap.has(facKey)) fMap.set(facKey, []);
    fMap.get(facKey)!.push(row);
  }

  const parseNumOrBlank = (s: string): number | '' => {
    const t = String(s ?? '').trim();
    if (!t) return '';
    const n = Number(t);
    return Number.isFinite(n) ? n : '';
  };

  let commIdx = 0;
  for (const [communeName, villageMap] of communeMap.entries()) {
    ws.mergeCells(r, 2, r, 15);
    ws.getCell(r, 1).value = toAlphaLetter(commIdx++);
    ws.getCell(r, 2).value = communeName;
    styleRange(r, 1, r, 15, {
      font: { size: tblFont, bold: true },
      alignment: { horizontal: 'left' },
      fill: FILL_GROUP,
      border: BORDER_THIN
    });
    ws.getCell(r, 1).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    ws.getRow(r).height = 20;
    r++;

    let villIdx = 1;
    for (const [villageName, facGroupMap] of villageMap.entries()) {
      ws.mergeCells(r, 2, r, 15);
      ws.getCell(r, 1).value = `${toRomanNumeral(villIdx++)}.`;
      ws.getCell(r, 2).value = villageName;
      styleRange(r, 1, r, 15, {
        font: { size: tblFont, bold: true, italic: true },
        alignment: { horizontal: 'left' },
        border: BORDER_THIN
      });
      ws.getCell(r, 1).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      ws.getRow(r).height = 19.5;
      r++;

      const sortedFacGroups = sortFacilitiesABC(
        [...facGroupMap.values()].map((facRows) => ({
          owner_name: facRows[0]?.owner_and_address || '',
          facility_name: facRows[0]?.owner_and_address || '',
          facRows
        }))
      );
      let facStt = 1;
      for (const { facRows } of sortedFacGroups) {
        const startFacRow = r;
        const endFacRow = r + facRows.length - 1;
        const first = facRows[0];

        for (let i = 0; i < facRows.length; i++) {
          const item = facRows[i];
          const curR = r + i;
          if (i === 0) {
            ws.getCell(curR, 1).value = facStt;
            ws.getCell(curR, 2).value = first.owner_and_address;
            ws.getCell(curR, 11).value = first.facility_code || '';
            ws.getCell(curR, 12).value = first.cites_code || '';
            ws.getCell(curR, 13).value = first.issue_date ? normalizeDateIfISO(first.issue_date) : '';
            ws.getCell(curR, 15).value = first.note || '';
          }

          ws.getCell(curR, 3).value = item.vietnamese_name || '';
          ws.getCell(curR, 4).value = item.scientific_name || '';

          const bmDuc = item.is_growth_only ? '' : parseNumOrBlank(item.bm_duc);
          const bmCai = item.is_growth_only ? '' : parseNumOrBlank(item.bm_cai);
          const kDuc = parseNumOrBlank(item.k_duc);
          const kCai = parseNumOrBlank(item.k_cai);
          const kCxd = parseNumOrBlank(item.k_cxd);
          const hasAnyNum = [bmDuc, bmCai, kDuc, kCai, kCxd].some((v) => v !== '');
          const sumVal = computeRowTotal(item);

          ws.getCell(curR, 5).value = {
            formula: `IF(COUNT(F${curR}:J${curR})=0,"",SUM(F${curR}:J${curR}))`,
            result: hasAnyNum ? sumVal : ''
          };
          if (bmDuc !== '') ws.getCell(curR, 6).value = bmDuc;
          if (bmCai !== '') ws.getCell(curR, 7).value = bmCai;
          if (kDuc !== '') ws.getCell(curR, 8).value = kDuc;
          if (kCai !== '') ws.getCell(curR, 9).value = kCai;
          if (kCxd !== '') ws.getCell(curR, 10).value = kCxd;
          ws.getCell(curR, 14).value = item.purpose_symbol || '';

          styleRange(curR, 1, curR, 15, {
            font: { size: tblFont },
            alignment: { horizontal: 'left' },
            border: BORDER_THIN
          });
          ws.getCell(curR, 4).font = { name: 'Times New Roman', size: tblFont, italic: true };
          [1, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14].forEach((cIdx) => {
            ws.getCell(curR, cIdx).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
          });
          [5, 6, 7, 8, 9, 10].forEach((cIdx) => {
            ws.getCell(curR, cIdx).numFmt = '#,##0';
          });

          const spLines = Math.max(
            measureExcelWrappedLines(item.vietnamese_name || '', colWidths[2]),
            measureExcelWrappedLines(item.scientific_name || '', colWidths[3], { italic: true }),
            facRows.length === 1 ? measureExcelWrappedLines(first.owner_and_address || '', colWidths[1]) : 1
          );
          ws.getRow(curR).height = spLines <= 1 ? 19.5 : Math.min(180, spLines * 15.2 + 6);
        }

        if (endFacRow > startFacRow) {
          for (const mergeCol of [1, 2, 11, 12, 13, 15]) {
            ws.mergeCells(startFacRow, mergeCol, endFacRow, mergeCol);
          }
          const addrLines = measureExcelWrappedLines(first.owner_and_address || '', colWidths[1]);
          const neededH = addrLines <= 1 ? 19.5 : addrLines * 15.2 + 6;
          let sumH = 0;
          for (let rr = startFacRow; rr <= endFacRow; rr++) sumH += ws.getRow(rr).height || 19.5;
          if (neededH > sumH) {
            const extra = (neededH - sumH) / (endFacRow - startFacRow + 1);
            for (let rr = startFacRow; rr <= endFacRow; rr++) {
              ws.getRow(rr).height = Number(((ws.getRow(rr).height || 19.5) + extra).toFixed(1));
            }
          }
          // *Test v3: Prevent 1 multi-species facility from splitting across 2 printed A4 landscape pages
          if (testV3On && startFacRow > 1) {
            // Printable height on A4 landscape scaled by fitToWidth (totalTableW ~ 200 chars -> ~580pt effective per page)
            const PAGE_BUDGET_PT = 540;
            let cumH = 0;
            for (let rr = 1; rr < startFacRow; rr++) cumH += ws.getRow(rr).height || 19.5;
            let facH = 0;
            for (let rr = startFacRow; rr <= endFacRow; rr++) facH += ws.getRow(rr).height || 19.5;
            const posOnPage = cumH % PAGE_BUDGET_PT;
            if (posOnPage > 120 && posOnPage + facH > PAGE_BUDGET_PT) {
              ws.getRow(startFacRow - 1).addPageBreak();
            }
          }
        }

        facStt++;
        r = endFacRow + 1;
      }
    }
  }

  if (draft.table11_rows.length === 0) {
    ws.mergeCells(r, 1, r, 15);
    ws.getCell(r, 1).value = 'Không phát sinh';
    styleRange(r, 1, r, 15, { font: { size: tblFont, italic: true }, alignment: { horizontal: 'center' }, border: BORDER_THIN });
    ws.getRow(r).height = 20;
    r++;
  }

  r++;

  // ======================== BẢNG 1.2: TỔNG HỢP THEO LOÀI ========================
  ws.mergeCells(r, 1, r, 15);
  ws.getCell(r, 1).value = draft.table12_title;
  styleRange(r, 1, r, 15, {
    font: {
      size: useCustomFmt ? fitSingleLineFontSize(draft.table12_title, totalTableW, 13, { bold: true, italic: true }) : 10.5,
      bold: true,
      italic: true
    },
    alignment: { horizontal: 'left' }
  });
  ws.getRow(r).height = 22;
  r++;

  const t12H1 = r;
  const t12H2 = r + 1;
  const t12Num = r + 2;

  ws.mergeCells(t12H1, 1, t12H2, 1); ws.getCell(t12H1, 1).value = 'TT';
  ws.mergeCells(t12H1, 2, t12H1, 7); ws.getCell(t12H1, 2).value = 'Tên loài nuôi';
  ws.mergeCells(t12H1, 8, t12H1, 12); ws.getCell(t12H1, 8).value = 'Số lượng';
  ws.mergeCells(t12H1, 13, t12H2, 15); ws.getCell(t12H1, 13).value = 'Ghi chú';

  ws.mergeCells(t12H2, 2, t12H2, 3); ws.getCell(t12H2, 2).value = 'Tên tiếng Việt';
  ws.mergeCells(t12H2, 4, t12H2, 7); ws.getCell(t12H2, 4).value = 'Tên khoa học';
  ws.mergeCells(t12H2, 8, t12H2, 10); ws.getCell(t12H2, 8).value = 'Tổng số cá thể';
  ws.mergeCells(t12H2, 11, t12H2, 12); ws.getCell(t12H2, 11).value = 'Tổng số cơ sở nuôi';

  const t12Font = testV3On ? 11 : tblFont;
  const t12HdrFont = testV3On ? 11 : tblHeaderFont;
  const t12SubNumFont = testV3On ? 11 : subNumFont;

  styleRange(t12H1, 1, t12H2, 15, {
    font: { size: t12HdrFont, bold: true },
    alignment: { horizontal: 'center' },
    fill: FILL_HEADER,
    border: BORDER_THIN
  });
  ws.getRow(t12H1).height = 20;
  ws.getRow(t12H2).height = 24;
  headerRows.add(t12H1);
  headerRows.add(t12H2);

  ws.getCell(t12Num, 1).value = 1;
  ws.mergeCells(t12Num, 2, t12Num, 3); ws.getCell(t12Num, 2).value = 2;
  ws.mergeCells(t12Num, 4, t12Num, 7); ws.getCell(t12Num, 4).value = 3;
  ws.mergeCells(t12Num, 8, t12Num, 10); ws.getCell(t12Num, 8).value = 4;
  ws.mergeCells(t12Num, 11, t12Num, 12); ws.getCell(t12Num, 11).value = 5;
  ws.mergeCells(t12Num, 13, t12Num, 15); ws.getCell(t12Num, 13).value = 6;
  styleRange(t12Num, 1, t12Num, 15, {
    font: { size: t12SubNumFont, italic: true },
    alignment: { horizontal: 'center' },
    fill: FILL_SUBNUM,
    border: BORDER_THIN
  });
  ws.getRow(t12Num).height = 18;
  r = t12Num + 1;

  const t12Data = computeMau40Table12FromDraft(draft.table11_rows, draft.table12_notes);

  const writeAggGroup = (
    roman: string,
    title: string,
    list: typeof t12Data.groupI
  ): { startRow: number; endRow: number } => {
    ws.mergeCells(r, 2, r, 15);
    ws.getCell(r, 1).value = roman;
    ws.getCell(r, 2).value = title;
    styleRange(r, 1, r, 15, {
      font: { size: t12Font, bold: true },
      alignment: { horizontal: 'left' },
      fill: FILL_GROUP,
      border: BORDER_THIN
    });
    ws.getCell(r, 1).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    ws.getRow(r).height = 20;
    r++;

    const startRow = r;
    const rowsToWrite = list.length > 0 ? list : [null];
    rowsToWrite.forEach((item, idx) => {
      ws.mergeCells(r, 2, r, 3);
      ws.mergeCells(r, 4, r, 7);
      ws.mergeCells(r, 8, r, 10);
      ws.mergeCells(r, 11, r, 12);
      ws.mergeCells(r, 13, r, 15);
      if (item) {
        ws.getCell(r, 1).value = idx + 1;
        ws.getCell(r, 2).value = item.vietnamese_name;
        ws.getCell(r, 4).value = item.scientific_name;
        ws.getCell(r, 8).value = item.total_individuals;
        ws.getCell(r, 11).value = item.total_facilities;
        ws.getCell(r, 13).value = item.note || '';
      }
      styleRange(r, 1, r, 15, { font: { size: t12Font }, alignment: { horizontal: 'left' }, border: BORDER_THIN });
      ws.getCell(r, 1).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      ws.getCell(r, 4).font = { name: 'Times New Roman', size: t12Font, italic: true };
      ws.getCell(r, 8).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      ws.getCell(r, 8).numFmt = '#,##0';
      ws.getCell(r, 11).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      ws.getCell(r, 11).numFmt = '#,##0';
      if (testV3On) {
        ws.getCell(r, 13).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      }
      ws.getRow(r).height = 19.5;
      r++;
    });
    return { startRow, endRow: r - 1 };
  };

  const g1Range = writeAggGroup('I', 'Động vật nguy cấp, quý, hiếm; động vật thuộc Phụ lục CITES', t12Data.groupI);
  const g2Range = writeAggGroup('II', 'Động vật rừng thông thường', t12Data.groupII);

  ws.mergeCells(r, 1, r, 7);
  ws.mergeCells(r, 8, r, 10);
  ws.mergeCells(r, 11, r, 12);
  ws.mergeCells(r, 13, r, 15);
  ws.getCell(r, 1).value = 'Tổng';
  // Col 4 (Tổng số cá thể): dynamic Excel SUM formula across Group I and Group II
  ws.getCell(r, 8).value = {
    formula: `IF(COUNT(H${g1Range.startRow}:H${g1Range.endRow},H${g2Range.startRow}:H${g2Range.endRow})=0,"",SUM(H${g1Range.startRow}:H${g1Range.endRow},H${g2Range.startRow}:H${g2Range.endRow}))`,
    result: t12Data.totalIndividuals
  };
  // Col 5 (Tổng số cơ sở nuôi): DISTINCT unique facility count (NOT SUM of species appearances!)
  ws.getCell(r, 11).value = t12Data.totalFacilities;
  // Col 6 (Ghi chú M:O): ưu tiên cỡ 10.5pt (rút gọn bỏ chữ "có") trên 1 dòng, trong khi toàn bảng 1.2 cỡ 11pt
  const rawTotalNote =
    draft.table12_total_note !== undefined ? draft.table12_total_note : t12Data.autoTotalNote;
  const totalRowNote = String(rawTotalNote || '').replace(/\(\s*có\s+/gi, '(');
  ws.getCell(r, 13).value = totalRowNote;
  styleRange(r, 1, r, 15, {
    font: { size: t12Font, bold: true },
    alignment: { horizontal: 'center' },
    fill: FILL_TOTAL,
    border: BORDER_THIN
  });
  ws.getCell(r, 8).numFmt = '#,##0';
  ws.getCell(r, 11).numFmt = '#,##0';
  ws.getCell(r, 13).font = {
    name: 'Times New Roman',
    size: 10.5,
    italic: true,
    bold: false
  };
  ws.getCell(r, 13).alignment = {
    horizontal: 'center',
    vertical: 'middle',
    wrapText: false
  };
  ws.getRow(r).height = 21;
  r += 2;

  // ======================== MỤC II: TRỒNG THỰC VẬT (WYSIWYG từ draft.section2_rows) ========================
  ws.mergeCells(r, 1, r, 15);
  ws.getCell(r, 1).value = draft.section2_title;
  styleRange(r, 1, r, 15, {
    font: {
      size: useCustomFmt ? fitSingleLineFontSize(draft.section2_title, totalTableW, 13, { bold: true }) : 11,
      bold: true
    },
    alignment: { horizontal: 'left' }
  });
  ws.getRow(r).height = 22;
  r++;

  const t2H1 = r;
  const t2H2 = r + 1;
  const t2H3 = r + 2;
  const t2Num = r + 3;

  ws.mergeCells(t2H1, 1, t2H3, 1); ws.getCell(t2H1, 1).value = 'TT';
  ws.mergeCells(t2H1, 2, t2H3, 2); ws.getCell(t2H1, 2).value = 'Họ và tên chủ\ncơ sở trồng';
  ws.mergeCells(t2H1, 3, t2H1, 4); ws.getCell(t2H1, 3).value = 'Loài thực vật trồng';
  ws.mergeCells(t2H1, 5, t2H1, 9); ws.getCell(t2H1, 5).value = 'Số lượng trồng hiện tại';
  ws.mergeCells(t2H1, 10, t2H3, 10); ws.getCell(t2H1, 10).value = 'Năm\ntrồng';
  ws.mergeCells(t2H1, 11, t2H3, 11); ws.getCell(t2H1, 11).value = 'Mã số cơ sở\nnuôi, trồng (1)';
  ws.mergeCells(t2H1, 12, t2H2, 13);
  ws.getCell(t2H1, 12).value = useCustomFmt
    ? 'Cơ sở được Ban Thư ký CITES cấp mã số, cơ sở BTĐDSH'
    : 'Cơ sở được Ban Thư ký\nCITES cấp mã số,\ncơ sở BTĐDSH';
  ws.mergeCells(t2H1, 14, t2H3, 14); ws.getCell(t2H1, 14).value = 'Mục đích\ntrồng (2)';
  ws.mergeCells(t2H1, 15, t2H3, 15); ws.getCell(t2H1, 15).value = 'Ghi chú';

  ws.mergeCells(t2H2, 3, t2H3, 3); ws.getCell(t2H2, 3).value = 'Tên phổ thông';
  ws.mergeCells(t2H2, 4, t2H3, 4); ws.getCell(t2H2, 4).value = 'Tên khoa học';
  ws.mergeCells(t2H2, 5, t2H3, 5); ws.getCell(t2H2, 5).value = 'Số lượng';
  ws.mergeCells(t2H2, 6, t2H3, 7); ws.getCell(t2H2, 6).value = 'Đơn vị tính';
  ws.mergeCells(t2H2, 8, t2H3, 9); ws.getCell(t2H2, 8).value = 'Diện tích\n(ha)';

  ws.getCell(t2H3, 12).value = useCustomFmt
    ? 'Mã số/ GCN cơ sở BTĐDSH số'
    : 'Mã số/ GCN cơ sở\nBTĐDSH số';
  ws.getCell(t2H3, 13).value = 'Ngày cấp';

  styleRange(t2H1, 1, t2H3, 15, {
    font: { size: tblHeaderFont, bold: true },
    alignment: { horizontal: 'center' },
    fill: FILL_HEADER,
    border: BORDER_THIN
  });
  ws.getRow(t2H1).height = 21;
  ws.getRow(t2H2).height = 22;
  ws.getRow(t2H3).height = 32;
  headerRows.add(t2H1);
  headerRows.add(t2H2);
  headerRows.add(t2H3);

  ws.getCell(t2Num, 1).value = 1;
  ws.getCell(t2Num, 2).value = 2;
  ws.getCell(t2Num, 3).value = 3;
  ws.getCell(t2Num, 4).value = 4;
  ws.getCell(t2Num, 5).value = 5;
  ws.mergeCells(t2Num, 6, t2Num, 7); ws.getCell(t2Num, 6).value = 6;
  ws.mergeCells(t2Num, 8, t2Num, 9); ws.getCell(t2Num, 8).value = 7;
  ws.getCell(t2Num, 10).value = 8;
  ws.getCell(t2Num, 11).value = 9;
  ws.getCell(t2Num, 12).value = 10;
  ws.getCell(t2Num, 13).value = 11;
  ws.getCell(t2Num, 14).value = 12;
  ws.getCell(t2Num, 15).value = 13;
  styleRange(t2Num, 1, t2Num, 15, {
    font: { size: subNumFont, italic: true },
    alignment: { horizontal: 'center' },
    fill: FILL_SUBNUM,
    border: BORDER_THIN
  });
  ws.getRow(t2Num).height = 18;
  r = t2Num + 1;

  const s2Rows = draft.section2_rows.length > 0 ? draft.section2_rows : [null, null, null];
  s2Rows.forEach((row2, idx) => {
    ws.mergeCells(r, 6, r, 7);
    ws.mergeCells(r, 8, r, 9);
    const hasData = row2 && Object.values(row2).some((v, vi) => vi > 0 && String(v || '').trim() !== '');
    if (row2 && hasData) {
      ws.getCell(r, 1).value = idx + 1;
      ws.getCell(r, 2).value = row2.owner_name;
      ws.getCell(r, 3).value = row2.common_name;
      ws.getCell(r, 4).value = row2.scientific_name;
      ws.getCell(r, 5).value = parseNumOrBlank(row2.quantity);
      ws.getCell(r, 6).value = row2.unit;
      ws.getCell(r, 8).value = parseNumOrBlank(row2.area_ha);
      ws.getCell(r, 10).value = row2.plant_year;
      ws.getCell(r, 11).value = row2.facility_code;
      ws.getCell(r, 12).value = row2.cites_code;
      ws.getCell(r, 13).value = row2.issue_date ? normalizeDateIfISO(row2.issue_date) : '';
      ws.getCell(r, 14).value = row2.purpose;
      ws.getCell(r, 15).value = row2.note;
    }
    styleRange(r, 1, r, 15, { font: { size: tblFont }, alignment: { horizontal: 'left' }, border: BORDER_THIN });
    [1, 5, 6, 8, 10, 11, 12, 13, 14].forEach((cIdx) => {
      ws.getCell(r, cIdx).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    });
    ws.getCell(r, 4).font = { name: 'Times New Roman', size: tblFont, italic: true };
    ws.getRow(r).height = 19.5;
    r++;
  });
  r++;

  // ======================== MỤC III: KHAI THÁC TỰ NHIÊN (WYSIWYG từ draft.section3_rows) ========================
  ws.mergeCells(r, 1, r, 15);
  ws.getCell(r, 1).value = draft.section3_title;
  styleRange(r, 1, r, 15, {
    font: {
      size: useCustomFmt ? fitSingleLineFontSize(draft.section3_title, totalTableW, 13, { bold: true }) : 11,
      bold: true
    },
    alignment: { horizontal: 'left' }
  });
  ws.getRow(r).height = 22;
  r++;

  const t3H1 = r;
  const t3H2 = r + 1;
  ws.mergeCells(t3H1, 1, t3H2, 1); ws.getCell(t3H1, 1).value = 'TT';
  ws.mergeCells(t3H1, 2, t3H1, 4); ws.getCell(t3H1, 2).value = 'Tổ chức, cá nhân khai thác';
  ws.mergeCells(t3H1, 5, t3H1, 12); ws.getCell(t3H1, 5).value = 'Loài động vật, thực vật khai thác';
  ws.mergeCells(t3H1, 13, t3H2, 14); ws.getCell(t3H1, 13).value = 'Địa điểm\nkhai thác';
  ws.mergeCells(t3H1, 15, t3H2, 15); ws.getCell(t3H1, 15).value = 'Ghi chú';

  ws.getCell(t3H2, 2).value = 'Tên';
  ws.mergeCells(t3H2, 3, t3H2, 4); ws.getCell(t3H2, 3).value = 'Địa chỉ';
  ws.mergeCells(t3H2, 5, t3H2, 6); ws.getCell(t3H2, 5).value = 'Tên phổ thông';
  ws.mergeCells(t3H2, 7, t3H2, 8); ws.getCell(t3H2, 7).value = 'Tên khoa học';
  ws.mergeCells(t3H2, 9, t3H2, 10); ws.getCell(t3H2, 9).value = 'Loại mẫu vật\nkhai thác';
  ws.getCell(t3H2, 11).value = 'Số lượng';
  ws.getCell(t3H2, 12).value = 'Đơn vị tính';

  styleRange(t3H1, 1, t3H2, 15, {
    font: { size: tblHeaderFont, bold: true },
    alignment: { horizontal: 'center' },
    fill: FILL_HEADER,
    border: BORDER_THIN
  });
  ws.getRow(t3H1).height = 21;
  ws.getRow(t3H2).height = 28;
  headerRows.add(t3H1);
  headerRows.add(t3H2);
  r = t3H2 + 1;

  const s3Rows = draft.section3_rows.length > 0 ? draft.section3_rows : [null, null, null];
  s3Rows.forEach((row3, idx) => {
    ws.mergeCells(r, 3, r, 4);
    ws.mergeCells(r, 5, r, 6);
    ws.mergeCells(r, 7, r, 8);
    ws.mergeCells(r, 9, r, 10);
    ws.mergeCells(r, 13, r, 14);
    const hasData = row3 && Object.values(row3).some((v, vi) => vi > 0 && String(v || '').trim() !== '');
    if (row3 && hasData) {
      ws.getCell(r, 1).value = idx + 1;
      ws.getCell(r, 2).value = row3.org_name;
      ws.getCell(r, 3).value = row3.org_address;
      ws.getCell(r, 5).value = row3.common_name;
      ws.getCell(r, 7).value = row3.scientific_name;
      ws.getCell(r, 9).value = row3.specimen_type;
      ws.getCell(r, 11).value = parseNumOrBlank(row3.quantity);
      ws.getCell(r, 12).value = row3.unit;
      ws.getCell(r, 13).value = row3.location;
      ws.getCell(r, 15).value = row3.note;
    }
    styleRange(r, 1, r, 15, { font: { size: tblFont }, alignment: { horizontal: 'left' }, border: BORDER_THIN });
    [1, 11, 12].forEach((cIdx) => {
      ws.getCell(r, cIdx).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    });
    ws.getCell(r, 7).font = { name: 'Times New Roman', size: tblFont, italic: true };
    ws.getRow(r).height = 19.5;
    r++;
  });
  r++;

  // ======================== CHÂN TRANG & KHỐI CHỮ KÝ (BỎ dòng "Ký, ghi rõ họ tên và đóng dấu") ========================
  // Đặt "Nơi nhận" tại cột 2 (cột B) — sát ngay cạnh bên phải của cột TT (cột A)
  const sigStart = r;
  (draft.recipients_lines || ['Nơi nhận:', '- Như trên;', '- Lưu: VT.']).forEach((line, idx) => {
    const targetRow = sigStart + idx;
    ws.mergeCells(targetRow, 2, targetRow, 8);
    const cell = ws.getCell(targetRow, 2);
    cell.value = line;
    cell.font = {
      name: 'Times New Roman',
      size: useCustomFmt ? (idx === 0 ? 12 : 11) : idx === 0 ? 10.5 : 10,
      bold: idx === 0,
      italic: idx === 0
    };
    cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
  });

  // Chức danh & Tên người ký cỡ 13 căn giữa dưới ô "Địa điểm khai thác" (cột 13..14 = M..N)
  const sigColStart = 13;
  const sigColEnd = 14;
  const sigSpanW = sumColW(sigColStart, sigColEnd);
  const sigTitleSize = 13;
  const signerNameText = (draft.signer_name || '').trim();
  // Patch v2: keep signer name strictly at 13pt on 1 single line, centered under M..N (wrapText: false so Excel centers cleanly without clipping!)
  const sigNameSize = applyPatchV2
    ? 13
    : fitSingleLineFontSize(signerNameText, sigSpanW, 13, { bold: true, minSize: 11 });
  const sigAlign: Partial<ExcelJS.Alignment> = {
    horizontal: 'center',
    vertical: 'middle',
    wrapText: !applyPatchV2
  };

  const sigTitleLines = (
    draft.signer_title_text ||
    (draft.signer_role === 'head' ? 'HẠT TRƯỞNG' : 'KT. HẠT TRƯỞNG\nPHÓ HẠT TRƯỞNG')
  )
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);

  if (sigTitleLines.length <= 1) {
    ws.mergeCells(sigStart, sigColStart, sigStart, sigColEnd);
    ws.getCell(sigStart, sigColStart).value = sigTitleLines[0] || 'HẠT TRƯỞNG';
    styleRange(sigStart, sigColStart, sigStart, sigColEnd, {
      font: { size: sigTitleSize, bold: true },
      alignment: sigAlign
    });
    ws.getRow(sigStart).height = 20;

    for (let k = 1; k <= 4; k++) {
      ws.getRow(sigStart + k).height = 18;
      preserveRows.add(sigStart + k);
    }

    ws.mergeCells(sigStart + 5, sigColStart, sigStart + 5, sigColEnd);
    ws.getCell(sigStart + 5, sigColStart).value = signerNameText;
    styleRange(sigStart + 5, sigColStart, sigStart + 5, sigColEnd, {
      font: { size: sigNameSize, bold: true },
      alignment: sigAlign
    });
    ws.getRow(sigStart + 5).height = 22;
    if (applyPatchV2) preserveRows.add(sigStart + 5);
  } else {
    sigTitleLines.forEach((line, li) => {
      const rr = sigStart + li;
      ws.mergeCells(rr, sigColStart, rr, sigColEnd);
      ws.getCell(rr, sigColStart).value = line;
      styleRange(rr, sigColStart, rr, sigColEnd, {
        font: { size: sigTitleSize, bold: true },
        alignment: sigAlign
      });
      ws.getRow(rr).height = 20;
    });

    const blankBase = sigStart + sigTitleLines.length;
    for (let k = 0; k < 4; k++) {
      ws.getRow(blankBase + k).height = 18;
      preserveRows.add(blankBase + k);
    }

    const nameRow = blankBase + 4;
    ws.mergeCells(nameRow, sigColStart, nameRow, sigColEnd);
    ws.getCell(nameRow, sigColStart).value = signerNameText;
    styleRange(nameRow, sigColStart, nameRow, sigColEnd, {
      font: { size: sigNameSize, bold: true },
      alignment: sigAlign
    });
    ws.getRow(nameRow).height = 22;
    if (applyPatchV2) preserveRows.add(nameRow);
  }

  // Run universal autoFitRowHeight across the entire worksheet (snug fit: zero clipping, zero wasted whitespace)
  autoFitRowHeight(ws, colWidths, { preserveRows, headerRows, minDataRowHeight: 18 });

  applyCanvasAutoFitToWorksheet(ws, {
    colCount: 15,
    singleLineRowHeight: 19.5,
    preserveRows,
    maxColWidthBoost: 2.5
  });

  const buffer = await wb.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName || 'Bao_cao_Mau_so_40.xlsx';
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
