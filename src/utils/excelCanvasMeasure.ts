import type ExcelJS from 'exceljs';

let cachedCtx: CanvasRenderingContext2D | null | undefined;

function getMeasureCtx(): CanvasRenderingContext2D | null {
  if (cachedCtx !== undefined) return cachedCtx;
  if (typeof document === 'undefined') {
    cachedCtx = null;
    return null;
  }
  try {
    const canvas = document.createElement('canvas');
    cachedCtx = canvas.getContext('2d');
  } catch {
    cachedCtx = null;
  }
  return cachedCtx;
}

export interface CanvasFontSpec {
  fontName?: string;
  fontSizePt?: number;
  bold?: boolean;
  italic?: boolean;
}

/**
 * Measures exact pixel width of a text string at 96 DPI using HTML5 Canvas `measureText()`
 * with the actual Times New Roman / Excel font specification.
 */
export function measureTextWidthPx(text: string, spec: CanvasFontSpec = {}): number {
  const s = String(text ?? '');
  if (!s) return 0;
  const pt = spec.fontSizePt ?? 12;
  const px = (pt * 96) / 72; // 1pt = 1.3333px at 96 DPI
  const ctx = getMeasureCtx();
  if (!ctx) {
    return s.length * px * 0.52;
  }
  const fontFamily = spec.fontName ? `"${spec.fontName}", "Times New Roman", serif` : '"Times New Roman", serif';
  ctx.font = `${spec.italic ? 'italic ' : ''}${spec.bold ? 'bold ' : ''}${px.toFixed(2)}px ${fontFamily}`;
  return ctx.measureText(s).width;
}

/**
 * Generates a solid continuous horizontal black line ("─" repeated) whose exact pixel width
 * matches `text` under the same font specification (e.g. "Độc lập - Tự do - Hạnh phúc").
 */
export function buildMatchingUnderline(text: string, spec: CanvasFontSpec = {}): string {
  const targetPx = measureTextWidthPx(text, spec);
  const dashPx = Math.max(1, measureTextWidthPx('─', { ...spec, bold: false }));
  const count = Math.max(10, Math.round(targetPx / dashPx));
  return '─'.repeat(count);
}

/**
 * Microsoft Excel's real 96-DPI pixel width for a given column `width` (Calibri-11 char units).
 */
export function excelColWidthToPixels(colWidthChars: number): number {
  return Math.max(20, Math.floor(colWidthChars * 7.0 + 5));
}

/**
 * Converts a required pixel width (including horizontal cell padding) back to Excel column `width`.
 */
export function pixelsToExcelColWidth(requiredPx: number): number {
  return Number(Math.max(4, (requiredPx + 12) / 7.0).toFixed(1));
}

/**
 * Simulates real word-wrapping using `canvas.measureText()` against the exact available pixel width
 * of a single or horizontally-merged Excel cell.
 */
export function measureCanvasWrappedLines(
  text: string,
  totalColWidthChars: number,
  spec: CanvasFontSpec = {}
): number {
  const raw = String(text ?? '');
  if (!raw.trim()) return 1;
  // Reserve 10px for Excel's internal left+right cell margin + tiny safety buffer (3%)
  const availablePx = Math.max(18, excelColWidthToPixels(totalColWidthChars) - 10) * 0.97;
  const spacePx = Math.max(3, measureTextWidthPx(' ', spec));

  let totalLines = 0;
  for (const para of raw.split(/\r?\n/)) {
    if (!para.trim()) {
      totalLines += 1;
      continue;
    }
    const words = para.split(/\s+/).filter(Boolean);
    let currentPx = 0;
    let lines = 1;
    for (const word of words) {
      const wPx = measureTextWidthPx(word, spec);
      if (currentPx === 0) {
        if (wPx > availablePx) {
          lines += Math.floor((wPx - 0.1) / availablePx);
          currentPx = wPx % availablePx;
        } else {
          currentPx = wPx;
        }
      } else if (currentPx + spacePx + wPx <= availablePx) {
        currentPx += spacePx + wPx;
      } else {
        lines += 1;
        if (wPx > availablePx) {
          lines += Math.floor((wPx - 0.1) / availablePx);
          currentPx = wPx % availablePx;
        } else {
          currentPx = wPx;
        }
      }
    }
    totalLines += lines;
  }
  return Math.max(1, totalLines);
}

/**
 * Computes tight row height in points from real canvas-measured line count:
 * - Uniform `singleLineHeightPt` when `lines <= 1`
 * - Tightly fitted multi-line height when `lines >= 2` so zero text is clipped
 */
export function computeCanvasRowHeightPt(
  lines: number,
  fontSizePt = 12,
  singleLineHeightPt = 19
): number {
  if (lines <= 1) return singleLineHeightPt;
  const lineStep = Math.max(13.2, fontSizePt * 1.24);
  return Number((lines * lineStep + 4.5).toFixed(1));
}

function getCellDisplayText(cell: ExcelJS.Cell): string {
  const v = cell.value;
  if (v === null || v === undefined) return '';
  if (typeof v === 'string') return v;
  if (typeof v === 'number') {
    return v.toLocaleString('vi-VN');
  }
  if (typeof v === 'object') {
    if ('result' in v && v.result !== undefined && v.result !== null) {
      return typeof v.result === 'number' ? v.result.toLocaleString('vi-VN') : String(v.result);
    }
    if ('richText' in v && Array.isArray((v as any).richText)) {
      return (v as any).richText.map((rt: any) => rt.text || '').join('');
    }
    if ('text' in v) return String((v as any).text || '');
  }
  return String(v);
}

/**
 * Applies a real `canvas.measureText()` post-pass to an ExcelJS worksheet:
 * 1. Ensures single-line cells with `wrapText === false` or compact numeric/code/formula-header tokens
 *    never clip (adjusting column width gently within bounds).
 * 2. Measures EVERY populated cell (including horizontally & vertically merged cells) with exact pixel
 *    metrics and sets row heights tightly — keeping ALL 1-line data rows at a uniform height while
 *    preventing any clipped text in multi-line or merged cells.
 */
export function applyCanvasAutoFitToWorksheet(
  ws: ExcelJS.Worksheet,
  opts: {
    colCount: number;
    singleLineRowHeight?: number;
    preserveRows?: Set<number>;
    minRowHeight?: number;
    maxColWidthBoost?: number;
  }
): void {
  const colCount = opts.colCount;
  const singleLineH = opts.singleLineRowHeight ?? 19;
  const preserveRows = opts.preserveRows ?? new Set<number>();
  const maxBoost = opts.maxColWidthBoost ?? 4;

  // 1. Parse all merged cell ranges on the sheet
  interface MergeBox {
    r1: number;
    c1: number;
    r2: number;
    c2: number;
  }
  const merges: MergeBox[] = [];
  const mergeByTopLeft = new Map<string, MergeBox>();
  const coveredNonOrigin = new Set<string>();

  const rawMerges: string[] = Array.isArray((ws.model as any)?.merges)
    ? (ws.model as any).merges
    : [];
  const colLettersToNum = (letters: string) => {
    let n = 0;
    for (let i = 0; i < letters.length; i++) {
      n = n * 26 + (letters.charCodeAt(i) - 64);
    }
    return n;
  };
  for (const ref of rawMerges) {
    const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(ref);
    if (!m) continue;
    const box: MergeBox = {
      c1: colLettersToNum(m[1]),
      r1: Number(m[2]),
      c2: colLettersToNum(m[3]),
      r2: Number(m[4])
    };
    merges.push(box);
    mergeByTopLeft.set(`${box.r1}:${box.c1}`, box);
    for (let rr = box.r1; rr <= box.r2; rr++) {
      for (let cc = box.c1; cc <= box.c2; cc++) {
        if (rr !== box.r1 || cc !== box.c1) {
          coveredNonOrigin.add(`${rr}:${cc}`);
        }
      }
    }
  }

  // Snapshot base column widths
  const colWidths: number[] = [];
  for (let c = 1; c <= colCount; c++) {
    colWidths[c] = ws.getColumn(c).width || 10;
  }

  // 2. Pass 1: Gently widen single-column non-wrapping cells (e.g. "4=5+6+7+8+9", "5=6+7+8+9+10", dates, numbers)
  const rowCount = ws.rowCount;
  for (let r = 1; r <= rowCount; r++) {
    const row = ws.getRow(r);
    for (let c = 1; c <= colCount; c++) {
      if (coveredNonOrigin.has(`${r}:${c}`)) continue;
      const box = mergeByTopLeft.get(`${r}:${c}`);
      if (box && box.c2 > box.c1) continue; // skip horizontal merges for col widening
      const cell = row.getCell(c);
      const text = getCellDisplayText(cell).trim();
      if (!text) continue;
      const isNoWrap = cell.alignment?.wrapText === false;
      const isShortToken =
        /^\d+=[\d+]+$/.test(text) ||
        /^\d{2}\/\d{2}\/\d{4}$/.test(text) ||
        /^[\d.,]+$/.test(text);
      if (!isNoWrap && !isShortToken) continue;

      const font: CanvasFontSpec = {
        fontName: cell.font?.name || 'Times New Roman',
        fontSizePt: cell.font?.size || 12,
        bold: Boolean(cell.font?.bold),
        italic: Boolean(cell.font?.italic)
      };
      const reqWidth = pixelsToExcelColWidth(measureTextWidthPx(text, font));
      if (reqWidth > colWidths[c]) {
        const capped = Math.min(colWidths[c] + maxBoost, reqWidth);
        colWidths[c] = capped;
        ws.getColumn(c).width = capped;
      }
    }
  }

  const spanWidth = (c1: number, c2: number) => {
    let sum = 0;
    for (let c = c1; c <= c2; c++) sum += colWidths[c] || 10;
    return sum;
  };

  // 3. Pass 2: Compute exact row height for every non-preserved row (single-row cells & horizontal merges)
  const rowNeededH = new Map<number, number>();
  const rowHasMultiLine = new Set<number>();

  for (let r = 1; r <= rowCount; r++) {
    if (preserveRows.has(r)) continue;
    const row = ws.getRow(r);
    let maxH = 0;
    let hasAnyText = false;
    let multiLine = false;

    for (let c = 1; c <= colCount; c++) {
      if (coveredNonOrigin.has(`${r}:${c}`)) continue;
      const box = mergeByTopLeft.get(`${r}:${c}`);
      if (box && box.r2 > box.r1) continue; // handle vertical merges in Pass 3!

      const cell = row.getCell(c);
      const text = getCellDisplayText(cell);
      if (!text.trim()) continue;
      hasAnyText = true;

      const font: CanvasFontSpec = {
        fontName: cell.font?.name || 'Times New Roman',
        fontSizePt: cell.font?.size || 12,
        bold: Boolean(cell.font?.bold),
        italic: Boolean(cell.font?.italic)
      };
      const wChars = box ? spanWidth(box.c1, box.c2) : colWidths[c];
      const lines = cell.alignment?.wrapText === false ? 1 : measureCanvasWrappedLines(text, wChars, font);
      if (lines > 1) multiLine = true;

      const h = computeCanvasRowHeightPt(lines, font.fontSizePt ?? 12, singleLineH);
      if (h > maxH) maxH = h;
    }

    if (hasAnyText) {
      rowNeededH.set(r, Math.max(opts.minRowHeight ?? singleLineH, maxH));
      if (multiLine) rowHasMultiLine.add(r);
    }
  }

  for (const [r, h] of rowNeededH.entries()) {
    ws.getRow(r).height = rowHasMultiLine.has(r) ? h : Math.max(singleLineH, h);
  }

  // 4. Pass 3: Distribute any extra needed height for vertically merged cells (`r2 > r1`)
  for (const box of merges) {
    if (box.r2 <= box.r1) continue;
    const cell = ws.getCell(box.r1, box.c1);
    const text = getCellDisplayText(cell);
    if (!text.trim()) continue;

    const font: CanvasFontSpec = {
      fontName: cell.font?.name || 'Times New Roman',
      fontSizePt: cell.font?.size || 12,
      bold: Boolean(cell.font?.bold),
      italic: Boolean(cell.font?.italic)
    };
    const wChars = spanWidth(box.c1, box.c2);
    const lines = measureCanvasWrappedLines(text, wChars, font);
    const neededTotalH = computeCanvasRowHeightPt(lines, font.fontSizePt ?? 12, singleLineH);

    let currentTotalH = 0;
    for (let rr = box.r1; rr <= box.r2; rr++) {
      currentTotalH += ws.getRow(rr).height || singleLineH;
    }
    if (neededTotalH > currentTotalH) {
      const spanRows = box.r2 - box.r1 + 1;
      const extraPerRow = (neededTotalH - currentTotalH) / spanRows;
      for (let rr = box.r1; rr <= box.r2; rr++) {
        ws.getRow(rr).height = Number(((ws.getRow(rr).height || singleLineH) + extraPerRow).toFixed(1));
      }
    }
  }
}
