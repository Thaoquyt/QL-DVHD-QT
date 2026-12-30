import { db, type AuditLogRecord } from '../db/database';

export const AUDIT_LOG_MAX_RECORDS = 100;
export const AUDIT_LOG_BATCH_SIZE = 100;
export const AUDIT_LOG_AUTO_EXPORTED_EVENT = 'wf-audit-log-auto-exported';
const AUDIT_EXPORTED_ONCE_KEY = 'wf_audit_log_exported_once';

let rotationInFlight: Promise<void> | null = null;
let recheckQueued = false;

function formatDateTimeSecondsVN(iso?: string): string {
  const d = iso ? new Date(iso) : new Date();
  if (Number.isNaN(d.getTime())) return String(iso || '');
  const dd = String(d.getDate()).padStart(2, '0');
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const yyyy = d.getFullYear();
  const hh = String(d.getHours()).padStart(2, '0');
  const mi = String(d.getMinutes()).padStart(2, '0');
  const ss = String(d.getSeconds()).padStart(2, '0');
  return `${dd}/${mm}/${yyyy} ${hh}:${mi}:${ss}`;
}

function buildAuditFilename(now: Date, count: number): string {
  const dd = String(now.getDate()).padStart(2, '0');
  const mm = String(now.getMonth() + 1).padStart(2, '0');
  const yyyy = now.getFullYear();
  const hh = String(now.getHours()).padStart(2, '0');
  const mi = String(now.getMinutes()).padStart(2, '0');
  const ss = String(now.getSeconds()).padStart(2, '0');
  return `NhatKyThaoTac_${dd}${mm}${yyyy}_${hh}${mi}${ss}_${count}dong.xlsx`;
}

async function exportAuditBatchToExcel(batch: AuditLogRecord[]): Promise<string> {
  const { buildStyledWorksheet, writeStyledWorkbook } = await import('../utils/excelStyleHelper');
  const headers = [
    'STT',
    'Thời gian',
    'Loại thao tác',
    'Bảng dữ liệu',
    'ID đối tượng',
    'Nội dung chi tiết',
    'Thiết bị'
  ];
  const body = batch.map((l, idx) => [
    idx + 1,
    formatDateTimeSecondsVN(l.created_at),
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
    dataEndRow: Math.max(1, aoa.length - 1),
    colCount: headers.length,
    centerColIndices: [0, 1, 2, 3]
  });
  const fileName = buildAuditFilename(new Date(), batch.length);
  await writeStyledWorkbook([{ name: 'NhatKyThaoTac', ws }], fileName);
  return fileName;
}

/**
 * Kiểm tra, tự động xuất Excel theo từng lô đúng 100 nhật ký chưa xuất và cắt tỉa IndexedDB
 * để luôn giữ tối đa 100 nhật ký gần nhất:
 * - Lần đầu (khi tổng số > 100, tức bản ghi thứ 101): xuất 100 nhật ký cũ nhất (1..100),
 *   đánh dấu đã xuất, cắt tỉa còn 100 bản ghi gần nhất (2..101).
 * - Các lần sau: cứ tích lũy đủ 100 nhật ký mới chưa xuất (VD 101..200) -> xuất đúng 100 bản ghi đó,
 *   đánh dấu đã xuất, luôn giữ tối đa 100 bản ghi gần nhất.
 * - Có mutex chống gọi chồng chéo khi ghi hàng loạt; chỉ đánh dấu đã xuất & cắt tỉa SAU KHI xuất Excel thành công.
 */
export function checkAndRotateAuditLogs(): Promise<void> {
  if (typeof window === 'undefined' || typeof document === 'undefined') {
    return Promise.resolve();
  }
  if (rotationInFlight) {
    recheckQueued = true;
    return rotationInFlight;
  }

  rotationInFlight = runRotationLoop().finally(() => {
    rotationInFlight = null;
    if (recheckQueued) {
      recheckQueued = false;
      void checkAndRotateAuditLogs();
    }
  });
  return rotationInFlight;
}

async function runRotationLoop(): Promise<void> {
  try {
    let exportedAnyBatch = false;
    let lastFileName = '';
    let totalExportedRows = 0;

    // Loop safely in case DB already accumulated > 200 legacy unexported logs
    for (let guard = 0; guard < 20; guard++) {
      const allAsc = (await db.audit_logs.orderBy('created_at').toArray()).filter((l) => !l.is_deleted);
      const unexported = allAsc.filter((l) => !l.exported_to_excel);
      const hasExportedBefore =
        allAsc.some((l) => l.exported_to_excel === true) ||
        (typeof localStorage !== 'undefined' && localStorage.getItem(AUDIT_EXPORTED_ONCE_KEY) === '1');

      const shouldExport = hasExportedBefore
        ? unexported.length >= AUDIT_LOG_BATCH_SIZE
        : allAsc.length > AUDIT_LOG_MAX_RECORDS && unexported.length >= AUDIT_LOG_BATCH_SIZE;

      if (!shouldExport) break;

      const batch = unexported.slice(0, AUDIT_LOG_BATCH_SIZE);
      // Step 1: Generate and trigger Excel download FIRST; abort if this fails!
      const fileName = await exportAuditBatchToExcel(batch);

      // Step 2: ONLY AFTER Excel export succeeded, mark all 100 records as exported_to_excel = true
      await db.transaction('rw', [db.audit_logs], async () => {
        for (const rec of batch) {
          await db.audit_logs.update(rec.id, { exported_to_excel: true });
        }
      });
      try {
        localStorage.setItem(AUDIT_EXPORTED_ONCE_KEY, '1');
      } catch {
        // ignore
      }

      exportedAnyBatch = true;
      lastFileName = fileName;
      totalExportedRows += batch.length;
    }

    // Step 3: Trim IndexedDB to keep at most 100 most recent logs — ONLY deleting already-exported oldest records
    const finalAsc = (await db.audit_logs.orderBy('created_at').toArray()).filter((l) => !l.is_deleted);
    if (finalAsc.length > AUDIT_LOG_MAX_RECORDS) {
      const excessCount = finalAsc.length - AUDIT_LOG_MAX_RECORDS;
      const deletableIds = finalAsc
        .slice(0, excessCount)
        .filter((r) => r.exported_to_excel === true)
        .map((r) => r.id);
      if (deletableIds.length > 0) {
        await db.audit_logs.bulkDelete(deletableIds);
      }
    }

    if (exportedAnyBatch && typeof window !== 'undefined') {
      window.dispatchEvent(
        new CustomEvent(AUDIT_LOG_AUTO_EXPORTED_EVENT, {
          detail: { count: totalExportedRows, fileName: lastFileName }
        })
      );
    }
  } catch (err) {
    console.warn('Tự động xuất & xoay vòng Nhật ký thao tác tạm hoãn:', err);
  }
}
