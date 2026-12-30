import {
  db,
  logAudit,
  type DocAttachmentRef,
  type PendingUploadFolderMeta,
  type PendingUploadRecord
} from '../db/database';
import { deduplicateFieldRegistry, upsertFieldRegistryByKey } from '../db/seed';
import {
  applyIncomingBrandingRecord,
  ensureFacilitiesColTemplatesInDb,
  hydrateFacilitiesColTemplatesFromDb
} from '../utils/uiConfigSync';
import {
  buildFacilityFolderName,
  buildFacilityLocalRelPath,
  buildFolderMetaForAttachment,
  buildLocalRelPath,
  compressImage,
  createOfflinePreviewBlob,
  createUltraLightThumbnail,
  dataUrlToBlob,
  downloadBinaryFromDrive,
  ensureDocumentBranchOnDrive,
  ensureQlDvhdTree,
  ensureValidDriveToken,
  moveOrRenameFacilityFolderOnDrive,
  renameOrMoveDocumentLeafFolderOnDrive,
  sanitizeFolderName,
  SYNC_TABLES,
  syncDeviceFileWithDrive,
  trashDriveFileOrFolder,
  uploadBinaryToDrive,
  type ConflictItem,
  type FreshDriveHydrationInfo,
  type PeerDeviceInfo,
  type SyncRecord
} from './driveSyncEngine';
import {
  getDeviceProfile,
  getOfflinePreviewCacheEnabled,
  getSessionDriveToken,
  getStoredDriveFolderId,
  getWindowsAutoMirrorEnabled,
  isWindowsDesktop
} from '../utils/offlineGuard';

export { SYNC_TABLES };

export interface WindowsMirrorSyncStatus {
  syncedFiles: number;
  movedFolders: number;
  cleanedOrphans: number;
  usbSkipped: number;
  syncedAt: string;
  permissionWarning?: string;
}

const WIN_SYNC_STATUS_KEY = 'wf_win_last_sync_status';

export function getWindowsMirrorSyncStatus(): WindowsMirrorSyncStatus | null {
  try {
    const raw = localStorage.getItem(WIN_SYNC_STATUS_KEY);
    return raw ? JSON.parse(raw) : null;
  } catch {
    return null;
  }
}

export function setWindowsMirrorSyncStatus(status: WindowsMirrorSyncStatus): void {
  try {
    localStorage.setItem(WIN_SYNC_STATUS_KEY, JSON.stringify(status));
  } catch {
    // ignore
  }
}

const ROOT_HANDLE_ID = 'windows_root_handle';

// ============================================================================
// 1. Windows File System Access API Handle Management
// ============================================================================

export async function pickWindowsMirrorDirectory(): Promise<{ handle: any; folderName: string }> {
  if (!isWindowsDesktop()) {
    throw new Error('Tính năng chọn thư mục ổ cứng chỉ khả dụng trên Máy tính Windows (Chrome / Edge).');
  }
  const handle = await (window as any).showDirectoryPicker({ mode: 'readwrite' });
  await db.local_sync_meta.put({
    id: ROOT_HANDLE_ID,
    kind: 'root_handle',
    handle,
    folder_name: handle.name || 'QL_DVHD',
    synced_at: new Date().toISOString()
  });
  await logAudit('SET_WINDOWS_MIRROR', 'local_sync_meta', ROOT_HANDLE_ID, `Chọn thư mục ổ cứng Windows: ${handle.name}`);
  return { handle, folderName: handle.name || 'QL_DVHD' };
}

export async function getSavedWindowsMirrorHandle(): Promise<{
  handle: any | null;
  folderName: string;
  permissionState: 'granted' | 'prompt' | 'denied' | 'none';
}> {
  const rec = await db.local_sync_meta.get(ROOT_HANDLE_ID);
  if (!rec || !rec.handle) {
    return { handle: null, folderName: '', permissionState: 'none' };
  }
  try {
    const perm = await rec.handle.queryPermission({ mode: 'readwrite' });
    return {
      handle: rec.handle,
      folderName: rec.folder_name || rec.handle.name || 'Thư mục ổ cứng',
      permissionState: perm === 'granted' ? 'granted' : perm === 'denied' ? 'denied' : 'prompt'
    };
  } catch {
    return { handle: rec.handle, folderName: rec.folder_name || '', permissionState: 'prompt' };
  }
}

export async function requestWindowsHandlePermission(handle: any): Promise<boolean> {
  if (!handle?.requestPermission) return false;
  try {
    const res = await handle.requestPermission({ mode: 'readwrite' });
    return res === 'granted';
  } catch {
    return false;
  }
}

export async function deleteLocalFacilityFolder(
  rootHandle: any,
  relDir: string | undefined
): Promise<boolean> {
  if (!rootHandle || !relDir) return false;
  try {
    const parts = relDir.split('/').map((p) => p.trim()).filter(Boolean);
    const folderName = parts.pop();
    if (!folderName || parts.length === 0) return false;
    const parentDir = await getExistingDirectoryHandle(rootHandle, parts.join('/'));
    if (!parentDir?.removeEntry) return false;
    await parentDir.removeEntry(folderName, { recursive: true });
    return true;
  } catch {
    return false;
  }
}

export async function permanentlyDeleteFacilityEverywhere(
  facilityId: string,
  accessToken?: string
): Promise<{ driveTrashed: boolean; windowsDeleted: boolean }> {
  const fac = await db.facilities.get(facilityId);
  let driveTrashed = false;
  let windowsDeleted = false;

  if (fac) {
    // 1. Trash corresponding folder on Google Drive if connected & online
    if (fac.drive_folder_id && navigator.onLine && accessToken?.trim()) {
      try {
        await trashDriveFileOrFolder(accessToken.trim(), fac.drive_folder_id);
        driveTrashed = true;
      } catch {
        // continue local cleanup even if Drive call fails
      }
    }

    // 2. Delete corresponding folder on Windows hard drive if connected & granted
    const facMeta = await db.local_sync_meta.get(`fac_dir:${facilityId}`);
    const targetLocalRel =
      facMeta?.local_rel_path ||
      (facMeta?.local_unit_name && facMeta?.local_facility_folder
        ? `QL_DVHD/HoSo/${facMeta.local_unit_name}/${facMeta.local_facility_folder}`
        : fac.local_folder_rel_path);

    if (isWindowsDesktop() && targetLocalRel) {
      const win = await getSavedWindowsMirrorHandle();
      if (win.handle && win.permissionState === 'granted') {
        windowsDeleted = await deleteLocalFacilityFolder(win.handle, targetLocalRel);
      }
    }
  }

  // 3. Permanently remove facility & all child records/cache in IndexedDB
  const docs = await db.documents.where('facility_id').equals(facilityId).toArray();
  const driveIdsToUncache = new Set<string>();
  docs.forEach((d) => d.drive_file_id && driveIdsToUncache.add(d.drive_file_id));
  if (fac?.attachments) {
    Object.values(fac.attachments).forEach((a) => a?.drive_file_id && driveIdsToUncache.add(a.drive_file_id));
  }

  await db.transaction(
    'rw',
    [
      db.facilities,
      db.facility_species,
      db.inventory,
      db.documents,
      db.violations,
      db.facility_owner_history,
      db.facility_code_history,
      db.pending_uploads,
      db.local_sync_meta,
      db.offline_preview_cache
    ],
    async () => {
      await db.facilities.delete(facilityId);
      await db.facility_species.where('facility_id').equals(facilityId).delete();
      await db.inventory.where('facility_id').equals(facilityId).delete();
      await db.documents.where('facility_id').equals(facilityId).delete();
      await db.violations.where('facility_id').equals(facilityId).delete();
      await db.facility_owner_history.where('facility_id').equals(facilityId).delete();
      await db.facility_code_history.where('facility_id').equals(facilityId).delete();
      await db.pending_uploads.where('facility_id').equals(facilityId).delete();
      await db.local_sync_meta.delete(`fac_dir:${facilityId}`);
      for (const did of driveIdsToUncache) {
        await db.offline_preview_cache.delete(did);
        await db.local_sync_meta.delete(did);
      }
    }
  );

  await logAudit(
    'PERMANENT_DELETE_FACILITY',
    'facilities',
    facilityId,
    `Xóa vĩnh viễn cơ sở "${fac?.facility_name || facilityId}" (Drive: ${driveTrashed ? 'Đã xóa' : 'Chưa xóa'}, Windows: ${windowsDeleted ? 'Đã xóa' : 'Chưa xóa'})`
  );

  return { driveTrashed, windowsDeleted };
}

export async function disconnectWindowsMirrorDirectory(): Promise<void> {
  await db.local_sync_meta.delete(ROOT_HANDLE_ID);
}

// ============================================================================
// 2. Local Disk Read / Write / USB-Copy Detection
// ============================================================================

function splitRelPath(relPath: string): { dirs: string[]; fileName: string } {
  const parts = relPath.split('/').map((p) => p.trim()).filter(Boolean);
  const fileName = parts.pop() || 'file.jpg';
  return { dirs: parts, fileName };
}

export async function writeBlobToLocalMirror(
  rootHandle: any,
  relPath: string,
  blob: Blob
): Promise<boolean> {
  if (!rootHandle) return false;
  try {
    const { dirs, fileName } = splitRelPath(relPath);
    let cur = rootHandle;
    for (const d of dirs) {
      cur = await cur.getDirectoryHandle(d, { create: true });
    }
    const fileHandle = await cur.getFileHandle(fileName, { create: true });
    const writable = await fileHandle.createWritable();
    await writable.write(blob);
    await writable.close();
    return true;
  } catch (err) {
    console.warn('Không thể ghi file vào ổ cứng Windows:', relPath, err);
    return false;
  }
}

export async function ensureDirectoryBranchOnLocalMirror(
  rootHandle: any,
  relDirPath: string
): Promise<any | null> {
  if (!rootHandle) return null;
  try {
    const dirs = relDirPath.split('/').map((p) => p.trim()).filter(Boolean);
    let cur = rootHandle;
    for (const d of dirs) {
      cur = await cur.getDirectoryHandle(d, { create: true });
    }
    return cur;
  } catch {
    return null;
  }
}

async function getExistingDirectoryHandle(rootHandle: any, relDirPath: string): Promise<any | null> {
  if (!rootHandle || !relDirPath) return null;
  try {
    const dirs = relDirPath.split('/').map((p) => p.trim()).filter(Boolean);
    let cur = rootHandle;
    for (const d of dirs) {
      cur = await cur.getDirectoryHandle(d, { create: false });
    }
    return cur;
  } catch {
    return null;
  }
}

async function copyDirectoryRecursive(srcDir: any, dstDir: any): Promise<void> {
  for await (const [name, entry] of srcDir.entries()) {
    if (entry.kind === 'directory') {
      const subDst = await dstDir.getDirectoryHandle(name, { create: true });
      await copyDirectoryRecursive(entry, subDst);
    } else if (entry.kind === 'file') {
      const file = await entry.getFile();
      const dstFile = await dstDir.getFileHandle(name, { create: true });
      const writable = await dstFile.createWritable();
      await writable.write(file);
      await writable.close();
    }
  }
}

/**
 * Moves a facility's local Windows folder INTACT from oldRelDir to newRelDir:
 * 1. Recursively copies all subfolders & binary files into newRelDir
 * 2. Deletes the old folder cleanly via parentDirHandle.removeEntry(oldFolderName, { recursive: true })
 */
export async function moveLocalFacilityFolder(
  rootHandle: any,
  oldRelDir: string | undefined,
  newRelDir: string
): Promise<boolean> {
  if (!rootHandle || !newRelDir) return false;
  if (!oldRelDir || oldRelDir === newRelDir) {
    await ensureDirectoryBranchOnLocalMirror(rootHandle, newRelDir);
    return false;
  }

  try {
    const srcDir = await getExistingDirectoryHandle(rootHandle, oldRelDir);
    if (!srcDir) {
      await ensureDirectoryBranchOnLocalMirror(rootHandle, newRelDir);
      return false;
    }

    const dstDir = await ensureDirectoryBranchOnLocalMirror(rootHandle, newRelDir);
    if (!dstDir) return false;

    await copyDirectoryRecursive(srcDir, dstDir);

    // Delete old facility folder recursively from its parent (<DonViCu>)
    // And if <DonViCu> is now completely empty, remove it cleanly as well!
    const oldParts = oldRelDir.split('/').map((p) => p.trim()).filter(Boolean);
    const oldFolderName = oldParts.pop();
    if (oldFolderName && oldParts.length > 0) {
      const oldParentDir = await getExistingDirectoryHandle(rootHandle, oldParts.join('/'));
      if (oldParentDir?.removeEntry) {
        await oldParentDir.removeEntry(oldFolderName, { recursive: true });
        // Check if old unit folder is now empty
        let hasRemaining = false;
        for await (const _ of oldParentDir.entries()) {
          hasRemaining = true;
          break;
        }
        if (!hasRemaining && oldParts.length >= 2) {
          const oldUnitName = oldParts.pop();
          const hoSoDir = await getExistingDirectoryHandle(rootHandle, oldParts.join('/'));
          if (oldUnitName && hoSoDir?.removeEntry) {
            try {
              await hoSoDir.removeEntry(oldUnitName, { recursive: true });
            } catch {
              // ignore if unit dir cannot be removed
            }
          }
        }
      }
    }
    return true;
  } catch (err) {
    console.warn('Không thể di chuyển thư mục cơ sở trên ổ cứng Windows:', oldRelDir, '->', newRelDir, err);
    return false;
  }
}

/**
 * Updates local_rel_path across all documents, facility attachments, transactions,
 * and local_sync_meta entries belonging to a facility after its folder moved/renamed.
 */
async function rewriteFacilityLocalPathsInDb(
  facilityId: string,
  oldPrefix: string | undefined,
  newPrefix: string
): Promise<void> {
  if (!oldPrefix || oldPrefix === newPrefix) return;
  const now = new Date().toISOString();
  const replacePrefix = (p?: string) =>
    p && p.startsWith(`${oldPrefix}/`) ? `${newPrefix}${p.slice(oldPrefix.length)}` : p;

  const [fac, docs, txs, metaList] = await Promise.all([
    db.facilities.get(facilityId),
    db.documents.where('facility_id').equals(facilityId).toArray(),
    db.transactions.where('facility_id').equals(facilityId).toArray(),
    db.local_sync_meta.where('kind').equals('file_index').toArray()
  ]);

  if (fac?.attachments) {
    let changed = false;
    const nextAtts: Record<string, DocAttachmentRef> = {};
    for (const [k, att] of Object.entries(fac.attachments)) {
      const nextPath = replacePrefix(att.local_rel_path);
      if (nextPath !== att.local_rel_path) changed = true;
      nextAtts[k] = { ...att, local_rel_path: nextPath };
    }
    if (changed) {
      await db.facilities.update(facilityId, { attachments: nextAtts, updated_at: now });
    }
  }

  for (const d of docs) {
    const nextPath = replacePrefix(d.local_rel_path);
    if (nextPath !== d.local_rel_path) {
      await db.documents.update(d.id, { local_rel_path: nextPath, updated_at: now });
    }
  }

  for (const tx of txs) {
    if (tx.attachment?.local_rel_path) {
      const nextPath = replacePrefix(tx.attachment.local_rel_path);
      if (nextPath !== tx.attachment.local_rel_path) {
        await db.transactions.update(tx.id, {
          attachment: { ...tx.attachment, local_rel_path: nextPath },
          updated_at: now
        });
      }
    }
  }

  for (const m of metaList) {
    const nextPath = replacePrefix(m.local_rel_path);
    if (nextPath !== m.local_rel_path) {
      await db.local_sync_meta.update(m.id, { local_rel_path: nextPath, synced_at: now });
    }
  }
}

export async function readBlobFromLocalMirror(
  rootHandle: any,
  relPath: string
): Promise<{ blob: Blob; size: number } | null> {
  if (!rootHandle || !relPath) return null;
  try {
    const { dirs, fileName } = splitRelPath(relPath);
    let cur = rootHandle;
    for (const d of dirs) {
      cur = await cur.getDirectoryHandle(d, { create: false });
    }
    const fileHandle = await cur.getFileHandle(fileName, { create: false });
    const file = await fileHandle.getFile();
    return { blob: file, size: file.size };
  } catch {
    return null;
  }
}

/**
 * USB-Transfer Shortcut: checks if the exact file already exists on Windows hard drive
 * with valid size so we index it into local_sync_meta and skip downloading from Drive!
 */
export async function checkLocalFileExists(
  rootHandle: any,
  relPath: string,
  expectedSize?: number
): Promise<{ exists: boolean; size: number }> {
  const found = await readBlobFromLocalMirror(rootHandle, relPath);
  if (!found) return { exists: false, size: 0 };
  if (expectedSize && expectedSize > 0) {
    // Allow minor size tolerance if file was re-encoded, otherwise require > 0 bytes
    const valid = found.size === expectedSize || found.size > 0;
    return { exists: valid, size: found.size };
  }
  return { exists: found.size > 0, size: found.size };
}

// ============================================================================
// 3. Offline Preview Cache (Stream 2 Light Cache for Images + Smart PDFs)
// ============================================================================

const PDF_RAW_CACHE_LIMIT_BYTES = 2 * 1024 * 1024; // 2 MB

/**
 * Renders heavy scanned PDFs (> 2MB) page-by-page into compressed ~900px JPEG Blobs
 * (capped at 20 pages max to keep phones/tablets fast & memory-safe).
 */
async function renderHeavyPdfToCompressedJpegPages(
  pdfBlob: Blob,
  maxPages = 20,
  maxWidth = 900,
  quality = 0.7
): Promise<{ pages: Blob[]; totalPages: number }> {
  const pdfjs: any = await import('pdfjs-dist');
  if (pdfjs?.GlobalWorkerOptions && !pdfjs.GlobalWorkerOptions.workerSrc) {
    pdfjs.GlobalWorkerOptions.workerSrc = new URL(
      'pdfjs-dist/build/pdf.worker.min.mjs',
      import.meta.url
    ).toString();
  }
  const data = await pdfBlob.arrayBuffer();
  const loadingTask = pdfjs.getDocument({ data });
  const pdfDoc = await loadingTask.promise;
  const totalPages = Number(pdfDoc.numPages || 0);
  const limit = Math.min(totalPages, maxPages);
  const pages: Blob[] = [];

  for (let p = 1; p <= limit; p++) {
    const page = await pdfDoc.getPage(p);
    const baseViewport = page.getViewport({ scale: 1 });
    const scale = Math.min(1.5, maxWidth / Math.max(1, baseViewport.width));
    const viewport = page.getViewport({ scale });
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.round(viewport.width));
    canvas.height = Math.max(1, Math.round(viewport.height));
    const ctx = canvas.getContext('2d');
    if (!ctx) continue;
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, viewport }).promise;
    const pageBlob = await new Promise<Blob | null>((resolve) =>
      canvas.toBlob((b) => resolve(b), 'image/jpeg', quality)
    );
    if (pageBlob) pages.push(pageBlob);
  }

  return { pages, totalPages };
}

const DEFAULT_OFFLINE_CACHE_MAX_BYTES = 150 * 1024 * 1024; // 150 MB LRU cap for mobile/iPad safety (P2-3)

/**
 * Dọn bộ đệm xem ảnh/PDF offline theo cơ chế LRU (`last_accessed_at` cũ nhất)
 * khi tổng dung lượng vượt quá `maxBytes` (mặc định 150 MB).
 */
export async function pruneOfflinePreviewCache(
  maxBytes: number = DEFAULT_OFFLINE_CACHE_MAX_BYTES
): Promise<{ deletedCount: number; freedBytes: number }> {
  try {
    const all = await db.offline_preview_cache.toArray();
    let totalBytes = all.reduce((s, r) => s + (r.size_bytes || 0), 0);
    if (totalBytes <= maxBytes) return { deletedCount: 0, freedBytes: 0 };

    // Sort oldest last_accessed_at first (LRU)
    const sorted = [...all].sort((a, b) =>
      String(a.last_accessed_at || '').localeCompare(String(b.last_accessed_at || ''))
    );
    const toDelete: string[] = [];
    let freedBytes = 0;
    for (const item of sorted) {
      if (totalBytes - freedBytes <= maxBytes) break;
      toDelete.push(item.drive_file_id);
      freedBytes += item.size_bytes || 0;
    }
    if (toDelete.length > 0) {
      await db.offline_preview_cache.bulkDelete(toDelete);
    }
    return { deletedCount: toDelete.length, freedBytes };
  } catch {
    return { deletedCount: 0, freedBytes: 0 };
  }
}

/**
 * Thu hồi an toàn các `blob:` ObjectURL đã tạo bởi `resolveAttachmentForViewing` (P2-2).
 */
export function revokeResolvedAttachmentUrls(resolved?: {
  objectUrl?: string | null;
  pageUrls?: string[];
} | null): void {
  if (!resolved) return;
  const seen = new Set<string>();
  const list = [resolved.objectUrl, ...(resolved.pageUrls || [])];
  for (const url of list) {
    if (url && url.startsWith('blob:') && !seen.has(url)) {
      seen.add(url);
      try {
        URL.revokeObjectURL(url);
      } catch {
        // ignore
      }
    }
  }
}

export async function saveToOfflinePreviewCache(
  driveFileId: string,
  fileName: string,
  sourceBlob: Blob,
  forceSave = false
): Promise<number> {
  if (!driveFileId || (!forceSave && !getOfflinePreviewCacheEnabled())) return 0;
  try {
    const isPdf =
      sourceBlob.type === 'application/pdf' || /\.pdf$/i.test(fileName || '');

    if (isPdf) {
      if (sourceBlob.size <= PDF_RAW_CACHE_LIMIT_BYTES) {
        // <= 2MB PDF: store crisp original PDF Blob directly
        await db.offline_preview_cache.put({
          drive_file_id: driveFileId,
          blob: sourceBlob,
          mime_type: 'application/pdf',
          file_name: fileName,
          size_bytes: sourceBlob.size,
          last_accessed_at: new Date().toISOString()
        });
        await pruneOfflinePreviewCache();
        return sourceBlob.size;
      }

      // > 2MB heavy scanned PDF: render up to 20 pages as compressed ~900px JPEG Blobs
      try {
        const { pages, totalPages } = await renderHeavyPdfToCompressedJpegPages(sourceBlob, 20, 900, 0.7);
        if (pages.length > 0) {
          const totalBytes = pages.reduce((s, b) => s + b.size, 0);
          await db.offline_preview_cache.put({
            drive_file_id: driveFileId,
            blob: pages[0],
            page_blobs: pages,
            total_pages: totalPages,
            mime_type: 'application/x-pdf-pages',
            file_name: fileName,
            size_bytes: totalBytes,
            last_accessed_at: new Date().toISOString()
          });
          await pruneOfflinePreviewCache();
          return totalBytes;
        }
      } catch (err) {
        console.warn('Không render được PDF nặng sang ảnh nén, lưu fallback:', err);
      }
      return 0;
    }

    const cachedBlob = sourceBlob.type.startsWith('image/')
      ? await createOfflinePreviewBlob(sourceBlob)
      : sourceBlob;
    await db.offline_preview_cache.put({
      drive_file_id: driveFileId,
      blob: cachedBlob,
      mime_type: cachedBlob.type || sourceBlob.type || 'image/jpeg',
      file_name: fileName,
      size_bytes: cachedBlob.size,
      last_accessed_at: new Date().toISOString()
    });
    await pruneOfflinePreviewCache();
    return cachedBlob.size;
  } catch {
    return 0;
  }
}

export async function preloadAllOfflinePreviews(params: {
  accessToken?: string;
  signal?: AbortSignal;
  onProgress?: (info: { done: number; total: number; totalBytes: number; currentName: string }) => void;
}): Promise<{ downloaded: number; total: number; totalBytes: number; aborted: boolean }> {
  const validToken = await ensureValidDriveToken(params.accessToken);
  const [docs, facs, txs, cachedKeys] = await Promise.all([
    db.documents.filter((d) => !d.is_deleted).toArray(),
    db.facilities.filter((f) => !f.is_deleted).toArray(),
    db.transactions.filter((t) => !t.is_deleted).toArray(),
    db.offline_preview_cache.toCollection().primaryKeys()
  ]);

  const cachedSet = new Set(cachedKeys.map(String));
  const queueMap = new Map<string, { drive_file_id: string; file_name: string }>();

  const enqueue = (id?: string, name?: string) => {
    if (!id || id.startsWith('pending:') || cachedSet.has(id) || queueMap.has(id)) return;
    queueMap.set(id, { drive_file_id: id, file_name: name || 'tai_lieu.jpg' });
  };

  for (const d of docs) enqueue(d.drive_file_id, d.file_name || d.title);
  for (const f of facs) {
    if (!f.attachments) continue;
    for (const att of Object.values(f.attachments)) {
      enqueue(att?.drive_file_id, att?.file_name);
    }
  }
  for (const tx of txs) {
    enqueue(tx.attachment?.drive_file_id, tx.attachment?.file_name);
  }

  const queue = [...queueMap.values()];
  let done = 0;
  let totalBytes = 0;
  let aborted = false;

  params.onProgress?.({ done: 0, total: queue.length, totalBytes: 0, currentName: '' });

  for (const item of queue) {
    if (params.signal?.aborted) {
      aborted = true;
      break;
    }
    params.onProgress?.({ done, total: queue.length, totalBytes, currentName: item.file_name });
    try {
      const blob = await downloadBinaryFromDrive(validToken, item.drive_file_id);
      const savedBytes = await saveToOfflinePreviewCache(item.drive_file_id, item.file_name, blob, true);
      totalBytes += savedBytes;
    } catch (err: any) {
      if (err?.code === 'DRIVE_AUTH_EXPIRED') throw err;
      // skip single broken file and continue
    }
    done++;
    params.onProgress?.({ done, total: queue.length, totalBytes, currentName: item.file_name });
  }

  return { downloaded: done, total: queue.length, totalBytes, aborted };
}

export async function getOfflinePreviewCacheStats(): Promise<{ count: number; totalBytes: number }> {
  const all = await db.offline_preview_cache.toArray();
  return {
    count: all.length,
    totalBytes: all.reduce((s, r) => s + (r.size_bytes || r.blob?.size || 0), 0)
  };
}

export async function clearOfflinePreviewCache(): Promise<number> {
  const count = await db.offline_preview_cache.count();
  await db.offline_preview_cache.clear();
  return count;
}

// ============================================================================
// 4. Stream 2 Queue Helper (Used by FacilityDetailView & InventoryModule)
// ============================================================================

export async function queueBinaryAttachment(params: {
  file: File;
  entity_type: PendingUploadRecord['entity_type'];
  entity_id: string;
  attachment_key?: string;
  facility_id?: string;
  folder_meta: PendingUploadFolderMeta;
}): Promise<{
  pendingId: string;
  fileName: string;
  mimeType: string;
  fileSize: number;
  localRelPath: string;
  thumbnailDataUrl?: string;
}> {
  const isImage = params.file.type.startsWith('image/');
  const processedBlob = isImage ? await compressImage(params.file, 2000, 0.8) : params.file;
  const finalFileName = isImage
    ? params.file.name.replace(/\.[^.]+$/, '') + '.jpg'
    : params.file.name;
  const mimeType = isImage ? 'image/jpeg' : params.file.type || 'application/octet-stream';
  const localRelPath = buildLocalRelPath(params.folder_meta, finalFileName);
  const thumbnailDataUrl = isImage ? await createUltraLightThumbnail(processedBlob) : undefined;

  const pendingId = crypto.randomUUID();
  const now = new Date().toISOString();

  await db.pending_uploads.put({
    id: pendingId,
    entity_type: params.entity_type,
    entity_id: params.entity_id,
    attachment_key: params.attachment_key,
    facility_id: params.facility_id,
    blob: processedBlob,
    file_name: finalFileName,
    mime_type: mimeType,
    file_size: processedBlob.size,
    target_rel_path: localRelPath,
    folder_meta: params.folder_meta,
    status: 'pending',
    created_at: now,
    updated_at: now
  });

  // Also save immediately to Windows local mirror if already connected & granted!
  if (isWindowsDesktop()) {
    const win = await getSavedWindowsMirrorHandle();
    if (win.handle && win.permissionState === 'granted') {
      await writeBlobToLocalMirror(win.handle, localRelPath, processedBlob);
    }
  }

  // Also save compressed preview to offline_preview_cache under pendingId so it opens offline immediately!
  await saveToOfflinePreviewCache(`pending:${pendingId}`, finalFileName, processedBlob);

  return {
    pendingId,
    fileName: finalFileName,
    mimeType,
    fileSize: processedBlob.size,
    localRelPath,
    thumbnailDataUrl
  };
}

/**
 * Safely deletes a single local file from the Windows local mirror if it exists.
 */
export async function deleteLocalFileIfExists(rootHandle: any, relPath: string): Promise<boolean> {
  try {
    const parts = relPath
      .replace(/\\/g, '/')
      .replace(/^QL_DVHD\//i, '')
      .split('/')
      .map((s) => s.trim())
      .filter(Boolean);
    if (parts.length === 0) return false;
    let dir = rootHandle;
    for (let i = 0; i < parts.length - 1; i++) {
      dir = await dir.getDirectoryHandle(parts[i], { create: false });
    }
    await dir.removeEntry(parts[parts.length - 1], { recursive: false });
    return true;
  } catch {
    return false;
  }
}

/**
 * Cleans up an old attachment file everywhere (offline preview cache, pending upload queue,
 * Windows local mirror, and Google Drive trash) when a document image/PDF is replaced or deleted.
 */
export async function cleanupAttachmentStorageEverywhere(params: {
  oldDriveFileId?: string;
  oldLocalRelPath?: string;
  entityId?: string;
  attachmentKey?: string;
  accessToken?: string;
}): Promise<{ driveTrashed: boolean; windowsDeleted: boolean }> {
  let driveTrashed = false;
  let windowsDeleted = false;

  // 1. Remove old offline preview cache entry
  if (params.oldDriveFileId) {
    try {
      await db.offline_preview_cache.delete(params.oldDriveFileId);
    } catch {
      // ignore
    }
  }

  // 2. Remove stale pending_uploads for this entity / attachment key
  if (params.oldDriveFileId?.startsWith('pending:')) {
    const pendingId = params.oldDriveFileId.slice('pending:'.length);
    try {
      await db.pending_uploads.delete(pendingId);
    } catch {
      // ignore
    }
  } else if (params.entityId) {
    try {
      const stale = await db.pending_uploads
        .filter(
          (p) =>
            p.entity_id === params.entityId &&
            (!params.attachmentKey || p.attachment_key === params.attachmentKey)
        )
        .toArray();
      if (stale.length) {
        await db.pending_uploads.bulkDelete(stale.map((x) => x.id));
      }
    } catch {
      // ignore
    }
  }

  // 3. Remove old file from Windows local mirror
  if (params.oldLocalRelPath && isWindowsDesktop()) {
    try {
      const win = await getSavedWindowsMirrorHandle();
      if (win.handle && win.permissionState === 'granted') {
        windowsDeleted = await deleteLocalFileIfExists(win.handle, params.oldLocalRelPath);
      }
    } catch {
      // ignore
    }
  }

  // 4. Trash old file on Google Drive if online & token available
  const token = (params.accessToken || getSessionDriveToken() || '').trim();
  if (token && navigator.onLine && params.oldDriveFileId && !params.oldDriveFileId.startsWith('pending:')) {
    try {
      await trashDriveFileOrFolder(token, params.oldDriveFileId);
      driveTrashed = true;
    } catch {
      // non-fatal
    }
  }

  return { driveTrashed, windowsDeleted };
}

/**
 * Safely renames/moves a document's leaf folder in-place on Google Drive & Windows local mirror
 * when document metadata (e.g. CCCD number, doc number, doc category, photo title) changes.
 */
export async function syncDocumentFolderRenameEverywhere(params: {
  facilityFolderId?: string;
  oldFolderMeta: PendingUploadFolderMeta;
  newFolderMeta: PendingUploadFolderMeta;
  existingDriveFolderId?: string;
  existingFileName?: string;
  accessToken?: string;
}): Promise<{
  driveFolderId?: string;
  driveFolderUrl?: string;
  facilityFolderId?: string;
  unitFolderId?: string;
  facilityFolderUrl?: string;
  newLocalRelPath?: string;
  driveRenamed: boolean;
  windowsMoved: boolean;
}> {
  const oldDir = `QL_DVHD/HoSo/${params.oldFolderMeta.management_unit}/${params.oldFolderMeta.facility_folder}/${params.oldFolderMeta.doc_category_folder}/${params.oldFolderMeta.doc_item_folder}`;
  const newDir = `QL_DVHD/HoSo/${params.newFolderMeta.management_unit}/${params.newFolderMeta.facility_folder}/${params.newFolderMeta.doc_category_folder}/${params.newFolderMeta.doc_item_folder}`;
  const newLocalRelPath = params.existingFileName ? `${newDir}/${params.existingFileName}` : undefined;

  if (oldDir === newDir) {
    return {
      driveFolderId: params.existingDriveFolderId,
      newLocalRelPath,
      driveRenamed: false,
      windowsMoved: false
    };
  }

  let windowsMoved = false;
  if (isWindowsDesktop()) {
    try {
      const win = await getSavedWindowsMirrorHandle();
      if (win.handle && win.permissionState === 'granted') {
        windowsMoved = await moveLocalFacilityFolder(win.handle, oldDir, newDir);
      }
    } catch {
      // ignore
    }
  }

  let driveRenamed = false;
  let driveFolderId = params.existingDriveFolderId;
  let driveFolderUrl: string | undefined;
  let facilityFolderId = params.facilityFolderId;
  let unitFolderId: string | undefined;
  let facilityFolderUrl: string | undefined;

  const token = (params.accessToken || getSessionDriveToken() || '').trim();
  if (token && navigator.onLine && params.existingDriveFolderId) {
    try {
      const tree = await ensureQlDvhdTree(token, getStoredDriveFolderId());
      const res = await renameOrMoveDocumentLeafFolderOnDrive(
        token,
        tree.hoSoFolderId,
        params.existingDriveFolderId,
        params.newFolderMeta,
        params.facilityFolderId
      );
      driveFolderId = res.leafFolderId;
      driveFolderUrl = res.leafFolderUrl;
      facilityFolderId = res.facilityFolderId;
      unitFolderId = res.unitFolderId;
      facilityFolderUrl = res.facilityFolderUrl;
      driveRenamed = true;
    } catch {
      // non-fatal; will reconcile on next Drive sync
    }
  }

  return {
    driveFolderId,
    driveFolderUrl,
    facilityFolderId,
    unitFolderId,
    facilityFolderUrl,
    newLocalRelPath,
    driveRenamed,
    windowsMoved
  };
}

/**
 * Permanently empties ALL soft-deleted items in Trash (facilities & species) from IndexedDB,
 * removes corresponding Drive folders & Windows mirror folders, and syncs Drive if connected.
 */
export async function emptySoftDeleteTrashEverywhere(accessToken?: string): Promise<{
  deletedFacilitiesCount: number;
  deletedSpeciesCount: number;
  driveTrashedCount: number;
  windowsDeletedCount: number;
  syncedDrive: boolean;
}> {
  const [deletedFacilities, deletedSpecies] = await Promise.all([
    db.facilities.filter((f) => f.is_deleted).toArray(),
    db.species.filter((s) => s.is_deleted).toArray()
  ]);

  const totalDeleted = deletedFacilities.length + deletedSpecies.length;
  if (totalDeleted === 0) {
    return {
      deletedFacilitiesCount: 0,
      deletedSpeciesCount: 0,
      driveTrashedCount: 0,
      windowsDeletedCount: 0,
      syncedDrive: false
    };
  }

  const deletedFacIds = deletedFacilities.map((f) => f.id);
  const deletedSpIds = deletedSpecies.map((s) => s.id);
  const token = (accessToken || getSessionDriveToken() || '').trim() || undefined;

  // 1. Collect all Drive folder IDs, Windows folder paths, and attachment Drive file IDs in ONE batch
  const [relatedDocs, facMetaList, winHandleInfo] = await Promise.all([
    deletedFacIds.length ? db.documents.where('facility_id').anyOf(deletedFacIds).toArray() : Promise.resolve([]),
    deletedFacIds.length
      ? db.local_sync_meta.bulkGet(deletedFacIds.map((id) => `fac_dir:${id}`))
      : Promise.resolve([]),
    isWindowsDesktop() ? getSavedWindowsMirrorHandle() : Promise.resolve({ handle: null, permissionState: 'denied' as const })
  ]);

  const driveIdsToUncache = new Set<string>();
  for (const d of relatedDocs) {
    if (d.drive_file_id) driveIdsToUncache.add(d.drive_file_id);
  }
  for (const f of deletedFacilities) {
    if (f.attachments) {
      Object.values(f.attachments).forEach((a) => a?.drive_file_id && driveIdsToUncache.add(a.drive_file_id));
    }
  }

  // 2. Run external Drive/Windows folder cleanups concurrently (never serial await per facility!)
  let driveTrashedCount = 0;
  let windowsDeletedCount = 0;
  const externalTasks: Array<Promise<void>> = [];

  if (navigator.onLine && token) {
    for (const f of deletedFacilities) {
      if (f.drive_folder_id) {
        externalTasks.push(
          trashDriveFileOrFolder(token, f.drive_folder_id)
            .then(() => {
              driveTrashedCount++;
            })
            .catch(() => {})
        );
      }
    }
  }
  if (winHandleInfo.handle && winHandleInfo.permissionState === 'granted') {
    const winHandle = winHandleInfo.handle;
    deletedFacilities.forEach((f, idx) => {
      const facMeta = facMetaList[idx];
      const targetLocalRel =
        facMeta?.local_rel_path ||
        (facMeta?.local_unit_name && facMeta?.local_facility_folder
          ? `QL_DVHD/HoSo/${facMeta.local_unit_name}/${facMeta.local_facility_folder}`
          : f.local_folder_rel_path);
      if (targetLocalRel) {
        externalTasks.push(
          deleteLocalFacilityFolder(winHandle, targetLocalRel)
            .then((ok) => {
              if (ok) windowsDeletedCount++;
            })
            .catch(() => {})
        );
      }
    });
  }
  if (externalTasks.length > 0) {
    await Promise.allSettled(externalTasks);
  }

  // 3. Batch-delete ALL records across ALL related tables in ONE SINGLE IndexedDB readwrite transaction!
  const uncacheIds = [...driveIdsToUncache];
  const facDirMetaKeys = deletedFacIds.map((id) => `fac_dir:${id}`);
  await db.transaction(
    'rw',
    [
      db.facilities,
      db.species,
      db.facility_species,
      db.inventory,
      db.documents,
      db.violations,
      db.facility_owner_history,
      db.facility_code_history,
      db.pending_uploads,
      db.local_sync_meta,
      db.offline_preview_cache
    ],
    async () => {
      const ops: Array<Promise<any>> = [];
      if (deletedFacIds.length > 0) {
        ops.push(
          db.facilities.bulkDelete(deletedFacIds),
          db.facility_species.where('facility_id').anyOf(deletedFacIds).delete(),
          db.inventory.where('facility_id').anyOf(deletedFacIds).delete(),
          db.documents.where('facility_id').anyOf(deletedFacIds).delete(),
          db.violations.where('facility_id').anyOf(deletedFacIds).delete(),
          db.facility_owner_history.where('facility_id').anyOf(deletedFacIds).delete(),
          db.facility_code_history.where('facility_id').anyOf(deletedFacIds).delete(),
          db.pending_uploads.where('facility_id').anyOf(deletedFacIds).delete(),
          db.local_sync_meta.bulkDelete(facDirMetaKeys)
        );
      }
      if (deletedSpIds.length > 0) {
        ops.push(db.species.bulkDelete(deletedSpIds));
      }
      if (uncacheIds.length > 0) {
        ops.push(
          db.offline_preview_cache.bulkDelete(uncacheIds),
          db.local_sync_meta.bulkDelete(uncacheIds)
        );
      }
      await Promise.all(ops);
    }
  );

  // 4. Write 1 single audit log entry & trigger 1 single Drive sync cycle at the end
  await logAudit(
    'EMPTY_TRASH',
    'system',
    'trash',
    `Xóa vĩnh viễn toàn bộ thùng rác (lô): ${deletedFacilities.length} cơ sở, ${deletedSpecies.length} loài`
  );

  let syncedDrive = false;
  if (token && navigator.onLine) {
    try {
      await runFullSyncCycle({
        accessToken: token,
        configuredFolderId: getStoredDriveFolderId() || undefined
      });
      syncedDrive = true;
    } catch {
      // non-fatal
    }
  }

  return {
    deletedFacilitiesCount: deletedFacilities.length,
    deletedSpeciesCount: deletedSpecies.length,
    driveTrashedCount,
    windowsDeletedCount,
    syncedDrive
  };
}

// ============================================================================
// 5. Priority Viewer Resolution: (1) Windows Disk -> (2) Offline Cache / Pending -> (3) Google Drive
// ============================================================================

export async function resolveAttachmentForViewing(params: {
  drive_file_id?: string;
  local_rel_path?: string;
  preview_data_url?: string;
  thumbnail_data_url?: string;
  file_name?: string;
  mime_type?: string;
  accessToken?: string;
}): Promise<{
  objectUrl: string | null;
  pageUrls?: string[];
  totalPages?: number;
  mimeType: string;
  source: 'windows_disk' | 'offline_cache' | 'pending_upload' | 'google_drive' | 'legacy_base64' | 'none';
  isRevocable?: boolean;
}> {
  const fallbackMime = params.mime_type || 'image/jpeg';

  // Priority 0: If still sitting in pending_uploads (created offline), read directly from Blob!
  if (params.drive_file_id?.startsWith('pending:')) {
    const pid = params.drive_file_id.slice(8);
    const pending = await db.pending_uploads.get(pid);
    if (pending?.blob) {
      return {
        objectUrl: URL.createObjectURL(pending.blob),
        mimeType: pending.mime_type || fallbackMime,
        source: 'pending_upload',
        isRevocable: true
      };
    }
  }

  // Priority 1: Read directly from Windows hard drive mirror (if available)
  if (isWindowsDesktop() && params.local_rel_path) {
    const win = await getSavedWindowsMirrorHandle();
    if (win.handle && win.permissionState === 'granted') {
      const local = await readBlobFromLocalMirror(win.handle, params.local_rel_path);
      if (local?.blob) {
        return {
          objectUrl: URL.createObjectURL(local.blob),
          mimeType: local.blob.type || fallbackMime,
          source: 'windows_disk',
          isRevocable: true
        };
      }
    }
  }

  // Priority 2: Read from offline_preview_cache (image, original PDF <= 2MB, OR compressed PDF pages)
  if (params.drive_file_id) {
    const cached = await db.offline_preview_cache.get(params.drive_file_id);
    if (cached) {
      await db.offline_preview_cache.update(params.drive_file_id, {
        last_accessed_at: new Date().toISOString()
      });
      if (cached.page_blobs && cached.page_blobs.length > 0) {
        const pageUrls = cached.page_blobs.map((b) => URL.createObjectURL(b));
        return {
          objectUrl: pageUrls[0],
          pageUrls,
          totalPages: cached.total_pages || pageUrls.length,
          mimeType: 'application/x-pdf-pages',
          source: 'offline_cache',
          isRevocable: true
        };
      }
      if (cached.blob) {
        return {
          objectUrl: URL.createObjectURL(cached.blob),
          mimeType: cached.mime_type || fallbackMime,
          source: 'offline_cache',
          isRevocable: true
        };
      }
    }
  }

  // Priority 3: Download from Google Drive if online + token available
  if (navigator.onLine && params.accessToken && params.drive_file_id && !params.drive_file_id.startsWith('pending:')) {
    try {
      const blob = await downloadBinaryFromDrive(params.accessToken, params.drive_file_id);
      // Save compressed copy to offline_preview_cache if enabled (supports images + smart PDF)
      await saveToOfflinePreviewCache(params.drive_file_id, params.file_name || 'file.jpg', blob);
      // Also mirror to Windows hard drive if enabled
      if (isWindowsDesktop() && params.local_rel_path && getWindowsAutoMirrorEnabled()) {
        const win = await getSavedWindowsMirrorHandle();
        if (win.handle && win.permissionState === 'granted') {
          await writeBlobToLocalMirror(win.handle, params.local_rel_path, blob);
        }
      }
      return {
        objectUrl: URL.createObjectURL(blob),
        mimeType: blob.type || fallbackMime,
        source: 'google_drive',
        isRevocable: true
      };
    } catch {
      // fall through to legacy base64 / thumbnail
    }
  }

  // Fallback: legacy preview_data_url or ultra-light thumbnail
  if (params.preview_data_url) {
    return { objectUrl: params.preview_data_url, mimeType: fallbackMime, source: 'legacy_base64' };
  }
  if (params.thumbnail_data_url) {
    return { objectUrl: params.thumbnail_data_url, mimeType: fallbackMime, source: 'legacy_base64' };
  }

  return { objectUrl: null, mimeType: fallbackMime, source: 'none' };
}

// ============================================================================
// 6. Full 5-Step Sync Pipeline (with concurrency lock) & Legacy Base64 Migrator
// ============================================================================

let syncInProgress = false;

export function isFullSyncRunning(): boolean {
  return syncInProgress;
}

export interface FullSyncSummary {
  deviceFileName: string;
  scannedFiles: number;
  peerDevices: PeerDeviceInfo[];
  conflicts: ConflictItem[];
  uploadedPendingCount: number;
  movedFoldersCount: number;
  mirroredToWindowsCount: number;
  usbSkippedCount: number;
  modifiedTime: string;
  hydratedFromDrive?: boolean;
  hydrationCancelled?: boolean;
  pendingFreshHydration?: FreshDriveHydrationInfo;
}

export async function runFullSyncCycle(params: {
  accessToken: string;
  configuredFolderId?: string;
  onStatus?: (msg: string) => void;
  onConfirmFreshHydration?: (info: FreshDriveHydrationInfo) => Promise<boolean>;
}): Promise<FullSyncSummary> {
  if (syncInProgress) {
    throw new Error('Đang có tiến trình đồng bộ khác đang chạy...');
  }
  syncInProgress = true;

  try {
    const profile = getDeviceProfile();
    const { configuredFolderId, onStatus, onConfirmFreshHydration } = params;
    const accessToken = await ensureValidDriveToken(params.accessToken);

    onStatus?.('Đang kiểm tra cây thư mục QL_DVHD trên Google Drive...');
    const tree = await ensureQlDvhdTree(accessToken, configuredFolderId);

    // Step A: Push & Pull lightweight JSON (Stream 1)
    onStatus?.('Đang đồng bộ dữ liệu lõi JSON...');
    await ensureFacilitiesColTemplatesInDb();
    const existingSyncMeta = await db.sync_metadata.get('sync-primary');
    const localPayload: Record<string, SyncRecord[]> = {};
    for (const t of SYNC_TABLES) {
      localPayload[t] = await (db as any)[t].toArray();
    }

    let syncRes = await syncDeviceFileWithDrive(
      accessToken,
      tree.dongBoFolderId,
      profile.devId,
      localPayload,
      {
        device_name: profile.device_name,
        device_type: profile.device_type
      },
      {
        lastSyncedAt: existingSyncMeta?.last_synced_at || '',
        onConfirmFreshHydration
      }
    );

    if (syncRes.hydrationCancelled || syncRes.pendingFreshHydration) {
      return {
        deviceFileName: syncRes.deviceFileName,
        scannedFiles: syncRes.scannedFiles,
        peerDevices: syncRes.peerDevices,
        conflicts: [],
        uploadedPendingCount: 0,
        movedFoldersCount: 0,
        mirroredToWindowsCount: 0,
        usbSkippedCount: 0,
        modifiedTime: syncRes.modifiedTime,
        hydratedFromDrive: false,
        hydrationCancelled: syncRes.hydrationCancelled,
        pendingFreshHydration: syncRes.pendingFreshHydration
      };
    }

    for (const t of SYNC_TABLES) {
      if (Array.isArray(syncRes.merged[t])) {
        if (syncRes.hydratedFromDrive) {
          // Nạp sạch dữ liệu cho máy mới: xóa sạch bản seed cục bộ trước khi nạp để tránh tồn dư bản ghi rác
          await (db as any)[t].clear();
        }
        if (t === 'field_registry') {
          await upsertFieldRegistryByKey(
            syncRes.merged[t].map((r) => ({ ...r, sync_status: 'synced' })) as any
          );
        } else if (t === 'app_settings') {
          for (const rec of syncRes.merged[t]) {
            if (rec.id === 'branding') {
              await applyIncomingBrandingRecord(rec as any, 'synced');
            } else {
              await db.app_settings.put({ ...(rec as any), sync_status: 'synced' });
            }
          }
        } else {
          await (db as any)[t].bulkPut(syncRes.merged[t].map((r) => ({ ...r, sync_status: 'synced' })));
        }
      }
    }
    await deduplicateFieldRegistry();
    await hydrateFacilitiesColTemplatesFromDb();

    // Step B: Upload queued binary files from pending_uploads (Stream 2)
    const pendingList = await db.pending_uploads.toArray();
    let uploadedPendingCount = 0;
    const winHandleInfo = isWindowsDesktop() ? await getSavedWindowsMirrorHandle() : null;

    if (pendingList.length > 0) {
      onStatus?.(`Đang tải ${pendingList.length} ảnh/tài liệu lên Google Drive...`);
    }

    for (const item of pendingList) {
      try {
        await db.pending_uploads.update(item.id, { status: 'uploading', updated_at: new Date().toISOString() });
        const fac = item.facility_id ? await db.facilities.get(item.facility_id) : undefined;
        const branch = await ensureDocumentBranchOnDrive(
          accessToken,
          tree.hoSoFolderId,
          item.folder_meta,
          fac?.drive_folder_id
        );

        const uploaded = await uploadBinaryToDrive(
          accessToken,
          branch.leafFolderId,
          item.file_name,
          item.blob,
          item.mime_type
        );

        const now = new Date().toISOString();

        // Persist facility folder ID + unit folder ID immediately if newly created or updated
        if (
          fac &&
          (fac.drive_folder_id !== branch.facilityFolderId ||
            fac.drive_unit_folder_id !== branch.unitFolderId)
        ) {
          await db.facilities.update(fac.id, {
            drive_folder_id: branch.facilityFolderId,
            drive_unit_folder_id: branch.unitFolderId,
            drive_folder_url: branch.facilityFolderUrl,
            local_folder_rel_path:
              fac.local_folder_rel_path ||
              `QL_DVHD/HoSo/${item.folder_meta.management_unit}/${item.folder_meta.facility_folder}`,
            updated_at: now,
            version: (fac.version || 1) + 1
          });
        }

        // Update owning business entity metadata
        if (item.entity_type === 'facility_attachment' && item.attachment_key) {
          const targetFac = await db.facilities.get(item.entity_id);
          if (targetFac) {
            const curAtt = targetFac.attachments?.[item.attachment_key] || {
              file_name: item.file_name,
              drive_url: uploaded.drive_url
            };
            const nextAtt: DocAttachmentRef = {
              ...curAtt,
              file_name: item.file_name,
              drive_file_id: uploaded.drive_file_id,
              drive_folder_id: branch.leafFolderId,
              drive_folder_url: branch.leafFolderUrl,
              drive_url: uploaded.drive_url,
              local_rel_path: item.target_rel_path,
              mime_type: item.mime_type,
              file_size: uploaded.file_size,
              modified_time: uploaded.modified_time
            };
            delete nextAtt.preview_data_url;
            await db.facilities.update(targetFac.id, {
              attachments: { ...(targetFac.attachments || {}), [item.attachment_key]: nextAtt },
              updated_at: now,
              version: (targetFac.version || 1) + 1,
              sync_status: 'pending'
            });
          }
        } else if (item.entity_type === 'document') {
          const doc = await db.documents.get(item.entity_id);
          if (doc) {
            await db.documents.update(doc.id, {
              drive_file_id: uploaded.drive_file_id,
              drive_folder_id: branch.leafFolderId,
              drive_folder_url: branch.leafFolderUrl,
              drive_url: uploaded.drive_url,
              local_rel_path: item.target_rel_path,
              file_size: uploaded.file_size,
              modified_time: uploaded.modified_time,
              preview_data_url: undefined,
              updated_at: now,
              version: (doc.version || 1) + 1,
              sync_status: 'pending'
            });
          }
        } else if (item.entity_type === 'transaction') {
          const tx = await db.transactions.get(item.entity_id);
          if (tx) {
            const nextAtt: DocAttachmentRef = {
              ...(tx.attachment || { file_name: item.file_name, drive_url: uploaded.drive_url }),
              file_name: item.file_name,
              drive_file_id: uploaded.drive_file_id,
              drive_folder_id: branch.leafFolderId,
              drive_folder_url: branch.leafFolderUrl,
              drive_url: uploaded.drive_url,
              local_rel_path: item.target_rel_path,
              mime_type: item.mime_type,
              file_size: uploaded.file_size,
              modified_time: uploaded.modified_time
            };
            delete nextAtt.preview_data_url;
            await db.transactions.update(tx.id, {
              attachment: nextAtt,
              updated_at: now,
              version: (tx.version || 1) + 1,
              sync_status: 'pending'
            });
          }
        }

        // Save light preview under real drive_file_id & remove temp pending cache
        await saveToOfflinePreviewCache(uploaded.drive_file_id, item.file_name, item.blob);
        await db.offline_preview_cache.delete(`pending:${item.id}`);

        // Mirror to Windows hard drive if connected
        if (winHandleInfo?.handle && winHandleInfo.permissionState === 'granted' && getWindowsAutoMirrorEnabled()) {
          const ok = await writeBlobToLocalMirror(winHandleInfo.handle, item.target_rel_path, item.blob);
          if (ok) {
            await db.local_sync_meta.put({
              id: uploaded.drive_file_id,
              kind: 'file_index',
              drive_file_id: uploaded.drive_file_id,
              local_rel_path: item.target_rel_path,
              file_size: uploaded.file_size,
              modified_time: uploaded.modified_time,
              synced_at: now
            });
          }
        }

        // Delete Blob from pending_uploads to free device IndexedDB storage!
        await db.pending_uploads.delete(item.id);
        uploadedPendingCount++;
      } catch (err: any) {
        await db.pending_uploads.update(item.id, {
          status: 'failed',
          error_message: err?.message || 'Lỗi upload lên Drive',
          updated_at: new Date().toISOString()
        });
      }
    }

    // Step C: Process facilities with drive_folder_dirty === true (auto move/rename on Drive)
    const dirtyFacs = await db.facilities.filter((f) => !f.is_deleted && Boolean(f.drive_folder_dirty)).toArray();
    let movedFoldersCount = 0;
    if (dirtyFacs.length > 0) {
      onStatus?.(`Đang cập nhật tên/vị trí ${dirtyFacs.length} thư mục cơ sở trên Drive...`);
      const [allFs, allSp] = await Promise.all([
        db.facility_species.filter((x) => !x.is_deleted).toArray(),
        db.species.filter((x) => !x.is_deleted).toArray()
      ]);
      const spMap = new Map(allSp.map((s) => [s.id, s.vietnamese_name]));

      for (const fac of dirtyFacs) {
        const spNames = allFs
          .filter((x) => x.facility_id === fac.id)
          .map((x) => spMap.get(x.species_id) || '')
          .filter(Boolean);
        const newFolderName = buildFacilityFolderName(fac.facility_name, fac.owner_name, spNames);
        const newLocalRel = buildFacilityLocalRelPath(
          fac.management_unit || 'Chưa phân đơn vị',
          fac.facility_name,
          fac.owner_name,
          spNames
        );
        try {
          let folderId = fac.drive_folder_id;
          let folderUrl = fac.drive_folder_url;
          let unitFolderId = fac.drive_unit_folder_id;
          if (folderId) {
            const moved = await moveOrRenameFacilityFolderOnDrive(
              accessToken,
              tree.hoSoFolderId,
              folderId,
              fac.management_unit || 'Chưa phân đơn vị',
              newFolderName
            );
            folderId = moved.id;
            folderUrl = moved.url;
            unitFolderId = moved.unitFolderId;
          }
          const oldLocalRel = fac.previous_local_folder_rel_path || fac.local_folder_rel_path;
          if (winHandleInfo?.handle && winHandleInfo.permissionState === 'granted') {
            await moveLocalFacilityFolder(winHandleInfo.handle, oldLocalRel, newLocalRel);
          }
          await rewriteFacilityLocalPathsInDb(fac.id, oldLocalRel, newLocalRel);
          await db.facilities.update(fac.id, {
            drive_folder_id: folderId,
            drive_unit_folder_id: unitFolderId,
            drive_folder_url: folderUrl,
            local_folder_rel_path: newLocalRel,
            previous_local_folder_rel_path: undefined,
            drive_folder_dirty: false,
            updated_at: new Date().toISOString(),
            version: (fac.version || 1) + 1
          });
          movedFoldersCount++;
        } catch {
          // keep dirty for next retry
        }
      }
    }

    // Step D: Re-push JSON metadata if Stream 2 uploads or folder moves changed IDs
    if (uploadedPendingCount > 0 || movedFoldersCount > 0) {
      onStatus?.('Đang cập nhật chỉ mục tài liệu mới lên Google Drive...');
      const refreshedPayload: Record<string, SyncRecord[]> = {};
      for (const t of SYNC_TABLES) {
        refreshedPayload[t] = await (db as any)[t].toArray();
      }
      syncRes = await syncDeviceFileWithDrive(accessToken, tree.dongBoFolderId, profile.devId, refreshedPayload, {
        device_name: profile.device_name,
        device_type: profile.device_type
      });
    }

    // Step E: Full 2-way Windows hard drive mirror (move/delete old folders + download missing + orphan cleanup)
    let mirroredToWindowsCount = 0;
    let usbSkippedCount = 0;
    if (isWindowsDesktop() && winHandleInfo?.handle) {
      if (winHandleInfo.permissionState === 'granted' && getWindowsAutoMirrorEnabled()) {
        onStatus?.('Đang đồng bộ 2 chiều & di chuyển thư mục trên ổ cứng Windows...');
        const mirrorRes = await syncLocalMirrorWithDrive(accessToken, winHandleInfo.handle);
        mirroredToWindowsCount = mirrorRes.downloaded;
        usbSkippedCount = mirrorRes.skippedExisting;
        movedFoldersCount += mirrorRes.movedFolders;
        setWindowsMirrorSyncStatus({
          syncedFiles: mirrorRes.downloaded + mirrorRes.skippedExisting,
          movedFolders: mirrorRes.movedFolders,
          cleanedOrphans: mirrorRes.cleanedOrphans,
          usbSkipped: mirrorRes.skippedExisting,
          syncedAt: new Date().toISOString()
        });
      } else if (winHandleInfo.permissionState !== 'granted') {
        setWindowsMirrorSyncStatus({
          syncedFiles: 0,
          movedFolders: 0,
          cleanedOrphans: 0,
          usbSkipped: 0,
          syncedAt: new Date().toISOString(),
          permissionWarning: `Trình duyệt chưa được cấp lại quyền ghi cho thư mục "${winHandleInfo.folderName}". Hãy bấm "Cấp lại quyền (1 chạm)" để tiếp tục đồng bộ ổ cứng Windows!`
        });
      }
    }

    await db.sync_metadata.update('sync-primary', {
      drive_folder_id: tree.dongBoFolderId,
      drive_file_id: syncRes.deviceFileName,
      last_synced_at: new Date().toISOString(),
      last_modified_time: syncRes.modifiedTime,
      device_name: profile.device_name || profile.devId,
      updated_at: new Date().toISOString()
    });

    await logAudit(
      'DRIVE_SYNC',
      'sync_metadata',
      syncRes.deviceFileName,
      `Đồng bộ ${syncRes.deviceFileName}: quét ${syncRes.scannedFiles} thiết bị, đẩy ${uploadedPendingCount} file, di chuyển ${movedFoldersCount} thư mục, tải về Windows ${mirroredToWindowsCount} file`
    );

    return {
      deviceFileName: syncRes.deviceFileName,
      scannedFiles: syncRes.scannedFiles,
      peerDevices: syncRes.peerDevices,
      conflicts: syncRes.conflicts,
      uploadedPendingCount,
      movedFoldersCount,
      mirroredToWindowsCount,
      usbSkippedCount,
      modifiedTime: syncRes.modifiedTime,
      hydratedFromDrive: syncRes.hydratedFromDrive
    };
  } finally {
    syncInProgress = false;
  }
}

/**
 * Full 2-way Windows local mirror sync with Google Drive:
 * 1. Tracks (local_unit_name, local_facility_folder) per facility in local_sync_meta (`fac_dir:<id>`)
 * 2. Moves facility folders intact (recursive copy + removeEntry old folder + remove empty old unit folder)
 *    whenever unit or facility folder name changed, rewriting all child local_rel_path in IndexedDB
 * 3. Reconciles all Drive files -> Windows hard drive (skipping files already present e.g. via USB)
 * 4. Cleans up orphaned folders under QL_DVHD/HoSo/ only after confirming all active files are safely synced
 */
export async function syncLocalMirrorWithDrive(
  accessToken: string,
  rootHandle: any
): Promise<{
  downloaded: number;
  skippedExisting: number;
  movedFolders: number;
  cleanedOrphans: number;
}> {
  let downloaded = 0;
  let skippedExisting = 0;
  let movedFolders = 0;
  let cleanedOrphans = 0;
  let downloadErrors = 0;

  const [docs, facs, txs, allFs, allSp] = await Promise.all([
    db.documents.filter((d) => !d.is_deleted).toArray(),
    db.facilities.filter((f) => !f.is_deleted).toArray(),
    db.transactions.filter((t) => !t.is_deleted).toArray(),
    db.facility_species.filter((x) => !x.is_deleted).toArray(),
    db.species.filter((s) => !s.is_deleted).toArray()
  ]);

  const spMap = new Map(allSp.map((s) => [s.id, s.vietnamese_name]));
  const now = new Date().toISOString();

  // Step 1: Track & move facility folders on Windows hard drive
  const validFacilityRelSet = new Set<string>();
  const validUnitSet = new Set<string>();
  const facCanonicalRel = new Map<string, string>();

  for (const fac of facs) {
    const spNames = allFs
      .filter((x) => x.facility_id === fac.id)
      .map((x) => spMap.get(x.species_id) || '')
      .filter(Boolean);
    const unitName = sanitizeFolderName(fac.management_unit?.trim() || 'Chưa phân đơn vị', 60);
    const facFolder = buildFacilityFolderName(fac.facility_name, fac.owner_name, spNames);
    const canonicalRel = `QL_DVHD/HoSo/${unitName}/${facFolder}`;

    validUnitSet.add(unitName);
    validFacilityRelSet.add(`${unitName}/${facFolder}`);
    facCanonicalRel.set(fac.id, canonicalRel);

    const metaId = `fac_dir:${fac.id}`;
    const prevMeta = await db.local_sync_meta.get(metaId);
    const oldUnit = prevMeta?.local_unit_name;
    const oldFacFolder = prevMeta?.local_facility_folder;

    if (prevMeta && oldUnit && oldFacFolder && (oldUnit !== unitName || oldFacFolder !== facFolder)) {
      const oldRel = `QL_DVHD/HoSo/${oldUnit}/${oldFacFolder}`;
      const moved = await moveLocalFacilityFolder(rootHandle, oldRel, canonicalRel);
      await rewriteFacilityLocalPathsInDb(fac.id, oldRel, canonicalRel);
      if (moved) movedFolders++;
    } else if (fac.local_folder_rel_path && fac.local_folder_rel_path !== canonicalRel) {
      const moved = await moveLocalFacilityFolder(rootHandle, fac.local_folder_rel_path, canonicalRel);
      await rewriteFacilityLocalPathsInDb(fac.id, fac.local_folder_rel_path, canonicalRel);
      if (moved) movedFolders++;
    }

    await db.local_sync_meta.put({
      id: metaId,
      kind: 'facility_folder',
      facility_id: fac.id,
      local_unit_name: unitName,
      local_facility_folder: facFolder,
      local_rel_path: canonicalRel,
      synced_at: now
    });

    if (fac.local_folder_rel_path !== canonicalRel) {
      await db.facilities.update(fac.id, { local_folder_rel_path: canonicalRel });
    }
  }

  // Re-read fresh documents/facilities/transactions after any path rewrites
  const [freshDocs, freshFacs, freshTxs] = await Promise.all([
    db.documents.filter((d) => !d.is_deleted).toArray(),
    db.facilities.filter((f) => !f.is_deleted).toArray(),
    db.transactions.filter((t) => !t.is_deleted).toArray()
  ]);

  // Step 2: Reconcile all Drive files -> Windows hard drive
  const targets: Array<{ drive_file_id: string; local_rel_path: string; file_size?: number; modified_time?: string }> = [];

  const normalizeTargetRel = (facId: string | undefined, relPath?: string): string => {
    if (!relPath) return '';
    if (!facId) return relPath;
    const canon = facCanonicalRel.get(facId);
    if (!canon) return relPath;
    const parts = relPath.split('/').filter(Boolean);
    // QL_DVHD / HoSo / <unit> / <fac> / <cat> / <item> / <file>
    if (parts.length >= 6 && parts[0] === 'QL_DVHD' && parts[1] === 'HoSo') {
      return `${canon}/${parts.slice(4).join('/')}`;
    }
    return relPath;
  };

  for (const d of freshDocs) {
    if (d.drive_file_id && !d.drive_file_id.startsWith('pending:') && d.local_rel_path) {
      const targetRel = normalizeTargetRel(d.facility_id, d.local_rel_path);
      if (targetRel !== d.local_rel_path) {
        await db.documents.update(d.id, { local_rel_path: targetRel });
      }
      targets.push({
        drive_file_id: d.drive_file_id,
        local_rel_path: targetRel,
        file_size: d.file_size,
        modified_time: d.modified_time
      });
    }
  }
  for (const f of freshFacs) {
    if (!f.attachments) continue;
    for (const att of Object.values(f.attachments)) {
      if (att?.drive_file_id && !att.drive_file_id.startsWith('pending:') && att.local_rel_path) {
        const targetRel = normalizeTargetRel(f.id, att.local_rel_path);
        targets.push({
          drive_file_id: att.drive_file_id,
          local_rel_path: targetRel,
          file_size: att.file_size,
          modified_time: att.modified_time
        });
      }
    }
  }
  for (const tx of freshTxs) {
    const att = tx.attachment;
    if (att?.drive_file_id && !att.drive_file_id.startsWith('pending:') && att.local_rel_path) {
      const targetRel = normalizeTargetRel(tx.facility_id, att.local_rel_path);
      targets.push({
        drive_file_id: att.drive_file_id,
        local_rel_path: targetRel,
        file_size: att.file_size,
        modified_time: att.modified_time
      });
    }
  }

  for (const item of targets) {
    const existsCheck = await checkLocalFileExists(rootHandle, item.local_rel_path, item.file_size);
    if (existsCheck.exists) {
      await db.local_sync_meta.put({
        id: item.drive_file_id,
        kind: 'file_index',
        drive_file_id: item.drive_file_id,
        local_rel_path: item.local_rel_path,
        file_size: existsCheck.size,
        modified_time: item.modified_time,
        synced_at: new Date().toISOString()
      });
      skippedExisting++;
      continue;
    }

    try {
      const blob = await downloadBinaryFromDrive(accessToken, item.drive_file_id);
      const ok = await writeBlobToLocalMirror(rootHandle, item.local_rel_path, blob);
      if (ok) {
        await db.local_sync_meta.put({
          id: item.drive_file_id,
          kind: 'file_index',
          drive_file_id: item.drive_file_id,
          local_rel_path: item.local_rel_path,
          file_size: blob.size,
          modified_time: item.modified_time,
          synced_at: new Date().toISOString()
        });
        downloaded++;
      } else {
        downloadErrors++;
      }
    } catch {
      downloadErrors++;
    }
  }

  // Step 3: Orphan folder cleanup under QL_DVHD/HoSo/ ONLY after confirming 0 download errors
  if (downloadErrors === 0 && facs.length > 0) {
    try {
      const hoSoDir = await getExistingDirectoryHandle(rootHandle, 'QL_DVHD/HoSo');
      if (hoSoDir) {
        for await (const [unitName, unitEntry] of hoSoDir.entries()) {
          if (unitEntry.kind !== 'directory') continue;
          let remainingFacCount = 0;
          for await (const [facName, facEntry] of unitEntry.entries()) {
            if (facEntry.kind !== 'directory') {
              remainingFacCount++;
              continue;
            }
            const relKey = `${unitName}/${facName}`;
            if (!validFacilityRelSet.has(relKey)) {
              try {
                await unitEntry.removeEntry(facName, { recursive: true });
                cleanedOrphans++;
              } catch {
                remainingFacCount++;
              }
            } else {
              remainingFacCount++;
            }
          }
          if (remainingFacCount === 0 && !validUnitSet.has(unitName)) {
            try {
              await hoSoDir.removeEntry(unitName, { recursive: true });
              cleanedOrphans++;
            } catch {
              // ignore
            }
          }
        }
      }
    } catch {
      // ignore if HoSo directory does not exist yet
    }
  }

  return { downloaded, skippedExisting, movedFolders, cleanedOrphans };
}

export async function syncDriveFilesToWindowsMirror(
  accessToken: string,
  rootHandle: any
): Promise<{ downloaded: number; skippedExisting: number }> {
  const res = await syncLocalMirrorWithDrive(accessToken, rootHandle);
  return { downloaded: res.downloaded, skippedExisting: res.skippedExisting };
}

/**
 * Requirement #6: Migrate all legacy base64 preview_data_url images in facilities, documents,
 * and transactions onto Google Drive (Stream 2) and clear large base64 from IndexedDB!
 */
export async function migrateLegacyBase64ToDrive(
  accessToken: string,
  configuredFolderId?: string,
  onProgress?: (msg: string) => void
): Promise<{ migratedCount: number; freedBytes: number }> {
  const tree = await ensureQlDvhdTree(accessToken, configuredFolderId);
  const [facs, docs, txs, allFs, allSp] = await Promise.all([
    db.facilities.filter((f) => !f.is_deleted).toArray(),
    db.documents.filter((d) => !d.is_deleted).toArray(),
    db.transactions.filter((t) => !t.is_deleted).toArray(),
    db.facility_species.filter((x) => !x.is_deleted).toArray(),
    db.species.filter((x) => !x.is_deleted).toArray()
  ]);

  const facMap = new Map(facs.map((f) => [f.id, f]));
  const spMap = new Map(allSp.map((s) => [s.id, s.vietnamese_name]));
  const getSpNames = (facId: string) =>
    allFs.filter((x) => x.facility_id === facId).map((x) => spMap.get(x.species_id) || '').filter(Boolean);

  let migratedCount = 0;
  let freedBytes = 0;

  // 1. Facilities attachments
  for (const f of facs) {
    if (!f.attachments) continue;
    let changed = false;
    const nextAtts: Record<string, DocAttachmentRef> = { ...f.attachments };

    for (const [k, att] of Object.entries(f.attachments)) {
      if (!att?.preview_data_url || !att.preview_data_url.startsWith('data:')) continue;
      onProgress?.(`Đang đẩy ${att.file_name || k} (${f.facility_name})...`);
      const blob = dataUrlToBlob(att.preview_data_url);
      const thumb = await createUltraLightThumbnail(blob);
      const meta = buildFolderMetaForAttachment({
        managementUnit: f.management_unit,
        facilityName: f.facility_name,
        ownerName: f.owner_name,
        speciesNames: getSpNames(f.id),
        docCategory: k,
        fallbackLabel: att.file_name || k
      });
      const branch = await ensureDocumentBranchOnDrive(accessToken, tree.hoSoFolderId, meta, f.drive_folder_id);
      const uploaded = await uploadBinaryToDrive(accessToken, branch.leafFolderId, att.file_name || `${k}.jpg`, blob, blob.type);
      await saveToOfflinePreviewCache(uploaded.drive_file_id, att.file_name || `${k}.jpg`, blob);

      freedBytes += att.preview_data_url.length;
      nextAtts[k] = {
        ...att,
        drive_file_id: uploaded.drive_file_id,
        drive_folder_id: branch.leafFolderId,
        drive_folder_url: branch.leafFolderUrl,
        drive_url: uploaded.drive_url,
        local_rel_path: buildLocalRelPath(meta, att.file_name || `${k}.jpg`),
        file_size: uploaded.file_size,
        modified_time: uploaded.modified_time,
        thumbnail_data_url: thumb,
        preview_data_url: undefined
      };
      changed = true;
      migratedCount++;
    }
    if (changed) {
      await db.facilities.update(f.id, {
        attachments: nextAtts,
        updated_at: new Date().toISOString(),
        version: (f.version || 1) + 1
      });
    }
  }

  // 2. Documents (legal docs & photos)
  for (const d of docs) {
    if (!d.preview_data_url || !d.preview_data_url.startsWith('data:')) continue;
    const f = facMap.get(d.facility_id);
    onProgress?.(`Đang đẩy ${d.file_name || d.title || 'tài liệu'}...`);
    const blob = dataUrlToBlob(d.preview_data_url);
    const thumb = await createUltraLightThumbnail(blob);
    const meta = buildFolderMetaForAttachment({
      managementUnit: f?.management_unit,
      facilityName: f?.facility_name,
      ownerName: f?.owner_name,
      speciesNames: f ? getSpNames(f.id) : [],
      docCategory: d.doc_type === 'photo' ? 'photo' : d.doc_category || 'Tài liệu khác',
      docNumber: d.doc_number,
      fallbackLabel: d.title || d.file_name,
      issueDate: d.issue_date || d.captured_date
    });
    const branch = await ensureDocumentBranchOnDrive(accessToken, tree.hoSoFolderId, meta, f?.drive_folder_id);
    const uploaded = await uploadBinaryToDrive(accessToken, branch.leafFolderId, d.file_name || 'tai_lieu.jpg', blob, blob.type);
    await saveToOfflinePreviewCache(uploaded.drive_file_id, d.file_name || 'tai_lieu.jpg', blob);

    freedBytes += d.preview_data_url.length;
    await db.documents.update(d.id, {
      drive_file_id: uploaded.drive_file_id,
      drive_folder_id: branch.leafFolderId,
      drive_folder_url: branch.leafFolderUrl,
      drive_url: uploaded.drive_url,
      local_rel_path: buildLocalRelPath(meta, d.file_name || 'tai_lieu.jpg'),
      file_size: uploaded.file_size,
      modified_time: uploaded.modified_time,
      thumbnail_data_url: thumb,
      preview_data_url: undefined,
      updated_at: new Date().toISOString(),
      version: (d.version || 1) + 1
    });
    migratedCount++;
  }

  // 3. Transactions attachments
  for (const tx of txs) {
    if (!tx.attachment?.preview_data_url || !tx.attachment.preview_data_url.startsWith('data:')) continue;
    const f = facMap.get(tx.facility_id);
    onProgress?.(`Đang đẩy chứng từ ${tx.document_ref || tx.tx_code}...`);
    const blob = dataUrlToBlob(tx.attachment.preview_data_url);
    const thumb = await createUltraLightThumbnail(blob);
    const meta = buildFolderMetaForAttachment({
      managementUnit: f?.management_unit,
      facilityName: f?.facility_name,
      ownerName: f?.owner_name,
      speciesNames: f ? getSpNames(f.id) : [],
      docCategory: 'transaction',
      docNumber: tx.document_ref,
      fallbackLabel: tx.tx_code,
      issueDate: tx.tx_date
    });
    const branch = await ensureDocumentBranchOnDrive(accessToken, tree.hoSoFolderId, meta, f?.drive_folder_id);
    const uploaded = await uploadBinaryToDrive(
      accessToken,
      branch.leafFolderId,
      tx.attachment.file_name || `${tx.tx_code}.jpg`,
      blob,
      blob.type
    );
    await saveToOfflinePreviewCache(uploaded.drive_file_id, tx.attachment.file_name || `${tx.tx_code}.jpg`, blob);

    freedBytes += tx.attachment.preview_data_url.length;
    await db.transactions.update(tx.id, {
      attachment: {
        ...tx.attachment,
        drive_file_id: uploaded.drive_file_id,
        drive_folder_id: branch.leafFolderId,
        drive_folder_url: branch.leafFolderUrl,
        drive_url: uploaded.drive_url,
        local_rel_path: buildLocalRelPath(meta, tx.attachment.file_name || `${tx.tx_code}.jpg`),
        file_size: uploaded.file_size,
        modified_time: uploaded.modified_time,
        thumbnail_data_url: thumb,
        preview_data_url: undefined
      },
      updated_at: new Date().toISOString(),
      version: (tx.version || 1) + 1
    });
    migratedCount++;
  }

  await logAudit(
    'MIGRATE_LEGACY_BASE64',
    'documents',
    'batch',
    `Đã đẩy ${migratedCount} ảnh/tài liệu base64 cũ lên Google Drive (giải phóng ${(freedBytes / 1024).toFixed(0)} KB)`
  );

  return { migratedCount, freedBytes };
}
