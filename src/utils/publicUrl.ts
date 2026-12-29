/**
 * Chuẩn hóa URL tài nguyên tĩnh trong `public/` dựa trên `import.meta.env.BASE_URL`
 * để hoạt động đồng nhất trên `localhost:5173`, GitHub Pages subpath (`/QL-DVHD-QT/`)
 * và mọi tên miền riêng.
 *
 * - Giữ nguyên các URL tuyệt đối (`http://`, `https://`, `blob:`, `data:`, `//`).
 * - Với đường dẫn nội bộ (`/data/...`, `./data/...`, `data/...`), tự ghép đúng `BASE_URL`.
 */
export function resolvePublicUrl(relPath: string): string {
  const trimmed = String(relPath || '').trim();
  if (!trimmed) return '';
  if (/^(https?:\/\/|blob:|data:|\/\/)/i.test(trimmed)) {
    return trimmed;
  }
  const base = (import.meta.env.BASE_URL || './').replace(/\/?$/, '/');
  const cleaned = trimmed.replace(/^(\.\/)+/, '').replace(/^\/+/, '');
  return `${base}${cleaned}`;
}
