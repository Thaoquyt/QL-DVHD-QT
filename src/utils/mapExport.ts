export interface MapExportFacility {
  id: string;
  facility_name: string;
  facility_code: string;
  owner_name: string;
  address_full: string;
  management_unit: string;
  activity_status: string;
  code_status: string;
  lat: number;
  lng: number;
  total_animals: number;
}

function escapeXml(str: string): string {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function triggerDownload(content: string, mime: string, filename: string) {
  const blob = new Blob([content], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  a.click();
  URL.revokeObjectURL(url);
}

export function exportFacilitiesKML(facilities: MapExportFacility[]): void {
  const placemarks = facilities
    .map((f) => {
      const styleId =
        f.code_status === 'Đã thu hồi'
          ? 'pin-red'
          : ['Ngừng hoạt động', 'Đã dừng hoạt động', 'Tạm ngừng hoạt động'].includes(f.activity_status)
            ? 'pin-grey'
            : 'pin-green';
      const desc = `
        <b>Mã cơ sở:</b> ${escapeXml(f.facility_code || 'Chưa cấp mã')}<br/>
        <b>Chủ sở hữu:</b> ${escapeXml(f.owner_name || '—')}<br/>
        <b>Đơn vị quản lý:</b> ${escapeXml(f.management_unit || '—')}<br/>
        <b>Địa chỉ:</b> ${escapeXml(f.address_full || '—')}<br/>
        <b>Trạng thái:</b> ${escapeXml(f.activity_status)}<br/>
        <b>Tổng số cá thể:</b> ${f.total_animals}
      `;
      return `    <Placemark>
      <name>${escapeXml(f.facility_name)}</name>
      <styleUrl>#${styleId}</styleUrl>
      <description><![CDATA[${desc}]]></description>
      <Point>
        <coordinates>${f.lng},${f.lat},0</coordinates>
      </Point>
    </Placemark>`;
    })
    .join('\n');

  const kml = `<?xml version="1.0" encoding="UTF-8"?>
<kml xmlns="http://www.opengis.net/kml/2.2">
  <Document>
    <name>Bản đồ Cơ sở nuôi động vật hoang dã</name>
    <description>Xuất từ Web App Quản lý cơ sở nuôi ĐVHD (Offline-first)</description>
    <Style id="pin-green"><IconStyle><color>ff477a2f</color><scale>1.1</scale></IconStyle></Style>
    <Style id="pin-red"><IconStyle><color>ff2626dc</color><scale>1.1</scale></IconStyle></Style>
    <Style id="pin-grey"><IconStyle><color>ff8b7464</color><scale>1.0</scale></IconStyle></Style>
${placemarks}
  </Document>
</kml>`;

  triggerDownload(kml, 'application/vnd.google-earth.kml+xml;charset=utf-8', `co_so_nuoi_dvhd_${new Date().toISOString().slice(0, 10)}.kml`);
}

export function exportStandaloneOfflineMapHTML(facilities: MapExportFacility[]): void {
  const safeData = JSON.stringify(facilities).replace(/<\/script>/gi, '<\\/script>');
  const generatedAt = new Date().toLocaleString('vi-VN');

  const html = `<!DOCTYPE html>
<html lang="vi">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>Bản đồ độc lập – Cơ sở nuôi động vật hoang dã</title>
<style>
  * { box-sizing: border-box; font-family: "Segoe UI", system-ui, -apple-system, sans-serif; }
  body { margin: 0; background: #f6faf6; color: #1e293b; display: flex; flex-direction: column; height: 100vh; }
  header { background: #2f7a47; color: #fff; padding: 12px 18px; display: flex; align-items: center; justify-content: space-between; flex-wrap: wrap; gap: 8px; }
  header h1 { margin: 0; font-size: 16px; }
  header small { opacity: 0.85; font-size: 12px; }
  .wrap { flex: 1; display: flex; min-height: 0; }
  .sidebar { width: 320px; background: #fff; border-right: 1px solid #c3e3ca; overflow-y: auto; padding: 12px; }
  .search { width: 100%; padding: 8px 10px; border: 1px solid #cbd5e1; border-radius: 8px; margin-bottom: 10px; font-size: 13px; }
  .item { padding: 9px 10px; border: 1px solid #e1f1e4; border-radius: 8px; margin-bottom: 8px; cursor: pointer; }
  .item:hover, .item.active { background: #f2f9f3; border-color: #2f7a47; }
  .item-title { font-weight: 600; color: #1c3f2a; font-size: 13px; }
  .item-meta { font-size: 11px; color: #64748b; margin-top: 2px; }
  .stage { flex: 1; position: relative; overflow: hidden; background:
    linear-gradient(rgba(47,122,71,0.08) 1px, transparent 1px) 0 0 / 48px 48px,
    linear-gradient(90deg, rgba(47,122,71,0.08) 1px, transparent 1px) 0 0 / 48px 48px,
    linear-gradient(135deg, #ebf6ed, #d8eedd); }
  svg { width: 100%; height: 100%; display: block; }
  .popup { position: absolute; right: 16px; bottom: 16px; width: 320px; max-width: calc(100% - 32px); background: #fff; border: 1px solid #97cda5; border-radius: 12px; box-shadow: 0 10px 25px rgba(0,0,0,0.12); padding: 14px; display: none; font-size: 13px; }
  .popup h3 { margin: 0 0 6px; color: #1c3f2a; font-size: 15px; }
  .popup .row { margin: 3px 0; color: #334155; }
  .popup .btn { display: inline-block; margin-top: 8px; padding: 6px 12px; background: #2f7a47; color: #fff; text-decoration: none; border-radius: 6px; font-size: 12px; }
  .legend { position: absolute; left: 14px; bottom: 14px; background: rgba(255,255,255,0.95); border: 1px solid #c3e3ca; border-radius: 8px; padding: 8px 12px; font-size: 12px; display: flex; gap: 12px; }
  .dot { display: inline-block; width: 10px; height: 10px; border-radius: 50%; margin-right: 5px; }
  @media (max-width: 768px) { .wrap { flex-direction: column-reverse; } .sidebar { width: 100%; height: 40vh; border-right: none; border-top: 1px solid #c3e3ca; } }
</style>
</head>
<body>
<header>
  <div>
    <h1>Bản đồ độc lập – Cơ sở nuôi động vật hoang dã</h1>
    <small>Hoạt động 100% Offline · Xuất lúc ${generatedAt} · ${facilities.length} cơ sở có tọa độ</small>
  </div>
</header>
<div class="wrap">
  <aside class="sidebar">
    <input id="q" class="search" placeholder="Tìm cơ sở, mã số, chủ cơ sở..." />
    <div id="list"></div>
  </aside>
  <div class="stage">
    <svg id="mapSvg" viewBox="0 0 1000 650" preserveAspectRatio="xMidYMid meet"></svg>
    <div class="legend">
      <span><i class="dot" style="background:#2f7a47"></i>Hoạt động</span>
      <span><i class="dot" style="background:#64748b"></i>Ngừng hoạt động</span>
      <span><i class="dot" style="background:#dc2626"></i>Thu hồi mã</span>
    </div>
    <div id="popup" class="popup"></div>
  </div>
</div>
<script>
const DATA = ${safeData};
const svg = document.getElementById('mapSvg');
const listEl = document.getElementById('list');
const popupEl = document.getElementById('popup');
const qEl = document.getElementById('q');

function colorOf(f) {
  if (f.code_status === 'Đã thu hồi') return '#dc2626';
  if (['Ngừng hoạt động', 'Đã dừng hoạt động', 'Tạm ngừng hoạt động'].includes(f.activity_status)) return '#64748b';
  return '#2f7a47';
}

function showPopup(f) {
  popupEl.innerHTML = '<h3>' + f.facility_name + '</h3>'
    + '<div class="row"><b>Mã số:</b> ' + (f.facility_code || 'Chưa cấp mã') + '</div>'
    + '<div class="row"><b>Chủ sở hữu:</b> ' + (f.owner_name || '—') + '</div>'
    + '<div class="row"><b>Đơn vị QL:</b> ' + (f.management_unit || '—') + '</div>'
    + '<div class="row"><b>Địa chỉ:</b> ' + (f.address_full || '—') + '</div>'
    + '<div class="row"><b>Tọa độ:</b> ' + f.lat + ', ' + f.lng + '</div>'
    + '<div class="row"><b>Tổng đàn:</b> ' + f.total_animals + ' cá thể</div>'
    + '<a class="btn" target="_blank" rel="noopener" href="https://www.google.com/maps/dir/?api=1&destination=' + f.lat + ',' + f.lng + '">Dẫn đường Google Maps</a>';
  popupEl.style.display = 'block';
}

function render() {
  const q = (qEl.value || '').toLowerCase();
  const rows = DATA.filter(f => (f.facility_name + ' ' + f.facility_code + ' ' + f.owner_name + ' ' + f.address_full).toLowerCase().includes(q));
  listEl.innerHTML = rows.map(f => '<div class="item" data-id="' + f.id + '"><div class="item-title">' + f.facility_name + '</div><div class="item-meta">' + (f.facility_code || 'Chưa mã') + ' · ' + f.total_animals + ' cá thể · ' + f.lat + ', ' + f.lng + '</div></div>').join('');
  listEl.querySelectorAll('.item').forEach(el => {
    el.onclick = () => {
      const f = rows.find(x => x.id === el.dataset.id);
      if (f) showPopup(f);
    };
  });

  if (!rows.length) { svg.innerHTML = '<text x="500" y="325" text-anchor="middle" fill="#64748b">Không có cơ sở có tọa độ</text>'; return; }
  const lats = rows.map(r => r.lat), lngs = rows.map(r => r.lng);
  const minLat = Math.min(...lats) - 0.03, maxLat = Math.max(...lats) + 0.03;
  const minLng = Math.min(...lngs) - 0.03, maxLng = Math.max(...lngs) + 0.03;
  const dx = Math.max(0.01, maxLng - minLng), dy = Math.max(0.01, maxLat - minLat);

  svg.innerHTML = rows.map(f => {
    const x = 80 + ((f.lng - minLng) / dx) * 840;
    const y = 570 - ((f.lat - minLat) / dy) * 490;
    const c = colorOf(f);
    return '<g style="cursor:pointer" data-id="' + f.id + '">'
      + '<circle cx="' + x + '" cy="' + y + '" r="10" fill="' + c + '" stroke="#fff" stroke-width="2.5"></circle>'
      + '<text x="' + (x + 13) + '" y="' + (y + 4) + '" font-size="12" font-weight="600" fill="#1c3f2a">' + f.facility_name + '</text>'
      + '</g>';
  }).join('');
  svg.querySelectorAll('g[data-id]').forEach(g => {
    g.onclick = () => {
      const f = rows.find(x => x.id === g.dataset.id);
      if (f) showPopup(f);
    };
  });
}

qEl.addEventListener('input', render);
render();
</script>
</body>
</html>`;

  triggerDownload(html, 'text/html;charset=utf-8', `ban_do_co_so_nuoi_dvhd_${new Date().toISOString().slice(0, 10)}.html`);
}
