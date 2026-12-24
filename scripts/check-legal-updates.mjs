import fs from 'node:fs';
import path from 'node:path';

const REGISTRY_PATH = path.resolve('public/data/legal_registry.json');

// 1. Doc file legal_registry.json hien tai (hoac tao khung mac dinh neu chua co)
let registry = {
  schema_version: 1,
  last_checked_at: '',
  documents: [],
  detected_alerts: []
};

if (fs.existsSync(REGISTRY_PATH)) {
  registry = JSON.parse(fs.readFileSync(REGISTRY_PATH, 'utf8'));
  if (!Array.isArray(registry.detected_alerts)) registry.detected_alerts = [];
}

const existingIds = new Set([
  ...(registry.documents || []).map((d) => d.code),
  ...registry.detected_alerts.map((a) => a.id)
]);

const todayISO = new Date().toISOString();
const newAlerts = [];

// 2. Kiem tra moc cap nhat Phu luc CITES chinh thuc (cites.org)
async function checkCitesAppendices() {
  try {
    const res = await fetch('https://cites.org/eng/app/appendices.php', {
      headers: { 'User-Agent': 'QL-DVHD-Legal-Checker/1.0' }
    });
    if (!res.ok) return;
    const html = await res.text();
    // Tim dong "valid from DD Month YYYY" tren trang CITES
    const match = html.match(/valid from\s+(\d{1,2}\s+[A-Za-z]+\s+\d{4})/i);
    if (match) {
      const validText = match[1].trim();
      const alertId = `CITES-${validText.replace(/\s+/g, '-')}`;
      if (!existingIds.has(alertId)) {
        newAlerts.push({
          id: alertId,
          domain: 'CITES_APPENDIX',
          title: `Phụ lục CITES cập nhật mới (hiệu lực từ ${validText})`,
          source_url: 'https://cites.org/eng/app/appendices.php',
          detected_at: todayISO,
          status: 'NEW_DETECTED'
        });
      }
    }
  } catch (err) {
    console.warn('Khong ket noi duoc CITES:', err.message);
  }
}

// 3. Kiem tra tin van ban moi ve DVHD / Thong tu BNNMT qua RSS cong khai (bo loc chuyen nganh chat che)
const REQUIRED_DOMAIN_KEYWORDS = [
  'động vật hoang dã',
  'nguy cấp',
  'quý, hiếm',
  'cites',
  'động vật rừng',
  'thực vật rừng',
  'gây nuôi',
  'lâm sản'
];

const EXCLUDED_TOPIC_KEYWORDS = [
  'thủy sản',
  'vị trí công tác',
  'chuyển đổi vị trí',
  'trồng trọt',
  'chăn nuôi gia súc',
  'đất đai',
  'khoáng sản',
  'khí tượng'
];

function isRelevantWildlifeLegalTitle(title) {
  const low = String(title || '').toLowerCase();
  if (EXCLUDED_TOPIC_KEYWORDS.some((bad) => low.includes(bad))) {
    return false;
  }
  return REQUIRED_DOMAIN_KEYWORDS.some((good) => low.includes(good));
}

async function checkVietnamLegalRSS() {
  const keywords = [
    'TT-BNNMT động vật hoang dã',
    'nguy cấp quý hiếm BNNMT thông tư'
  ];
  for (const kw of keywords) {
    try {
      const url = `https://news.google.com/rss/search?q=${encodeURIComponent(kw)}&hl=vi&gl=VN&ceid=VN:vi`;
      const res = await fetch(url);
      if (!res.ok) continue;
      const xml = await res.text();
      const items = [...xml.matchAll(/<item>[\s\S]*?<title>(.*?)<\/title>[\s\S]*?<link>(.*?)<\/link>[\s\S]*?<pubDate>(.*?)<\/pubDate>/g)];

      for (const [, rawTitle, link, pubDate] of items.slice(0, 8)) {
        const title = rawTitle.replace(/<!\[CDATA\[|\]\]>/g, '').trim();
        // Bat buoc khop so hieu van ban + chua tu khoa chuyen nganh + khong thuoc linh vuc loai tru
        const codeMatch = title.match(/\b(\d{1,3}\/20\d{2}\/[A-ZĐ-]+)\b/i);
        if (!codeMatch) continue;
        if (!isRelevantWildlifeLegalTitle(title)) continue;

        const docCode = codeMatch[1].toUpperCase();
        if (!existingIds.has(docCode)) {
          existingIds.add(docCode);
          newAlerts.push({
            id: docCode,
            domain: 'VN_APPENDIX',
            title,
            source_url: link.trim(),
            published_at: pubDate.trim(),
            detected_at: todayISO,
            status: 'NEW_DETECTED'
          });
        }
      }
    } catch (err) {
      console.warn('Khong quet duoc nguon VN:', err.message);
    }
  }
}

await checkCitesAppendices();
await checkVietnamLegalRSS();

// 4. Ghi lai file legal_registry.json (luon cap nhat thoi diem kiem tra)
registry.last_checked_at = todayISO;
if (newAlerts.length > 0) {
  registry.detected_alerts = [...newAlerts, ...registry.detected_alerts].slice(0, 30);
  console.log(`Phat hien ${newAlerts.length} canh bao phap ly moi.`);
} else {
  console.log('Khong co van ban moi trong dot quet nay.');
}

fs.mkdirSync(path.dirname(REGISTRY_PATH), { recursive: true });
fs.writeFileSync(REGISTRY_PATH, JSON.stringify(registry, null, 2) + '\n', 'utf8');
