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

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

const VALID_CITES_LISTING_RE = /^(I|II|III|NC)(\/(I|II|III|NC))*$/i;

// 4. Quet Species+ API (Muc 1: Chi quet loai dong vat CITES co bien dong moi qua updated_since)
async function checkSpeciesPlusUpdates(reg) {
  const token = String(process.env.SPECIESPLUS_TOKEN || '').trim();
  if (!token) {
    console.warn('Bo qua Species+ API: chua cau hinh bien moi truong SPECIESPLUS_TOKEN.');
    return;
  }

  // Mac dinh 30 ngay gan nhat cho lan quet dau tien de khong keo du lieu lich su cu
  const defaultSince = new Date(Date.now() - 30 * 86400_000).toISOString();
  const updatedSince = reg.last_speciesplus_checked_at || defaultSince;
  const maxPages = 10;
  const perPage = 500;
  const collected = [];
  const seenSci = new Set();

  try {
    for (let page = 1; page <= maxPages; page++) {
      const params = new URLSearchParams({
        taxonomy: 'CITES',
        with_eu_listings: 'false',
        updated_since: updatedSince,
        per_page: String(perPage),
        page: String(page)
      });
      const url = `https://api.speciesplus.net/api/v1/taxon_concepts?${params.toString()}`;
      const res = await fetch(url, {
        headers: {
          'X-Authentication-Token': token,
          'User-Agent': 'QL-DVHD-Legal-Checker/1.0',
          Accept: 'application/json'
        }
      });

      if (!res.ok) {
        console.warn(`Species+ API tra ve HTTP ${res.status} o trang ${page}. Tam dung quet Species+.`);
        return;
      }

      const payload = await res.json();
      const concepts = Array.isArray(payload?.taxon_concepts) ? payload.taxon_concepts : [];
      if (concepts.length === 0) break;

      for (const tc of concepts) {
        if (tc?.higher_taxa?.kingdom !== 'Animalia') continue;
        if (tc?.active !== true) continue;
        const listing = String(tc?.cites_listing || '').trim().toUpperCase();
        if (!listing || !VALID_CITES_LISTING_RE.test(listing)) continue;

        const sciName = String(tc?.full_name || '').trim();
        if (!sciName) continue;
        const sciKey = sciName.toLowerCase();
        if (seenSci.has(sciKey)) continue;
        seenSci.add(sciKey);

        // Lay ten tieng Anh (neu co) va chu thich CITES
        const commonNames = Array.isArray(tc?.common_names) ? tc.common_names : [];
        const enName = commonNames.find((cn) => String(cn?.language || '').toUpperCase() === 'EN')?.name || '';
        const listingsArr = Array.isArray(tc?.cites_listings) ? tc.cites_listings : [];
        const annotation = listingsArr.map((l) => l?.annotation).filter(Boolean)[0] || '';

        const noteParts = [];
        if (enName) noteParts.push(`Tên tiếng Anh: ${enName}`);
        if (annotation) noteParts.push(`Chú thích CITES: ${String(annotation).slice(0, 220)}`);
        if (noteParts.length === 0) {
          noteParts.push(`Biến động phát hiện tự động từ Species+ API (Phụ lục ${listing})`);
        }

        collected.push({
          scientific_name: sciName,
          vietnamese_name: '',
          cites_appendix: listing === 'NC' ? 'Không' : listing,
          note: noteParts.join(' · ')
        });
      }

      if (concepts.length < perPage) break;
      if (page < maxPages) await sleep(300);
    }

    reg.last_speciesplus_checked_at = new Date().toISOString();

    if (collected.length === 0) {
      console.log('Species+ API: Khong co loai dong vat CITES nao bien dong ke tu moc truoc.');
      return;
    }

    const todayDateOnly = todayISO.slice(0, 10);
    const batchCode = `CITES-SPECIESPLUS-${todayDateOnly}`;
    if (!Array.isArray(reg.documents)) reg.documents = [];

    const existingIdx = reg.documents.findIndex(
      (d) => String(d?.code || '').toLowerCase() === batchCode.toLowerCase()
    );

    if (existingIdx >= 0) {
      // Gop them loai moi vao goi cung ngay, giu nguyen cac loai da co
      const prevChanges = Array.isArray(reg.documents[existingIdx].species_changes)
        ? reg.documents[existingIdx].species_changes
        : [];
      const prevSci = new Set(prevChanges.map((x) => String(x?.scientific_name || '').toLowerCase()));
      const mergedChanges = [
        ...prevChanges,
        ...collected.filter((c) => !prevSci.has(c.scientific_name.toLowerCase()))
      ];
      reg.documents[existingIdx].species_changes = mergedChanges;
      reg.documents[existingIdx].policy_changes = `Cập nhật tự động từ Species+ API ngày ${todayDateOnly} (${mergedChanges.length} loài động vật CITES có biến động).`;
    } else {
      reg.documents.push({
        code: batchCode,
        domain: 'CITES_APPENDIX',
        title: `Cập nhật biến động loài động vật CITES từ Species+ (${todayDateOnly})`,
        issued_date: todayDateOnly,
        effective_date: todayDateOnly,
        relation_type: 'AMENDS',
        target_doc_code: 'CITES-CoP20',
        policy_changes: `Cập nhật tự động từ Species+ API ngày ${todayDateOnly} (${collected.length} loài động vật CITES có biến động kể từ ${updatedSince.slice(0, 10)}).`,
        source_url: 'https://www.speciesplus.net/',
        species_changes: collected
      });
    }

    console.log(`Species+ API: Phat hien ${collected.length} loai dong vat CITES bien dong -> goi ${batchCode}.`);
  } catch (err) {
    console.warn('Loi khi quet Species+ API:', err?.message || err);
  }
}

await checkCitesAppendices();
await checkVietnamLegalRSS();
await checkSpeciesPlusUpdates(registry);

// 5. Ghi lai file legal_registry.json (luon cap nhat thoi diem kiem tra)
registry.last_checked_at = todayISO;
if (newAlerts.length > 0) {
  registry.detected_alerts = [...newAlerts, ...registry.detected_alerts].slice(0, 30);
  console.log(`Phat hien ${newAlerts.length} canh bao phap ly moi.`);
} else {
  console.log('Khong co van ban moi trong dot quet nay.');
}

fs.mkdirSync(path.dirname(REGISTRY_PATH), { recursive: true });
fs.writeFileSync(REGISTRY_PATH, JSON.stringify(registry, null, 2) + '\n', 'utf8');
