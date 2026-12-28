import fs from 'node:fs';
import path from 'node:path';

const OUT_PATH = path.resolve('public/data/cites_index_compact.json');
const API_BASE = 'https://api.speciesplus.net/api/v1/taxon_concepts';
const PER_PAGE = 500;
const MAX_PAGES = 160; // Safe upper bound (~80,000 concepts)
const DELAY_MS = 280;

const VALID_CITES_RE = /^(I|II|III|NC)(\/(I|II|III|NC))*$/i;
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

function extractAppendixIIIisoCountries(concept) {
  const listings = Array.isArray(concept?.cites_listings) ? concept.cites_listings : [];
  const isoSet = new Set();
  for (const item of listings) {
    const app = String(item?.appendix || '').trim().toUpperCase();
    if (!app.includes('III')) continue;
    const party = item?.party;
    if (party?.iso_code2) {
      isoSet.add(String(party.iso_code2).trim().toUpperCase());
    }
    if (Array.isArray(item?.parties)) {
      for (const p of item.parties) {
        if (p?.iso_code2) isoSet.add(String(p.iso_code2).trim().toUpperCase());
      }
    }
  }
  return [...isoSet].sort();
}

async function main() {
  const token = String(process.env.SPECIESPLUS_TOKEN || '').trim();
  if (!token) {
    console.error('Loi: Thieu bien moi truong SPECIESPLUS_TOKEN. Khong the goi Species+ API.');
    process.exit(1);
  }

  const index = {};
  let totalScanned = 0;
  let totalAnimalsMatched = 0;

  for (let page = 1; page <= MAX_PAGES; page++) {
    const params = new URLSearchParams({
      taxonomy: 'CITES',
      per_page: String(PER_PAGE),
      page: String(page)
    });
    const url = `${API_BASE}?${params.toString()}`;
    const res = await fetch(url, {
      headers: {
        'X-Authentication-Token': token,
        'User-Agent': 'QL-DVHD-CITES-Index-Builder/1.0',
        Accept: 'application/json'
      }
    });

    if (!res.ok) {
      const errBody = await res.text().catch(() => '');
      throw new Error(`Species+ API HTTP ${res.status} tai trang ${page}: ${errBody}`);
    }

    const payload = await res.json();
    const concepts = Array.isArray(payload?.taxon_concepts)
      ? payload.taxon_concepts
      : Array.isArray(payload)
        ? payload
        : [];

    if (concepts.length === 0) break;
    totalScanned += concepts.length;

    for (const tc of concepts) {
      if (tc?.active !== true) continue;
      const kingdom = String(tc?.higher_taxa?.kingdom || '').trim().toLowerCase();
      if (kingdom !== 'animalia') continue;

      const rawListing = String(tc?.cites_listing || '').trim().toUpperCase();
      if (!rawListing || rawListing === 'NC' || !VALID_CITES_RE.test(rawListing)) continue;

      const fullName = String(tc?.full_name || '').trim().toLowerCase();
      if (!fullName) continue;

      // Build ultra-compact entry: ["II"] or ["III", "PK"]
      const entry = [rawListing];
      if (rawListing.includes('III')) {
        const countries = extractAppendixIIIisoCountries(tc);
        if (countries.length > 0) {
          entry.push(countries.join(','));
        }
      }

      if (!index[fullName]) {
        totalAnimalsMatched++;
      }
      index[fullName] = entry;
    }

    console.log(`Trang ${page}: doc ${concepts.length} ban ghi · tong dong vat CITES hien tai: ${totalAnimalsMatched}`);
    if (concepts.length < PER_PAGE) break;
    await sleep(DELAY_MS);
  }

  // Sort keys alphabetically for clean, minimal git diffs
  const sortedIndex = {};
  for (const k of Object.keys(index).sort()) {
    sortedIndex[k] = index[k];
  }

  const todayYMD = new Date().toISOString().slice(0, 10);
  const output = {
    updated_at: todayYMD,
    index: sortedIndex
  };

  fs.mkdirSync(path.dirname(OUT_PATH), { recursive: true });
  fs.writeFileSync(OUT_PATH, JSON.stringify(output, null, 2) + '\n', 'utf8');
  console.log(
    `Hoan tat! Da quet ${totalScanned} taxon_concepts -> xuat ${Object.keys(sortedIndex).length} dong vat CITES vao ${OUT_PATH}`
  );
}

main().catch((err) => {
  console.error('Loi khi build cites_index_compact.json:', err);
  process.exit(1);
});
