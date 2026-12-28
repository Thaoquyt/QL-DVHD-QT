import fs from 'node:fs';
import path from 'node:path';

// Mirror exact core normalization & 2-branch parallel classification logic from src/engines/citesIndexEngine.ts
const UNVERIFIED_LABEL = 'Chưa xác định (Cần đối chiếu)';

function normalizeSciKey(raw) {
  let s = String(raw || '')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!s) return '';
  s = s.replace(/\([^)]*\)/g, ' ').replace(/\s+/g, ' ').trim();
  s = s.replace(/,\s*\d{4}\b.*$/g, '').replace(/\s+\d{4}\b.*$/g, '').trim();
  const tokens = s.split(' ').filter(Boolean);
  if (tokens.length >= 3) {
    const kept = [tokens[0]];
    for (let i = 1; i < tokens.length; i++) {
      const tok = tokens[i];
      if (i >= 2 && (/^[A-ZÀ-Ỹ]/.test(tok) || tok === '&' || tok === 'et' || /,$/.test(tok))) break;
      kept.push(tok);
    }
    s = kept.join(' ');
  }
  return s.replace(/[,;]+$/g, '').replace(/\s+/g, ' ').trim().toLowerCase();
}

function extractBinomial(normSci) {
  const parts = normSci.split(' ').filter(Boolean);
  if (parts.length >= 3 && !/^spp?\.?$/i.test(parts[1])) return `${parts[0]} ${parts[1]}`;
  return '';
}

function extractGenus(normSci) {
  return normSci.split(' ').filter(Boolean)[0] || '';
}

function normalizeVnKey(raw) {
  return String(raw || '')
    .replace(/\u00A0/g, ' ')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/\s+/g, ' ')
    .trim();
}

function isValidVnGroup(g) {
  const s = String(g || '').trim();
  if (!s) return false;
  const low = s.toLowerCase();
  return low !== 'không' && low !== 'none' && low !== '-' && low !== 'chưa rõ';
}

function isExcluded(sciKey, binomialKey, excluded) {
  if (!excluded?.length || !sciKey) return false;
  return excluded.some((exRaw) => {
    const ex = normalizeSciKey(exRaw);
    if (!ex) return false;
    return ex === sciKey || (binomialKey && ex === binomialKey) || sciKey.startsWith(ex + ' ');
  });
}

function classify(input, ctx) {
  const sciKey = normalizeSciKey(input.scientific_name);
  const binomialKey = extractBinomial(sciKey);
  const genusKey = extractGenus(sciKey);
  const vnKey = normalizeVnKey(input.vietnamese_name);

  // Build unified VN pool
  const vnPool = [];
  for (const item of ctx.activeVnCatalog || []) {
    if (!isValidVnGroup(item.vn_group)) continue;
    const isGenus = item.taxon_rank === 'genus' || /\bspp?\.?$/i.test(item.scientific_name || '');
    vnPool.push({
      scientific_name: item.scientific_name || '',
      vietnamese_name: item.vietnamese_name || '',
      other_names: item.other_names || [],
      old_scientific_names: item.old_scientific_names || [],
      vn_group: item.vn_group,
      vn_priority: Boolean(item.vn_priority),
      taxon_rank: isGenus ? 'genus' : 'species',
      excluded_taxa: item.excluded_taxa || []
    });
  }
  for (const r of ctx.classificationRefs || []) {
    if (!isValidVnGroup(r.vn_group)) continue;
    const isGenus = r.taxon_rank === 'genus' || /\bspp?\.?$/i.test(r.scientific_name || '');
    vnPool.push({
      scientific_name: r.scientific_name || '',
      vietnamese_name: r.vietnamese_name || '',
      other_names: r.other_names || [],
      old_scientific_names: r.old_scientific_names || [],
      vn_group: r.vn_group,
      vn_priority: Boolean(r.vn_priority),
      taxon_rank: isGenus ? 'genus' : 'species',
      excluded_taxa: r.excluded_taxa || []
    });
  }

  const vnSpecies = vnPool.filter((x) => x.taxon_rank !== 'genus');
  const vnGenus = vnPool.filter((x) => x.taxon_rank === 'genus');

  let vnHit;
  if (sciKey) {
    vnHit = vnSpecies.find((x) => normalizeSciKey(x.scientific_name) === sciKey && !isExcluded(sciKey, binomialKey, x.excluded_taxa));
    if (!vnHit) {
      vnHit = vnSpecies.find(
        (x) => x.old_scientific_names.some((o) => normalizeSciKey(o) === sciKey) && !isExcluded(sciKey, binomialKey, x.excluded_taxa)
      );
    }
    if (!vnHit && binomialKey) {
      vnHit = vnSpecies.find(
        (x) =>
          (normalizeSciKey(x.scientific_name) === binomialKey ||
            x.old_scientific_names.some((o) => normalizeSciKey(o) === binomialKey)) &&
          !isExcluded(sciKey, binomialKey, x.excluded_taxa)
      );
    }
  }
  if (!vnHit && vnKey) {
    vnHit = vnSpecies.find(
      (x) =>
        (normalizeVnKey(x.vietnamese_name) === vnKey || x.other_names.some((o) => normalizeVnKey(o) === vnKey)) &&
        !isExcluded(sciKey, binomialKey, x.excluded_taxa)
    );
  }
  if (!vnHit && genusKey.length >= 3) {
    vnHit = vnGenus.find((g) => {
      const gSci = normalizeSciKey(g.scientific_name).replace(/\s+spp?\.?$/i, '').trim();
      return gSci === genusKey && !isExcluded(sciKey, binomialKey, g.excluded_taxa);
    });
  }

  const vn_matched = Boolean(vnHit);
  const vn_classification = vnHit ? vnHit.vn_group : '';
  const vn_priority = vnHit ? Boolean(vnHit.vn_priority || vnHit.vn_group === 'Ưu tiên bảo vệ') : false;

  // CITES branch
  const citesKeys = [];
  const pushK = (k) => {
    const nk = normalizeSciKey(k);
    if (nk && !citesKeys.includes(nk)) citesKeys.push(nk);
  };
  pushK(sciKey);
  if (binomialKey) pushK(binomialKey);
  if (vnHit?.scientific_name) {
    pushK(vnHit.scientific_name);
    const vb = extractBinomial(normalizeSciKey(vnHit.scientific_name));
    if (vb) pushK(vb);
  }
  for (const old of vnHit?.old_scientific_names || []) pushK(old);

  let cites_matched = false;
  let cites_appendix = '';
  let cites_country = undefined;
  for (const k of citesKeys) {
    const entry = ctx.citesCompactIndex[k];
    if (entry?.length) {
      cites_matched = true;
      cites_appendix = entry[0];
      cites_country = entry[1];
      break;
    }
  }
  if (!cites_matched) {
    const ref = (ctx.classificationRefs || []).find((r) => citesKeys.includes(normalizeSciKey(r.scientific_name)));
    if (ref?.cites_appendix && ref.cites_appendix !== 'Không') {
      cites_matched = true;
      cites_appendix = ref.cites_appendix;
    }
  }

  const is_unverified = !vn_matched && !cites_matched;
  return {
    vn_matched,
    vn_classification: is_unverified ? UNVERIFIED_LABEL : vn_classification,
    vn_priority,
    cites_matched,
    cites_appendix,
    cites_country,
    is_unverified
  };
}

// Load all real datasets
const readJson = (p) => JSON.parse(fs.readFileSync(path.resolve(p), 'utf8'));
const tt85Raw = readJson('public/data/tt85_2025_animals.json');
const tt85 = Array.isArray(tt85Raw) ? tt85Raw : tt85Raw.entries || tt85Raw.animals || [];
const tt66Raw = readJson('public/data/tt66_2026_animals.json');
const tt66 = Array.isArray(tt66Raw) ? tt66Raw : tt66Raw.entries || tt66Raw.animals || [];
const refs951Raw = readJson('public/data/classification_refs.json');
const refs951 = Array.isArray(refs951Raw) ? refs951Raw : refs951Raw.entries || [];
const citesCompact = readJson('public/data/cites_index_compact.json').index || {};

const ctx85 = { activeVnCatalog: tt85, classificationRefs: refs951, citesCompactIndex: citesCompact };
const ctx66 = { activeVnCatalog: tt66, classificationRefs: refs951, citesCompactIndex: citesCompact };

function runDatasetAudit(label, list, ctx, expectedVnOnly) {
  let scanned = 0;
  let matched = 0;
  const failures = [];
  for (const item of list) {
    const sci = String(item.scientific_name || '').trim();
    if (!sci) continue;
    scanned++;
    const res = classify({ scientific_name: sci }, ctx);
    const expectVn = isValidVnGroup(item.vn_group);
    const expectCites = Boolean(item.cites_appendix && item.cites_appendix !== 'Không');
    let ok = true;
    if (expectVn && (!res.vn_matched || res.vn_classification !== item.vn_group)) {
      ok = false;
      failures.push(`${sci}: expected VN=${item.vn_group}, got VN=${res.vn_classification || '(trống)'}`);
    } else if (!expectedVnOnly && expectCites && !res.cites_matched) {
      ok = false;
      failures.push(`${sci}: expected CITES=${item.cites_appendix}, got unmatched`);
    }
    if (ok) matched++;
  }
  return { label, scanned, matched, mismatched: failures.length, failures };
}

const r1 = runDatasetAudit('TT 85/2025 (tt85_2025_animals.json)', tt85, ctx85, true);
const r2 = runDatasetAudit('TT 66/2026 (tt66_2026_animals.json)', tt66, ctx66, true);
const r3 = runDatasetAudit('Danh mục 951 loài chuẩn (classification_refs.json)', refs951, ctx85, false);

// Spot-check critical cases
const spotChecks = [
  { name: 'Pavo muticus (VN + CITES)', input: { scientific_name: 'Pavo muticus' }, ctx: ctx85, check: (r) => r.vn_classification === 'IB' && r.vn_priority && r.cites_appendix === 'II' },
  { name: 'Pavo muticus (NBSP + Author)', input: { scientific_name: '  Pavo\u00A0muticus  Linnaeus, 1766 ' }, ctx: ctx85, check: (r) => r.vn_classification === 'IB' && r.cites_appendix === 'II' },
  { name: 'Pavo muticus imperator (3-word subspecies)', input: { scientific_name: 'Pavo muticus imperator' }, ctx: ctx85, check: (r) => r.vn_classification === 'IB' && r.cites_appendix === 'II' },
  { name: 'Macaca mulatta (VN + CITES)', input: { scientific_name: 'Macaca mulatta' }, ctx: ctx85, check: (r) => r.vn_matched && r.cites_appendix === 'II' },
  { name: 'Python bivittatus (VN + CITES)', input: { scientific_name: 'Python bivittatus' }, ctx: ctx85, check: (r) => r.vn_matched && r.cites_appendix === 'II' },
  { name: 'Pavo cristatus (CITES III PK, NOT Thông thường)', input: { scientific_name: 'Pavo cristatus' }, ctx: ctx85, check: (r) => !r.vn_matched && r.cites_appendix === 'III' && r.cites_country === 'PK' && r.vn_classification !== 'Thông thường' },
  { name: 'Homo fictionalis (Unmatched -> Chưa xác định)', input: { scientific_name: 'Homo fictionalis' }, ctx: ctx85, check: (r) => r.is_unverified && r.vn_classification === UNVERIFIED_LABEL }
];

console.log('================ BẢNG KẾT QUẢ KIỂM THỬ TỰ ĐỘNG 100% DANH MỤC ================');
for (const r of [r1, r2, r3]) {
  console.log(`- ${r.label}: Quét ${r.scanned} | Khớp ${r.matched} | Lệch ${r.mismatched}`);
  if (r.failures.length) console.log('  Chi tiết lệch:', r.failures.slice(0, 10));
}
console.log('---------------- KIỂM TRA CÁC TRƯỜNG HỢP TRỌNG ĐIỂM ----------------');
let spotFail = 0;
for (const sc of spotChecks) {
  const res = classify(sc.input, sc.ctx);
  const ok = sc.check(res);
  if (!ok) spotFail++;
  console.log(
    `[${ok ? 'PASS' : 'FAIL'}] ${sc.name} => VN="${res.vn_classification}" (priority=${res.vn_priority}), CITES="${res.cites_appendix}${res.cites_country ? ' (' + res.cites_country + ')' : ''}"`
  );
}

const totalFail = r1.mismatched + r2.mismatched + r3.mismatched + spotFail;
console.log(`================ TỔNG LỆCH: ${totalFail} ================`);
if (totalFail > 0) process.exit(1);
