import React, { useMemo, useState } from 'react';
import { useLiveQuery } from 'dexie-react-hooks';
import {
  Building2,
  CheckCircle2,
  AlertTriangle,
  PawPrint,
  Layers,
  Scale,
  Database,
  ArrowUpRight,
  Filter,
  SlidersHorizontal,
  X
} from 'lucide-react';
import {
  ResponsiveContainer,
  BarChart,
  Bar,
  XAxis,
  YAxis,
  Tooltip,
  PieChart,
  Pie,
  Cell,
  CartesianGrid,
  Legend
} from 'recharts';
import { db } from '../db/database';
import { hasActiveCitesCode, hasActiveFacilityCode, isCodeRevokedStatus } from '../utils/formatters';
import { useCoreData } from '../hooks/useCoreData';
import { isSpeciesPriorityForDoc } from '../engines/legalUpdateEngine';
import type { ModuleId } from '../types/navigation';

interface Props {
  onNavigate: (mod: ModuleId, filterPreset?: Record<string, string>) => void;
  onLoadSample: () => Promise<void>;
  loadingSample: boolean;
}

type ChartKey = 'vn_legal' | 'cites_legal' | 'units' | 'purposes' | 'monthly_tx';

interface ChartConfig {
  title: string;
  excludedItems: string[];
}

const DEFAULT_CHART_TITLES: Record<ChartKey, string> = {
  vn_legal: 'Cơ cấu cá thể theo Phân loại Việt Nam',
  cites_legal: 'Cơ cấu cá thể theo Phân loại CITES',
  units: 'Thống kê cơ sở, cá thể & xã/phường theo Đơn vị quản lý',
  purposes: 'Thống kê cá thể & lượt nuôi theo Mục đích nuôi',
  monthly_tx: 'Biến động tăng / giảm đàn theo tháng'
};

const PIE_COLORS = ['#DC2626', '#D97706', '#2563EB', '#7C3AED', '#0D9488', '#DB2777'];

function getVnSliceColor(name: string, index: number): string {
  const low = name.toLowerCase();
  if (low.includes('ib') && !low.includes('iib')) return '#DC2626'; // Đỏ cam cho IB
  if (low.includes('iib')) return '#D97706'; // Vàng hổ phách cho IIB
  if (low.includes('thông thường')) return '#2563EB'; // Xanh dương cho Thông thường
  if (low.includes('ưu tiên')) return '#7C3AED'; // Tím cho Ưu tiên bảo vệ
  return PIE_COLORS[index % PIE_COLORS.length];
}

function loadChartConfigs(): Record<ChartKey, ChartConfig> {
  try {
    const raw = localStorage.getItem('wf_dashboard_charts_cfg');
    if (raw) {
      const parsed = JSON.parse(raw);
      const out = {} as Record<ChartKey, ChartConfig>;
      (Object.keys(DEFAULT_CHART_TITLES) as ChartKey[]).forEach((k) => {
        out[k] = {
          title: parsed?.[k]?.title || DEFAULT_CHART_TITLES[k],
          excludedItems: Array.isArray(parsed?.[k]?.excludedItems) ? parsed[k].excludedItems : []
        };
      });
      return out;
    }
  } catch {
    // ignore
  }
  const init = {} as Record<ChartKey, ChartConfig>;
  (Object.keys(DEFAULT_CHART_TITLES) as ChartKey[]).forEach((k) => {
    init[k] = { title: DEFAULT_CHART_TITLES[k], excludedItems: [] };
  });
  return init;
}

export const DashboardModule: React.FC<Props> = ({ onNavigate, onLoadSample, loadingSample }) => {
  const core = useCoreData();
  const [unitFilter, setUnitFilter] = useState('');
  const [vnFilter, setVnFilter] = useState('');
  const [citesFilter, setCitesFilter] = useState('');
  const [provinceFilter, setProvinceFilter] = useState('');
  const [chartConfigs, setChartConfigs] = useState<Record<ChartKey, ChartConfig>>(loadChartConfigs);
  const [editingChartKey, setEditingChartKey] = useState<ChartKey | null>(null);
  const [draftTitle, setDraftTitle] = useState('');
  const [draftExcluded, setDraftExcluded] = useState<Set<string>>(new Set());

  const data = useLiveQuery(async () => {
    const [facilities, species, facilitySpecies, inventories, transactions, violations, warnings, purposes] =
      await Promise.all([
        db.facilities.filter((f) => !f.is_deleted).toArray(),
        db.species.filter((s) => !s.is_deleted).toArray(),
        db.facility_species.filter((fs) => !fs.is_deleted).toArray(),
        db.inventory.filter((i) => !i.is_deleted).toArray(),
        db.transactions.filter((t) => !t.is_deleted && (t.status || 'confirmed') === 'confirmed').toArray(),
        db.violations.filter((v) => !v.is_deleted).toArray(),
        db.data_warnings.filter((w) => !w.is_deleted && w.status === 'open').toArray(),
        db.breeding_purposes.filter((p) => !p.is_deleted).toArray()
      ]);
    return { facilities, species, facilitySpecies, inventories, transactions, violations, warnings, purposes };
  }, []);

  const stats = useMemo(() => {
    if (!data) return null;
    const spMap = new Map(data.species.map((s) => [s.id, s]));
    const purposeNameMap = new Map(data.purposes.map((p) => [p.code.toUpperCase(), `${p.code} - ${p.name}`]));
    const activeVnDocCode = core?.activeVnDocCode || '85/2025/TT-BNNMT';

    const matchesVnGroupFilter = (sp: { vn_classification?: string; vn_priority?: boolean } | undefined) => {
      if (!vnFilter) return true;
      if (!sp) return false;
      if (vnFilter === 'Ưu tiên bảo vệ') return isSpeciesPriorityForDoc(sp, activeVnDocCode);
      return sp.vn_classification === vnFilter;
    };

    const filteredFacilities = data.facilities.filter((f) => {
      if (unitFilter && f.management_unit !== unitFilter) return false;
      if (provinceFilter && !(f.province === provinceFilter || f.address_full?.includes(provinceFilter))) {
        return false;
      }
      if (vnFilter || citesFilter) {
        const facSp = data.facilitySpecies.filter((fs) => fs.facility_id === f.id);
        const matchesLegal = facSp.some((fs) => {
          const sp = spMap.get(fs.species_id);
          if (!sp) return false;
          if (!matchesVnGroupFilter(sp)) return false;
          if (citesFilter && (sp.cites_appendix || 'Không') !== citesFilter) return false;
          return true;
        });
        if (!matchesLegal) return false;
      }
      return true;
    });

    const facIds = new Set(filteredFacilities.map((f) => f.id));
    const filteredFs = data.facilitySpecies.filter((fs) => {
      if (!facIds.has(fs.facility_id)) return false;
      const sp = spMap.get(fs.species_id);
      if (!matchesVnGroupFilter(sp)) return false;
      if (citesFilter && (sp?.cites_appendix || 'Không') !== citesFilter) return false;
      return true;
    });
    const filteredInv = data.inventories.filter((inv) => {
      if (!facIds.has(inv.facility_id)) return false;
      const sp = spMap.get(inv.species_id);
      if (!matchesVnGroupFilter(sp)) return false;
      if (citesFilter && (sp?.cites_appendix || 'Không') !== citesFilter) return false;
      return true;
    });

    const filteredTx = data.transactions.filter((tx) => {
      if (!facIds.has(tx.facility_id)) return false;
      const sp = spMap.get(tx.species_id);
      if (!matchesVnGroupFilter(sp)) return false;
      if (citesFilter && (sp?.cites_appendix || 'Không') !== citesFilter) return false;
      return true;
    });

    const filteredViolations = data.violations.filter((v) => facIds.has(v.facility_id));

    const activeCount = filteredFacilities.filter((f) =>
      ['Đang hoạt động', 'Hoạt động'].includes(f.activity_status)
    ).length;

    // Requirement #1: "Đã cấp mã / Tổng số" where Tổng số = facilities breeding CITES (I,II,III) or VN appendix (IB,IIB,Ưu tiên)
    const regulatedFacilities = filteredFacilities.filter((f) => {
      const fSpecies = filteredFs.filter((fs) => fs.facility_id === f.id);
      return fSpecies.some((fs) => {
        const sp = spMap.get(fs.species_id);
        if (!sp) return false;
        const inVN = ['IB', 'IIB', 'Ưu tiên bảo vệ'].includes(sp.vn_classification);
        const inCites = ['I', 'II', 'III'].includes(sp.cites_appendix);
        return inVN || inCites;
      });
    });
    const regulatedCodedCount = regulatedFacilities.filter(
      (f) => hasActiveFacilityCode(f) || hasActiveCitesCode(f)
    ).length;
    const regulatedTotalCount = regulatedFacilities.length;

    const inactiveOrRevoked = filteredFacilities.filter(
      (f) =>
        ['Ngừng hoạt động', 'Đã dừng hoạt động', 'Tạm ngừng hoạt động'].includes(f.activity_status) ||
        isCodeRevokedStatus(f.code_status) ||
        isCodeRevokedStatus(f.cites_code_status)
    ).length;

    const activeSpeciesIds = new Set(filteredInv.filter((i) => i.total > 0).map((i) => i.species_id));
    const totalIndividuals = filteredInv.reduce((acc, i) => acc + (i.total || 0), 0);

    // 1. Cơ cấu theo Phân loại Việt Nam
    const vnMap: Record<string, number> = {
      'Nhóm IB': 0,
      'Nhóm IIB': 0,
      'Thông thường': 0,
      'Ưu tiên bảo vệ': 0
    };
    for (const inv of filteredInv) {
      const sp = spMap.get(inv.species_id);
      const rawG = sp?.vn_classification || 'Thông thường';
      const label = rawG === 'IB' ? 'Nhóm IB' : rawG === 'IIB' ? 'Nhóm IIB' : rawG;
      vnMap[label] = (vnMap[label] || 0) + inv.total;
    }
    const vnChartRaw = Object.entries(vnMap)
      .filter(([, v]) => v > 0 || ['Nhóm IB', 'Nhóm IIB', 'Thông thường'].includes(nameOf(v)))
      .map(([name, value]) => ({ key: name, name, value }));

    // 2. Cơ cấu theo Phân loại CITES
    const citesMap: Record<string, number> = {
      'Phụ lục I': 0,
      'Phụ lục II': 0,
      'Phụ lục III': 0,
      'Không thuộc CITES': 0
    };
    for (const inv of filteredInv) {
      const sp = spMap.get(inv.species_id);
      const rawC = sp?.cites_appendix || 'Không';
      const label =
        rawC === 'I'
          ? 'Phụ lục I'
          : rawC === 'II'
            ? 'Phụ lục II'
            : rawC === 'III'
              ? 'Phụ lục III'
              : 'Không thuộc CITES';
      citesMap[label] = (citesMap[label] || 0) + inv.total;
    }
    const citesChartRaw = Object.entries(citesMap).map(([name, value]) => ({ key: name, name, value }));

    // 3. Thống kê theo Đơn vị quản lý (Cơ sở, Cá thể, + Số xã/phường quản lý)
    const unitBuckets: Record<
      string,
      { key: string; name: string; facilities: number; individuals: number; communesSet: Set<string> }
    > = {};
    for (const f of filteredFacilities) {
      const u = f.management_unit || 'Chưa phân công';
      unitBuckets[u] ||= {
        key: u,
        name: u.replace('Hạt Kiểm lâm ', 'HKL '),
        facilities: 0,
        individuals: 0,
        communesSet: new Set()
      };
      unitBuckets[u].facilities += 1;
      const communeName = f.commune?.trim() || f.address_full?.split(',').slice(-2, -1)[0]?.trim();
      if (communeName) unitBuckets[u].communesSet.add(communeName);
    }
    for (const inv of filteredInv) {
      const fac = filteredFacilities.find((x) => x.id === inv.facility_id);
      const u = fac?.management_unit || 'Chưa phân công';
      if (unitBuckets[u]) unitBuckets[u].individuals += inv.total;
    }
    const unitChartRaw = Object.values(unitBuckets).map((u) => ({
      key: u.key,
      name: u.name,
      facilities: u.facilities,
      individuals: u.individuals,
      communes: u.communesSet.size
    }));

    // 4. Thống kê theo Mục đích nuôi (đầy đủ tất cả mục đích nuôi trong dữ liệu lõi)
    const invByFs = new Map(filteredInv.map((i) => [i.facility_species_id, i.total || 0]));
    const purposeBuckets: Record<string, { key: string; name: string; individuals: number; records: number }> = {};
    for (const p of data.purposes) {
      const label = `${p.code} - ${p.name}`;
      purposeBuckets[label] = { key: label, name: label, individuals: 0, records: 0 };
    }
    for (const fs of filteredFs) {
      const code = (fs.purpose || 'O').trim().toUpperCase();
      const label = purposeNameMap.get(code) || fs.purpose || 'Khác';
      purposeBuckets[label] ||= { key: label, name: label, individuals: 0, records: 0 };
      purposeBuckets[label].records += 1;
      purposeBuckets[label].individuals += invByFs.get(fs.id) || 0;
    }
    const purposeChartRaw = Object.values(purposeBuckets);

    // 5. Biến động tăng / giảm theo tháng (format mm-yyyy)
    const monthMap: Record<string, { key: string; name: string; tang: number; giam: number }> = {};
    for (const tx of filteredTx) {
      const ym = (tx.tx_date || '').slice(0, 7) || '2026-01';
      const [y, m] = ym.split('-');
      const label = m && y ? `${m}-${y}` : ym;
      monthMap[ym] ||= { key: ym, name: label, tang: 0, giam: 0 };
      if (tx.quantity_change > 0) monthMap[ym].tang += tx.quantity_change;
      else monthMap[ym].giam += Math.abs(tx.quantity_change);
    }
    const txChartRaw = Object.values(monthMap).sort((a, b) => a.key.localeCompare(b.key));

    const units = [
      ...new Set([
        ...(core?.units.map((u) => u.name) || []),
        ...data.facilities.map((f) => f.management_unit).filter(Boolean)
      ])
    ];
    const provinces = [
      ...new Set([
        ...(core?.provinces || []),
        ...data.facilities
          .map((f) => f.province || f.address_full?.split(',').pop()?.trim() || '')
          .filter(Boolean)
      ])
    ];
    const vnGroupOptions = core?.vnGroups || ['IB', 'IIB', 'Thông thường', 'Ưu tiên bảo vệ'];
    const citesGroupOptions = core?.citesGroups || ['I', 'II', 'III', 'Không'];

    return {
      totalFacilities: filteredFacilities.length,
      activeCount,
      regulatedCodedCount,
      regulatedTotalCount,
      inactiveOrRevoked,
      speciesCount: activeSpeciesIds.size || data.species.length,
      totalIndividuals,
      violationsCount: filteredViolations.length,
      warningsCount: data.warnings.length,
      vnChartRaw,
      citesChartRaw,
      unitChartRaw,
      purposeChartRaw,
      txChartRaw,
      units,
      provinces,
      vnGroupOptions,
      citesGroupOptions,
      isEmpty: data.facilities.length === 0
    };
  }, [data, core, unitFilter, vnFilter, citesFilter, provinceFilter]);

  function nameOf(_v: number) {
    return '';
  }

  const openEditChart = (key: ChartKey) => {
    setEditingChartKey(key);
    setDraftTitle(chartConfigs[key].title);
    setDraftExcluded(new Set(chartConfigs[key].excludedItems));
  };

  const saveEditChart = () => {
    if (!editingChartKey) return;
    const next = {
      ...chartConfigs,
      [editingChartKey]: {
        title: draftTitle.trim() || DEFAULT_CHART_TITLES[editingChartKey],
        excludedItems: [...draftExcluded]
      }
    };
    setChartConfigs(next);
    localStorage.setItem('wf_dashboard_charts_cfg', JSON.stringify(next));
    setEditingChartKey(null);
  };

  if (!stats) {
    return <div className="p-6 text-sm text-slate-500">Đang tải dữ liệu tổng quan từ IndexedDB...</div>;
  }

  const filterVisible = <T extends { key: string }>(chartKey: ChartKey, rows: T[]): T[] => {
    const excluded = new Set(chartConfigs[chartKey].excludedItems);
    return rows.filter((r) => !excluded.has(r.key));
  };

  const vnChart = filterVisible('vn_legal', stats.vnChartRaw);
  const citesChart = filterVisible('cites_legal', stats.citesChartRaw);
  const unitChart = filterVisible('units', stats.unitChartRaw);
  const purposeChart = filterVisible('purposes', stats.purposeChartRaw);
  const txChart = filterVisible('monthly_tx', stats.txChartRaw);

  const getRowsForEditModal = (key: ChartKey): Array<{ key: string; name: string; summary: string }> => {
    switch (key) {
      case 'vn_legal':
        return stats.vnChartRaw.map((r) => ({ key: r.key, name: r.name, summary: `${r.value} cá thể` }));
      case 'cites_legal':
        return stats.citesChartRaw.map((r) => ({ key: r.key, name: r.name, summary: `${r.value} cá thể` }));
      case 'units':
        return stats.unitChartRaw.map((r) => ({
          key: r.key,
          name: r.name,
          summary: `${r.facilities} cơ sở · ${r.communes} xã/phường · ${r.individuals} cá thể`
        }));
      case 'purposes':
        return stats.purposeChartRaw.map((r) => ({
          key: r.key,
          name: r.name,
          summary: `${r.records} lượt nuôi · ${r.individuals} cá thể`
        }));
      case 'monthly_tx':
        return stats.txChartRaw.map((r) => ({
          key: r.key,
          name: `Tháng ${r.name}`,
          summary: `+${r.tang} tăng / -${r.giam} giảm`
        }));
    }
  };

  const ChartHeader = ({ chartKey }: { chartKey: ChartKey }) => (
    <div className="flex items-start justify-between gap-2 mb-3">
      <h3 className="font-semibold text-forest-900 text-sm leading-snug break-words">
        {chartConfigs[chartKey].title}
      </h3>
      <button
        onClick={() => openEditChart(chartKey)}
        className="shrink-0 h-7 px-2.5 rounded-lg border border-forest-200 bg-forest-50/70 hover:bg-forest-100 text-forest-800 text-[11px] font-medium inline-flex items-center gap-1"
      >
        <SlidersHorizontal className="w-3.5 h-3.5" /> Chỉnh sửa
      </button>
    </div>
  );

  return (
    <div className="space-y-4">
      {stats.isEmpty && (
        <div className="bg-white rounded-xl border-2 border-dashed border-forest-300 p-5 flex flex-col md:flex-row items-start md:items-center justify-between gap-4">
          <div className="space-y-1">
            <div className="inline-flex items-center gap-1.5 text-xs font-semibold uppercase tracking-wide text-forest-700 bg-forest-100 px-2.5 py-1 rounded-full">
              <Database className="w-3.5 h-3.5" /> Khởi tạo Offline-first hoàn tất
            </div>
            <h2 className="text-lg font-semibold text-forest-900">
              Hệ thống đã tự động nạp cấu hình Field Registry & 951 loài danh mục pháp lý
            </h2>
            <p className="text-sm text-slate-600">
              Bạn có thể thêm cơ sở mới, nhập Excel 3 tầng hoặc nạp bộ dữ liệu mẫu kiểm thử để trải nghiệm ngay.
            </p>
          </div>
          <div className="flex flex-wrap gap-2 shrink-0">
            <button
              onClick={onLoadSample}
              disabled={loadingSample}
              className="h-10 px-4 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-sm font-medium flex items-center gap-2 shadow-sm disabled:opacity-50"
            >
              <Database className="w-4 h-4" />
              {loadingSample ? 'Đang nạp...' : 'Nạp dữ liệu mẫu kiểm thử'}
            </button>
            <button
              onClick={() => onNavigate('excel')}
              className="h-10 px-4 rounded-lg border border-forest-300 bg-white hover:bg-forest-50 text-forest-800 text-sm font-medium"
            >
              Nhập Excel 3 tầng
            </button>
          </div>
        </div>
      )}

      {/* Filter Bar */}
      <div className="bg-white rounded-xl border border-forest-200 p-3.5 flex flex-wrap items-center gap-3">
        <div className="flex items-center gap-1.5 text-sm font-semibold text-forest-900">
          <Filter className="w-4 h-4 text-forest-600" /> Bộ lọc tổng quan:
        </div>
        <select value={provinceFilter} onChange={(e) => setProvinceFilter(e.target.value)} className="h-9 rounded-lg border border-slate-300 text-sm px-2.5 bg-white">
          <option value="">Tất cả Tỉnh/Thành phố</option>
          {stats.provinces.map((p) => <option key={p} value={p}>{p}</option>)}
        </select>
        <select value={unitFilter} onChange={(e) => setUnitFilter(e.target.value)} className="h-9 rounded-lg border border-slate-300 text-sm px-2.5 bg-white">
          <option value="">Tất cả Đơn vị quản lý</option>
          {stats.units.map((u) => <option key={u} value={u}>{u}</option>)}
        </select>
        <select value={vnFilter} onChange={(e) => setVnFilter(e.target.value)} className="h-9 rounded-lg border border-slate-300 text-sm px-2.5 bg-white">
          <option value="">Phân loại Việt Nam: Tất cả</option>
          {stats.vnGroupOptions.map((g) => (
            <option key={g} value={g}>
              {g === 'IB' || g === 'IIB' ? `Nhóm ${g}` : g}
            </option>
          ))}
        </select>
        <select value={citesFilter} onChange={(e) => setCitesFilter(e.target.value)} className="h-9 rounded-lg border border-slate-300 text-sm px-2.5 bg-white">
          <option value="">Phân loại CITES: Tất cả</option>
          {stats.citesGroupOptions.map((c) => (
            <option key={c} value={c}>
              {c === 'Không' ? 'Không thuộc CITES' : `Phụ lục ${c}`}
            </option>
          ))}
        </select>
        {(unitFilter || vnFilter || citesFilter || provinceFilter) && (
          <button
            onClick={() => {
              setUnitFilter('');
              setVnFilter('');
              setCitesFilter('');
              setProvinceFilter('');
            }}
            className="text-xs font-medium text-forest-700 hover:underline ml-auto"
          >
            Xóa bộ lọc
          </button>
        )}
      </div>

      {/* KPI Cards */}
      <div className="grid grid-cols-2 lg:grid-cols-3 xl:grid-cols-6 gap-3">
        <button
          onClick={() => onNavigate('facilities', { status: 'Đang hoạt động' })}
          className="bg-white rounded-xl border border-forest-200 p-4 text-left hover:border-forest-400 hover:shadow-sm transition group"
        >
          <div className="flex items-center justify-between text-slate-500 text-xs font-medium gap-1">
            <span className="leading-snug">Cơ sở hoạt động</span>
            <Building2 className="w-4 h-4 text-forest-600 shrink-0" />
          </div>
          <div className="mt-2 text-2xl font-bold text-forest-900">{stats.activeCount}</div>
          <div className="mt-1 text-xs text-slate-500 flex items-center gap-1">
            Tổng {stats.totalFacilities} cơ sở <ArrowUpRight className="w-3 h-3 opacity-0 group-hover:opacity-100" />
          </div>
        </button>

        {/* Requirement #1: Đã cấp mã / Tổng số (cơ sở nuôi loài thuộc Phụ lục CITES hoặc Phụ lục VN) */}
        <button
          onClick={() => onNavigate('facilities', { code: 'coded' })}
          className="bg-white rounded-xl border border-forest-200 p-4 text-left hover:border-forest-400 hover:shadow-sm transition group"
          title="Tổng số là tổng các cơ sở có nuôi loài thuộc Phụ lục CITES hoặc Phụ lục Việt Nam (IB, IIB, Ưu tiên bảo vệ)"
        >
          <div className="flex items-center justify-between text-slate-500 text-xs font-medium gap-1">
            <span className="leading-snug">Đã cấp mã / Tổng số</span>
            <CheckCircle2 className="w-4 h-4 text-forest-600 shrink-0" />
          </div>
          <div className="mt-2 text-2xl font-bold text-forest-900">
            {stats.regulatedCodedCount}{' '}
            <span className="text-base font-semibold text-slate-500">/ {stats.regulatedTotalCount}</span>
          </div>
          <div className="mt-1 text-[11px] text-slate-500 leading-tight">
            Thuộc PL CITES/VN · Ngừng: {stats.inactiveOrRevoked}
          </div>
        </button>

        <button
          onClick={() => onNavigate('species')}
          className="bg-white rounded-xl border border-forest-200 p-4 text-left hover:border-forest-400 hover:shadow-sm transition group"
        >
          <div className="flex items-center justify-between text-slate-500 text-xs font-medium gap-1">
            <span className="leading-snug">Số loài đang nuôi</span>
            <PawPrint className="w-4 h-4 text-forest-600 shrink-0" />
          </div>
          <div className="mt-2 text-2xl font-bold text-forest-900">{stats.speciesCount}</div>
          <div className="mt-1 text-xs text-slate-500">Đối chiếu TT 85/2025</div>
        </button>

        <button
          onClick={() => onNavigate('inventory')}
          className="bg-white rounded-xl border border-forest-200 p-4 text-left hover:border-forest-400 hover:shadow-sm transition group"
        >
          <div className="flex items-center justify-between text-slate-500 text-xs font-medium gap-1">
            <span className="leading-snug">Tổng số cá thể</span>
            <Layers className="w-4 h-4 text-forest-600 shrink-0" />
          </div>
          <div className="mt-2 text-2xl font-bold text-forest-800">{stats.totalIndividuals.toLocaleString('vi-VN')}</div>
          <div className="mt-1 text-xs text-slate-500">Tự cộng từ 5 nhóm đàn</div>
        </button>

        <button
          onClick={() => onNavigate('facilities', { violation: 'co' })}
          className="bg-white rounded-xl border border-forest-200 p-4 text-left hover:border-forest-400 hover:shadow-sm transition group"
        >
          <div className="flex items-center justify-between text-slate-500 text-xs font-medium gap-1">
            <span className="leading-snug">Quyết định vi phạm</span>
            <Scale className="w-4 h-4 text-red-600 shrink-0" />
          </div>
          <div className="mt-2 text-2xl font-bold text-red-700">{stats.violationsCount}</div>
          <div className="mt-1 text-xs text-slate-500">Xem cơ sở bị xử phạt</div>
        </button>

        <button
          onClick={() => onNavigate('audit')}
          className="bg-white rounded-xl border border-forest-200 p-4 text-left hover:border-forest-400 hover:shadow-sm transition group"
        >
          <div className="flex items-center justify-between text-slate-500 text-xs font-medium gap-1">
            <span className="leading-snug">Cảnh báo dữ liệu</span>
            <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0" />
          </div>
          <div className="mt-2 text-2xl font-bold text-amber-700">{stats.warningsCount}</div>
          <div className="mt-1 text-xs text-slate-500">Mở phân hệ rà soát</div>
        </button>
      </div>

      {/* Row 1: Two Separate Legal Classification Charts (VN & CITES) with non-clipped legends */}
      <div className="grid lg:grid-cols-2 gap-4">
        <div className="bg-white rounded-xl border border-forest-200 p-4">
          <ChartHeader chartKey="vn_legal" />
          <div className="h-72">
            <ResponsiveContainer width="100%" height="100%">
              <PieChart margin={{ top: 8, right: 12, bottom: 8, left: 12 }}>
                <Pie
                  data={vnChart}
                  dataKey="value"
                  nameKey="name"
                  cx="50%"
                  cy="46%"
                  innerRadius={45}
                  outerRadius={82}
                  paddingAngle={2}
                >
                  {vnChart.map((entry, index) => (
                    <Cell key={index} fill={getVnSliceColor(entry.name, index)} />
                  ))}
                </Pie>
                <Tooltip formatter={(val: any) => [`${val} cá thể`, 'Số lượng']} />
                <Legend
                  verticalAlign="bottom"
                  wrapperStyle={{ fontSize: '12px', paddingTop: '8px', lineHeight: '18px' }}
                  formatter={(value: string, entry: any) => `${value} (${entry?.payload?.value ?? 0})`}
                />
              </PieChart>
            </ResponsiveContainer>
          </div>
        </div>

        <div className="bg-white rounded-xl border border-forest-200 p-4">
          <ChartHeader chartKey="cites_legal" />
          <div className="h-72">
            <ResponsiveContainer width="100%" height="100%">
              <PieChart margin={{ top: 8, right: 12, bottom: 8, left: 12 }}>
                <Pie
                  data={citesChart}
                  dataKey="value"
                  nameKey="name"
                  cx="50%"
                  cy="46%"
                  innerRadius={45}
                  outerRadius={82}
                  paddingAngle={2}
                >
                  {citesChart.map((_, index) => (
                    <Cell key={index} fill={PIE_COLORS[(index + 1) % PIE_COLORS.length]} />
                  ))}
                </Pie>
                <Tooltip formatter={(val: any) => [`${val} cá thể`, 'Số lượng']} />
                <Legend
                  verticalAlign="bottom"
                  wrapperStyle={{ fontSize: '12px', paddingTop: '8px', lineHeight: '18px' }}
                  formatter={(value: string, entry: any) => `${value} (${entry?.payload?.value ?? 0})`}
                />
              </PieChart>
            </ResponsiveContainer>
          </div>
        </div>
      </div>

      {/* Row 2: Management Units (+ Số xã/phường quản lý) & Breeding Purposes (NEW) */}
      <div className="grid lg:grid-cols-2 gap-4">
        <div className="bg-white rounded-xl border border-forest-200 p-4">
          <ChartHeader chartKey="units" />
          <div className="h-72">
            <ResponsiveContainer width="100%" height="100%">
              <BarChart data={unitChart} margin={{ top: 8, right: 12, left: 0, bottom: 20 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="#e1f1e4" />
                <XAxis dataKey="name" tick={{ fontSize: 11 }} interval={0} angle={-12} textAnchor="end" height={45} />
                <YAxis tick={{ fontSize: 11 }} />
                <Tooltip />
                <Legend wrapperStyle={{ fontSize: '12px' }} />
                <Bar dataKey="facilities" name="Số cơ sở" fill="#2f7a47" radius={[4, 4, 0, 0]} />
                <Bar dataKey="communes" name="Số xã/phường QL" fill="#0284c7" radius={[4, 4, 0, 0]} />
                <Bar dataKey="individuals" name="Số cá thể" fill="#97cda5" radius={[4, 4, 0, 0]} />
              </BarChart>
            </ResponsiveContainer>
          </div>
        </div>

        <div className="bg-white rounded-xl border border-forest-200 p-4">
          <ChartHeader chartKey="purposes" />
          <div className="h-72">
            <ResponsiveContainer width="100%" height="100%">
              <BarChart data={purposeChart} margin={{ top: 8, right: 12, left: 0, bottom: 24 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="#e1f1e4" />
                <XAxis dataKey="name" tick={{ fontSize: 11 }} interval={0} angle={-12} textAnchor="end" height={50} />
                <YAxis tick={{ fontSize: 11 }} />
                <Tooltip />
                <Legend wrapperStyle={{ fontSize: '12px' }} />
                <Bar dataKey="individuals" name="Số cá thể" fill="#3f9459" radius={[4, 4, 0, 0]} />
                <Bar dataKey="records" name="Số lượt đăng ký nuôi" fill="#d97706" radius={[4, 4, 0, 0]} />
              </BarChart>
            </ResponsiveContainer>
          </div>
        </div>
      </div>

      {/* Row 3: Monthly Increase / Decrease */}
      <div className="bg-white rounded-xl border border-forest-200 p-4">
        <ChartHeader chartKey="monthly_tx" />
        <div className="h-64">
          <ResponsiveContainer width="100%" height="100%">
            <BarChart data={txChart} margin={{ top: 8, right: 12, left: 0, bottom: 8 }}>
              <CartesianGrid strokeDasharray="3 3" stroke="#e1f1e4" />
              <XAxis dataKey="name" tick={{ fontSize: 11 }} />
              <YAxis tick={{ fontSize: 11 }} />
              <Tooltip />
              <Legend wrapperStyle={{ fontSize: '12px' }} />
              <Bar dataKey="tang" name="Tăng đàn (Nhập/Sinh)" fill="#3f9459" radius={[4, 4, 0, 0]} />
              <Bar dataKey="giam" name="Giảm đàn (Xuất/Chết)" fill="#dc2626" radius={[4, 4, 0, 0]} />
            </BarChart>
          </ResponsiveContainer>
        </div>
      </div>

      {/* Per-Chart Edit Modal (Rename chart + Data Summary Table with checkboxes) */}
      {editingChartKey && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center overflow-y-auto">
          <div className="w-full max-w-lg bg-white rounded-xl shadow-2xl border border-forest-200 overflow-hidden">
            <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
              <h3 className="font-semibold text-forest-900 text-sm">Chỉnh sửa biểu đồ & chọn dữ liệu tổng hợp</h3>
              <button onClick={() => setEditingChartKey(null)}><X className="w-5 h-5 text-slate-500" /></button>
            </div>
            <div className="p-4 space-y-4 text-sm max-h-[75vh] overflow-y-auto">
              <div>
                <label className="block font-medium text-slate-700 mb-1">Tên hiển thị của biểu đồ</label>
                <input
                  value={draftTitle}
                  onChange={(e) => setDraftTitle(e.target.value)}
                  className="w-full h-10 rounded-lg border border-slate-300 px-3"
                />
              </div>

              <div>
                <div className="flex items-center justify-between mb-2">
                  <span className="font-medium text-slate-700">Bảng tổng hợp dữ liệu (tích chọn mục muốn hiển thị)</span>
                  <button
                    type="button"
                    onClick={() => setDraftExcluded(new Set())}
                    className="text-xs text-forest-700 hover:underline font-medium"
                  >
                    Chọn tất cả
                  </button>
                </div>
                <div className="border border-forest-200 rounded-lg overflow-hidden">
                  <table className="min-w-full text-xs">
                    <thead>
                      <tr className="bg-forest-50 border-b border-forest-200 text-forest-900">
                        <th className="px-3 py-2 w-12">Hiển thị</th>
                        <th className="px-3 py-2">Nhóm / Loại dữ liệu</th>
                        <th className="px-3 py-2">Số liệu tổng hợp</th>
                      </tr>
                    </thead>
                    <tbody>
                      {getRowsForEditModal(editingChartKey).map((row) => {
                        const checked = !draftExcluded.has(row.key);
                        return (
                          <tr key={row.key} className="border-b border-forest-100 hover:bg-forest-50/40">
                            <td className="px-3 py-2 text-center">
                              <input
                                type="checkbox"
                                checked={checked}
                                onChange={() => {
                                  const next = new Set(draftExcluded);
                                  if (checked) next.add(row.key);
                                  else next.delete(row.key);
                                  setDraftExcluded(next);
                                }}
                                className="accent-[#2f7a47] w-4 h-4"
                              />
                            </td>
                            <td className="px-3 py-2 font-medium text-forest-900">{row.name}</td>
                            <td className="px-3 py-2 text-right text-slate-600">{row.summary}</td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
            <div className="p-3 bg-forest-50 border-t border-forest-200 flex justify-end gap-2">
              <button onClick={() => setEditingChartKey(null)} className="h-9 px-4 rounded-lg border border-slate-300 bg-white text-sm">Hủy</button>
              <button onClick={saveEditChart} className="h-9 px-4 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-sm font-medium">
                Áp dụng thay đổi
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
