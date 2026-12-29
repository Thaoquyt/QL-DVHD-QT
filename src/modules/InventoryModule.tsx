import React, { useMemo, useState } from 'react';
import { useConfirm } from '../components/ConfirmProvider';
import { ConfirmSkipModal, type ConfirmSkipState } from '../components/ConfirmSkipModal';
import { useLiveQuery } from 'dexie-react-hooks';
import * as XLSX from 'xlsx';
import {
  Plus,
  ArrowDownLeft,
  ArrowUpRight,
  RefreshCw,
  X,
  Search,
  Download,
  CheckCircle2,
  XCircle,
  Pencil,
  Trash2,
  ChevronLeft,
  ChevronRight,
  List,
  CalendarRange,
  BookOpen,
  BarChart3,
  Eye,
  Upload,
  ExternalLink,
  FileText,
  Image as ImageIcon
} from 'lucide-react';
import {
  ResponsiveContainer,
  BarChart,
  Bar,
  XAxis,
  YAxis,
  Tooltip,
  CartesianGrid,
  Legend,
  Cell
} from 'recharts';
import {
  db,
  createBaseMeta,
  computeInventoryTotal,
  logAudit,
  type InventoryGroupKey,
  type TransactionRecord,
  type TransactionGroupDeltas,
  type DocAttachmentRef,
  type Facility
} from '../db/database';
import { runDataAudit } from '../db/seed';
import { buildFolderMetaForAttachment, createUltraLightThumbnail } from '../engines/driveSyncEngine';
import {
  cleanupAttachmentStorageEverywhere,
  queueBinaryAttachment,
  resolveAttachmentForViewing
} from '../engines/localMirrorEngine';
import { getSessionDriveToken } from '../utils/offlineGuard';
// excelStyleHelper is loaded via dynamic import() on export click (P2-1)
import { formatDateVN, formatDateForFilename } from '../utils/formatters';
import { DateInputVN } from '../components/DateInputVN';
import { AutocompleteInput } from '../components/AutocompleteInput';

const GROUP_KEYS: InventoryGroupKey[] = ['bm_duc', 'bm_cai', 'k_duc', 'k_cai', 'k_cxd'];

const GROUP_LABELS: Record<InventoryGroupKey, string> = {
  bm_duc: 'BM Đực',
  bm_cai: 'BM Cái',
  k_duc: 'Khác Đực',
  k_cai: 'Khác Cái',
  k_cxd: 'Chưa XĐ'
};

const TX_TYPES = ['Mua bán', 'Vận chuyển nội bộ', 'Giao cứu hộ', 'Sinh sản', 'Chết'] as const;
const GROUP_COLORS = ['#2f7a47', '#3f9459', '#62b078', '#97cda5', '#d97706'];

const emptyDeltas = (): TransactionGroupDeltas => ({ bm_duc: 0, bm_cai: 0, k_duc: 0, k_cai: 0, k_cxd: 0 });

function getTxDeltas(tx: TransactionRecord): TransactionGroupDeltas {
  if (tx.group_deltas) return tx.group_deltas;
  const d = emptyDeltas();
  d[tx.group_key] = Math.abs(tx.quantity_change || 0);
  return d;
}

function sumDeltas(d: TransactionGroupDeltas): number {
  return (d.bm_duc || 0) + (d.bm_cai || 0) + (d.k_duc || 0) + (d.k_cai || 0) + (d.k_cxd || 0);
}

interface FacilityAutocompleteProps {
  label: string;
  facilities: Facility[];
  selectedId: string;
  onSelect: (id: string) => void;
  placeholder: string;
}

const FacilityAutocomplete: React.FC<FacilityAutocompleteProps> = ({
  label,
  facilities,
  selectedId,
  onSelect,
  placeholder
}) => {
  const selectedFac = facilities.find((f) => f.id === selectedId);
  const [text, setText] = useState(selectedFac ? selectedFac.facility_name : '');

  React.useEffect(() => {
    const f = facilities.find((x) => x.id === selectedId);
    setText(f ? f.facility_name : '');
  }, [selectedId, facilities]);

  const options = useMemo(
    () =>
      facilities.map((f) => ({
        value: f.facility_name,
        label: f.facility_name,
        sublabel: `${f.facility_code || 'Chưa có mã'} · ${f.owner_name || '—'}`
      })),
    [facilities]
  );

  return (
    <div className="relative">
      <label className="block font-medium text-slate-700 mb-1 text-xs">{label}</label>
      <AutocompleteInput
        value={text}
        onChange={(val) => {
          setText(val);
          if (!val.trim()) onSelect('');
        }}
        options={options}
        placeholder={placeholder}
        clearable
        onSelectOption={(opt) => {
          const found = facilities.find((f) => f.facility_name === opt.value);
          if (found) onSelect(found.id);
        }}
      />
    </div>
  );
};

interface SpeciesOptionItem {
  id: string;
  vietnamese_name: string;
  scientific_name?: string;
  stockTotal?: number;
}

interface SpeciesAutocompleteProps {
  speciesList: SpeciesOptionItem[];
  selectedId: string;
  onSelect: (id: string) => void;
  placeholder: string;
}

const SpeciesAutocomplete: React.FC<SpeciesAutocompleteProps> = ({
  speciesList,
  selectedId,
  onSelect,
  placeholder
}) => {
  const selectedSp = speciesList.find((s) => s.id === selectedId);
  const [text, setText] = useState(selectedSp ? selectedSp.vietnamese_name : '');

  React.useEffect(() => {
    const sp = speciesList.find((x) => x.id === selectedId);
    setText(sp ? sp.vietnamese_name : '');
  }, [selectedId, speciesList]);

  const options = useMemo(
    () =>
      speciesList.map((s) => ({
        value: s.id,
        label: s.vietnamese_name,
        sublabel: [
          s.scientific_name || '',
          s.stockTotal !== undefined ? `Tồn hiện có: ${s.stockTotal}` : ''
        ]
          .filter(Boolean)
          .join(' · ')
      })),
    [speciesList]
  );

  return (
    <div className="flex-1 min-w-[220px]">
      <AutocompleteInput
        value={text}
        onChange={(val) => {
          setText(val);
          if (!val.trim()) onSelect('');
        }}
        options={options}
        placeholder={placeholder}
        clearable
        className="w-full h-8 rounded-lg border border-slate-300 px-2.5 text-xs bg-white font-medium"
        onSelectOption={(opt) => {
          const found = speciesList.find((s) => s.id === opt.value);
          if (found) {
            setText(found.vietnamese_name);
            onSelect(found.id);
          }
        }}
      />
    </div>
  );
};

interface TxSpeciesLine {
  rowId: string;
  existingTxId?: string;
  species_id: string;
  deltas: TransactionGroupDeltas;
}

interface Props {
  showToast: (msg: string) => void;
}

export const InventoryModule: React.FC<Props> = ({ showToast }) => {
  const confirm = useConfirm();
  const [confirmSkipState, setConfirmSkipState] = useState<ConfirmSkipState | null>(null);
  const [subTab, setSubTab] = useState<'list' | 'period' | 'ledger' | 'charts'>('list');
  const [facFilter, setFacFilter] = useState('');
  const [spFilter, setSpFilter] = useState('');
  const [typeFilter, setTypeFilter] = useState('');
  const [groupFilter, setGroupFilter] = useState<string>('');
  const [statusFilter, setStatusFilter] = useState<string>('');
  const [searchQuery, setSearchQuery] = useState('');

  // Pagination
  const [page, setPage] = useState(1);
  const [pageSize, setPageSize] = useState(10);

  // Period range for [Thống kê kỳ]
  const [periodStart, setPeriodStart] = useState('2026-01-01');
  const [periodEnd, setPeriodEnd] = useState('2026-12-31');

  // Unified Transaction Modal (Gộp làm 1, hỗ trợ 1 giao dịch nhiều loài!)
  const [openTxModal, setOpenTxModal] = useState(false);
  const [editingTx, setEditingTx] = useState<TransactionRecord | null>(null);
  const [editingSiblings, setEditingSiblings] = useState<TransactionRecord[]>([]);
  const [txDate, setTxDate] = useState(() => new Date().toISOString().slice(0, 10));
  const [txType, setTxType] = useState<string>('Mua bán');
  const [incFacId, setIncFacId] = useState('');
  const [decFacId, setDecFacId] = useState('');
  const [speciesLines, setSpeciesLines] = useState<TxSpeciesLine[]>([]);
  const [txDocRef, setTxDocRef] = useState('');
  const [txAttachment, setTxAttachment] = useState<DocAttachmentRef | undefined>(undefined);
  const [txNote, setTxNote] = useState('');

  // Document Preview Modal
  const [docViewer, setDocViewer] = useState<{ title: string; doc: DocAttachmentRef } | null>(null);
  const [docViewerResolved, setDocViewerResolved] = useState<{
    url: string | null;
    pageUrls?: string[];
    totalPages?: number;
    source: string;
    mime: string;
  } | null>(null);

  React.useEffect(() => {
    if (!docViewer) {
      setDocViewerResolved(null);
      return;
    }
    let cancelled = false;
    (async () => {
      const res = await resolveAttachmentForViewing({
        drive_file_id: docViewer.doc.drive_file_id,
        local_rel_path: docViewer.doc.local_rel_path,
        preview_data_url: docViewer.doc.preview_data_url,
        thumbnail_data_url: docViewer.doc.thumbnail_data_url,
        file_name: docViewer.doc.file_name,
        mime_type: docViewer.doc.mime_type,
        accessToken: getSessionDriveToken()
      });
      if (!cancelled) {
        setDocViewerResolved({
          url: res.objectUrl,
          pageUrls: res.pageUrls,
          totalPages: res.totalPages,
          source: res.source,
          mime: res.mimeType
        });
      } else {
        if (res.objectUrl && res.objectUrl.startsWith('blob:')) URL.revokeObjectURL(res.objectUrl);
        if (Array.isArray(res.pageUrls)) {
          for (const p of res.pageUrls) {
            if (p && p.startsWith('blob:') && p !== res.objectUrl) URL.revokeObjectURL(p);
          }
        }
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [docViewer]);

  // P2-2: Thu hồi ObjectURL khi đóng/đổi chứng từ hoặc unmount
  React.useEffect(() => {
    const url = docViewerResolved?.url;
    const pages = docViewerResolved?.pageUrls;
    return () => {
      if (url && url.startsWith('blob:')) {
        try {
          URL.revokeObjectURL(url);
        } catch {
          // ignore
        }
      }
      if (Array.isArray(pages)) {
        for (const pUrl of pages) {
          if (pUrl && pUrl.startsWith('blob:') && pUrl !== url) {
            try {
              URL.revokeObjectURL(pUrl);
            } catch {
              // ignore
            }
          }
        }
      }
    };
  }, [docViewerResolved?.url, docViewerResolved?.pageUrls]);

  // Linked-Document Audit Modal (Rà soát giấy tờ trùng nhau -> đề xuất biến động liên kết)
  const [linkAuditModal, setLinkAuditModal] = useState<
    Array<{
      id: string;
      tx: TransactionRecord;
      docNumber: string;
      direction: 'add_inc' | 'add_dec';
      matchedFacilityId: string;
      matchedSource: string;
      description: string;
    }> | null
  >(null);

  const data = useLiveQuery(async () => {
    const [facilities, species, facilitySpecies, inventories, transactions, documents] = await Promise.all([
      db.facilities.filter((f) => !f.is_deleted).toArray(),
      db.species.filter((s) => !s.is_deleted).toArray(),
      db.facility_species.filter((fs) => !fs.is_deleted).toArray(),
      db.inventory.filter((i) => !i.is_deleted).toArray(),
      db.transactions.filter((t) => !t.is_deleted).toArray(),
      db.documents.filter((d) => !d.is_deleted && d.doc_type !== 'photo').toArray()
    ]);
    return { facilities, species, facilitySpecies, inventories, transactions, documents };
  }, []);

  const facMap = useMemo(() => new Map((data?.facilities || []).map((f) => [f.id, f.facility_name])), [data]);
  const spMap = useMemo(() => new Map((data?.species || []).map((s) => [s.id, s])), [data]);
  const txCodeCountMap = useMemo(() => {
    const m = new Map<string, number>();
    for (const t of data?.transactions || []) {
      m.set(t.tx_code, (m.get(t.tx_code) || 0) + 1);
    }
    return m;
  }, [data?.transactions]);

  const searchSuggestions = useMemo(() => {
    if (!data || !searchQuery.trim()) return [];
    const q = searchQuery.toLowerCase();
    const out: Array<{ label: string; value: string }> = [];
    const seen = new Set<string>();
    for (const tx of data.transactions) {
      const candidates = [
        { label: 'Mã GD', value: tx.tx_code },
        { label: 'Cơ sở tăng', value: tx.increase_facility_id ? facMap.get(tx.increase_facility_id) || '' : '' },
        { label: 'Cơ sở giảm', value: tx.decrease_facility_id ? facMap.get(tx.decrease_facility_id) || '' : '' },
        { label: 'Cơ sở', value: facMap.get(tx.facility_id) || '' },
        { label: 'Loài', value: spMap.get(tx.species_id)?.vietnamese_name || '' },
        { label: 'Chứng từ', value: tx.document_ref || '' },
        { label: 'Loại', value: tx.tx_type }
      ];
      for (const c of candidates) {
        if (c.value && c.value.toLowerCase().includes(q) && !seen.has(`${c.label}:${c.value}`)) {
          seen.add(`${c.label}:${c.value}`);
          out.push(c);
          if (out.length >= 8) return out;
        }
      }
    }
    return out;
  }, [data, searchQuery, facMap, spMap]);

  const filteredTx = useMemo(() => {
    if (!data) return [];
    const q = searchQuery.trim().toLowerCase();
    return [...data.transactions]
      .filter((t) => {
        const st = t.status || 'confirmed';
        if (
          facFilter &&
          t.facility_id !== facFilter &&
          t.increase_facility_id !== facFilter &&
          t.decrease_facility_id !== facFilter
        )
          return false;
        if (spFilter && t.species_id !== spFilter) return false;
        if (typeFilter && t.tx_type !== typeFilter) return false;
        if (groupFilter) {
          const d = getTxDeltas(t);
          if (!d[groupFilter as InventoryGroupKey]) return false;
        }
        if (statusFilter && st !== statusFilter) return false;
        if (q) {
          const hay = [
            t.tx_code,
            facMap.get(t.facility_id) || '',
            t.increase_facility_id ? facMap.get(t.increase_facility_id) || '' : '',
            t.decrease_facility_id ? facMap.get(t.decrease_facility_id) || '' : '',
            spMap.get(t.species_id)?.vietnamese_name || '',
            t.tx_type,
            t.document_ref,
            t.note
          ]
            .join(' ')
            .toLowerCase();
          if (!hay.includes(q)) return false;
        }
        return true;
      })
      .sort((a, b) => (b.tx_date || '').localeCompare(a.tx_date || ''));
  }, [data, facFilter, spFilter, typeFilter, groupFilter, statusFilter, searchQuery, facMap, spMap]);

  const totalPages = Math.max(1, Math.ceil(filteredTx.length / pageSize));
  const safePage = Math.min(page, totalPages);
  const pagedTx = filteredTx.slice((safePage - 1) * pageSize, safePage * pageSize);

  // [Thống kê kỳ]
  const periodStats = useMemo(() => {
    if (!data) return [];
    return data.inventories
      .filter((inv) => {
        if (facFilter && inv.facility_id !== facFilter) return false;
        if (spFilter && inv.species_id !== spFilter) return false;
        return true;
      })
      .map((inv) => {
        const currentTotal = computeInventoryTotal(inv);
        const confirmedTxs = data.transactions.filter(
          (t) =>
            (t.status || 'confirmed') === 'confirmed' &&
            t.species_id === inv.species_id &&
            (t.facility_id === inv.facility_id ||
              t.increase_facility_id === inv.facility_id ||
              t.decrease_facility_id === inv.facility_id)
        );
        const signedForFac = (t: TransactionRecord) => {
          const mag = sumDeltas(getTxDeltas(t));
          if (t.increase_facility_id === inv.facility_id) return mag;
          if (t.decrease_facility_id === inv.facility_id) return -mag;
          return t.quantity_change;
        };
        const afterEndDelta = confirmedTxs
          .filter((t) => periodEnd && t.tx_date > periodEnd)
          .reduce((s, t) => s + signedForFac(t), 0);
        const ending = Math.max(0, currentTotal - afterEndDelta);

        const inRange = confirmedTxs.filter(
          (t) => (!periodStart || t.tx_date >= periodStart) && (!periodEnd || t.tx_date <= periodEnd)
        );
        let increase = 0;
        let decrease = 0;
        for (const t of inRange) {
          const v = signedForFac(t);
          if (v > 0) increase += v;
          else decrease += Math.abs(v);
        }
        const opening = Math.max(0, ending - increase + decrease);
        const sp = spMap.get(inv.species_id);
        return {
          inv,
          facilityName: facMap.get(inv.facility_id) || '—',
          speciesName: sp?.vietnamese_name || '—',
          scientificName: sp?.scientific_name || '',
          opening,
          increase,
          decrease,
          ending
        };
      });
  }, [data, facFilter, spFilter, periodStart, periodEnd, facMap, spMap]);

  // [Sổ biến động]
  const ledgerRows = useMemo(() => {
    if (!data) return [];
    const list = data.transactions
      .filter((t) => {
        if ((t.status || 'confirmed') !== 'confirmed') return false;
        if (
          facFilter &&
          t.facility_id !== facFilter &&
          t.increase_facility_id !== facFilter &&
          t.decrease_facility_id !== facFilter
        )
          return false;
        if (spFilter && t.species_id !== spFilter) return false;
        return true;
      })
      .sort((a, b) => (a.tx_date || '').localeCompare(b.tx_date || ''));

    return list.map((t) => {
      const d = getTxDeltas(t);
      const incName = t.increase_facility_id
        ? facMap.get(t.increase_facility_id) || '—'
        : t.quantity_change > 0
          ? facMap.get(t.facility_id) || '—'
          : '—';
      const decName = t.decrease_facility_id
        ? facMap.get(t.decrease_facility_id) || '—'
        : t.quantity_change < 0
          ? facMap.get(t.facility_id) || '—'
          : '—';
      return {
        ...t,
        deltas: d,
        totalMag: sumDeltas(d),
        incName,
        decName,
        speciesName: spMap.get(t.species_id)?.vietnamese_name || '—'
      };
    });
  }, [data, facFilter, spFilter, facMap, spMap]);

  // [Biểu đồ]
  const { txTypeChart, groupStructureChart } = useMemo(() => {
    const byType: Record<string, { name: string; tang: number; giam: number }> = {};
    for (const tx of (data?.transactions || []).filter((t) => (t.status || 'confirmed') === 'confirmed')) {
      if (
        facFilter &&
        tx.facility_id !== facFilter &&
        tx.increase_facility_id !== facFilter &&
        tx.decrease_facility_id !== facFilter
      )
        continue;
      if (spFilter && tx.species_id !== spFilter) continue;
      byType[tx.tx_type] ||= { name: tx.tx_type, tang: 0, giam: 0 };
      const mag = sumDeltas(getTxDeltas(tx));
      if (tx.increase_facility_id || tx.quantity_change > 0) byType[tx.tx_type].tang += mag;
      if (tx.decrease_facility_id || tx.quantity_change < 0) byType[tx.tx_type].giam += mag;
    }

    const sums: Record<InventoryGroupKey, number> = { bm_duc: 0, bm_cai: 0, k_duc: 0, k_cai: 0, k_cxd: 0 };
    for (const inv of data?.inventories || []) {
      if (facFilter && inv.facility_id !== facFilter) continue;
      if (spFilter && inv.species_id !== spFilter) continue;
      sums.bm_duc += inv.bm_duc || 0;
      sums.bm_cai += inv.bm_cai || 0;
      sums.k_duc += inv.k_duc || 0;
      sums.k_cai += inv.k_cai || 0;
      sums.k_cxd += inv.k_cxd || 0;
    }

    return {
      txTypeChart: Object.values(byType),
      groupStructureChart: GROUP_KEYS.map((k) => ({ key: k, name: GROUP_LABELS[k], value: sums[k] }))
    };
  }, [data, facFilter, spFilter]);

  /**
   * Apply signed 5-group delta to a facility's species inventory (sign = +1 or -1)
   */
  const applyGroupDeltasToFacility = async (
    facilityId: string,
    speciesId: string,
    d: TransactionGroupDeltas,
    sign: 1 | -1
  ): Promise<{ ok: boolean; error?: string }> => {
    const inv = await db.inventory
      .filter((i) => !i.is_deleted && i.facility_id === facilityId && i.species_id === speciesId)
      .first();

    const current: TransactionGroupDeltas = inv
      ? { bm_duc: inv.bm_duc, bm_cai: inv.bm_cai, k_duc: inv.k_duc, k_cai: inv.k_cai, k_cxd: inv.k_cxd }
      : emptyDeltas();

    const next: TransactionGroupDeltas = {
      bm_duc: current.bm_duc + sign * (d.bm_duc || 0),
      bm_cai: current.bm_cai + sign * (d.bm_cai || 0),
      k_duc: current.k_duc + sign * (d.k_duc || 0),
      k_cai: current.k_cai + sign * (d.k_cai || 0),
      k_cxd: current.k_cxd + sign * (d.k_cxd || 0)
    };

    for (const k of GROUP_KEYS) {
      if (next[k] < 0) {
        return {
          ok: false,
          error: `Cảnh báo tồn kho âm tại "${facMap.get(facilityId) || facilityId}": Nhóm "${GROUP_LABELS[k]}" hiện còn ${current[k]}, điều chỉnh sẽ thành ${next[k]}!`
        };
      }
    }

    if (!inv) {
      const fsId = crypto.randomUUID();
      await db.facility_species.put({
        ...createBaseMeta({ id: fsId }),
        facility_id: facilityId,
        species_id: speciesId,
        purpose: 'T'
      });
      await db.inventory.put({
        ...createBaseMeta(),
        facility_species_id: fsId,
        facility_id: facilityId,
        species_id: speciesId,
        ...next,
        total: computeInventoryTotal(next)
      });
    } else {
      await db.inventory.put({
        ...inv,
        ...next,
        total: computeInventoryTotal(next),
        updated_at: new Date().toISOString(),
        version: (inv.version || 1) + 1,
        sync_status: 'pending'
      });
    }
    return { ok: true };
  };

  const applyTxEffect = async (tx: TransactionRecord, direction: 1 | -1): Promise<{ ok: boolean; error?: string }> => {
    const d = getTxDeltas(tx);
    const incId = tx.increase_facility_id || (tx.quantity_change > 0 ? tx.facility_id : '');
    const decId = tx.decrease_facility_id || (tx.quantity_change < 0 ? tx.facility_id : '');

    if (decId) {
      const rDec = await applyGroupDeltasToFacility(decId, tx.species_id, d, (direction === 1 ? -1 : 1) as 1 | -1);
      if (!rDec.ok) return rDec;
    }
    if (incId) {
      const rInc = await applyGroupDeltasToFacility(incId, tx.species_id, d, direction);
      if (!rInc.ok) {
        // Rollback decId if incId failed
        if (decId) await applyGroupDeltasToFacility(decId, tx.species_id, d, direction);
        return rInc;
      }
    }
    return { ok: true };
  };

  const handleToggleConfirmTx = async (tx: TransactionRecord) => {
    const curStatus = tx.status || 'confirmed';
    const nextStatus = curStatus === 'confirmed' ? 'cancelled' : 'confirmed';
    const ok = await confirm({
      title: nextStatus === 'cancelled' ? 'Hủy giao dịch biến động' : 'Xác nhận lại giao dịch',
      message:
        nextStatus === 'cancelled'
          ? `Hủy giao dịch ${tx.tx_code} sẽ hoàn ngược tồn kho 5 nhóm liên quan. Tiếp tục?`
          : `Xác nhận lại giao dịch ${tx.tx_code} và áp dụng vào tồn kho?`,
      tone: nextStatus === 'cancelled' ? 'warning' : 'primary'
    });
    if (!ok) return;

    const res = await applyTxEffect(tx, nextStatus === 'cancelled' ? -1 : 1);
    if (!res.ok) {
      showToast(res.error || 'Thao tác gây tồn kho âm!');
      return;
    }

    await db.transactions.update(tx.id, {
      status: nextStatus,
      updated_at: new Date().toISOString(),
      version: (tx.version || 1) + 1,
      sync_status: 'pending'
    });
    await logAudit(
      nextStatus === 'cancelled' ? 'CANCEL_TRANSACTION' : 'CONFIRM_TRANSACTION',
      'transactions',
      tx.id,
      `${nextStatus === 'cancelled' ? 'Hủy' : 'Xác nhận'} giao dịch ${tx.tx_code}`
    );
    await runDataAudit();
    showToast(`Đã ${nextStatus === 'cancelled' ? 'hủy' : 'xác nhận'} giao dịch ${tx.tx_code}!`);
  };

  const handleDeleteTx = async (tx: TransactionRecord) => {
    const isConfirmed = (tx.status || 'confirmed') === 'confirmed';
    if (
      !(await confirm({
        title: isConfirmed ? 'Cảnh báo xóa giao dịch ảnh hưởng tồn kho' : 'Xóa mềm giao dịch',
        message: isConfirmed
          ? `CẢNH BÁO TỒN KHO: Xóa giao dịch ${tx.tx_code} sẽ tự tính lại và hoàn ngược tồn kho 5 nhóm. Bạn chắc chắn xóa?`
          : `Xác nhận xóa mềm giao dịch ${tx.tx_code}?`,
        tone: 'danger',
        confirmLabel: 'Xác nhận xóa'
      }))
    )
      return;

    if (isConfirmed) {
      const res = await applyTxEffect(tx, -1);
      if (!res.ok) {
        showToast(res.error || 'Không thể xóa vì gây tồn kho âm!');
        return;
      }
    }
    await db.transactions.update(tx.id, {
      is_deleted: true,
      updated_at: new Date().toISOString(),
      version: (tx.version || 1) + 1,
      sync_status: 'pending'
    });
    await logAudit('DELETE_TRANSACTION', 'transactions', tx.id, `Xóa mềm giao dịch ${tx.tx_code}`);
    await runDataAudit();
    showToast(`Đã xóa mềm giao dịch ${tx.tx_code} và cập nhật tồn kho!`);
  };

  const openNewTxModal = () => {
    setEditingTx(null);
    setEditingSiblings([]);
    setTxDate(new Date().toISOString().slice(0, 10));
    setTxType('Mua bán');
    setIncFacId('');
    setDecFacId('');
    setSpeciesLines([
      {
        rowId: crypto.randomUUID(),
        species_id: '',
        deltas: emptyDeltas()
      }
    ]);
    setTxDocRef('');
    setTxAttachment(undefined);
    setTxNote('');
    setOpenTxModal(true);
  };

  const openEditTxModal = (tx: TransactionRecord) => {
    const siblings = (data?.transactions || []).filter((t) => t.tx_code === tx.tx_code);
    const groupList = siblings.length > 0 ? siblings : [tx];
    setEditingTx(tx);
    setEditingSiblings(groupList);
    setTxDate(tx.tx_date);
    setTxType(tx.tx_type);
    setIncFacId(tx.increase_facility_id || (tx.quantity_change > 0 ? tx.facility_id : ''));
    setDecFacId(tx.decrease_facility_id || (tx.quantity_change < 0 ? tx.facility_id : ''));
    setSpeciesLines(
      groupList.map((item) => ({
        rowId: item.id,
        existingTxId: item.id,
        species_id: item.species_id,
        deltas: { ...getTxDeltas(item) }
      }))
    );
    setTxDocRef(tx.document_ref || '');
    setTxAttachment(tx.attachment);
    setTxNote(tx.note || '');
    setOpenTxModal(true);
  };

  // Species suggestion list for Transaction Modal:
  // If Cơ sở giảm (decFacId) is selected -> ONLY suggest species present in that facility (with live stockTotal).
  // Otherwise -> suggest ALL species from Danh mục loài.
  const availableSpeciesForTx = useMemo<SpeciesOptionItem[]>(() => {
    if (!data) return [];
    if (decFacId) {
      const stockBySp = new Map<string, number>();
      for (const inv of data.inventories) {
        if (inv.facility_id === decFacId) {
          stockBySp.set(inv.species_id, (stockBySp.get(inv.species_id) || 0) + computeInventoryTotal(inv));
        }
      }
      for (const fs of data.facilitySpecies) {
        if (fs.facility_id === decFacId && !stockBySp.has(fs.species_id)) {
          stockBySp.set(fs.species_id, 0);
        }
      }
      const list: SpeciesOptionItem[] = [];
      for (const [spId, stockTotal] of stockBySp.entries()) {
        const sp = spMap.get(spId);
        if (sp) {
          list.push({
            id: sp.id,
            vietnamese_name: sp.vietnamese_name,
            scientific_name: sp.scientific_name,
            stockTotal
          });
        }
      }
      return list.sort((a, b) => a.vietnamese_name.localeCompare(b.vietnamese_name, 'vi'));
    }
    return [...data.species]
      .map((s) => ({
        id: s.id,
        vietnamese_name: s.vietnamese_name,
        scientific_name: s.scientific_name
      }))
      .sort((a, b) => a.vietnamese_name.localeCompare(b.vietnamese_name, 'vi'));
  }, [data, decFacId, spMap]);

  const addSpeciesLine = () => {
    const usedIds = new Set(speciesLines.map((l) => l.species_id));
    const nextSp = availableSpeciesForTx.find((s) => !usedIds.has(s.id))?.id || '';
    setSpeciesLines((prev) => [
      ...prev,
      { rowId: crypto.randomUUID(), species_id: nextSp, deltas: emptyDeltas() }
    ]);
  };

  const updateSpeciesLine = (rowId: string, patch: Partial<TxSpeciesLine>) => {
    setSpeciesLines((prev) => prev.map((l) => (l.rowId === rowId ? { ...l, ...patch } : l)));
  };

  const removeSpeciesLine = (rowId: string) => {
    setSpeciesLines((prev) => (prev.length > 1 ? prev.filter((l) => l.rowId !== rowId) : prev));
  };

  const handleSaveUnifiedTx = async (e: React.FormEvent) => {
    e.preventDefault();
    if (speciesLines.length === 0) {
      showToast('Vui lòng thêm ít nhất 1 loài biến động!');
      return;
    }

    const seenSp = new Set<string>();
    for (let i = 0; i < speciesLines.length; i++) {
      const line = speciesLines[i];
      if (!line.species_id) {
        showToast(`Dòng loài #${i + 1} chưa chọn loài động vật!`);
        return;
      }
      if (seenSp.has(line.species_id)) {
        const spName = spMap.get(line.species_id)?.vietnamese_name || line.species_id;
        showToast(`Loài "${spName}" bị trùng trong cùng giao dịch — vui lòng gộp chung vào 1 dòng!`);
        return;
      }
      seenSp.add(line.species_id);
      if (sumDeltas(line.deltas) <= 0) {
        const spName = spMap.get(line.species_id)?.vietnamese_name || `#${i + 1}`;
        showToast(`Vui lòng nhập ít nhất 1 cá thể cho loài "${spName}"!`);
        return;
      }
    }

    if (!incFacId && !decFacId) {
      showToast('Vui lòng chọn ít nhất một Cơ sở tăng hoặc Cơ sở giảm!');
      return;
    }
    if (incFacId && decFacId && incFacId === decFacId) {
      showToast('Cơ sở tăng và Cơ sở giảm không được trùng nhau!');
      return;
    }

    const primaryFacId = incFacId || decFacId;
    const grandTotal = speciesLines.reduce((acc, l) => acc + sumDeltas(l.deltas), 0);

    const buildTxRecord = (
      line: TxSpeciesLine,
      txCode: string,
      existing?: TransactionRecord
    ): TransactionRecord => {
      const lineMag = sumDeltas(line.deltas);
      const primaryGroup = GROUP_KEYS.find((k) => line.deltas[k] > 0) || 'k_cxd';
      const signedQty = incFacId && !decFacId ? lineMag : !incFacId && decFacId ? -lineMag : lineMag;
      if (existing) {
        return {
          ...existing,
          tx_date: txDate,
          tx_type: txType,
          facility_id: primaryFacId,
          increase_facility_id: incFacId || undefined,
          decrease_facility_id: decFacId || undefined,
          species_id: line.species_id,
          group_key: primaryGroup,
          group_deltas: { ...line.deltas },
          quantity_change: signedQty,
          document_ref: txDocRef,
          attachment: txAttachment,
          note: txNote,
          updated_at: new Date().toISOString(),
          version: (existing.version || 1) + 1,
          sync_status: 'pending'
        };
      }
      return {
        ...createBaseMeta(),
        tx_code: txCode,
        tx_date: txDate,
        facility_id: primaryFacId,
        increase_facility_id: incFacId || undefined,
        decrease_facility_id: decFacId || undefined,
        species_id: line.species_id,
        tx_type: txType,
        group_key: primaryGroup,
        group_deltas: { ...line.deltas },
        quantity_change: signedQty,
        document_ref: txDocRef,
        attachment: txAttachment,
        note: txNote,
        status: 'confirmed'
      };
    };

    if (editingTx) {
      const oldGroup = editingSiblings.length > 0 ? editingSiblings : [editingTx];
      const oldConfirmed = oldGroup.filter((t) => (t.status || 'confirmed') === 'confirmed');

      // Step 1: Revert all old confirmed sibling rows atomically
      const reverted: TransactionRecord[] = [];
      for (const oldRec of oldConfirmed) {
        const rev = await applyTxEffect(oldRec, -1);
        if (!rev.ok) {
          for (const done of reverted) await applyTxEffect(done, 1);
          showToast(rev.error || 'Không thể hoàn ngược giao dịch cũ vì gây tồn kho âm!');
          return;
        }
        reverted.push(oldRec);
      }

      const oldById = new Map(oldGroup.map((t) => [t.id, t]));
      const nextRecords = speciesLines.map((line) =>
        buildTxRecord(line, editingTx.tx_code, line.existingTxId ? oldById.get(line.existingTxId) : undefined)
      );

      // Step 2: Apply all new species lines (only for confirmed status)
      const applied: TransactionRecord[] = [];
      for (const rec of nextRecords) {
        if ((rec.status || 'confirmed') === 'confirmed') {
          const app = await applyTxEffect(rec, 1);
          if (!app.ok) {
            for (const done of applied) await applyTxEffect(done, -1);
            for (const oldRec of reverted) await applyTxEffect(oldRec, 1);
            showToast(app.error || 'Cập nhật giao dịch gây tồn kho âm!');
            return;
          }
          applied.push(rec);
        }
      }

      // Step 3: Save updated/created records and soft-delete removed species lines
      const keptIds = new Set(nextRecords.map((r) => r.id));
      for (const rec of nextRecords) {
        await db.transactions.put(rec);
      }
      for (const oldRec of oldGroup) {
        if (!keptIds.has(oldRec.id)) {
          await db.transactions.update(oldRec.id, {
            is_deleted: true,
            updated_at: new Date().toISOString(),
            version: (oldRec.version || 1) + 1,
            sync_status: 'pending'
          });
        }
      }

      await logAudit(
        'UPDATE_TRANSACTION',
        'transactions',
        editingTx.id,
        `Cập nhật giao dịch ${editingTx.tx_code} (${nextRecords.length} loài, ${grandTotal} cá thể)`
      );
      await runDataAudit();
      setOpenTxModal(false);
      setEditingTx(null);
      setEditingSiblings([]);
      showToast(`Đã cập nhật giao dịch ${editingTx.tx_code} (${nextRecords.length} loài · ${grandTotal} cá thể) và tính lại tồn kho!`);
      return;
    }

    // New unified multi-species transaction sharing ONE tx_code
    const code = `GD-${txDate.slice(0, 4)}-${String(Math.floor(100 + Math.random() * 900))}`;
    const newRecords = speciesLines.map((line) => buildTxRecord(line, code));

    const applied: TransactionRecord[] = [];
    for (const rec of newRecords) {
      const res = await applyTxEffect(rec, 1);
      if (!res.ok) {
        // Atomic rollback of already-applied species lines in this transaction
        for (const done of applied) await applyTxEffect(done, -1);
        showToast(res.error || 'Giao dịch gây tồn kho âm!');
        return;
      }
      applied.push(rec);
    }

    for (const rec of newRecords) {
      await db.transactions.put(rec);
    }
    await logAudit(
      'CREATE_TRANSACTION',
      'transactions',
      newRecords[0].id,
      `Ghi nhận giao dịch ${code} (${txType}, ${newRecords.length} loài, ${grandTotal} cá thể)`
    );
    await runDataAudit();
    setOpenTxModal(false);
    showToast(`Đã ghi nhận giao dịch ${code} (${newRecords.length} loài · ${grandTotal} cá thể) và tự động cập nhật tồn kho 5 nhóm!`);
  };

  const runLinkedDocAudit = () => {
    if (!data) return;
    const normDoc = (s?: string) => (s || '').trim().toLowerCase().replace(/\s+/g, '');
    const results: Array<{
      id: string;
      tx: TransactionRecord;
      docNumber: string;
      direction: 'add_inc' | 'add_dec';
      matchedFacilityId: string;
      matchedSource: string;
      description: string;
    }> = [];
    const seen = new Set<string>();

    for (const tx of data.transactions) {
      if ((tx.status || 'confirmed') !== 'confirmed') continue;
      const docNorm = normDoc(tx.document_ref);
      if (!docNorm) continue;

      const incId = tx.increase_facility_id || (tx.quantity_change > 0 ? tx.facility_id : '');
      const decId = tx.decrease_facility_id || (tx.quantity_change < 0 ? tx.facility_id : '');
      // Only consider one-sided (external) transactions
      if (incId && decId) continue;

      const knownFacId = decId || incId;
      const direction: 'add_inc' | 'add_dec' = decId && !incId ? 'add_inc' : 'add_dec';
      const spName = spMap.get(tx.species_id)?.vietnamese_name || 'loài';
      const qty = Math.abs(tx.quantity_change || sumDeltas(getTxDeltas(tx)));

      // 1. Match against legal documents of another facility
      for (const doc of data.documents) {
        if (doc.facility_id === knownFacId) continue;
        if (normDoc(doc.doc_number) !== docNorm) continue;
        const key = `${tx.id}:${doc.facility_id}`;
        if (seen.has(key)) continue;
        seen.add(key);

        const knownName = facMap.get(knownFacId) || knownFacId;
        const otherName = facMap.get(doc.facility_id) || doc.facility_id;
        results.push({
          id: key,
          tx,
          docNumber: tx.document_ref,
          direction,
          matchedFacilityId: doc.facility_id,
          matchedSource: `Giấy tờ ${doc.doc_category || 'nguồn gốc'} (${doc.doc_number}) của ${otherName}`,
          description:
            direction === 'add_inc'
              ? `Cơ sở "${knownName}" xuất/bán ${qty} cá thể ${spName} ra ngoài theo chứng từ "${tx.document_ref}" → khớp giấy tờ của "${otherName}". Đề xuất chuyển thành biến động liên kết: "${knownName}" → "${otherName}" (giữ nguyên mọi hồ sơ, thông tin khác).`
              : `Cơ sở "${knownName}" nhập ${qty} cá thể ${spName} từ ngoài theo chứng từ "${tx.document_ref}" → khớp giấy tờ của "${otherName}". Đề xuất chuyển thành biến động liên kết: "${otherName}" → "${knownName}" (giữ nguyên mọi hồ sơ, thông tin khác).`
        });
      }

      // 2. Match against another opposite one-sided transaction of a different facility
      for (const otherTx of data.transactions) {
        if (otherTx.id === tx.id || (otherTx.status || 'confirmed') !== 'confirmed') continue;
        if (normDoc(otherTx.document_ref) !== docNorm) continue;
        const oInc = otherTx.increase_facility_id || (otherTx.quantity_change > 0 ? otherTx.facility_id : '');
        const oDec = otherTx.decrease_facility_id || (otherTx.quantity_change < 0 ? otherTx.facility_id : '');
        if (oInc && oDec) continue;
        const otherFacId = direction === 'add_inc' ? oInc : oDec;
        if (!otherFacId || otherFacId === knownFacId) continue;
        const key = `${tx.id}:${otherFacId}`;
        if (seen.has(key)) continue;
        seen.add(key);

        const knownName = facMap.get(knownFacId) || knownFacId;
        const otherName = facMap.get(otherFacId) || otherFacId;
        results.push({
          id: key,
          tx,
          docNumber: tx.document_ref,
          direction,
          matchedFacilityId: otherFacId,
          matchedSource: `Giao dịch ${otherTx.tx_code} (${otherTx.document_ref}) của ${otherName}`,
          description:
            direction === 'add_inc'
              ? `Giao dịch ${tx.tx_code} của "${knownName}" xuất ${qty} cá thể ${spName} khớp chứng từ "${tx.document_ref}" với giao dịch ${otherTx.tx_code} của "${otherName}". Đề xuất liên kết thành biến động "${knownName}" → "${otherName}".`
              : `Giao dịch ${tx.tx_code} của "${knownName}" nhập ${qty} cá thể ${spName} khớp chứng từ "${tx.document_ref}" với giao dịch ${otherTx.tx_code} của "${otherName}". Đề xuất liên kết thành biến động "${otherName}" → "${knownName}".`
        });
      }
    }

    setLinkAuditModal(results);
    if (results.length === 0) {
      showToast('Không phát hiện giấy tờ/bảng kê trùng nhau nào cần liên kết biến động!');
    }
  };

  const handleAcceptLinkedSuggestion = async (item: NonNullable<typeof linkAuditModal>[number]) => {
    const ok = await confirm({
      title: 'Xác nhận liên kết chứng từ',
      message: `Chấp nhận liên kết giao dịch ${item.tx.tx_code} theo chứng từ "${item.docNumber}" với cơ sở "${facMap.get(item.matchedFacilityId) || item.matchedFacilityId}"?`,
      tone: 'primary',
      confirmLabel: 'Xác nhận liên kết'
    });
    if (!ok) return;
    const patch: Partial<TransactionRecord> =
      item.direction === 'add_inc'
        ? { increase_facility_id: item.matchedFacilityId }
        : { decrease_facility_id: item.matchedFacilityId };

    await db.transactions.update(item.tx.id, {
      ...patch,
      updated_at: new Date().toISOString(),
      version: (item.tx.version || 1) + 1,
      sync_status: 'pending'
    });
    await logAudit(
      'LINK_TRANSACTION_DOC',
      'transactions',
      item.tx.id,
      `Liên kết biến động ${item.tx.tx_code} theo chứng từ ${item.docNumber} với cơ sở ${facMap.get(item.matchedFacilityId)}`
    );
    setLinkAuditModal((prev) => (prev ? prev.filter((x) => x.id !== item.id) : null));
    showToast(`Đã liên kết giao dịch ${item.tx.tx_code} với "${facMap.get(item.matchedFacilityId)}"!`);
  };

  const handleExportLedgerExcel = async () => {
    const headers = [
      'STT',
      'Ngày giao dịch',
      'Mã GD',
      'Loại biến động',
      'Cơ sở tăng',
      'Cơ sở giảm',
      'Loài động vật',
      'BM Đực',
      'BM Cái',
      'Khác Đực',
      'Khác Cái',
      'Chưa XĐ',
      'Tổng SL',
      'Chứng từ',
      'Ghi chú'
    ];
    const body = ledgerRows.map((r, idx) => [
      idx + 1,
      formatDateVN(r.tx_date),
      r.tx_code,
      r.tx_type,
      r.incName,
      r.decName,
      r.speciesName,
      r.deltas.bm_duc,
      r.deltas.bm_cai,
      r.deltas.k_duc,
      r.deltas.k_cai,
      r.deltas.k_cxd,
      r.totalMag,
      r.document_ref || '',
      r.note || ''
    ]);
    const aoa = [headers, ...body];
    const { buildStyledWorksheet, writeStyledWorkbook } = await import('../utils/excelStyleHelper');
    const ws = buildStyledWorksheet({
      aoa,
      headerStartRow: 0,
      headerRowCount: 1,
      dataStartRow: 1,
      dataEndRow: aoa.length - 1,
      colCount: headers.length,
      centerColIndices: [0, 1, 2, 7, 8, 9, 10, 11, 12]
    });
    await writeStyledWorkbook(
      [{ name: 'SoBienDong', ws }],
      `so_bien_dong_dvhd_${formatDateForFilename()}.xlsx`
    );
    showToast('Đã xuất Sổ biến động ra file Excel có kẻ khung chuẩn!');
  };

  if (!data) return <div className="p-6 text-sm text-slate-500">Đang tải dữ liệu tồn kho &amp; biến động...</div>;

  return (
    <div className="space-y-4">
      {/* 4 Sub-views Navigation Bar */}
      <div className="bg-white rounded-xl border border-forest-200 p-3 flex flex-wrap items-center gap-2 justify-between">
        <div className="flex flex-wrap gap-1.5">
          {[
            { id: 'list', label: `Danh sách giao dịch (${filteredTx.length})`, icon: List },
            { id: 'period', label: 'Thống kê kỳ', icon: CalendarRange },
            { id: 'ledger', label: 'Sổ biến động', icon: BookOpen },
            { id: 'charts', label: 'Biểu đồ', icon: BarChart3 }
          ].map((tab) => {
            const Icon = tab.icon;
            const active = subTab === tab.id;
            return (
              <button
                key={tab.id}
                onClick={() => setSubTab(tab.id as any)}
                className={`h-9 px-3 rounded-lg text-xs font-medium flex items-center gap-1.5 border transition ${
                  active
                    ? 'bg-forest-600 text-white border-forest-600 shadow-sm'
                    : 'bg-forest-50/50 text-forest-800 border-forest-200 hover:bg-forest-100'
                }`}
              >
                <Icon className="w-4 h-4" /> {tab.label}
              </button>
            );
          })}
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <select value={facFilter} onChange={(e) => { setFacFilter(e.target.value); setPage(1); }} className="h-9 rounded-lg border border-slate-300 text-xs px-2.5 bg-white">
            <option value="">Tất cả cơ sở</option>
            {data.facilities.map((f) => <option key={f.id} value={f.id}>{f.facility_name}</option>)}
          </select>
          <select value={spFilter} onChange={(e) => { setSpFilter(e.target.value); setPage(1); }} className="h-9 rounded-lg border border-slate-300 text-xs px-2.5 bg-white">
            <option value="">Tất cả loài</option>
            {data.species.map((s) => <option key={s.id} value={s.id}>{s.vietnamese_name}</option>)}
          </select>
          <button
            onClick={runLinkedDocAudit}
            className="h-9 px-3 rounded-lg border border-amber-300 bg-amber-50 hover:bg-amber-100 text-amber-900 text-xs font-medium flex items-center gap-1.5"
          >
            <RefreshCw className="w-4 h-4" /> Rà soát giấy tờ liên kết
          </button>
          <button
            onClick={openNewTxModal}
            className="h-9 px-3 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-xs font-medium flex items-center gap-1.5"
          >
            <Plus className="w-4 h-4" /> Ghi giao dịch mới
          </button>
        </div>
      </div>

      {/* VIEW 1: [Danh sách giao dịch] */}
      {subTab === 'list' && (
        <div className="space-y-3">
          <div className="bg-white rounded-xl border border-forest-200 p-3 flex flex-wrap items-center gap-2">
            <div className="relative flex-1 min-w-[240px]">
              <Search className="w-4 h-4 absolute left-3 top-1/2 -translate-y-1/2 text-slate-400 z-10 pointer-events-none" />
              <AutocompleteInput
                value={searchQuery}
                onChange={(val) => {
                  setSearchQuery(val);
                  setPage(1);
                }}
                options={searchSuggestions.map((s) => ({
                  value: s.value,
                  label: s.value,
                  badge: s.label
                }))}
                placeholder="Tìm gợi ý đa trường: mã GD, cơ sở tăng/giảm, loài, chứng từ..."
                className="w-full h-9 pl-9 pr-3 rounded-lg border border-slate-300 text-xs bg-white"
                clearable
              />
            </div>

            <select value={typeFilter} onChange={(e) => { setTypeFilter(e.target.value); setPage(1); }} className="h-9 rounded-lg border border-slate-300 text-xs px-2 bg-white">
              <option value="">Tất cả loại biến động</option>
              {TX_TYPES.map((t) => <option key={t}>{t}</option>)}
              <option>Nhập ngoài</option>
              <option>Xuất ngoài</option>
            </select>
            <select value={groupFilter} onChange={(e) => { setGroupFilter(e.target.value); setPage(1); }} className="h-9 rounded-lg border border-slate-300 text-xs px-2 bg-white">
              <option value="">Tất cả 5 nhóm</option>
              {GROUP_KEYS.map((k) => <option key={k} value={k}>{GROUP_LABELS[k]}</option>)}
            </select>
            <select value={statusFilter} onChange={(e) => { setStatusFilter(e.target.value); setPage(1); }} className="h-9 rounded-lg border border-slate-300 text-xs px-2 bg-white">
              <option value="">Mọi trạng thái</option>
              <option value="confirmed">Đã xác nhận</option>
              <option value="cancelled">Đã hủy</option>
            </select>
          </div>

          <div className="bg-white rounded-xl border border-forest-200 overflow-hidden">
            <div className="overflow-x-auto scroll-thin">
              <table className="min-w-full text-xs">
                <thead>
                  <tr className="bg-forest-100 border-b border-forest-200 text-forest-900">
                    <th className="px-3 py-2 font-semibold">Mã GD</th>
                    <th className="px-3 py-2 font-semibold">Ngày GD</th>
                    <th className="px-3 py-2 font-semibold">Loại biến động</th>
                    <th className="px-3 py-2 font-semibold">Cơ sở tăng (+)</th>
                    <th className="px-3 py-2 font-semibold">Cơ sở giảm (-)</th>
                    <th className="px-3 py-2 font-semibold">Loài</th>
                    <th className="px-2 py-2 font-semibold">5 nhóm (Tổng)</th>
                    <th className="px-3 py-2 font-semibold">Bảng kê / CT</th>
                    <th className="px-3 py-2 font-semibold">Trạng thái</th>
                    <th className="px-3 py-2 font-semibold">Thao tác</th>
                  </tr>
                </thead>
                <tbody>
                  {pagedTx.map((tx) => {
                    const isCancelled = tx.status === 'cancelled';
                    const d = getTxDeltas(tx);
                    const totalMag = sumDeltas(d);
                    const incName = tx.increase_facility_id
                      ? facMap.get(tx.increase_facility_id) || '—'
                      : tx.quantity_change > 0
                        ? facMap.get(tx.facility_id) || '—'
                        : '—';
                    const decName = tx.decrease_facility_id
                      ? facMap.get(tx.decrease_facility_id) || '—'
                      : tx.quantity_change < 0
                        ? facMap.get(tx.facility_id) || '—'
                        : '—';
                    const groupBreakdown = GROUP_KEYS.filter((k) => d[k] > 0)
                      .map((k) => `${GROUP_LABELS[k]}: ${d[k]}`)
                      .join(', ');

                    return (
                      <tr key={tx.id} className={`border-b border-forest-100 ${isCancelled ? 'bg-slate-50/80 text-slate-400 line-through' : 'hover:bg-forest-50/40'}`}>
                        <td className="px-3 py-2 font-mono font-semibold">
                          <div>{tx.tx_code}</div>
                          {(txCodeCountMap.get(tx.tx_code) || 1) > 1 && (
                            <span className="inline-block mt-0.5 text-[10px] font-sans font-medium px-1.5 py-0.2 rounded bg-blue-50 text-blue-700 border border-blue-200">
                              {txCodeCountMap.get(tx.tx_code)} loài cùng GD
                            </span>
                          )}
                        </td>
                        <td className="px-3 py-2 whitespace-nowrap text-center">{formatDateVN(tx.tx_date)}</td>
                        <td className="px-3 py-2 whitespace-nowrap font-medium">
                          <span className="inline-flex items-center gap-1">
                            {tx.tx_type === 'Vận chuyển nội bộ' ? (
                              <RefreshCw className="w-3.5 h-3.5 text-blue-600" />
                            ) : incName !== '—' ? (
                              <ArrowDownLeft className="w-3.5 h-3.5 text-forest-600" />
                            ) : (
                              <ArrowUpRight className="w-3.5 h-3.5 text-red-600" />
                            )}
                            {tx.tx_type}
                          </span>
                        </td>
                        <td className="px-3 py-2 text-forest-800 font-medium">{incName}</td>
                        <td className="px-3 py-2 text-red-700 font-medium">{decName}</td>
                        <td className="px-3 py-2">{spMap.get(tx.species_id)?.vietnamese_name || '—'}</td>
                        <td className="px-2 py-2 text-center">
                          <div className="font-bold text-forest-900">{totalMag}</div>
                          <div className="text-[10px] text-slate-500">{groupBreakdown}</div>
                        </td>
                        <td className="px-3 py-2 text-center">
                          <div>{tx.document_ref || <span className="text-amber-600">Chưa có</span>}</div>
                          {tx.attachment && (
                            <button
                              type="button"
                              onClick={() => setDocViewer({ title: `Chứng từ ${tx.document_ref || tx.tx_code}`, doc: tx.attachment! })}
                              className="mt-0.5 text-[11px] text-forest-700 hover:underline inline-flex items-center gap-0.5 font-medium"
                            >
                              <Eye className="w-3 h-3" /> Xem file
                            </button>
                          )}
                        </td>
                        <td className="px-3 py-2 text-center">
                          <span className={`inline-block px-2 py-0.5 rounded-full text-[11px] font-medium ${isCancelled ? 'bg-slate-200 text-slate-600' : 'bg-forest-100 text-forest-800'}`}>
                            {isCancelled ? 'Đã hủy' : 'Đã xác nhận'}
                          </span>
                        </td>
                        <td className="px-3 py-2 text-center whitespace-nowrap">
                          <button onClick={() => handleToggleConfirmTx(tx)} className="w-7 h-7 inline-grid place-items-center rounded hover:bg-amber-50 text-amber-700" title={isCancelled ? 'Xác nhận lại' : 'Hủy giao dịch'}>
                            {isCancelled ? <CheckCircle2 className="w-4 h-4 text-forest-700" /> : <XCircle className="w-4 h-4" />}
                          </button>
                          <button onClick={() => openEditTxModal(tx)} className="w-7 h-7 inline-grid place-items-center rounded hover:bg-forest-100 text-forest-700" title="Sửa giao dịch">
                            <Pencil className="w-3.5 h-3.5" />
                          </button>
                          <button onClick={() => handleDeleteTx(tx)} className="w-7 h-7 inline-grid place-items-center rounded hover:bg-red-50 text-red-600" title="Xóa mềm giao dịch">
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </td>
                      </tr>
                    );
                  })}
                  {pagedTx.length === 0 && (
                    <tr><td colSpan={10} className="p-8 text-center text-slate-500">Không có giao dịch nào phù hợp.</td></tr>
                  )}
                </tbody>
              </table>
            </div>

            <div className="px-4 py-2.5 bg-forest-50 border-t border-forest-200 flex flex-wrap items-center justify-between gap-2 text-xs">
              <div className="flex items-center gap-2 text-slate-600">
                <span>Hiển thị</span>
                <select value={pageSize} onChange={(e) => { setPageSize(Number(e.target.value)); setPage(1); }} className="h-7 rounded border border-slate-300 bg-white px-1.5">
                  <option value={10}>10</option>
                  <option value={20}>20</option>
                  <option value={50}>50</option>
                </select>
                <span>/ trang · Tổng <b>{filteredTx.length}</b> giao dịch</span>
              </div>
              <div className="flex items-center gap-1.5">
                <button disabled={safePage <= 1} onClick={() => setPage(safePage - 1)} className="h-7 px-2 rounded border border-forest-300 bg-white disabled:opacity-40 inline-flex items-center gap-1">
                  <ChevronLeft className="w-3.5 h-3.5" /> Trước
                </button>
                <span className="px-2 font-medium text-forest-900">Trang {safePage} / {totalPages}</span>
                <button disabled={safePage >= totalPages} onClick={() => setPage(safePage + 1)} className="h-7 px-2 rounded border border-forest-300 bg-white disabled:opacity-40 inline-flex items-center gap-1">
                  Sau <ChevronRight className="w-3.5 h-3.5" />
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* VIEW 2: [Thống kê kỳ] */}
      {subTab === 'period' && (
        <div className="bg-white rounded-xl border border-forest-200 overflow-hidden">
          <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex flex-wrap items-center justify-between gap-2">
            <span className="font-semibold text-forest-900 text-sm">Đối chiếu Tồn đầu kỳ – Tổng tăng – Tổng giảm – Tồn cuối kỳ</span>
            <div className="flex flex-wrap items-center gap-2 text-xs">
              <span>Từ ngày:</span>
              <div className="w-36">
                <DateInputVN value={periodStart} onChange={setPeriodStart} className="w-full h-8 rounded border border-forest-300 bg-white px-2 text-xs" />
              </div>
              <span>Đến ngày:</span>
              <div className="w-36">
                <DateInputVN value={periodEnd} onChange={setPeriodEnd} className="w-full h-8 rounded border border-forest-300 bg-white px-2 text-xs" />
              </div>
            </div>
          </div>
          <div className="overflow-x-auto scroll-thin">
            <table className="min-w-full text-sm">
              <thead>
                <tr className="bg-forest-50 border-b border-forest-200 text-forest-900">
                  <th className="px-3 py-2 font-semibold">Cơ sở nuôi</th>
                  <th className="px-3 py-2 font-semibold">Loài</th>
                  <th className="px-3 py-2 font-semibold">Tồn đầu kỳ</th>
                  <th className="px-3 py-2 font-semibold text-forest-700">Tổng tăng (+)</th>
                  <th className="px-3 py-2 font-semibold text-red-600">Tổng giảm (-)</th>
                  <th className="px-3 py-2 font-semibold bg-forest-100">Tồn cuối kỳ</th>
                </tr>
              </thead>
              <tbody>
                {periodStats.map((r) => (
                  <tr key={r.inv.id} className="border-b border-forest-100 hover:bg-forest-50/40">
                    <td className="px-3 py-2 font-medium text-forest-900">{r.facilityName}</td>
                    <td className="px-3 py-2">
                      <div className="font-medium">{r.speciesName}</div>
                      <div className="text-xs italic text-slate-500">{r.scientificName}</div>
                    </td>
                    <td className="px-3 py-2 text-center font-semibold text-slate-700">{r.opening}</td>
                    <td className="px-3 py-2 text-center font-semibold text-forest-700">+{r.increase}</td>
                    <td className="px-3 py-2 text-center font-semibold text-red-600">-{r.decrease}</td>
                    <td className="px-3 py-2 text-center font-bold text-forest-900 bg-forest-50">{r.ending}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* VIEW 3: [Sổ biến động] */}
      {subTab === 'ledger' && (
        <div className="bg-white rounded-xl border border-forest-200 overflow-hidden">
          <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex flex-wrap items-center justify-between gap-2">
            <span className="font-semibold text-forest-900 text-sm">Sổ theo dõi biến động chi tiết ({ledgerRows.length} bút toán)</span>
            <button onClick={handleExportLedgerExcel} className="h-8 px-3 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-xs font-medium flex items-center gap-1.5">
              <Download className="w-3.5 h-3.5" /> Xuất Excel Sổ biến động
            </button>
          </div>
          <div className="overflow-x-auto scroll-thin">
            <table className="min-w-full text-xs">
              <thead>
                <tr className="bg-forest-50 border-b border-forest-200 text-forest-900">
                  <th className="px-2 py-2 font-semibold">Ngày GD</th>
                  <th className="px-2 py-2 font-semibold">Mã GD</th>
                  <th className="px-2 py-2 font-semibold">Loại</th>
                  <th className="px-2 py-2 font-semibold">Cơ sở tăng</th>
                  <th className="px-2 py-2 font-semibold">Cơ sở giảm</th>
                  <th className="px-2 py-2 font-semibold">Loài</th>
                  <th className="px-2 py-2 font-semibold">BM Đực</th>
                  <th className="px-2 py-2 font-semibold">BM Cái</th>
                  <th className="px-2 py-2 font-semibold">K.Đực</th>
                  <th className="px-2 py-2 font-semibold">K.Cái</th>
                  <th className="px-2 py-2 font-semibold">Chưa XĐ</th>
                  <th className="px-2 py-2 font-semibold bg-forest-100/70">Tổng</th>
                  <th className="px-2 py-2 font-semibold">Chứng từ</th>
                </tr>
              </thead>
              <tbody>
                {ledgerRows.map((r) => (
                  <tr key={r.id} className="border-b border-forest-100 hover:bg-forest-50/40">
                    <td className="px-2 py-2 text-center whitespace-nowrap">{formatDateVN(r.tx_date)}</td>
                    <td className="px-2 py-2 font-mono font-semibold">{r.tx_code}</td>
                    <td className="px-2 py-2 whitespace-nowrap">{r.tx_type}</td>
                    <td className="px-2 py-2 text-forest-800">{r.incName}</td>
                    <td className="px-2 py-2 text-red-700">{r.decName}</td>
                    <td className="px-2 py-2 font-medium">{r.speciesName}</td>
                    <td className="px-2 py-2 text-center">{r.deltas.bm_duc}</td>
                    <td className="px-2 py-2 text-center">{r.deltas.bm_cai}</td>
                    <td className="px-2 py-2 text-center">{r.deltas.k_duc}</td>
                    <td className="px-2 py-2 text-center">{r.deltas.k_cai}</td>
                    <td className="px-2 py-2 text-center">{r.deltas.k_cxd}</td>
                    <td className="px-2 py-2 text-center font-bold bg-forest-50">{r.totalMag}</td>
                    <td className="px-2 py-2">{r.document_ref || '—'}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* VIEW 4: [Biểu đồ] */}
      {subTab === 'charts' && (
        <div className="grid lg:grid-cols-2 gap-4">
          <div className="bg-white rounded-xl border border-forest-200 p-4">
            <h3 className="font-semibold text-forest-900 text-sm">Biểu đồ tăng / giảm đàn theo loại biến động</h3>
            <p className="text-xs text-slate-500 mb-3">Bấm vào cột để lọc nhanh Danh sách giao dịch tương ứng.</p>
            <div className="h-64">
              <ResponsiveContainer width="100%" height="100%">
                <BarChart data={txTypeChart} margin={{ top: 8, right: 12, left: 0, bottom: 18 }}>
                  <CartesianGrid strokeDasharray="3 3" stroke="#e1f1e4" />
                  <XAxis dataKey="name" tick={{ fontSize: 11 }} interval={0} angle={-10} textAnchor="end" height={40} />
                  <YAxis tick={{ fontSize: 11 }} />
                  <Tooltip />
                  <Legend wrapperStyle={{ fontSize: '12px' }} />
                  <Bar dataKey="tang" name="Tăng đàn" fill="#2f7a47" radius={[4, 4, 0, 0]} cursor="pointer" onClick={(d) => { if (d?.name) { setTypeFilter(String(d.name)); setSubTab('list'); } }} />
                  <Bar dataKey="giam" name="Giảm đàn" fill="#dc2626" radius={[4, 4, 0, 0]} cursor="pointer" onClick={(d) => { if (d?.name) { setTypeFilter(String(d.name)); setSubTab('list'); } }} />
                </BarChart>
              </ResponsiveContainer>
            </div>
          </div>

          <div className="bg-white rounded-xl border border-forest-200 p-4">
            <h3 className="font-semibold text-forest-900 text-sm">Biểu đồ cơ cấu đàn 5 nhóm tuổi / giới tính</h3>
            <p className="text-xs text-slate-500 mb-3">Bấm vào nhóm để lọc các giao dịch của nhóm đó.</p>
            <div className="h-64">
              <ResponsiveContainer width="100%" height="100%">
                <BarChart data={groupStructureChart} margin={{ top: 8, right: 12, left: 0, bottom: 10 }}>
                  <CartesianGrid strokeDasharray="3 3" stroke="#e1f1e4" />
                  <XAxis dataKey="name" tick={{ fontSize: 11 }} />
                  <YAxis tick={{ fontSize: 11 }} />
                  <Tooltip />
                  <Bar dataKey="value" name="Số cá thể hiện có" radius={[4, 4, 0, 0]} cursor="pointer" onClick={(d) => { if (d?.key) { setGroupFilter(String(d.key)); setSubTab('list'); } }}>
                    {groupStructureChart.map((_, idx) => <Cell key={idx} fill={GROUP_COLORS[idx % GROUP_COLORS.length]} />)}
                  </Bar>
                </BarChart>
              </ResponsiveContainer>
            </div>
          </div>
        </div>
      )}

      {/* UNIFIED TRANSACTION FORM MODAL (Gộp làm 1, hỗ trợ 1 giao dịch nhiều loài, 5 loại biến động, Autocomplete Cơ sở tăng/giảm, 5 nhóm số lượng, tải & Xem chứng từ) */}
      {openTxModal && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center overflow-y-auto">
          <form onSubmit={handleSaveUnifiedTx} className="w-full max-w-3xl bg-white rounded-xl shadow-2xl border border-forest-200 overflow-hidden">
            <div className="px-4 py-3 bg-forest-100 border-b border-forest-200 flex items-center justify-between">
              <h3 className="font-semibold text-forest-900 text-sm">
                {editingTx
                  ? `Chỉnh sửa giao dịch ${editingTx.tx_code} (${speciesLines.length} loài)`
                  : 'Ghi nhận giao dịch biến động đàn (hỗ trợ nhiều loài)'}
              </h3>
              <button type="button" onClick={() => { setOpenTxModal(false); setEditingTx(null); setEditingSiblings([]); }}><X className="w-5 h-5 text-slate-500" /></button>
            </div>

            <div className="p-4 space-y-3 text-xs max-h-[78vh] overflow-y-auto">
              <div className="grid sm:grid-cols-2 gap-3">
                <div>
                  <label className="block font-medium text-slate-700 mb-1">Ngày giao dịch *</label>
                  <DateInputVN required value={txDate} onChange={setTxDate} />
                </div>
                <div>
                  <label className="block font-medium text-slate-700 mb-1">Loại biến động *</label>
                  <select value={txType} onChange={(e) => setTxType(e.target.value)} className="w-full h-9 rounded-lg border border-slate-300 px-2 bg-white">
                    {TX_TYPES.map((t) => <option key={t} value={t}>{t}</option>)}
                  </select>
                </div>
              </div>

              {/* Autocomplete Cơ sở tăng & Cơ sở giảm */}
              <div className="grid sm:grid-cols-2 gap-3 p-3 rounded-lg bg-forest-50/70 border border-forest-200">
                <FacilityAutocomplete
                  label="Cơ sở tăng (+) (gõ tìm gợi ý, để trống nếu xuất ra ngoài)"
                  facilities={data.facilities}
                  selectedId={incFacId}
                  onSelect={setIncFacId}
                  placeholder="Gõ tên hoặc mã cơ sở nhận / tăng đàn..."
                />
                <FacilityAutocomplete
                  label="Cơ sở giảm (-) (gõ tìm gợi ý, để trống nếu nhập từ ngoài)"
                  facilities={data.facilities}
                  selectedId={decFacId}
                  onSelect={(nextDecId) => {
                    setDecFacId(nextDecId);
                    if (nextDecId && data) {
                      const validSpIds = new Set<string>();
                      for (const inv of data.inventories) {
                        if (inv.facility_id === nextDecId) validSpIds.add(inv.species_id);
                      }
                      for (const fs of data.facilitySpecies) {
                        if (fs.facility_id === nextDecId) validSpIds.add(fs.species_id);
                      }
                      setSpeciesLines((prev) =>
                        prev.map((l) =>
                          l.species_id && !validSpIds.has(l.species_id) ? { ...l, species_id: '' } : l
                        )
                      );
                    }
                  }}
                  placeholder="Gõ tên hoặc mã cơ sở xuất / giảm đàn..."
                />
              </div>

              {/* Multi-Species 5-Group Quantity Matrix */}
              <div className="border border-forest-200 rounded-lg overflow-hidden">
                <div className="px-3 py-2 bg-forest-100/70 font-semibold text-forest-900 flex flex-wrap items-center justify-between gap-2">
                  <span>Danh sách loài &amp; số lượng thay đổi theo cơ cấu 5 nhóm tồn kho</span>
                  <div className="flex items-center gap-3">
                    <span>
                      Tổng: <b className="text-forest-800">{speciesLines.length} loài · {speciesLines.reduce((s, l) => s + sumDeltas(l.deltas), 0)} cá thể</b>
                    </span>
                    <button
                      type="button"
                      onClick={addSpeciesLine}
                      className="h-7 px-2.5 rounded-md bg-forest-600 hover:bg-forest-700 text-white text-[11px] font-medium inline-flex items-center gap-1"
                    >
                      <Plus className="w-3.5 h-3.5" /> Thêm loài
                    </button>
                  </div>
                </div>

                <div className="divide-y divide-forest-100">
                  {decFacId && (
                    <div className="px-3 py-1.5 bg-amber-50/70 text-[11px] text-amber-900">
                      Đang chọn <b>Cơ sở giảm</b> ({facMap.get(decFacId) || '—'}): chỉ gợi ý <b>{availableSpeciesForTx.length} loài</b> hiện có trong cơ sở này.
                    </div>
                  )}
                  {speciesLines.map((line, idx) => (
                    <div key={line.rowId} className="p-3 space-y-2 bg-white">
                      <div className="flex flex-wrap items-center gap-2">
                        <span className="text-[11px] font-bold text-forest-800 bg-forest-50 border border-forest-200 rounded px-1.5 py-0.5">
                          #{idx + 1}
                        </span>
                        <SpeciesAutocomplete
                          speciesList={availableSpeciesForTx}
                          selectedId={line.species_id}
                          onSelect={(spId) => updateSpeciesLine(line.rowId, { species_id: spId })}
                          placeholder={
                            decFacId
                              ? 'Gõ tìm loài có sẵn trong cơ sở giảm...'
                              : 'Gõ tìm loài trong Danh mục loài...'
                          }
                        />
                        <span className="text-[11px] text-slate-600">
                          Tổng loài: <b className="text-forest-900">{sumDeltas(line.deltas)}</b>
                        </span>
                        {speciesLines.length > 1 && (
                          <button
                            type="button"
                            onClick={async () => {
                              if (!(await confirm('Xác nhận xóa dòng loài này khỏi giao dịch?'))) return;
                              removeSpeciesLine(line.rowId);
                            }}
                            className="h-8 w-8 grid place-items-center rounded-lg border border-red-200 text-red-600 hover:bg-red-50"
                            title="Xóa dòng loài này"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        )}
                      </div>

                      <div className="grid grid-cols-5 gap-2">
                        {GROUP_KEYS.map((k) => (
                          <div key={k} className="text-center">
                            <label className="block text-[10px] text-slate-600 mb-0.5 font-medium">{GROUP_LABELS[k]}</label>
                            <input
                              type="number"
                              min={0}
                              value={line.deltas[k]}
                              onChange={(e) =>
                                updateSpeciesLine(line.rowId, {
                                  deltas: {
                                    ...line.deltas,
                                    [k]: Math.max(0, Math.floor(Number(e.target.value) || 0))
                                  }
                                })
                              }
                              className="w-full h-8 text-center rounded border border-slate-300 font-semibold"
                            />
                          </div>
                        ))}
                      </div>
                    </div>
                  ))}
                </div>
              </div>

              {/* Chứng từ + Tải file lên Google Drive & Xem trực tiếp */}
              <div className="grid sm:grid-cols-2 gap-3">
                <div>
                  <label className="block font-medium text-slate-700 mb-1">Số bảng kê / chứng từ</label>
                  <input value={txDocRef} onChange={(e) => setTxDocRef(e.target.value)} placeholder="VD: BK-028/2026" className="w-full h-9 rounded-lg border border-slate-300 px-2.5" />
                </div>
                <div>
                  <label className="block font-medium text-slate-700 mb-1">Đính kèm ảnh/PDF chứng từ (Google Drive)</label>
                  <div className="flex items-center gap-1.5">
                    <label className="h-9 px-3 rounded-lg border border-forest-300 bg-forest-50 hover:bg-forest-100 text-forest-800 font-medium inline-flex items-center gap-1 cursor-pointer">
                      <Upload className="w-3.5 h-3.5" /> {txAttachment ? 'Thay ảnh/file' : 'Tải ảnh/file'}
                      <input
                        type="file"
                        accept="image/*,.pdf"
                        className="hidden"
                        onChange={async (e) => {
                          const file = e.target.files?.[0];
                          if (!file) return;
                          if (txAttachment) {
                            await cleanupAttachmentStorageEverywhere({
                              oldDriveFileId: txAttachment.drive_file_id,
                              oldLocalRelPath: txAttachment.local_rel_path,
                              entityId: editingTx?.id
                            });
                          }
                          const targetFacId = incFacId || decFacId || editingTx?.facility_id || '';
                          const targetFac = data?.facilities.find((f) => f.id === targetFacId);
                          const folderMeta = buildFolderMetaForAttachment({
                            managementUnit: targetFac?.management_unit,
                            facilityName: targetFac?.facility_name,
                            ownerName: targetFac?.owner_name,
                            docCategory: 'transaction_doc',
                            docNumber: txDocRef,
                            fallbackLabel: file.name,
                            issueDate: txDate
                          });
                          const queued = await queueBinaryAttachment({
                            file,
                            entity_type: 'transaction',
                            entity_id: editingTx?.id || `tx-draft-${Date.now()}`,
                            facility_id: targetFacId || undefined,
                            folder_meta: folderMeta
                          });
                          const thumb = queued.thumbnailDataUrl || (file.type.startsWith('image/') ? await createUltraLightThumbnail(file) : undefined);
                          setTxAttachment({
                            file_name: queued.fileName,
                            drive_file_id: `pending:${queued.pendingId}`,
                            drive_url: '',
                            local_rel_path: queued.localRelPath,
                            file_size: queued.fileSize,
                            thumbnail_data_url: thumb,
                            mime_type: queued.mimeType
                          });
                          showToast(`Đã nén & đưa "${queued.fileName}" vào hàng đợi tải lên Google Drive!`);
                        }}
                      />
                    </label>
                    {txAttachment && (
                      <>
                        <button
                          type="button"
                          onClick={() => setDocViewer({ title: `Chứng từ ${txDocRef || txAttachment.file_name}`, doc: txAttachment })}
                          className="h-9 px-2.5 rounded-lg bg-forest-600 text-white font-medium inline-flex items-center gap-1"
                        >
                          <Eye className="w-3.5 h-3.5" /> Xem
                        </button>
                        <button
                          type="button"
                          onClick={async () => {
                            if (!(await confirm('Xóa ảnh/file chứng từ đang đính kèm?'))) return;
                            await cleanupAttachmentStorageEverywhere({
                              oldDriveFileId: txAttachment.drive_file_id,
                              oldLocalRelPath: txAttachment.local_rel_path,
                              entityId: editingTx?.id
                            });
                            setTxAttachment(undefined);
                            showToast('Đã xóa ảnh/file đính kèm khỏi giao dịch!');
                          }}
                          className="h-9 px-2.5 rounded-lg border border-red-300 bg-red-50 hover:bg-red-100 text-red-700 font-medium inline-flex items-center gap-1"
                        >
                          <Trash2 className="w-3.5 h-3.5" /> Xóa
                        </button>
                      </>
                    )}
                  </div>
                  {txAttachment && <div className="text-[11px] text-forest-700 mt-1 truncate">Đã gắn: {txAttachment.file_name}</div>}
                </div>
              </div>

              <div>
                <label className="block font-medium text-slate-700 mb-1">Ghi chú</label>
                <input value={txNote} onChange={(e) => setTxNote(e.target.value)} placeholder="Ghi chú nguồn gốc, biên bản..." className="w-full h-9 rounded-lg border border-slate-300 px-2.5" />
              </div>
            </div>

            <div className="p-3 bg-forest-50 border-t border-forest-200 flex justify-end gap-2">
              <button type="button" onClick={() => { setOpenTxModal(false); setEditingTx(null); }} className="h-9 px-4 rounded-lg border border-slate-300 bg-white text-xs">Hủy</button>
              <button type="submit" className="h-9 px-4 rounded-lg bg-forest-600 hover:bg-forest-700 text-white text-xs font-medium">
                {editingTx ? 'Lưu điều chỉnh & Tính lại tồn kho' : 'Xác nhận & Cập nhật tồn kho'}
              </button>
            </div>
          </form>
        </div>
      )}

      {/* Linked-Document Audit Modal */}
      {linkAuditModal && (
        <div className="fixed inset-0 z-50 bg-black/50 p-3 grid place-items-center overflow-y-auto">
          <div className="w-full max-w-2xl bg-white rounded-xl shadow-2xl border border-forest-200 overflow-hidden">
            <div className="px-4 py-3 bg-amber-50 border-b border-amber-200 flex items-center justify-between">
              <div className="font-semibold text-amber-950 text-sm">
                Rà soát giấy tờ trùng nhau → Đề xuất biến động liên kết ({linkAuditModal.length})
              </div>
              <button onClick={() => setLinkAuditModal(null)} className="w-8 h-8 grid place-items-center rounded-lg hover:bg-amber-100">
                <X className="w-5 h-5" />
              </button>
            </div>
            <div className="p-4 max-h-[70vh] overflow-y-auto space-y-2.5 text-xs">
              {linkAuditModal.length === 0 ? (
                <div className="p-6 text-center text-slate-500">
                  Không còn đề xuất biến động liên kết nào cần xử lý.
                </div>
              ) : (
                linkAuditModal.map((item) => (
                  <div key={item.id} className="p-3 rounded-lg border border-forest-200 bg-forest-50/40 space-y-2">
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <span className="font-semibold text-forest-900">
                        Chứng từ trùng khớp: <span className="font-mono text-amber-800">{item.docNumber}</span>
                      </span>
                      <span className="text-[11px] text-slate-500">{item.matchedSource}</span>
                    </div>
                    <p className="text-slate-700 leading-relaxed">{item.description}</p>
                    <div className="flex justify-end gap-2">
                      <button
                        onClick={() =>
                          setConfirmSkipState({
                            itemLabel: `Gợi ý liên kết chứng từ "${item.docNumber}"`,
                            warningDetail: 'Liên kết giao dịch này sẽ bị bỏ qua và không được ghép vào hồ sơ.',
                            onConfirm: () =>
                              setLinkAuditModal((prev) => (prev ? prev.filter((x) => x.id !== item.id) : null))
                          })
                        }
                        className="h-8 px-3 rounded border border-slate-300 bg-white text-slate-700"
                      >
                        Bỏ qua
                      </button>
                      <button
                        onClick={() => handleAcceptLinkedSuggestion(item)}
                        className="h-8 px-3 rounded bg-forest-600 hover:bg-forest-700 text-white font-medium"
                      >
                        Chấp nhận liên kết
                      </button>
                    </div>
                  </div>
                ))
              )}
            </div>
            <div className="p-3 bg-forest-50 border-t border-forest-200 flex justify-end">
              <button onClick={() => setLinkAuditModal(null)} className="h-9 px-4 rounded-lg bg-forest-600 text-white text-xs font-medium">
                Đóng
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Document Viewer Modal */}
      {docViewer && (
        <div className="fixed inset-0 z-[60] bg-black/65 p-4 grid place-items-center" onClick={() => setDocViewer(null)}>
          <div className="w-full max-w-2xl bg-white rounded-xl shadow-2xl overflow-hidden" onClick={(e) => e.stopPropagation()}>
            <div className="flex items-center justify-between p-3.5 border-b border-forest-200">
              <div className="font-semibold text-forest-900 text-sm">{docViewer.title}</div>
              <button onClick={() => setDocViewer(null)}><X className="w-5 h-5 text-slate-500" /></button>
            </div>
            <div className="p-4 bg-forest-50">
              {docViewerResolved?.url || docViewer.doc.preview_data_url || docViewer.doc.thumbnail_data_url ? (
                <div className="bg-black/90 rounded-lg grid place-items-center max-h-[55vh] overflow-hidden relative">
                  {docViewerResolved?.mime === 'application/x-pdf-pages' && docViewerResolved.pageUrls?.length ? (
                    <div className="w-full max-h-[55vh] overflow-y-auto bg-slate-900 p-2 space-y-2">
                      <div className="text-center text-[11px] text-slate-300">
                        Bản PDF nén nhẹ xem Offline ({docViewerResolved.pageUrls.length}
                        {docViewerResolved.totalPages && docViewerResolved.totalPages > docViewerResolved.pageUrls.length
                          ? `/${docViewerResolved.totalPages}`
                          : ''}{' '}
                        trang)
                      </div>
                      {docViewerResolved.pageUrls.map((pUrl, idx) => (
                        <div key={idx} className="space-y-1">
                          <img src={pUrl} alt={`Trang ${idx + 1}`} className="w-full rounded bg-white object-contain" />
                          <div className="text-center text-[10px] text-slate-400">Trang {idx + 1}</div>
                        </div>
                      ))}
                    </div>
                  ) : docViewerResolved?.mime === 'application/pdf' || docViewer.doc.file_name?.toLowerCase().endsWith('.pdf') ? (
                    <iframe
                      src={docViewerResolved?.url || docViewer.doc.preview_data_url}
                      title={docViewer.title}
                      className="w-full h-[52vh] bg-white"
                    />
                  ) : (
                    <img
                      src={docViewerResolved?.url || docViewer.doc.preview_data_url || docViewer.doc.thumbnail_data_url}
                      alt={docViewer.title}
                      className="max-h-[55vh] object-contain"
                    />
                  )}
                  {docViewerResolved?.source && docViewerResolved.source !== 'none' && (
                    <span className="absolute top-2 right-2 px-2 py-0.5 rounded bg-black/70 text-white text-[10px]">
                      Nguồn:{' '}
                      {docViewerResolved.source === 'windows_disk'
                        ? 'Ổ cứng Windows'
                        : docViewerResolved.source === 'offline_cache'
                          ? 'Đệm xem Offline'
                          : docViewerResolved.source === 'pending_upload'
                            ? 'Chờ đẩy lên Drive'
                            : docViewerResolved.source === 'google_drive'
                              ? 'Google Drive'
                              : 'Bản lưu máy'}
                    </span>
                  )}
                </div>
              ) : (
                <div className="h-48 rounded-lg border-2 border-dashed border-forest-300 bg-white grid place-items-center text-center text-xs text-slate-600">
                  <div>
                    {docViewer.doc.file_name?.endsWith('.pdf') ? <FileText className="w-9 h-9 mx-auto mb-2 text-forest-500" /> : <ImageIcon className="w-9 h-9 mx-auto mb-2 text-forest-500" />}
                    <div className="font-medium text-forest-900">{docViewer.doc.file_name}</div>
                    {docViewer.doc.local_rel_path && (
                      <div className="text-[11px] text-slate-500 mt-1">{docViewer.doc.local_rel_path}</div>
                    )}
                  </div>
                </div>
              )}
            </div>
            <div className="p-3 border-t border-forest-200 flex justify-end gap-2">
              <a
                href={docViewer.doc.drive_folder_url || docViewer.doc.drive_url || 'https://drive.google.com/drive/my-drive'}
                target="_blank"
                rel="noopener noreferrer"
                className="h-9 px-3 rounded-lg border border-forest-300 text-forest-800 text-xs font-medium inline-flex items-center gap-1.5"
              >
                <ExternalLink className="w-4 h-4" /> Mở trên Drive
              </a>
              <button onClick={() => setDocViewer(null)} className="h-9 px-4 rounded-lg bg-forest-600 text-white text-xs font-medium">Đóng</button>
            </div>
          </div>
        </div>
      )}
      <ConfirmSkipModal state={confirmSkipState} onCancel={() => setConfirmSkipState(null)} />
    </div>
  );
};
