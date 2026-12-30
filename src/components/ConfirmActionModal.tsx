import React, { useState } from 'react';
import { createPortal } from 'react-dom';
import { AlertTriangle, CheckCircle2, Trash2, X } from 'lucide-react';

export interface ConfirmActionState {
  title: string;
  message: string;
  detail?: string;
  confirmLabel?: string;
  cancelLabel?: string;
  tone?: 'danger' | 'primary' | 'warning';
  onConfirm: () => void | Promise<void>;
}

interface Props {
  state: ConfirmActionState | null;
  onCancel: () => void;
  closeOnConfirm?: boolean;
}

export const ConfirmActionModal: React.FC<Props> = ({ state, onCancel, closeOnConfirm = true }) => {
  const [busy, setBusy] = useState(false);
  if (!state) return null;

  const tone = state.tone || 'primary';
  const headerClass =
    tone === 'danger'
      ? 'bg-red-50 border-red-200 text-red-950'
      : tone === 'warning'
        ? 'bg-amber-50 border-amber-200 text-amber-950'
        : 'bg-forest-50 border-forest-200 text-forest-950';
  const detailClass =
    tone === 'danger'
      ? 'bg-red-50/80 border-red-200 text-red-900'
      : tone === 'warning'
        ? 'bg-amber-50/80 border-amber-200 text-amber-900'
        : 'bg-forest-50/80 border-forest-200 text-forest-900';
  const btnClass =
    tone === 'danger'
      ? 'bg-red-600 hover:bg-red-700 text-white'
      : tone === 'warning'
        ? 'bg-amber-600 hover:bg-amber-700 text-white'
        : 'bg-forest-600 hover:bg-forest-700 text-white';

  const modalNode = (
    <div className="fixed inset-0 z-[9999] bg-black/50 p-3 grid place-items-center">
      <div className="w-full max-w-md bg-white rounded-xl shadow-xl border border-slate-200 overflow-hidden">
        <div className={`px-4 py-3 border-b flex items-center justify-between ${headerClass}`}>
          <h3 className="font-semibold text-sm flex items-center gap-2">
            {tone === 'danger' ? (
              <Trash2 className="w-4 h-4 text-red-600 shrink-0" />
            ) : tone === 'warning' ? (
              <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0" />
            ) : (
              <CheckCircle2 className="w-4 h-4 text-forest-700 shrink-0" />
            )}
            {state.title}
          </h3>
          <button
            type="button"
            disabled={busy}
            onClick={onCancel}
            className="text-slate-500 hover:text-slate-700 disabled:opacity-40"
            aria-label="Đóng"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        <div className="p-4 space-y-2.5 text-xs text-slate-700 leading-relaxed whitespace-pre-line">
          <p className="font-medium text-slate-900">{state.message}</p>
          {state.detail && (
            <div className={`rounded-lg border p-2.5 ${detailClass}`}>{state.detail}</div>
          )}
        </div>

        <div className="px-4 py-3 bg-slate-50 border-t border-slate-200 flex justify-end gap-2">
          <button
            type="button"
            disabled={busy}
            onClick={onCancel}
            className="h-9 px-3.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-xs font-medium text-slate-700 disabled:opacity-40"
          >
            {state.cancelLabel || 'Hủy'}
          </button>
          <button
            type="button"
            disabled={busy}
            onClick={async () => {
              if (busy) return;
              setBusy(true);
              try {
                const fn = state.onConfirm;
                if (closeOnConfirm) onCancel();
                await fn();
              } finally {
                setBusy(false);
              }
            }}
            className={`h-9 px-4 rounded-lg text-xs font-semibold disabled:opacity-50 ${btnClass}`}
          >
            {busy ? 'Đang xử lý...' : state.confirmLabel || 'Xác nhận'}
          </button>
        </div>
      </div>
    </div>
  );

  return typeof document !== 'undefined' ? createPortal(modalNode, document.body) : modalNode;
};
