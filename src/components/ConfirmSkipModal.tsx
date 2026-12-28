import React from 'react';
import { AlertTriangle, X } from 'lucide-react';

export interface ConfirmSkipState {
  itemLabel: string;
  warningDetail?: string;
  onConfirm: () => void | Promise<void>;
}

interface Props {
  state: ConfirmSkipState | null;
  onCancel: () => void;
}

export const ConfirmSkipModal: React.FC<Props> = ({ state, onCancel }) => {
  if (!state) return null;
  return (
    <div className="fixed inset-0 z-[80] bg-black/50 p-3 grid place-items-center">
      <div className="w-full max-w-md bg-white rounded-xl shadow-xl border border-amber-300 overflow-hidden">
        <div className="px-4 py-3 bg-amber-50 border-b border-amber-200 flex items-center justify-between">
          <h3 className="font-semibold text-amber-950 text-sm flex items-center gap-2">
            <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0" />
            Xác nhận bỏ qua
          </h3>
          <button
            type="button"
            onClick={onCancel}
            className="text-slate-500 hover:text-slate-700"
            aria-label="Đóng"
          >
            <X className="w-5 h-5" />
          </button>
        </div>
        <div className="p-4 space-y-2.5 text-xs text-slate-700 leading-relaxed">
          <p>
            Bạn đang chọn bỏ qua: <b className="text-slate-950">{state.itemLabel}</b>.
          </p>
          <div className="rounded-lg bg-amber-50/80 border border-amber-200 p-2.5 text-amber-900">
            {state.warningDetail ||
              'Lưu ý: Mục đã bỏ qua sẽ KHÔNG được lưu hoặc cập nhật vào hệ thống dữ liệu.'}
          </div>
        </div>
        <div className="px-4 py-3 bg-slate-50 border-t border-slate-200 flex justify-end gap-2">
          <button
            type="button"
            onClick={onCancel}
            className="h-9 px-3.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-xs font-medium text-slate-700"
          >
            Hủy / Quay lại
          </button>
          <button
            type="button"
            onClick={async () => {
              const fn = state.onConfirm;
              onCancel();
              await fn();
            }}
            className="h-9 px-4 rounded-lg bg-amber-600 hover:bg-amber-700 text-white text-xs font-semibold"
          >
            Xác nhận bỏ qua
          </button>
        </div>
      </div>
    </div>
  );
};
