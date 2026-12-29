import React, { createContext, useCallback, useContext, useRef, useState } from 'react';
import { ConfirmActionModal, type ConfirmActionState } from './ConfirmActionModal';

export interface ConfirmOptions {
  title?: string;
  message: string;
  detail?: string;
  confirmLabel?: string;
  cancelLabel?: string;
  tone?: 'danger' | 'primary' | 'warning';
}

export type ConfirmFn = (options: string | ConfirmOptions) => Promise<boolean>;

const ConfirmContext = createContext<ConfirmFn | null>(null);

/**
 * Global confirmation provider backed by ConfirmActionModal.
 * - Replaces all native window.confirm() calls across the app.
 * - Blocks duplicate triggers while a modal is already open.
 */
export const ConfirmProvider: React.FC<{ children: React.ReactNode }> = ({ children }) => {
  const [modalState, setModalState] = useState<ConfirmActionState | null>(null);
  const resolverRef = useRef<((value: boolean) => void) | null>(null);

  const settle = useCallback((result: boolean) => {
    const resolve = resolverRef.current;
    resolverRef.current = null;
    setModalState(null);
    resolve?.(result);
  }, []);

  const confirm = useCallback<ConfirmFn>(
    (input) => {
      if (resolverRef.current) {
        return Promise.resolve(false);
      }
      const opts: ConfirmOptions = typeof input === 'string' ? { message: input } : input;
      const isDanger =
        opts.tone === 'danger' ||
        (!opts.tone &&
          /\b(xóa|xoá|hủy|huỷ|thu hồi|bỏ dòng|xóa mềm)\b/i.test(`${opts.title || ''} ${opts.message}`));
      const tone = opts.tone || (isDanger ? 'danger' : 'primary');

      return new Promise<boolean>((resolve) => {
        resolverRef.current = resolve;
        setModalState({
          title: opts.title || (tone === 'danger' ? 'Xác nhận xóa / hủy bỏ' : 'Xác nhận thao tác'),
          message: opts.message,
          detail: opts.detail,
          confirmLabel: opts.confirmLabel || (tone === 'danger' ? 'Xác nhận xóa' : 'Xác nhận'),
          cancelLabel: opts.cancelLabel || 'Hủy',
          tone,
          onConfirm: () => {
            settle(true);
          }
        });
      });
    },
    [settle]
  );

  return (
    <ConfirmContext.Provider value={confirm}>
      {children}
      <ConfirmActionModal state={modalState} closeOnConfirm={false} onCancel={() => settle(false)} />
    </ConfirmContext.Provider>
  );
};

export function useConfirm(): ConfirmFn {
  const ctx = useContext(ConfirmContext);
  if (!ctx) {
    throw new Error('useConfirm() must be used inside <ConfirmProvider>');
  }
  return ctx;
}
