import React, { useEffect, useRef, useState } from 'react';
import { Calendar } from 'lucide-react';
import { formatDateVN, parseDateVNToISO } from '../utils/formatters';

interface DateInputVNProps {
  value: string; // ISO YYYY-MM-DD (or partial yyyy / mm/yyyy if allowPartial)
  onChange: (val: string) => void;
  className?: string;
  placeholder?: string;
  required?: boolean;
  allowPartial?: boolean;
}

/**
 * Formats raw digits into dd/mm/yyyy automatically as the user types:
 * e.g. "22" -> "22", "221" -> "22/1", "22122026" -> "22/12/2026"
 */
function maskDateDigits(raw: string, prevText: string): string {
  const isDeleting = raw.length < prevText.length;
  // If user pressed Backspace right on a trailing '/', remove the digit before '/' too so cursor never gets stuck!
  let cleaned = raw;
  if (isDeleting && prevText.endsWith('/') && raw === prevText.slice(0, -1)) {
    cleaned = raw.slice(0, -1);
  }
  const digits = cleaned.replace(/\D/g, '').slice(0, 8);
  if (digits.length === 0) return '';
  if (digits.length <= 2) return digits;
  if (digits.length <= 4) return `${digits.slice(0, 2)}/${digits.slice(2)}`;
  return `${digits.slice(0, 2)}/${digits.slice(2, 4)}/${digits.slice(4)}`;
}

/**
 * DateInputVN:
 * - Always displays dd/mm/yyyy regardless of OS/Browser locale
 * - Auto-inserts '/' as the user types consecutive digits (22122026 -> 22/12/2026)
 * - Smooth Backspace across '/' without getting stuck
 * - Optional allowPartial mode for fields accepting yyyy, mm/yyyy, or dd/mm/yyyy
 */
export const DateInputVN: React.FC<DateInputVNProps> = ({
  value,
  onChange,
  className = 'w-full h-9 rounded-lg border border-slate-300 px-2.5 text-xs bg-white',
  placeholder = 'dd/mm/yyyy',
  required,
  allowPartial = false
}) => {
  const [text, setText] = useState(() => (allowPartial ? value : formatDateVN(value)));
  const hiddenPickerRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    setText(allowPartial ? value : formatDateVN(value));
  }, [value, allowPartial]);

  const handleTextChange = (raw: string) => {
    if (allowPartial) {
      // Allow yyyy (4 digits), mm/yyyy (6 digits), or dd/mm/yyyy (8 digits)
      const isDeleting = raw.length < text.length;
      let cleaned = raw;
      if (isDeleting && text.endsWith('/') && raw === text.slice(0, -1)) {
        cleaned = raw.slice(0, -1);
      }
      const digits = cleaned.replace(/\D/g, '').slice(0, 8);
      let formatted = digits;
      if (digits.length > 4 && digits.length <= 6) {
        formatted = `${digits.slice(0, 2)}/${digits.slice(2)}`;
      } else if (digits.length > 6) {
        formatted = `${digits.slice(0, 2)}/${digits.slice(2, 4)}/${digits.slice(4)}`;
      }
      setText(formatted);
      onChange(formatted);
      return;
    }

    const masked = maskDateDigits(raw, text);
    setText(masked);
    if (!masked) {
      onChange('');
      return;
    }
    if (masked.length === 10) {
      const iso = parseDateVNToISO(masked);
      if (iso) onChange(iso);
    }
  };

  const handleBlur = () => {
    if (allowPartial) return;
    if (!text.trim()) {
      onChange('');
      return;
    }
    const iso = parseDateVNToISO(text);
    if (iso) {
      onChange(iso);
      setText(formatDateVN(iso));
    } else {
      setText(formatDateVN(value));
    }
  };

  return (
    <div className="relative flex items-center">
      <input
        type="text"
        inputMode="numeric"
        autoComplete="off"
        required={required}
        value={text}
        onChange={(e) => handleTextChange(e.target.value)}
        onBlur={handleBlur}
        placeholder={placeholder}
        className={`${className} pr-8`}
      />
      <button
        type="button"
        onClick={() => {
          const el = hiddenPickerRef.current;
          if (!el) return;
          if (typeof (el as any).showPicker === 'function') {
            (el as any).showPicker();
          } else {
            el.focus();
            el.click();
          }
        }}
        className="absolute right-1.5 w-6 h-6 grid place-items-center rounded text-slate-500 hover:bg-forest-50 hover:text-forest-700"
        title="Chọn ngày từ lịch (dd/mm/yyyy)"
        tabIndex={-1}
      >
        <Calendar className="w-3.5 h-3.5" />
      </button>
      <input
        ref={hiddenPickerRef}
        type="date"
        value={value && /^\d{4}-\d{2}-\d{2}$/.test(value) ? value : ''}
        onChange={(e) => {
          const iso = e.target.value;
          if (allowPartial) {
            const dmy = formatDateVN(iso);
            onChange(dmy);
            setText(dmy);
          } else {
            onChange(iso);
            setText(formatDateVN(iso));
          }
        }}
        className="sr-only"
        tabIndex={-1}
        aria-hidden="true"
      />
    </div>
  );
};
