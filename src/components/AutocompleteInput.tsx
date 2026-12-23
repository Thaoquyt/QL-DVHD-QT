import React, { useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { X } from 'lucide-react';

export interface AutocompleteOption {
  value: string;
  label?: string;
  sublabel?: string;
  badge?: string;
}

export interface SmartAutocompleteProps {
  value: string;
  onChange: (value: string) => void;
  options: Array<string | AutocompleteOption>;
  placeholder?: string;
  className?: string;
  required?: boolean;
  onSelectOption?: (opt: AutocompleteOption) => void;
  clearable?: boolean;
  onEnterNoSelection?: (value: string) => void;
  footerAction?: {
    label: string;
    onClick: () => void;
  };
}

const norm = (s: string) =>
  s
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'd')
    .toLowerCase();

interface DropdownPos {
  top?: number;
  bottom?: number;
  left: number;
  width: number;
}

/**
 * SmartAutocomplete:
 * - Portal-mounted on document.body with position: fixed, zIndex: 9999
 * - Computes coordinates in useLayoutEffect via getBoundingClientRect()
 * - Never renders if !pos || pos.width === 0 (eliminates (0,0) flicker)
 * - Auto-flips upward when bottom space < 220px
 * - Tracks capture-phase scroll & resize across modals/tables
 * - Full keyboard navigation (ArrowUp, ArrowDown, Enter, Escape) + mouse onMouseDown + click-outside close
 */
export const SmartAutocomplete: React.FC<SmartAutocompleteProps> = ({
  value,
  onChange,
  options,
  placeholder,
  className = 'w-full h-9 rounded-lg border border-slate-300 px-2.5 text-xs bg-white',
  required,
  onSelectOption,
  clearable = false,
  onEnterNoSelection,
  footerAction
}) => {
  const containerRef = useRef<HTMLDivElement>(null);
  const inputRef = useRef<HTMLInputElement>(null);
  const dropdownRef = useRef<HTMLDivElement>(null);

  const [open, setOpen] = useState(false);
  const [activeIndex, setActiveIndex] = useState(-1);
  const [pos, setPos] = useState<DropdownPos | null>(null);

  const normalizedOptions: AutocompleteOption[] = useMemo(
    () =>
      options.map((o) =>
        typeof o === 'string'
          ? { value: o, label: o }
          : { value: o.value, label: o.label || o.value, sublabel: o.sublabel, badge: o.badge }
      ),
    [options]
  );

  const filtered = useMemo(() => {
    const q = norm(value.trim());
    return normalizedOptions
      .filter((o) => !q || norm(`${o.label || ''} ${o.sublabel || ''} ${o.badge || ''} ${o.value}`).includes(q))
      .slice(0, 25);
  }, [normalizedOptions, value]);

  const measurePos = () => {
    const el = inputRef.current;
    if (!el) {
      setPos(null);
      return;
    }
    const r = el.getBoundingClientRect();
    if (r.width === 0 && r.height === 0) {
      setPos(null);
      return;
    }
    const spaceBelow = window.innerHeight - r.bottom;
    const placeAbove = spaceBelow < 220 && r.top > spaceBelow;
    setPos({
      left: r.left,
      width: r.width,
      top: placeAbove ? undefined : r.bottom + 4,
      bottom: placeAbove ? window.innerHeight - r.top + 4 : undefined
    });
  };

  useLayoutEffect(() => {
    if (!open) {
      setPos(null);
      return;
    }
    measurePos();
  }, [open, value, filtered.length]);

  useEffect(() => {
    if (!open) return;
    const handleReposition = () => measurePos();
    const handleClickOutside = (e: MouseEvent) => {
      const target = e.target as Node;
      if (
        containerRef.current?.contains(target) ||
        dropdownRef.current?.contains(target)
      ) {
        return;
      }
      setOpen(false);
    };

    window.addEventListener('scroll', handleReposition, true);
    window.addEventListener('resize', handleReposition);
    document.addEventListener('mousedown', handleClickOutside);
    return () => {
      window.removeEventListener('scroll', handleReposition, true);
      window.removeEventListener('resize', handleReposition);
      document.removeEventListener('mousedown', handleClickOutside);
    };
  }, [open]);

  const selectOption = (opt: AutocompleteOption) => {
    onChange(opt.value);
    onSelectOption?.(opt);
    setOpen(false);
    setActiveIndex(-1);
  };

  const handleKeyDown = (e: React.KeyboardEvent<HTMLInputElement>) => {
    if (!open && (e.key === 'ArrowDown' || e.key === 'ArrowUp')) {
      setOpen(true);
      return;
    }
    if (e.key === 'ArrowDown') {
      e.preventDefault();
      if (filtered.length > 0) {
        setActiveIndex((prev) => (prev + 1) % filtered.length);
      }
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      if (filtered.length > 0) {
        setActiveIndex((prev) => (prev <= 0 ? filtered.length - 1 : prev - 1));
      }
    } else if (e.key === 'Enter') {
      if (open && activeIndex >= 0 && activeIndex < filtered.length) {
        e.preventDefault();
        selectOption(filtered[activeIndex]);
      } else if (onEnterNoSelection) {
        e.preventDefault();
        onEnterNoSelection(value);
        setOpen(false);
      }
    } else if (e.key === 'Escape') {
      setOpen(false);
      setActiveIndex(-1);
    }
  };

  const showDropdown = open && pos !== null && pos.width > 0 && (filtered.length > 0 || Boolean(footerAction));

  return (
    <div ref={containerRef} className="relative w-full">
      <input
        ref={inputRef}
        type="text"
        autoComplete="off"
        required={required}
        value={value}
        onChange={(e) => {
          onChange(e.target.value);
          setActiveIndex(-1);
          setOpen(true);
        }}
        onFocus={() => {
          setOpen(true);
        }}
        onKeyDown={handleKeyDown}
        placeholder={placeholder}
        className={`${className} ${clearable && value ? 'pr-7' : ''}`}
      />
      {clearable && value && (
        <button
          type="button"
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => {
            onChange('');
            setActiveIndex(-1);
          }}
          className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700"
          tabIndex={-1}
        >
          <X className="w-3.5 h-3.5" />
        </button>
      )}

      {showDropdown &&
        createPortal(
          <div
            ref={dropdownRef}
            style={{
              position: 'fixed',
              left: pos.left,
              width: Math.max(pos.width, 180),
              top: pos.top,
              bottom: pos.bottom,
              zIndex: 9999
            }}
            className="bg-white border border-forest-300 rounded-lg shadow-2xl max-h-56 overflow-y-auto divide-y divide-forest-50 text-xs"
          >
            {filtered.map((opt, idx) => (
              <button
                key={`${opt.value}-${idx}`}
                type="button"
                onMouseDown={(e) => {
                  e.preventDefault();
                  selectOption(opt);
                }}
                onMouseEnter={() => setActiveIndex(idx)}
                className={`w-full text-left px-2.5 py-2 transition flex items-center gap-2 ${
                  idx === activeIndex ? 'bg-forest-100 text-forest-950' : 'hover:bg-forest-50'
                }`}
              >
                {opt.badge && (
                  <span className="text-[11px] px-2 py-0.5 rounded bg-forest-100 text-forest-800 font-medium shrink-0 max-w-[130px] truncate">
                    {opt.badge}
                  </span>
                )}
                <div className="min-w-0 flex-1">
                  <div className="font-medium text-forest-900 truncate">{opt.label}</div>
                  {opt.sublabel && <div className="text-[11px] text-slate-500 truncate">{opt.sublabel}</div>}
                </div>
              </button>
            ))}
            {footerAction && (
              <button
                type="button"
                onMouseDown={(e) => {
                  e.preventDefault();
                  footerAction.onClick();
                  setOpen(false);
                }}
                className="w-full text-left px-2.5 py-2 bg-forest-50/70 hover:bg-forest-100 text-forest-800 font-semibold"
              >
                {footerAction.label}
              </button>
            )}
          </div>,
          document.body
        )}
    </div>
  );
};

// Backwards-compatible alias
export const AutocompleteInput = SmartAutocomplete;
