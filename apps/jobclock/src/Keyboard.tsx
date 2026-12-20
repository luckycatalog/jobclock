import { useEffect } from 'react';

const ROWS = ['1234567890', 'QWERTYUIOP', 'ASDFGHJKL', 'ZXCVBNM'];
export const MAX_NAME = 40;

// title case as you type: a letter after a space or at the start is capitalised.
function typed(value: string, ch: string): string {
  if (value.length >= MAX_NAME) return value;
  const startOfWord = value.length === 0 || value.endsWith(' ');
  return value + (startOfWord ? ch.toUpperCase() : ch.toLowerCase());
}

export default function Keyboard({
  value,
  onChange,
  onSave,
  onCancel,
  error,
  placeholder = 'NEW JOB NAME',
}: {
  placeholder?: string;
  value: string;
  onChange: (update: (v: string) => string) => void;
  onSave: () => void;
  onCancel: () => void;
  error: string;
}) {
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        onSave();
      } else if (e.key === 'Escape') {
        e.preventDefault();
        onCancel();
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [onCancel, onSave]);

  const key = (label: string, action: () => void, extra = '') => (
    <button
      type="button"
      key={label}
      onPointerDown={e => {
        e.preventDefault();
        action();
      }}
      className={`flex h-[48px] items-center justify-center rounded-md bg-panel-2 text-[20px] font-bold text-fg active:bg-hazard active:text-[#1a1712] ${extra}`}
    >
      {label}
    </button>
  );

  return (
    <div className="flex flex-1 flex-col">
      <div className="mt-3 flex h-[58px] items-center rounded-lg border-2 border-hazard px-4 text-[28px] font-semibold">
        <span className="truncate">{value}</span>
        <span className="ml-0.5 inline-block h-[30px] w-[3px] animate-pulse bg-hazard" />
        {!value && <span className="ml-2 text-[20px] font-normal text-dim">{placeholder}</span>}
      </div>
      <p className="h-[24px] pt-1 text-[16px] uppercase text-warn">{error}</p>
      <div className="mt-1 flex flex-col gap-[6px]">
        {ROWS.map(row => (
          <div key={row} className="flex justify-center gap-[6px]">
            {[...row].map(ch => key(ch, () => onChange(v => typed(v, ch)), 'w-[60px]'))}
          </div>
        ))}
        <div className="flex justify-center gap-[6px]">
          {key('Cancel', onCancel, 'w-[110px] text-[18px] text-muted')}
          {key('-', () => onChange(v => (v.length < MAX_NAME ? v + '-' : v)), 'w-[60px]')}
          {key('&', () => onChange(v => (v.length < MAX_NAME ? v + '&' : v)), 'w-[60px]')}
          {key('Space', () => onChange(v => (v && !v.endsWith(' ') && v.length < MAX_NAME ? v + ' ' : v)), 'w-[170px] text-[18px]')}
          {key('⌫', () => onChange(v => v.slice(0, -1)), 'w-[80px]')}
          {key('Save', onSave, 'w-[120px] bg-hazard text-[20px] text-[#1a1712]')}
        </div>
      </div>
    </div>
  );
}
