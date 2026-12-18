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
}: {
  value: string;
  onChange: (v: string) => void;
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
      className={`flex h-[50px] items-center justify-center rounded-md bg-[#1d1e20] text-[22px] font-semibold text-fg active:bg-brass active:text-[#1a1712] ${extra}`}
    >
      {label}
    </button>
  );

  return (
    <div className="flex flex-1 flex-col">
      <div className="mt-3 flex h-[58px] items-center rounded-lg border-2 border-brass px-4 text-[28px] font-semibold">
        <span className="truncate">{value}</span>
        <span className="ml-0.5 inline-block h-[30px] w-[3px] animate-pulse bg-brass" />
        {!value && <span className="ml-2 text-[20px] font-normal text-dim">New job name</span>}
      </div>
      <p className="h-[22px] pt-1 text-[14px] text-warn">{error}</p>
      <div className="mt-1 flex flex-col gap-[6px]">
        {ROWS.map(row => (
          <div key={row} className="flex justify-center gap-[6px]">
            {[...row].map(ch => key(ch, () => onChange(typed(value, ch)), 'w-[66px]'))}
          </div>
        ))}
        <div className="flex justify-center gap-[6px]">
          {key('Cancel', onCancel, 'w-[120px] text-[18px] text-muted')}
          {key('-', () => onChange(value.length < MAX_NAME ? value + '-' : value), 'w-[66px]')}
          {key('&', () => onChange(value.length < MAX_NAME ? value + '&' : value), 'w-[66px]')}
          {key('Space', () => onChange(value && !value.endsWith(' ') && value.length < MAX_NAME ? value + ' ' : value), 'w-[200px] text-[18px]')}
          {key('⌫', () => onChange(value.slice(0, -1)), 'w-[90px]')}
          {key('Save', onSave, 'w-[130px] bg-brass text-[20px] text-[#1a1712]')}
        </div>
      </div>
    </div>
  );
}
