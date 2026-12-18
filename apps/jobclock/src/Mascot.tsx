import { useEffect, useState } from 'react';
import blink from './jobo_blink.png';
import idle from './jobo_idle.png';

export type Mood = 'idle' | 'working' | 'paused' | 'worried' | 'happy';

// the shop's star mascot: blinks, bobs, fires a finger gun while the clock runs, dozes when paused.
export default function Mascot({ mood, line, scale = 3 }: { mood: Mood; line: string; scale?: number }) {
  const [closed, setClosed] = useState(false);
  const [pew, setPew] = useState(0);

  useEffect(() => {
    let alive = true;
    const loop = () => {
      if (!alive) return;
      setClosed(true);
      setTimeout(() => alive && setClosed(false), 160);
      setTimeout(loop, 2800 + Math.random() * 2600);
    };
    const t = setTimeout(loop, 1800);
    return () => {
      alive = false;
      clearTimeout(t);
    };
  }, []);

  useEffect(() => {
    if (mood !== 'working' && mood !== 'happy') return;
    const id = setInterval(() => setPew(p => p + 1), mood === 'happy' ? 900 : 6000);
    return () => clearInterval(id);
  }, [mood]);

  const w = 80 * scale;
  const h = 73 * scale;
  const eyesShut = closed || mood === 'paused';

  return (
    <div className="flex flex-col items-center">
      <div className="relative mb-2 max-w-[228px] border-2 border-fg bg-fg px-3 py-1.5 text-center text-[13px] leading-tight text-bg">
        {line}
        <span className="absolute -bottom-[8px] left-1/2 h-0 w-0 -translate-x-1/2 border-x-[7px] border-t-[8px] border-x-transparent border-t-fg" />
      </div>
      <div className="relative" style={{ width: w, height: h }}>
        <img
          src={eyesShut ? blink : idle}
          alt="Lucky Catalog 8 star mascot"
          width={w}
          height={h}
          className={`pixel ${mood === 'working' || mood === 'happy' ? 'bob-fast' : mood === 'paused' ? '' : 'bob'}`}
          style={{ width: w, height: h }}
        />
        {(mood === 'working' || mood === 'happy') && pew > 0 && (
          <div key={pew} className="pew pointer-events-none absolute" style={{ left: w * 0.84, top: h * 0.33 }}>
            <span className="block h-[10px] w-[10px] rotate-45 bg-hazard" />
            <span className="absolute left-[14px] top-[-6px] text-[12px] font-bold text-hazard">PEW</span>
          </div>
        )}
        {mood === 'paused' && (
          <span className="zz pointer-events-none absolute text-[16px] font-bold text-muted" style={{ left: w * 0.55, top: h * 0.12 }}>
            z
          </span>
        )}
        {mood === 'worried' && (
          <span className="pointer-events-none absolute text-[22px] font-bold text-bad" style={{ left: w * 0.62, top: h * 0.02 }}>
            !
          </span>
        )}
      </div>
    </div>
  );
}
