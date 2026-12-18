import { useEffect, useState } from 'react';
import blink from './sprites/blink.png';
import idle from './sprites/idle.png';
import rest from './sprites/rest.png';
import workDown from './sprites/work_down.png';
import workMid from './sprites/work_mid.png';
import workUp from './sprites/work_up.png';

export type Mood = 'idle' | 'working' | 'paused' | 'worried' | 'happy';

const SW = 130;
const SH = 106;
// one hammer swing: wind up, come through, strike, recover
const SWING: { src: string; ms: number }[] = [
  { src: workUp, ms: 420 },
  { src: workMid, ms: 110 },
  { src: workDown, ms: 300 },
  { src: workMid, ms: 160 },
];

function useReducedMotion(): boolean {
  const [reduced, setReduced] = useState(() => window.matchMedia?.('(prefers-reduced-motion: reduce)').matches ?? false);
  useEffect(() => {
    const mq = window.matchMedia?.('(prefers-reduced-motion: reduce)');
    if (!mq) return;
    const on = () => setReduced(mq.matches);
    mq.addEventListener('change', on);
    return () => mq.removeEventListener('change', on);
  }, []);
  return reduced;
}

// the shop's star mascot: finger guns while idle, swings a ball peen hammer on the clock, naps when paused.
export default function Mascot({ mood, line, scale = 2 }: { mood: Mood; line: string; scale?: number }) {
  const reduced = useReducedMotion();
  const [closed, setClosed] = useState(false);
  const [beat, setBeat] = useState(0);

  useEffect(() => {
    if (reduced) return;
    let alive = true;
    let t: ReturnType<typeof setTimeout>;
    const loop = () => {
      if (!alive) return;
      setClosed(true);
      setTimeout(() => alive && setClosed(false), 150);
      t = setTimeout(loop, 2600 + Math.random() * 2600);
    };
    t = setTimeout(loop, 1600);
    return () => {
      alive = false;
      clearTimeout(t);
    };
  }, [reduced]);

  useEffect(() => {
    if (mood !== 'working' || reduced) {
      setBeat(0);
      return;
    }
    let i = 0;
    let t: ReturnType<typeof setTimeout>;
    const step = () => {
      setBeat(i);
      const ms = SWING[i % SWING.length]!.ms;
      i += 1;
      // every few swings, a short breather so it reads as working, not vibrating
      t = setTimeout(step, i % (SWING.length * 3) === 0 ? ms + 900 : ms);
    };
    step();
    return () => clearTimeout(t);
  }, [mood, reduced]);

  let src = closed ? blink : idle;
  if (mood === 'working') src = reduced ? workMid : SWING[beat % SWING.length]!.src;
  if (mood === 'paused') src = rest;

  const w = SW * scale;
  const h = SH * scale;
  const motion =
    reduced || mood === 'working' ? '' : mood === 'happy' ? 'hop' : mood === 'paused' ? 'breathe' : mood === 'worried' ? 'shake' : 'bob';

  return (
    <div className="flex flex-col items-center">
      <div className="relative mb-3 max-w-[236px] border-[3px] border-bg bg-fg px-3 py-2 text-center text-[17px] font-bold leading-tight text-bg">
        {line}
        <span className="absolute -bottom-[11px] left-1/2 h-0 w-0 -translate-x-1/2 border-x-[9px] border-t-[10px] border-x-transparent border-t-fg" />
      </div>
      <div className="relative" style={{ width: w, height: h }}>
        <img src={src} alt="Lucky Catalog 8 star mascot" width={w} height={h} className={`pixel ${motion}`} style={{ width: w, height: h }} />
        {mood === 'paused' && !reduced && (
          <>
            <span className="zz pointer-events-none absolute text-[22px] font-bold text-fg" style={{ left: w * 0.5, top: h * 0.08 }}>
              z
            </span>
            <span
              className="zz pointer-events-none absolute text-[16px] font-bold text-fg"
              style={{ left: w * 0.6, top: h * 0.0, animationDelay: '1.2s' }}
            >
              z
            </span>
          </>
        )}
        {mood === 'worried' && (
          <span className="pointer-events-none absolute text-[30px] font-bold text-bad" style={{ left: w * 0.55, top: -h * 0.04 }}>
            !
          </span>
        )}
      </div>
    </div>
  );
}
