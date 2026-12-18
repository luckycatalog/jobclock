import { useEffect, useState } from 'react';
import blink from './sprites/blink.png';
import idle from './sprites/idle.png';
import pewFrame from './sprites/pew.png';
import rest from './sprites/rest.png';

export type Mood = 'idle' | 'working' | 'paused' | 'worried' | 'happy';

const SW = 130;
const SH = 106;
// where the fingertip sits in the sprite, in sprite pixels
const TIP_X = 111;
const TIP_Y = 58;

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

// the shop's star mascot, traced from the original drawing: finger guns that go pew while the clock runs,
// a nap when paused.
export default function Mascot({ mood, line, scale = 2 }: { mood: Mood; line: string; scale?: number }) {
  const reduced = useReducedMotion();
  const [closed, setClosed] = useState(false);
  const [shot, setShot] = useState(0);
  const [recoil, setRecoil] = useState(false);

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

  // pew pew: a quick double shot, a beat, repeat
  useEffect(() => {
    if ((mood !== 'working' && mood !== 'happy') || reduced) return;
    let alive = true;
    let n = 0;
    let t: ReturnType<typeof setTimeout>;
    const fire = () => {
      if (!alive) return;
      setShot(s => s + 1);
      setRecoil(true);
      setTimeout(() => alive && setRecoil(false), 140);
      n += 1;
      t = setTimeout(fire, n % 2 === 1 ? 320 : mood === 'happy' ? 700 : 2200);
    };
    t = setTimeout(fire, 500);
    return () => {
      alive = false;
      clearTimeout(t);
    };
  }, [mood, reduced]);

  let src = closed ? blink : idle;
  if (recoil && (mood === 'working' || mood === 'happy')) src = pewFrame;
  if (mood === 'paused') src = rest;

  const w = SW * scale;
  const h = SH * scale;
  const motion = reduced
    ? ''
    : mood === 'happy'
      ? 'hop'
      : mood === 'paused'
        ? 'breathe'
        : mood === 'worried'
          ? 'shake'
          : 'bob';
  const shooting = (mood === 'working' || mood === 'happy') && shot > 0 && !reduced;

  return (
    <div className="flex flex-col items-center">
      <div className="relative mb-3 max-w-[236px] border-[3px] border-bg bg-fg px-3 py-2 text-center text-[17px] font-bold leading-tight text-bg">
        {line}
        <span className="absolute -bottom-[11px] left-1/2 h-0 w-0 -translate-x-1/2 border-x-[9px] border-t-[10px] border-x-transparent border-t-fg" />
      </div>
      <div className={`relative ${motion}`} style={{ width: w, height: h }}>
        <img src={src} alt="Lucky Catalog 8 star mascot" width={w} height={h} className="pixel" style={{ width: w, height: h }} />
        {shooting && (
          <div key={shot} className="pew pointer-events-none absolute" style={{ left: (TIP_X + 6) * scale, top: (TIP_Y - 4) * scale }}>
            <span className="block h-[6px] w-[12px] bg-hazard" />
            <span className="absolute left-[-34px] top-[-30px] text-[16px] font-bold text-hazard">PEW</span>
          </div>
        )}
        {mood === 'paused' && !reduced && (
          <>
            <span className="zz pointer-events-none absolute text-[24px] font-bold text-fg" style={{ left: w * 0.5, top: h * 0.06 }}>
              z
            </span>
            <span
              className="zz pointer-events-none absolute text-[17px] font-bold text-fg"
              style={{ left: w * 0.6, top: 0, animationDelay: '1.2s' }}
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
