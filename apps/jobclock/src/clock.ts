// pure timer rules, no device calls, so they can be unit tested.

export const GRACE_MS = 10_000;
export const MIN_LOG_MS = 10_000;

export type Kind = 'job' | 'shop';

export const SHOP = 'Shop';
export const JOB_TASKS = ['Prep', 'Fab', 'Finishing', 'Install', 'Drive', 'Design', 'Material Run'] as const;
export const SHOP_TASKS = ['Admin', 'Quoting', 'Clean Up', 'Maintenance', 'Material Run', 'Drive'] as const;

export function tasksFor(kind: Kind): readonly string[] {
  return kind === 'shop' ? SHOP_TASKS : JOB_TASKS;
}

export interface Session {
  job: string;
  task: string;
  kind: Kind;
  // time banked before the current running stretch
  accumulatedMs: number;
  // monotonic ms when the current running stretch began, null while paused
  runningSince: number | null;
  // already sent to the sheet during this sitting (hourly checkpoints, send-to-sheet),
  // so the clock on screen keeps counting up instead of starting over
  loggedMs?: number;
}

// what the timer screen shows: the whole sitting, logged or not
export function shownMs(s: Session, now: number): number {
  return (s.loggedMs ?? 0) + elapsedMs(s, now);
}

export interface Pending {
  session: Session;
  leftAt: number;
  wasRunning: boolean;
}

export interface Entry {
  id: string;
  job: string;
  task: string;
  kind: Kind;
  seconds: number;
  date: string;
  loggedAt: string;
}

export function start(job: string, task: string, kind: Kind, now: number): Session {
  return { job, task, kind, accumulatedMs: 0, runningSince: now };
}

export function elapsedMs(s: Session, now: number): number {
  return s.accumulatedMs + (s.runningSince === null ? 0 : Math.max(0, now - s.runningSince));
}

export function pause(s: Session, now: number): Session {
  if (s.runningSince === null) return s;
  return { ...s, accumulatedMs: elapsedMs(s, now), runningSince: null };
}

export function resume(s: Session, now: number): Session {
  if (s.runningSince !== null) return s;
  return { ...s, runningSince: now };
}

export function togglePause(s: Session, now: number): Session {
  return s.runningSince === null ? resume(s, now) : pause(s, now);
}

export function leave(s: Session, now: number): Pending {
  return { session: pause(s, now), leftAt: now, wasRunning: s.runningSince !== null };
}

export function sameTarget(p: Pending, job: string, task: string): boolean {
  return p.session.job === job && p.session.task === task;
}

export function withinGrace(p: Pending, now: number): boolean {
  return now - p.leftAt <= GRACE_MS;
}

// coming back inside the grace window picks up as if the person never left: the time away counts.
export function reenter(p: Pending, now: number): Session {
  if (!p.wasRunning) return p.session;
  const away = Math.max(0, now - p.leftAt);
  return { ...p.session, accumulatedMs: p.session.accumulatedMs + away, runningSince: now };
}

// a stint shorter than MIN_LOG_MS is treated as an accidental tap and dropped.
export function toEntry(s: Session, now: number, id: string, date: string, loggedAt: string): Entry | null {
  const ms = elapsedMs(s, now);
  if (ms < MIN_LOG_MS) return null;
  return { id, job: s.job, task: s.task, kind: s.kind, seconds: Math.round(ms / 1000), date, loggedAt };
}

export function formatClock(ms: number): string {
  const total = Math.max(0, Math.floor(ms / 1000));
  const h = Math.floor(total / 3600);
  const m = Math.floor((total % 3600) / 60);
  const s = total % 60;
  return `${String(h).padStart(2, '0')}:${String(m).padStart(2, '0')}:${String(s).padStart(2, '0')}`;
}

export function formatHours(seconds: number): string {
  const h = Math.floor(seconds / 3600);
  const m = Math.floor((seconds % 3600) / 60);
  return h > 0 ? `${h}h ${String(m).padStart(2, '0')}m` : `${m}m`;
}

export function newId(): string {
  const bytes = new Uint8Array(8);
  crypto.getRandomValues(bytes);
  return `${Date.now().toString(36)}-${[...bytes].map(b => b.toString(16).padStart(2, '0')).join('')}`;
}
