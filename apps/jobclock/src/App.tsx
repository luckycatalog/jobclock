import { useCallback, useEffect, useRef, useState } from 'react';
import {
  GRACE_MS,
  SHOP,
  elapsedMs,
  formatClock,
  formatHours,
  leave,
  newId,
  reenter,
  sameTarget,
  start,
  tasksFor,
  toEntry,
  togglePause,
  withinGrace,
  type Entry,
  type Kind,
  type Pending,
  type Session,
} from './clock';
import { configGet, device, httpJson, initTime, storeDelete, storeGet, storePut, today, wallNow } from './device';

type Screen = 'jobs' | 'tasks' | 'timer';

interface Job {
  name: string;
  totalSeconds: number;
}

interface Active {
  job: string;
  task: string;
  kind: Kind;
  ms: number;
}

interface SheetReply {
  ok?: boolean;
  error?: string;
  received?: string[];
  jobs?: Job[];
}

const DIM_AFTER_MS = 60_000;
const SYNC_EVERY_MS = 60_000;
const SAVE_EVERY_MS = 10_000;

const mono = () => performance.now();

export default function App() {
  const [screen, setScreen] = useState<Screen>('jobs');
  const [jobs, setJobs] = useState<Job[]>([]);
  const [jobIndex, setJobIndex] = useState(0);
  const [taskIndex, setTaskIndex] = useState(0);
  const [session, setSession] = useState<Session | null>(null);
  const [pending, setPending] = useState<Pending | null>(null);
  const [queue, setQueue] = useState<Entry[]>([]);
  const [status, setStatus] = useState('starting');
  const [, setTick] = useState(0);
  const [lastInput, setLastInput] = useState(mono());

  // handlers read the latest values through refs so window listeners stay stable.
  const ref = useRef({ screen, jobs, jobIndex, taskIndex, session, pending, queue });
  ref.current = { screen, jobs, jobIndex, taskIndex, session, pending, queue };
  const syncing = useRef(false);
  const loaded = useRef(false);

  const rows: { name: string; kind: Kind }[] = [
    ...jobs.map(j => ({ name: j.name, kind: 'job' as Kind })),
    { name: SHOP, kind: 'shop' as Kind },
  ];
  const row = rows[Math.min(jobIndex, rows.length - 1)]!;
  const tasks = tasksFor(row.kind);

  const saveQueue = useCallback((q: Entry[]) => {
    setQueue(q);
    void storePut('queue', q);
  }, []);

  const sync = useCallback(async () => {
    if (syncing.current) return;
    const url = await configGet('sheet_url');
    if (!url) {
      setStatus('sheet not set up');
      return;
    }
    const token = await configGet('token');
    syncing.current = true;
    try {
      const q = ref.current.queue;
      let reply: SheetReply;
      if (q.length) {
        setStatus(`syncing ${q.length}`);
        reply = (await httpJson(url, 'post', { action: 'log', token, entries: q })) as SheetReply;
      } else {
        const sep = url.includes('?') ? '&' : '?';
        reply = (await httpJson(`${url}${sep}action=jobs&token=${encodeURIComponent(token)}`, 'get')) as SheetReply;
      }
      if (!reply.ok) throw new Error(reply.error ?? 'sheet refused the request');
      if (reply.received?.length) {
        const got = new Set(reply.received);
        saveQueue(ref.current.queue.filter(e => !got.has(e.id)));
      }
      if (reply.jobs) {
        setJobs(reply.jobs);
        void storePut('jobs', reply.jobs);
      }
      setStatus('synced');
    } catch (err) {
      setStatus(err instanceof Error ? err.message : 'sync failed');
    } finally {
      syncing.current = false;
    }
  }, [saveQueue]);

  const enqueue = useCallback(
    (entry: Entry | null) => {
      if (!entry) return;
      saveQueue([...ref.current.queue, entry]);
      void sync();
    },
    [saveQueue, sync],
  );

  const finalize = useCallback(
    (p: Pending) => {
      enqueue(toEntry(p.session, p.leftAt, newId(), today(), wallNow().toISOString()));
      void storeDelete('active');
    },
    [enqueue],
  );

  // load cached jobs and queue, and log any stint cut short by a reboot or battery swap.
  useEffect(() => {
    if (loaded.current) return;
    loaded.current = true;
    void (async () => {
      await initTime();
      const [cachedJobs, cachedQueue, active] = await Promise.all([
        storeGet<Job[]>('jobs', []),
        storeGet<Entry[]>('queue', []),
        storeGet<Active | null>('active', null),
      ]);
      setJobs(cachedJobs);
      let q = cachedQueue;
      if (active && active.ms >= 10_000) {
        q = [
          ...q,
          {
            id: newId(),
            job: active.job,
            task: active.task,
            kind: active.kind,
            seconds: Math.round(active.ms / 1000),
            date: today(),
            loggedAt: wallNow().toISOString(),
          },
        ];
      }
      if (active) await storeDelete('active');
      ref.current.queue = q;
      saveQueue(q);
      void sync();
    })();
    const off = device().config.onChanged(() => void sync());
    const timer = setInterval(() => void sync(), SYNC_EVERY_MS);
    return () => {
      off();
      clearInterval(timer);
    };
  }, [saveQueue, sync]);

  // a steady tick redraws the clock and expires the grace window.
  useEffect(() => {
    const id = setInterval(() => {
      setTick(t => t + 1);
      const p = ref.current.pending;
      if (p && !withinGrace(p, mono())) {
        ref.current.pending = null;
        setPending(null);
        finalize(p);
      }
    }, 250);
    return () => clearInterval(id);
  }, [finalize]);

  // bank the running stint so a power loss costs at most a few seconds.
  useEffect(() => {
    const id = setInterval(() => {
      const s = ref.current.session ?? ref.current.pending?.session ?? null;
      if (!s) return;
      const active: Active = { job: s.job, task: s.task, kind: s.kind, ms: elapsedMs(s, mono()) };
      void storePut('active', active);
    }, SAVE_EVERY_MS);
    return () => clearInterval(id);
  }, []);

  const move = useCallback((dir: number) => {
    const { screen: sc, jobIndex: ji, jobs: js } = ref.current;
    if (sc === 'jobs') {
      const count = js.length + 1;
      setJobIndex(Math.min(count - 1, Math.max(0, ji + dir)));
    } else if (sc === 'tasks') {
      setTaskIndex(t => Math.min(tasks.length - 1, Math.max(0, t + dir)));
    }
  }, [tasks.length]);

  const select = useCallback(() => {
    const { screen: sc, session: s, pending: p, taskIndex: ti } = ref.current;
    const now = mono();
    if (sc === 'jobs') {
      setTaskIndex(0);
      setScreen('tasks');
    } else if (sc === 'tasks') {
      const task = tasks[ti]!;
      if (p && sameTarget(p, row.name, task) && withinGrace(p, now)) {
        setSession(reenter(p, now));
      } else {
        if (p) finalize(p);
        setSession(start(row.name, task, row.kind, now));
      }
      setPending(null);
      setScreen('timer');
    } else if (sc === 'timer' && s) {
      const next = togglePause(s, now);
      setSession(next);
      void storePut('active', { job: next.job, task: next.task, kind: next.kind, ms: elapsedMs(next, now) });
    }
  }, [finalize, row.kind, row.name, tasks]);

  const back = useCallback(() => {
    const { screen: sc, session: s } = ref.current;
    if (sc === 'timer') {
      if (s) {
        const p = leave(s, mono());
        setPending(p);
        void storePut('active', { job: s.job, task: s.task, kind: s.kind, ms: p.session.accumulatedMs });
      }
      setSession(null);
      setScreen('tasks');
    } else if (sc === 'tasks') {
      setScreen('jobs');
    }
  }, []);

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        setLastInput(mono());
        select();
      } else if (e.key === 'Escape') {
        e.preventDefault();
        setLastInput(mono());
        back();
      }
    };
    const onWheel = (e: WheelEvent) => {
      const d = e.deltaX || e.deltaY;
      if (!d) return;
      e.preventDefault();
      setLastInput(mono());
      move(d > 0 ? 1 : -1);
    };
    window.addEventListener('keydown', onKey);
    window.addEventListener('wheel', onWheel, { passive: false });
    return () => {
      window.removeEventListener('keydown', onKey);
      window.removeEventListener('wheel', onWheel);
    };
  }, [back, move, select]);

  const now = mono();
  const queuedFor = (name: string) => queue.filter(e => e.job === name).reduce((a, e) => a + e.seconds, 0);
  const sheetTotal = (name: string) => jobs.find(j => j.name === name)?.totalSeconds ?? 0;
  const pendingFor = (name: string) => (pending && pending.session.job === name ? pending.session.accumulatedMs / 1000 : 0);
  const totalFor = (name: string) =>
    sheetTotal(name) +
    queuedFor(name) +
    pendingFor(name) +
    (session && session.job === name ? elapsedMs(session, now) / 1000 : 0);

  const dimmed = screen === 'timer' && now - lastInput > DIM_AFTER_MS;

  return (
    <div className="relative flex h-[480px] w-[800px] flex-col bg-bg px-10 pb-6 pt-7">
      <header className="flex items-baseline justify-between">
        <p className="text-[13px] font-semibold uppercase tracking-[0.3em] text-brass">
          {screen === 'jobs' ? 'Job Clock' : screen === 'tasks' ? (row.kind === 'shop' ? 'Shop · not billed' : 'Tasks') : row.kind === 'shop' ? 'Shop · not billed' : 'On the clock'}
        </p>
        <p className="text-[13px] text-muted">
          {queue.length ? `${queue.length} waiting · ` : ''}
          {status}
        </p>
      </header>

      {screen === 'jobs' && (
        <List
          items={rows.map(r => ({
            label: r.name,
            detail: formatHours(totalFor(r.name)),
            accent: r.kind === 'shop',
          }))}
          index={Math.min(jobIndex, rows.length - 1)}
          empty={jobs.length === 0 ? 'No jobs yet. Add them in your Job Clock sheet.' : undefined}
        />
      )}

      {screen === 'tasks' && (
        <>
          <h1 className="mt-3 truncate text-[30px] font-bold leading-tight">{row.name}</h1>
          <List
            items={tasks.map(t => ({ label: t, detail: '', accent: false }))}
            index={taskIndex}
            compact
          />
        </>
      )}

      {screen === 'timer' && session && (
        <div className="flex flex-1 flex-col items-center justify-center text-center">
          <p className="max-w-[700px] truncate text-[26px] font-semibold text-muted">{session.job}</p>
          <p className="mt-1 text-[34px] font-bold text-brass">{session.task}</p>
          <p className="mt-4 font-mono text-[110px] font-bold leading-none tabular-nums">
            {formatClock(elapsedMs(session, now))}
          </p>
          <p className={`mt-5 text-[18px] font-semibold uppercase tracking-[0.25em] ${session.runningSince === null ? 'text-warn' : 'text-ok'}`}>
            {session.runningSince === null ? 'Paused' : 'Running'}
          </p>
          <p className="mt-3 text-[18px] text-muted">
            {session.kind === 'shop' ? 'Shop total' : 'Job total'} {formatHours(totalFor(session.job))}
          </p>
        </div>
      )}

      {pending && screen !== 'timer' && (
        <div className="absolute bottom-16 left-10 right-10 rounded-lg border border-brass bg-brass-soft px-5 py-3 text-[17px]">
          Stopped {pending.session.task} at {formatClock(pending.session.accumulatedMs)}. Go back in within{' '}
          {Math.max(0, Math.ceil((GRACE_MS - (now - pending.leftAt)) / 1000))}s to resume.
        </div>
      )}

      <footer className="mt-auto text-[14px] text-dim">
        {screen === 'jobs' && 'Turn to choose · Press to open'}
        {screen === 'tasks' && 'Turn to choose · Press to start the clock · Back for jobs'}
        {screen === 'timer' && 'Press to pause or resume · Back to stop'}
      </footer>

      {dimmed && <div className="pointer-events-none absolute inset-0 bg-black/45" />}
    </div>
  );
}

function List({
  items,
  index,
  empty,
  compact,
}: {
  items: { label: string; detail: string; accent: boolean }[];
  index: number;
  empty?: string;
  compact?: boolean;
}) {
  const span = compact ? 2 : 2;
  const from = Math.max(0, Math.min(index - span, items.length - (span * 2 + 1)));
  const visible = items.slice(from, from + span * 2 + 1);
  return (
    <div className="mt-4 flex flex-1 flex-col justify-center gap-2">
      {empty && <p className="mb-2 text-[16px] text-muted">{empty}</p>}
      {visible.map((item, i) => {
        const selected = from + i === index;
        return (
          <div
            key={`${item.label}-${from + i}`}
            className={`flex items-baseline justify-between rounded-lg px-5 ${compact ? 'py-2' : 'py-2.5'} ${
              selected ? 'bg-brass text-[#1a1712]' : 'text-fg'
            }`}
          >
            <span className={`truncate ${selected ? 'text-[30px] font-bold' : 'text-[24px] font-medium opacity-70'} ${item.accent && !selected ? 'text-brass' : ''}`}>
              {item.label}
            </span>
            {item.detail && (
              <span className={`ml-4 shrink-0 tabular-nums ${selected ? 'text-[20px] font-semibold' : 'text-[18px] opacity-60'}`}>
                {item.detail}
              </span>
            )}
          </div>
        );
      })}
    </div>
  );
}
