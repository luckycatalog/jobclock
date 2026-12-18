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
import Keyboard from './Keyboard';

type Screen = 'jobs' | 'tasks' | 'timer' | 'keyboard';
type RowKind = Kind | 'new';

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
// entries go up as soon as they are logged; this is the background retry and job-list refresh
const SYNC_EVERY_MS = 5 * 60_000;
const SAVE_EVERY_MS = 10_000;
// long stints are logged in hourly slices so the sheet stays current while the clock runs
const CHECKPOINT_MS = 60 * 60_000;
const NEW_JOB = '+ New job';

const mono = () => performance.now();
const norm = (s: string) => s.trim().toLowerCase();

export default function App() {
  const [screen, setScreen] = useState<Screen>('jobs');
  const [jobs, setJobs] = useState<Job[]>([]);
  const [newJobs, setNewJobs] = useState<string[]>([]);
  const [jobIndex, setJobIndex] = useState(1);
  const [taskIndex, setTaskIndex] = useState(0);
  const [session, setSession] = useState<Session | null>(null);
  const [pending, setPending] = useState<Pending | null>(null);
  const [queue, setQueue] = useState<Entry[]>([]);
  const [status, setStatus] = useState('starting');
  const [draft, setDraft] = useState('');
  const [draftError, setDraftError] = useState('');
  const [, setTick] = useState(0);
  const [lastInput, setLastInput] = useState(mono());

  // jobs from the sheet plus ones typed on the device that the sheet has not confirmed yet.
  const allJobs: Job[] = [
    ...jobs,
    ...newJobs.filter(n => !jobs.some(j => norm(j.name) === norm(n))).map(n => ({ name: n, totalSeconds: 0 })),
  ];
  const rows: { name: string; kind: RowKind }[] = [
    { name: NEW_JOB, kind: 'new' },
    ...allJobs.map(j => ({ name: j.name, kind: 'job' as RowKind })),
    { name: SHOP, kind: 'shop' },
  ];
  const safeIndex = Math.min(Math.max(jobIndex, 0), rows.length - 1);
  const row = rows[safeIndex]!;
  const rowKind: Kind = row.kind === 'shop' ? 'shop' : 'job';
  const tasks = tasksFor(rowKind);

  // handlers read the latest values through refs so window listeners stay stable.
  const ref = useRef({ screen, rows, row, tasks, taskIndex, session, pending, queue, newJobs, allJobs, draft });
  ref.current = { screen, rows, row, tasks, taskIndex, session, pending, queue, newJobs, allJobs, draft };
  const syncing = useRef(false);
  const loaded = useRef(false);

  const saveQueue = useCallback((q: Entry[]) => {
    ref.current.queue = q;
    setQueue(q);
    void storePut('queue', q);
  }, []);

  const saveNewJobs = useCallback((n: string[]) => {
    ref.current.newJobs = n;
    setNewJobs(n);
    void storePut('newJobs', n);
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
      const n = ref.current.newJobs;
      setStatus(q.length || n.length ? 'syncing' : 'checking');
      const reply = (await httpJson(url, 'post', { action: 'sync', token, entries: q, newJobs: n })) as SheetReply;
      if (!reply.ok) throw new Error(reply.error ?? 'sheet refused the request');
      if (reply.received?.length) {
        const got = new Set(reply.received);
        saveQueue(ref.current.queue.filter(e => !got.has(e.id)));
      }
      if (reply.jobs) {
        const serverJobs = reply.jobs;
        setJobs(serverJobs);
        void storePut('jobs', serverJobs);
        // the sheet now has these, so stop sending them
        saveNewJobs(ref.current.newJobs.filter(x => !serverJobs.some(j => norm(j.name) === norm(x))));
      }
      setStatus(`synced ${wallNow().toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' })}`);
    } catch (err) {
      setStatus(err instanceof Error ? err.message : 'sync failed');
    } finally {
      syncing.current = false;
    }
  }, [saveNewJobs, saveQueue]);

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

  // load cached state, and log any stint cut short by a reboot or battery swap.
  useEffect(() => {
    if (loaded.current) return;
    loaded.current = true;
    void (async () => {
      await initTime();
      const [cachedJobs, cachedQueue, cachedNew, active] = await Promise.all([
        storeGet<Job[]>('jobs', []),
        storeGet<Entry[]>('queue', []),
        storeGet<string[]>('newJobs', []),
        storeGet<Active | null>('active', null),
      ]);
      setJobs(cachedJobs);
      saveNewJobs(cachedNew);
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
      saveQueue(q);
      void sync();
    })();
    const off = device().config.onChanged(() => void sync());
    const timer = setInterval(() => void sync(), SYNC_EVERY_MS);
    return () => {
      off();
      clearInterval(timer);
    };
  }, [saveNewJobs, saveQueue, sync]);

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

  // bank the stint so a power loss costs seconds, and log an hourly slice of long stints.
  useEffect(() => {
    const id = setInterval(() => {
      const now = mono();
      const s = ref.current.session;
      if (s && elapsedMs(s, now) >= CHECKPOINT_MS) {
        enqueue(toEntry(s, now, newId(), today(), wallNow().toISOString()));
        const rest: Session = { ...s, accumulatedMs: 0, runningSince: s.runningSince === null ? null : now };
        ref.current.session = rest;
        setSession(rest);
      }
      const live = ref.current.session ?? ref.current.pending?.session ?? null;
      if (!live) return;
      const active: Active = { job: live.job, task: live.task, kind: live.kind, ms: elapsedMs(live, now) };
      void storePut('active', active);
    }, SAVE_EVERY_MS);
    return () => clearInterval(id);
  }, [enqueue]);

  const move = useCallback((dir: number) => {
    const { screen: sc, rows: rs, tasks: ts } = ref.current;
    if (sc === 'jobs') setJobIndex(i => Math.min(rs.length - 1, Math.max(0, i + dir)));
    else if (sc === 'tasks') setTaskIndex(t => Math.min(ts.length - 1, Math.max(0, t + dir)));
  }, []);

  const openKeyboard = useCallback(() => {
    setDraft('');
    setDraftError('');
    setScreen('keyboard');
  }, []);

  const startTask = useCallback(
    (ti: number) => {
      const { row: r, tasks: ts, pending: p } = ref.current;
      const task = ts[ti];
      if (!task) return;
      const now = mono();
      const kind: Kind = r.kind === 'shop' ? 'shop' : 'job';
      if (p && sameTarget(p, r.name, task) && withinGrace(p, now)) {
        setSession(reenter(p, now));
      } else {
        if (p) finalize(p);
        setSession(start(r.name, task, kind, now));
      }
      ref.current.pending = null;
      setPending(null);
      setScreen('timer');
    },
    [finalize],
  );

  const select = useCallback(() => {
    const { screen: sc, session: s, taskIndex: ti, row: r } = ref.current;
    const now = mono();
    if (sc === 'jobs') {
      if (r.kind === 'new') {
        openKeyboard();
        return;
      }
      setTaskIndex(0);
      setScreen('tasks');
    } else if (sc === 'tasks') {
      startTask(ti);
    } else if (sc === 'timer' && s) {
      const next = togglePause(s, now);
      setSession(next);
      void storePut('active', { job: next.job, task: next.task, kind: next.kind, ms: elapsedMs(next, now) });
    }
  }, [openKeyboard, startTask]);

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

  const saveDraft = useCallback(() => {
    const name = ref.current.draft.trim().replace(/\s+/g, ' ');
    if (!name) {
      setDraftError('Type a name first');
      return;
    }
    if (norm(name) === norm(SHOP) || name.startsWith('+')) {
      setDraftError('Pick a different name');
      return;
    }
    const existing = ref.current.allJobs.findIndex(j => norm(j.name) === norm(name));
    if (existing >= 0) {
      setJobIndex(existing + 1);
      setScreen('jobs');
      return;
    }
    const next = [...ref.current.newJobs, name];
    saveNewJobs(next);
    // the new job lands at the end of the job list, just above Shop
    setJobIndex(ref.current.allJobs.length + 1);
    setScreen('jobs');
    void sync();
  }, [saveNewJobs, sync]);

  const cancelDraft = useCallback(() => setScreen('jobs'), []);

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (ref.current.screen === 'keyboard') return;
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
      if (ref.current.screen === 'keyboard') return;
      const d = e.deltaX || e.deltaY;
      if (!d) return;
      e.preventDefault();
      setLastInput(mono());
      move(d > 0 ? 1 : -1);
    };
    const onTouch = () => setLastInput(mono());
    window.addEventListener('keydown', onKey);
    window.addEventListener('wheel', onWheel, { passive: false });
    window.addEventListener('pointerdown', onTouch);
    return () => {
      window.removeEventListener('keydown', onKey);
      window.removeEventListener('wheel', onWheel);
      window.removeEventListener('pointerdown', onTouch);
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
  const eyebrow =
    screen === 'jobs'
      ? 'Job Clock'
      : screen === 'keyboard'
        ? 'Add a job'
        : rowKind === 'shop'
          ? 'Shop · not billed'
          : screen === 'tasks'
            ? 'Tasks'
            : 'On the clock';

  return (
    <div className="relative flex h-[480px] w-[800px] flex-col bg-bg px-10 pb-5 pt-6">
      <header className="flex items-baseline justify-between">
        <p className="text-[13px] font-semibold uppercase tracking-[0.3em] text-brass">{eyebrow}</p>
        <p className="text-[13px] text-muted">
          {queue.length ? `${queue.length} waiting · ` : ''}
          {status}
        </p>
      </header>

      {screen === 'jobs' && (
        <List
          items={rows.map(r => ({
            label: r.name,
            detail: r.kind === 'new' ? '' : formatHours(totalFor(r.name)),
            accent: r.kind !== 'job',
          }))}
          index={safeIndex}
          empty={allJobs.length === 0 ? 'No jobs yet. Pick + New job, or add them in your sheet.' : undefined}
          onPick={i => {
            setJobIndex(i);
            const r = rows[i]!;
            if (r.kind === 'new') openKeyboard();
            else {
              setTaskIndex(0);
              setScreen('tasks');
            }
          }}
        />
      )}

      {screen === 'keyboard' && (
        <Keyboard
          value={draft}
          onChange={update => {
            setDraft(v => {
              const next = update(v);
              ref.current.draft = next;
              return next;
            });
            setDraftError('');
          }}
          onSave={saveDraft}
          onCancel={cancelDraft}
          error={draftError}
        />
      )}

      {screen === 'tasks' && (
        <>
          <h1 className="mt-3 truncate text-[30px] font-bold leading-tight">{row.name}</h1>
          <List
            items={tasks.map(t => ({ label: t, detail: '', accent: false }))}
            index={taskIndex}
            compact
            onPick={i => {
              setTaskIndex(i);
              startTask(i);
            }}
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
          <p
            className={`mt-5 text-[18px] font-semibold uppercase tracking-[0.25em] ${session.runningSince === null ? 'text-warn' : 'text-ok'}`}
          >
            {session.runningSince === null ? 'Paused' : 'Running'}
          </p>
          <p className="mt-3 text-[18px] text-muted">
            {session.kind === 'shop' ? 'Shop total' : 'Job total'} {formatHours(totalFor(session.job))}
          </p>
        </div>
      )}

      {pending && (screen === 'tasks' || screen === 'jobs') && (
        <div className="absolute bottom-14 left-10 right-10 rounded-lg border border-brass bg-[#2a2214] px-5 py-3 text-[17px]">
          Stopped {pending.session.task} at {formatClock(pending.session.accumulatedMs)}. Go back in within{' '}
          {Math.max(0, Math.ceil((GRACE_MS - (now - pending.leftAt)) / 1000))}s to resume.
        </div>
      )}

      {screen !== 'keyboard' && (
        <footer className="mt-auto pt-2 text-[14px] text-dim">
          {screen === 'jobs' && 'Turn to choose · Press to open'}
          {screen === 'tasks' && 'Turn to choose · Press to start the clock · Back for jobs'}
          {screen === 'timer' && 'Press to pause or resume · Back to stop'}
        </footer>
      )}

      {dimmed && <div className="pointer-events-none absolute inset-0 bg-black/45" />}
    </div>
  );
}

function List({
  items,
  index,
  empty,
  compact,
  onPick,
}: {
  items: { label: string; detail: string; accent: boolean }[];
  index: number;
  empty?: string;
  compact?: boolean;
  onPick: (i: number) => void;
}) {
  const span = 2;
  const from = Math.max(0, Math.min(index - span, items.length - (span * 2 + 1)));
  const visible = items.slice(from, from + span * 2 + 1);
  return (
    <div className="mt-3 flex flex-1 flex-col justify-center gap-2">
      {empty && <p className="mb-1 text-[16px] text-muted">{empty}</p>}
      {visible.map((item, i) => {
        const at = from + i;
        const selected = at === index;
        return (
          <button
            type="button"
            key={`${item.label}-${at}`}
            onClick={() => onPick(at)}
            className={`flex items-baseline justify-between rounded-lg px-5 text-left ${compact ? 'py-2' : 'py-2.5'} ${
              selected ? 'bg-brass text-[#1a1712]' : 'text-fg'
            }`}
          >
            <span
              className={`truncate ${selected ? 'text-[30px] font-bold' : 'text-[24px] font-medium opacity-70'} ${
                item.accent && !selected ? 'text-brass' : ''
              }`}
            >
              {item.label}
            </span>
            {item.detail && (
              <span className={`ml-4 shrink-0 tabular-nums ${selected ? 'text-[20px] font-semibold' : 'text-[18px] opacity-60'}`}>
                {item.detail}
              </span>
            )}
          </button>
        );
      })}
    </div>
  );
}
