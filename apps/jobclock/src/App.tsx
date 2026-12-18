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
import Mascot, { type Mood } from './Mascot';

type Screen = 'jobs' | 'tasks' | 'timer' | 'keyboard' | 'confirm';
type RowKind = Kind | 'new' | 'sync';
type Confirm = { action: 'delete' | 'done'; job: string };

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

interface MenuItem {
  label: string;
  detail?: string;
  tone?: 'normal' | 'accent' | 'danger' | 'quiet';
}

const DIM_AFTER_MS = 60_000;
// entries go up as soon as they are logged; this is the background retry and job-list refresh
const SYNC_EVERY_MS = 5 * 60_000;
const SAVE_EVERY_MS = 10_000;
// long stints are logged in hourly slices so the sheet stays current while the clock runs
const CHECKPOINT_MS = 60 * 60_000;
const NEW_JOB = '+ New job';
const SYNC_NOW = 'Send to sheet';
const MARK_DONE = 'Mark job done';
const DELETE_JOB = 'Delete job';

const mono = () => performance.now();
const norm = (s: string) => s.trim().toLowerCase();

export default function App() {
  const [screen, setScreen] = useState<Screen>('jobs');
  const [jobs, setJobs] = useState<Job[]>([]);
  const [newJobs, setNewJobs] = useState<string[]>([]);
  const [deleteJobs, setDeleteJobs] = useState<string[]>([]);
  const [doneJobs, setDoneJobs] = useState<string[]>([]);
  const [jobIndex, setJobIndex] = useState(1);
  const [taskIndex, setTaskIndex] = useState(0);
  const [confirm, setConfirm] = useState<Confirm | null>(null);
  const [confirmIndex, setConfirmIndex] = useState(0);
  const [session, setSession] = useState<Session | null>(null);
  const [pending, setPending] = useState<Pending | null>(null);
  const [queue, setQueue] = useState<Entry[]>([]);
  const [status, setStatus] = useState('starting');
  const [statusOk, setStatusOk] = useState(true);
  const [draft, setDraft] = useState('');
  const [draftError, setDraftError] = useState('');
  const [cheer, setCheer] = useState<{ text: string; until: number } | null>(null);
  const [, setTick] = useState(0);
  const [lastInput, setLastInput] = useState(mono());

  // jobs from the sheet plus ones typed on the device, minus ones removed here but not yet confirmed by the sheet.
  const hidden = new Set([...deleteJobs, ...doneJobs].map(norm));
  const allJobs: Job[] = [
    ...jobs,
    ...newJobs.filter(n => !jobs.some(j => norm(j.name) === norm(n))).map(n => ({ name: n, totalSeconds: 0 })),
  ].filter(j => !hidden.has(norm(j.name)));
  const rows: { name: string; kind: RowKind }[] = [
    { name: NEW_JOB, kind: 'new' },
    ...allJobs.map(j => ({ name: j.name, kind: 'job' as RowKind })),
    { name: SHOP, kind: 'shop' },
    { name: SYNC_NOW, kind: 'sync' },
  ];
  const safeIndex = Math.min(Math.max(jobIndex, 0), rows.length - 1);
  const row = rows[safeIndex]!;
  const rowKind: Kind = row.kind === 'shop' ? 'shop' : 'job';
  const tasks = tasksFor(rowKind);
  // a job's task list ends with the job's own actions; shop has none
  const taskMenu: string[] = rowKind === 'job' ? [...tasks, MARK_DONE, DELETE_JOB] : [...tasks];

  const ref = useRef({ screen, rows, row, safeIndex, taskMenu, taskIndex, session, pending, queue, newJobs, deleteJobs, doneJobs, allJobs, draft, confirm, confirmIndex });
  ref.current = { screen, rows, row, safeIndex, taskMenu, taskIndex, session, pending, queue, newJobs, deleteJobs, doneJobs, allJobs, draft, confirm, confirmIndex };
  const syncing = useRef(false);
  const loaded = useRef(false);

  const persistList = useCallback((key: 'newJobs' | 'deleteJobs' | 'doneJobs', list: string[]) => {
    ref.current[key] = list;
    if (key === 'newJobs') setNewJobs(list);
    if (key === 'deleteJobs') setDeleteJobs(list);
    if (key === 'doneJobs') setDoneJobs(list);
    void storePut(key, list);
  }, []);

  const saveQueue = useCallback((q: Entry[]) => {
    ref.current.queue = q;
    setQueue(q);
    void storePut('queue', q);
  }, []);

  const sync = useCallback(async () => {
    if (syncing.current) return;
    const url = await configGet('sheet_url');
    if (!url) {
      setStatus('sheet not set up');
      setStatusOk(false);
      return;
    }
    const token = await configGet('token');
    syncing.current = true;
    try {
      const { queue: q, newJobs: n, deleteJobs: del, doneJobs: done } = ref.current;
      setStatus(q.length || n.length || del.length || done.length ? 'syncing' : 'checking');
      const reply = (await httpJson(url, 'post', {
        action: 'sync',
        token,
        entries: q,
        newJobs: n,
        deleteJobs: del,
        doneJobs: done,
      })) as SheetReply;
      if (!reply.ok) throw new Error(reply.error ?? 'sheet refused the request');
      if (reply.received?.length) {
        const got = new Set(reply.received);
        saveQueue(ref.current.queue.filter(e => !got.has(e.id)));
      }
      // the sheet handled every delete and done it was sent
      persistList('deleteJobs', ref.current.deleteJobs.filter(x => !del.includes(x)));
      persistList('doneJobs', ref.current.doneJobs.filter(x => !done.includes(x)));
      if (reply.jobs) {
        const serverJobs = reply.jobs;
        setJobs(serverJobs);
        void storePut('jobs', serverJobs);
        persistList(
          'newJobs',
          ref.current.newJobs.filter(x => !n.includes(x) && !serverJobs.some(j => norm(j.name) === norm(x))),
        );
      }
      setStatus(`synced ${wallNow().toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' })}`);
      setStatusOk(true);
    } catch (err) {
      setStatus(err instanceof Error ? err.message : 'sync failed');
      setStatusOk(false);
    } finally {
      syncing.current = false;
    }
  }, [persistList, saveQueue]);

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

  const say = useCallback((text: string, ms = 3500) => setCheer({ text, until: mono() + ms }), []);

  // load cached state, and log any stint cut short by a reboot or battery swap.
  useEffect(() => {
    if (loaded.current) return;
    loaded.current = true;
    void (async () => {
      await initTime();
      const [cachedJobs, cachedQueue, cachedNew, cachedDel, cachedDone, active] = await Promise.all([
        storeGet<Job[]>('jobs', []),
        storeGet<Entry[]>('queue', []),
        storeGet<string[]>('newJobs', []),
        storeGet<string[]>('deleteJobs', []),
        storeGet<string[]>('doneJobs', []),
        storeGet<Active | null>('active', null),
      ]);
      setJobs(cachedJobs);
      persistList('newJobs', cachedNew);
      persistList('deleteJobs', cachedDel);
      persistList('doneJobs', cachedDone);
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
  }, [persistList, saveQueue, sync]);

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
    const { screen: sc, rows: rs, taskMenu: tm } = ref.current;
    if (sc === 'jobs') setJobIndex(i => Math.min(rs.length - 1, Math.max(0, i + dir)));
    else if (sc === 'tasks') setTaskIndex(t => Math.min(tm.length - 1, Math.max(0, t + dir)));
    else if (sc === 'confirm') setConfirmIndex(c => Math.min(1, Math.max(0, c + dir)));
  }, []);

  const pushNow = useCallback(() => {
    const now = mono();
    const p = ref.current.pending;
    if (p) {
      ref.current.pending = null;
      setPending(null);
      finalize(p);
    }
    const s = ref.current.session;
    if (s && elapsedMs(s, now) >= 10_000) {
      enqueue(toEntry(s, now, newId(), today(), wallNow().toISOString()));
      const rest: Session = { ...s, accumulatedMs: 0, runningSince: s.runningSince === null ? null : now };
      ref.current.session = rest;
      setSession(rest);
    }
    say('SENT TO SHEET!');
    void sync();
  }, [enqueue, finalize, say, sync]);

  const openKeyboard = useCallback(() => {
    setDraft('');
    setDraftError('');
    setScreen('keyboard');
  }, []);

  const openJob = useCallback(
    (i: number) => {
      const r = ref.current.rows[i];
      if (!r) return;
      setJobIndex(i);
      if (r.kind === 'sync') pushNow();
      else if (r.kind === 'new') openKeyboard();
      else {
        setTaskIndex(0);
        setScreen('tasks');
      }
    },
    [openKeyboard, pushNow],
  );

  const pickTask = useCallback(
    (ti: number) => {
      const { row: r, taskMenu: tm, pending: p } = ref.current;
      const item = tm[ti];
      if (!item) return;
      if (item === MARK_DONE || item === DELETE_JOB) {
        setConfirm({ action: item === DELETE_JOB ? 'delete' : 'done', job: r.name });
        setConfirmIndex(0);
        setScreen('confirm');
        return;
      }
      const now = mono();
      const kind: Kind = r.kind === 'shop' ? 'shop' : 'job';
      if (p && sameTarget(p, r.name, item) && withinGrace(p, now)) {
        setSession(reenter(p, now));
      } else {
        if (p) finalize(p);
        setSession(start(r.name, item, kind, now));
        say("LET'S GO!", 2500);
      }
      ref.current.pending = null;
      setPending(null);
      setScreen('timer');
    },
    [finalize, say],
  );

  const runConfirm = useCallback(
    (choice: number) => {
      const c = ref.current.confirm;
      if (!c) return;
      if (choice === 0) {
        setScreen('tasks');
        return;
      }
      const key = norm(c.job);
      const p = ref.current.pending;
      if (c.action === 'delete') {
        // deleting a job wipes its hours, including ones not yet sent
        saveQueue(ref.current.queue.filter(e => norm(e.job) !== key));
        if (p && norm(p.session.job) === key) {
          ref.current.pending = null;
          setPending(null);
          void storeDelete('active');
        }
        persistList('newJobs', ref.current.newJobs.filter(n => norm(n) !== key));
        persistList('deleteJobs', [...ref.current.deleteJobs.filter(n => norm(n) !== key), c.job]);
        say('GONE. POOF.');
      } else {
        if (p && norm(p.session.job) === key) {
          ref.current.pending = null;
          setPending(null);
          finalize(p);
        }
        persistList('doneJobs', [...ref.current.doneJobs.filter(n => norm(n) !== key), c.job]);
        say('NICE WORK!');
      }
      setConfirm(null);
      setJobIndex(1);
      setScreen('jobs');
      void sync();
    },
    [finalize, persistList, saveQueue, say, sync],
  );

  const select = useCallback(() => {
    const { screen: sc, session: s, taskIndex: ti, confirmIndex: ci, safeIndex: si } = ref.current;
    const now = mono();
    if (sc === 'jobs') openJob(si);
    else if (sc === 'tasks') pickTask(ti);
    else if (sc === 'confirm') runConfirm(ci);
    else if (sc === 'timer' && s) {
      const next = togglePause(s, now);
      setSession(next);
      void storePut('active', { job: next.job, task: next.task, kind: next.kind, ms: elapsedMs(next, now) });
    }
  }, [openJob, pickTask, runConfirm]);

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
    } else if (sc === 'confirm') {
      setScreen('tasks');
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
    // a job deleted earlier can come back under the same name with a clean slate
    persistList('deleteJobs', ref.current.deleteJobs.filter(n => norm(n) !== norm(name)));
    persistList('doneJobs', ref.current.doneJobs.filter(n => norm(n) !== norm(name)));
    persistList('newJobs', [...ref.current.newJobs, name]);
    setJobIndex(ref.current.allJobs.length + 1);
    setScreen('jobs');
    say('NEW JOB! WOO');
    void sync();
  }, [persistList, say, sync]);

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
      } else if (['1', '2', '3', '4'].includes(e.key)) {
        e.preventDefault();
        setLastInput(mono());
        pushNow();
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
  }, [back, move, pushNow, select]);

  const now = mono();
  const queuedFor = (name: string) => queue.filter(e => e.job === name).reduce((a, e) => a + e.seconds, 0);
  const sheetTotal = (name: string) => jobs.find(j => j.name === name)?.totalSeconds ?? 0;
  const pendingFor = (name: string) => (pending && pending.session.job === name ? pending.session.accumulatedMs / 1000 : 0);
  const totalFor = (name: string) =>
    sheetTotal(name) + queuedFor(name) + pendingFor(name) + (session && session.job === name ? elapsedMs(session, now) / 1000 : 0);

  const dimmed = screen === 'timer' && now - lastInput > DIM_AFTER_MS;
  const paused = screen === 'timer' && session?.runningSince === null;
  const cheering = cheer && cheer.until > now ? cheer.text : null;

  let mood: Mood = 'idle';
  let line = 'PICK A JOB!';
  if (screen === 'timer') {
    mood = paused ? 'paused' : 'working';
    line = paused ? 'BREAK TIME... zz' : `${session?.task.toUpperCase() ?? ''} MODE`;
  } else if (screen === 'tasks') line = rowKind === 'shop' ? 'SHOP STUFF?' : "WHAT'S THE TASK?";
  else if (screen === 'confirm') {
    mood = confirm?.action === 'delete' ? 'worried' : 'happy';
    line = confirm?.action === 'delete' ? 'YOU SURE?!' : 'ALL DONE?';
  } else if (pending) line = 'OOPS? 10S TO UNDO';
  if (cheering) {
    line = cheering;
    if (mood === 'idle') mood = 'happy';
  }
  if (screen === 'jobs' && !cheering && !pending) line = allJobs.length ? 'PICK A JOB!' : 'ADD A JOB!';

  const step = screen === 'jobs' || screen === 'keyboard' ? 0 : screen === 'tasks' || screen === 'confirm' ? 1 : 2;
  // one colour for the whole state, big enough to read across the shop
  const state: 'running' | 'paused' | 'danger' | 'idle' =
    screen === 'timer' ? (paused ? 'paused' : 'running') : screen === 'confirm' && confirm?.action === 'delete' ? 'danger' : 'idle';
  const deep = { running: 'bg-ok-deep', paused: 'bg-warn-deep', danger: 'bg-bad-deep', idle: 'bg-idle-deep' }[state];
  const bright = { running: 'bg-ok', paused: 'bg-warn', danger: 'bg-bad', idle: 'bg-panel-2' }[state];
  const banner = { running: 'RUNNING', paused: 'PAUSED', danger: 'CAREFUL', idle: 'READY' }[state];

  return (
    <div className="relative h-[480px] w-[800px] bg-bg">
      {/* the knob sits over the top right of the screen, so that strip only carries the state colour */}
      <div className={`absolute right-0 top-0 h-[434px] w-[100px] ${deep}`}>
        <div className={`absolute bottom-0 left-0 right-0 flex h-[96px] flex-col items-center justify-center gap-1 ${bright}`}>
          <span className={`h-[14px] w-[14px] ${state === 'running' ? 'blink-dot bg-bg' : 'bg-bg'}`} />
          <span className={`text-[15px] font-bold ${state === 'idle' ? 'text-fg' : 'text-bg'}`}>{banner}</span>
        </div>
      </div>

      <div className="absolute left-0 top-0 flex h-[434px] w-[700px] flex-col">
        <header className="flex h-[46px] items-center justify-between pl-4 pr-3">
          <div className="flex items-baseline gap-3">
            <span className="text-[26px] font-bold tracking-wide text-hazard">JOBO</span>
            <span className="text-[14px] text-dim">LUCKY CATALOG 8</span>
          </div>
          <div className={`flex items-center gap-2 text-[14px] ${statusOk ? 'text-muted' : 'text-bad'}`}>
            {queue.length > 0 && <span className="bg-panel-2 px-2 py-0.5 text-hazard">{queue.length} WAITING</span>}
            <span className={`inline-block h-[10px] w-[10px] ${statusOk ? 'bg-ok' : 'blink-dot bg-bad'}`} />
            <span className="max-w-[230px] truncate uppercase">{status}</span>
          </div>
        </header>
        <div className="hazard h-[5px]" />

        {screen === 'keyboard' ? (
          <div className="flex flex-1 flex-col px-4 pb-2 pt-2">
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
          </div>
        ) : (
          <div className="flex flex-1 gap-[10px] overflow-hidden px-[10px] pb-[8px] pt-[8px]">
            <aside className={`plate pegboard flex w-[276px] shrink-0 flex-col overflow-hidden ${deep}`}>
              <div className="flex flex-1 items-center justify-center pt-2">
                <Mascot mood={mood} line={line} />
              </div>
              <div className={`flex h-[40px] shrink-0 items-center justify-center gap-2 ${bright}`}>
                <span className={`inline-block h-[12px] w-[12px] bg-bg ${state === 'running' ? 'blink-dot' : ''}`} />
                <span className={`text-[20px] font-bold ${state === 'idle' ? 'text-fg' : 'text-bg'}`}>{banner}</span>
              </div>
            </aside>

            <main className="plate flex flex-1 flex-col overflow-hidden bg-panel px-4 pb-2 pt-3">
              {screen === 'jobs' && (
                <>
                  <Title text="Jobs" sub={allJobs.length ? `${allJobs.length} ACTIVE` : 'NONE YET'} />
                  <Menu
                    items={rows.map(r => ({
                      label: r.name,
                      detail: r.kind === 'new' || r.kind === 'sync' ? undefined : formatHours(totalFor(r.name)),
                      tone: r.kind === 'new' || r.kind === 'sync' ? 'accent' : r.kind === 'shop' ? 'quiet' : 'normal',
                    }))}
                    index={safeIndex}
                    onPick={openJob}
                  />
                </>
              )}

              {screen === 'tasks' && (
                <>
                  <Title text={row.name} sub={rowKind === 'shop' ? 'NOT BILLED' : formatHours(totalFor(row.name))} />
                  <Menu
                    items={taskMenu.map(t => ({
                      label: t,
                      tone: t === DELETE_JOB ? 'danger' : t === MARK_DONE ? 'accent' : 'normal',
                    }))}
                    index={taskIndex}
                    onPick={i => {
                      setTaskIndex(i);
                      pickTask(i);
                    }}
                  />
                </>
              )}

              {screen === 'confirm' && confirm && (
                <>
                  <Title text={confirm.action === 'delete' ? 'Delete job?' : 'Mark done?'} />
                  <p className="text-[18px] font-bold uppercase text-fg">{confirm.job}</p>
                  <p className="mb-3 mt-1 text-[15px] leading-snug text-muted">
                    {confirm.action === 'delete'
                      ? `ALL ${formatHours(totalFor(confirm.job)).toUpperCase()} LOGGED WILL BE ERASED. CAN'T BE UNDONE.`
                      : 'LEAVES THE LIST. INVOICE DRAFT ON MONDAY. HOURS STAY.'}
                  </p>
                  <Menu
                    items={[
                      { label: confirm.action === 'delete' ? 'Keep it' : 'Not yet', tone: 'normal' },
                      {
                        label: confirm.action === 'delete' ? 'Delete forever' : 'Mark done',
                        tone: confirm.action === 'delete' ? 'danger' : 'accent',
                      },
                    ]}
                    index={confirmIndex}
                    onPick={i => {
                      setConfirmIndex(i);
                      runConfirm(i);
                    }}
                  />
                </>
              )}

              {screen === 'timer' && session && (
                <div className="flex flex-1 flex-col">
                  <Title text={session.job} />
                  <div className="mt-1 flex items-center gap-3">
                    <span className="bg-hazard px-2 py-1 text-[20px] font-bold text-hazard-ink">{session.task.toUpperCase()}</span>
                    {session.kind === 'shop' && <span className="text-[15px] text-muted">NOT BILLED</span>}
                  </div>
                  <p className="mt-5 text-[54px] font-bold leading-none tabular-nums">{formatClock(elapsedMs(session, now))}</p>
                  <HourMeter ms={elapsedMs(session, now)} on={!paused} />
                  <p className="mt-auto pb-1 text-[17px] text-muted">
                    {session.kind === 'shop' ? 'SHOP TOTAL' : 'JOB TOTAL'}{' '}
                    <span className="font-bold text-fg">{formatHours(totalFor(session.job)).toUpperCase()}</span>
                  </p>
                </div>
              )}

              {pending && (screen === 'tasks' || screen === 'jobs') && (
                <div className="mb-1 mt-2 border-[3px] border-hazard bg-[#3a2e0c] px-3 py-2 text-[15px] leading-snug">
                  STOPPED {pending.session.task.toUpperCase()} · PICK IT AGAIN IN{' '}
                  {Math.max(0, Math.ceil((GRACE_MS - (now - pending.leftAt)) / 1000))}S TO RESUME
                </div>
              )}
            </main>
          </div>
        )}
      </div>

      <footer className="absolute bottom-0 left-0 flex h-[46px] w-[800px] items-stretch border-t-[3px] border-edge bg-panel text-[16px]">
        {['Jobs', 'Task', 'Clock'].map((t, i) => (
          <div
            key={t}
            className={`flex w-[150px] items-center justify-center gap-2 ${i === step ? 'border-t-[5px] border-hazard text-hazard' : 'text-dim'}`}
          >
            <span>{i + 1}</span>
            <span className="font-bold uppercase">{t}</span>
          </div>
        ))}
        <div className="flex flex-1 items-center justify-center text-[15px] text-muted">
          {screen === 'timer' ? 'PRESS = PAUSE · BACK = STOP' : screen === 'keyboard' ? 'TAP KEYS · BACK = CANCEL' : 'TOP BUTTONS = SEND TO SHEET'}
        </div>
      </footer>

      {dimmed && <div className="pointer-events-none absolute inset-0 bg-black/40" />}
    </div>
  );
}

function Title({ text, sub }: { text: string; sub?: string }) {
  return (
    <div className="mb-2 flex items-baseline justify-between gap-3 border-b-[3px] border-edge pb-2">
      <h1 className="truncate text-[24px] font-bold uppercase leading-tight">{text}</h1>
      {sub && <span className="shrink-0 text-[15px] uppercase text-muted">{sub}</span>}
    </div>
  );
}

// a 12-segment meter that fills over each hour, so a running clock reads at a glance.
function HourMeter({ ms, on }: { ms: number; on: boolean }) {
  const filled = Math.floor(((ms % 3_600_000) / 3_600_000) * 12);
  return (
    <div className="mt-5 flex gap-[4px]">
      {Array.from({ length: 12 }, (_, i) => (
        <span key={i} className={`h-[16px] flex-1 ${i < filled ? (on ? 'bg-ok' : 'bg-warn') : 'bg-panel-2'}`} />
      ))}
    </div>
  );
}

// a game-style menu: the selection moves a cursor and a highlight bar; text size never changes.
function Menu({ items, index, onPick }: { items: MenuItem[]; index: number; onPick: (i: number) => void }) {
  const span = 2;
  const size = span * 2 + 1;
  const from = Math.max(0, Math.min(index - span, items.length - size));
  const visible = items.slice(from, from + size);
  return (
    <div className="flex flex-1 flex-col gap-[6px]">
      {visible.map((item, i) => {
        const at = from + i;
        const selected = at === index;
        const tone =
          item.tone === 'danger'
            ? selected
              ? 'bg-bad text-bg'
              : 'text-bad'
            : selected
              ? 'bg-hazard text-hazard-ink'
              : item.tone === 'accent'
                ? 'text-hazard'
                : item.tone === 'quiet'
                  ? 'text-muted'
                  : 'text-fg';
        return (
          <button
            type="button"
            key={`${item.label}-${at}`}
            onClick={() => onPick(at)}
            className={`flex h-[46px] shrink-0 items-center gap-2 px-2 text-left text-[23px] font-bold ${tone}`}
          >
            <span className="w-[18px] shrink-0 text-[18px]">{selected ? '▶' : ''}</span>
            <span className="flex-1 truncate uppercase">{item.label}</span>
            {item.detail && <span className="shrink-0 text-[17px] uppercase tabular-nums">{item.detail}</span>}
          </button>
        );
      })}
      <div className="mt-auto flex justify-center gap-4 text-[13px] text-dim">
        {from > 0 && <span>▲ MORE</span>}
        {from + size < items.length && <span>▼ MORE</span>}
      </div>
    </div>
  );
}
