import { useCallback, useEffect, useRef, useState } from 'react';
import {
  GRACE_MS,
  SHOP,
  elapsedMs,
  shownMs,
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
import { configGet, dayOf, device, endOfLocalDay, httpJson, initTime, storeDelete, storeGet, storePut, today, wallNow } from './device';
import Keyboard, { MAX_NAME } from './Keyboard';
import Mascot, { type Mood } from './Mascot';

type Screen = 'jobs' | 'tasks' | 'timer' | 'keyboard' | 'confirm' | 'price' | 'archive' | 'office' | 'quotes' | 'board';
type RowKind = Kind | 'new' | 'sync' | 'studio' | 'archive' | 'office';
type Confirm = { action: 'delete' | 'done' | 'reopen' | 'archived' | 'paid' | 'close' | 'material' | 'receipt' | 'deposit' | 'quoteDeposit'; job: string; bill?: boolean; what?: string; amount?: number; client?: string; quote?: string };

interface Job {
  name: string;
  totalSeconds: number;
  price?: number;
  extraPrice?: number;
  reopened?: boolean;
  // money still owed on its invoices (a deposit or change order on an active job)
  unpaid?: number;
  unpaidNumbers?: string[];
}

interface ArchivedJob {
  name: string;
  totalSeconds: number;
  price: number;
  completed: number;
  // money still owed on its invoices, and those invoice numbers
  invoiced?: number;
  unpaid?: number;
  unpaidNumbers?: string[];
}

// an unpaid invoice past the overdue days (Settings), from the sheet
interface Overdue {
  number: string;
  job: string;
  client: string;
  amount: number;
  days: number;
}

// a material cost logged on Jobo, waiting to reach the Receipts tab
interface Material {
  id: string;
  job: string;
  amount: number;
  bill: boolean;
  what?: string;
  // 'pending' = a photo or PDF is coming by Siri or email; 'none' = no receipt, the log entry stands in
  receipt?: 'pending' | 'none';
}

// a trip logged on Jobo, waiting to reach the Mileage tab
interface Trip {
  id: string;
  job: string;
  miles: number;
  date: string;
}

interface PriceSet {
  job: string;
  price: number;
}

interface Reopen {
  job: string;
  bill: boolean;
  price: number;
}

// an open quote from the sheet's Documents tab, offered when adding a job
interface Quote {
  number: string;
  job: string;
  client: string;
  amount: number;
  // the deposit the quote asked for (0 = none); paying it on Mark paid makes the job
  deposit?: number;
  depositPct?: number;
}

interface JobQuote {
  job: string;
  quote: string;
}

interface Rename {
  from: string;
  to: string;
}

interface StudioEntry {
  id: string;
  in: string;
  out: string;
  auto: boolean;
}

// what the knob dial is pricing, and where Back goes
interface PriceEdit {
  job: string;
  value: number;
  step: number;
  purpose: 'new' | 'set' | 'reopen' | 'quote' | 'material' | 'change' | 'miles';
}

type OfficeRun = 'report' | 'invoices' | 'job' | 'paid' | 'quotePaid' | 'quote' | 'nudge' | 'change' | 'deposit';
interface OfficeRequest {
  run: OfficeRun;
  job?: string;
  method?: string;
  invoice?: string;
  quote?: { client: string; title: string; price: number; deposit?: number };
  change?: { title: string; price: number };
  percent?: number;
  // quotePaid: the quote whose deposit came in
  quoteNumber?: string;
}
// what picking a job in the list screen does
type PickPurpose = 'archive' | 'invoice' | 'summary' | 'paid' | 'close' | 'overdue' | 'change' | 'deposit' | 'client';
interface PickItem {
  name: string;
  detail?: string;
  invoice?: string;
  quote?: string;
}
type DraftFor = { mode: 'new'; quote: Quote | null } | { mode: 'rename'; job: string } | { mode: 'quoteClient' } | { mode: 'quoteItem'; client: string } | { mode: 'change'; job: string } | { mode: 'material'; job: string; bill: boolean };

interface Active {
  job: string;
  task: string;
  kind: Kind;
  ms: number;
}

// the job board: money owed, overdue, open quotes and this week's hours (from the sheet)
interface Board {
  owed: number;
  owedCount: number;
  overdue: number;
  overdueCount: number;
  quotes: number;
  quoteCount: number;
  weekSeconds: number;
  jobSeconds: number;
  shopSeconds: number;
}
// a client on the sheet's Clients tab, for New quote
interface ClientName {
  name: string;
  detail?: string;
}

interface SheetReply {
  ok?: boolean;
  error?: string;
  received?: string[];
  studio?: string[];
  jobs?: Job[];
  archive?: ArchivedJob[];
  ran?: OfficeRun;
  invoices?: number;
  requested?: number;
  made?: string[];
  problems?: string[];
  invoiceError?: string;
  already?: string;
  quotes?: Quote[];
  overdue?: Overdue[];
  board?: Board | null;
  clients?: ClientName[];
  materials?: string[];
  miles?: string[];
  closed?: string[];
}

// what the mascot says after the other Office runs
function officeCheer(run: OfficeRun, reply: SheetReply): string {
  const made = reply.made?.[reply.made.length - 1];
  const problem = reply.problems?.[0] ?? '';
  if (run === 'job') return problem ? 'COULD NOT MAKE IT' : 'JOB FILE EMAILED!';
  if (run === 'paid' || run === 'quotePaid') {
    if (made) return run === 'quotePaid' ? `JOB MADE! ${made} EMAILED` : `PAID! ${made} EMAILED`;
    if (reply.already) return 'ALREADY PAID';
    return /invoic/i.test(problem) ? 'INVOICE IT FIRST' : 'COULD NOT DO IT';
  }
  if (run === 'quote') return made ? `${made} EMAILED!` : 'COULD NOT MAKE IT';
  if (run === 'change' || run === 'deposit') {
    if (made) return `${made} EMAILED!`;
    if (/client/i.test(problem)) return 'NEEDS CLIENT NAME';
    if (/price/i.test(problem)) return 'SET A PRICE FIRST';
    return 'COULD NOT MAKE IT';
  }
  if (run === 'nudge') {
    if (made) return /email/i.test(problem) ? 'DRAFT IN GMAIL. ADD THEIR EMAIL' : 'REMINDER IN GMAIL DRAFTS';
    return /paid/i.test(problem) ? 'ALREADY PAID' : 'COULD NOT DO IT';
  }
  return 'DONE!';
}

// what the mascot says after Office > Invoice a job
function invoiceCheer(reply: SheetReply): string {
  if (reply.made?.length) return `${reply.made[reply.made.length - 1]} EMAILED!`;
  const problem = reply.problems?.[0] ?? '';
  if (/client/i.test(problem)) return 'NEEDS CLIENT NAME';
  if (/price/i.test(problem)) return 'NEEDS A PRICE';
  if (reply.invoiceError) return 'ERROR, RETRYING';
  if (reply.already) return `RESENT ${reply.already}`;
  return 'NOTHING TO INVOICE';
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
const SET_PRICE = 'Set price';
const RENAME_JOB = 'Rename job';
const NO_QUOTE = 'No quote';
const ARCHIVE = 'Archive';
const OFFICE = 'Office';
const STEPS = [1, 10, 50, 500];
const ADD_MATERIAL = 'Add material';
const LOG_MILES = 'Log miles';
const DEPOSIT_PERCENTS = [25, 33, 50, 100];
const OFFICE_ITEMS: { label: string; action: 'report' | 'quote' | 'board' | PickPurpose }[] = [
  { label: 'Job board', action: 'board' },
  { label: 'Invoice a job', action: 'invoice' },
  { label: 'Mark paid', action: 'paid' },
  { label: 'Change order', action: 'change' },
  { label: 'Deposit', action: 'deposit' },
  { label: 'Week summary', action: 'report' },
  { label: 'Job file', action: 'summary' },
  { label: 'New quote', action: 'quote' },
  { label: 'Overdue', action: 'overdue' },
  { label: 'Close a job', action: 'close' },
];
const PAY_METHODS = ['Zelle', 'Venmo', 'Wire', 'Cash', 'Check', 'Card'];
const CONFIRM_OPTIONS: Record<Confirm['action'], string[]> = {
  delete: ['Keep it', 'Delete forever'],
  done: ['Not yet', 'Mark done'],
  reopen: ['Cancel', 'Reopen, free', 'Reopen + bill'],
  archived: ['Back', 'Make invoice', 'Job file', 'Reopen job'],
  paid: PAY_METHODS,
  close: ['Keep it', 'Close job'],
  material: ['In the price', 'Add to invoice'],
  receipt: ['Will send it', 'No receipt'],
  deposit: DEPOSIT_PERCENTS.map(p => (p === 100 ? 'Pay in full' : `${p}% deposit`)),
  quoteDeposit: ['No deposit', ...DEPOSIT_PERCENTS.map(p => (p === 100 ? 'Pay in full' : `${p}% deposit`))],
};
const PICK_TITLE: Record<PickPurpose, string> = {
  archive: 'Archive',
  invoice: 'Invoice a job',
  summary: 'Job file',
  paid: 'Mark paid',
  close: 'Close a job',
  overdue: 'Overdue',
  change: 'Change order',
  deposit: 'Deposit',
  client: 'New quote',
};
const PICK_LINE: Record<PickPurpose, string> = {
  archive: 'REOPEN A JOB?',
  invoice: 'INVOICE WHICH JOB?',
  summary: 'FILE FOR WHICH JOB?',
  paid: 'WHO PAID?',
  close: 'PUT WHICH ONE AWAY?',
  overdue: 'NUDGE WHO?',
  change: 'EXTRA FOR WHICH JOB?',
  deposit: 'DEPOSIT FOR WHICH?',
  client: 'WHO IS IT FOR?',
};
const PICK_EMPTY: Record<PickPurpose, string> = {
  archive: 'JOBS YOU MARK DONE SHOW UP HERE.',
  invoice: 'JOBS YOU MARK DONE SHOW UP HERE.',
  summary: 'NO JOBS YET.',
  paid: 'NO UNPAID INVOICES.',
  close: 'NOTHING IN THE ARCHIVE.',
  overdue: 'NOTHING OVERDUE. NICE.',
  change: 'NO JOBS YET.',
  deposit: 'NO JOBS YET.',
  client: 'NO CLIENTS YET.',
};
const PICK_PRESS: Record<PickPurpose, string> = {
  archive: 'REOPEN',
  invoice: 'INVOICE',
  summary: 'JOB FILE',
  paid: 'PICK',
  close: 'PICK',
  overdue: 'DRAFT',
  change: 'PICK',
  deposit: 'PICK',
  client: 'PICK',
};

const money = (n: number) => `$${Math.round(n).toLocaleString('en-US')}`;
const clockHM = (ms: number) => {
  const m = Math.max(0, Math.floor(ms / 60_000));
  return `${Math.floor(m / 60)}:${String(m % 60).padStart(2, '0')}`;
};

const mono = () => performance.now();
const norm = (s: string) => s.trim().toLowerCase();

export default function App() {
  const [screen, setScreen] = useState<Screen>('jobs');
  const [jobs, setJobs] = useState<Job[]>([]);
  const [newJobs, setNewJobs] = useState<string[]>([]);
  const [deleteJobs, setDeleteJobs] = useState<string[]>([]);
  const [doneJobs, setDoneJobs] = useState<string[]>([]);
  const [prices, setPrices] = useState<PriceSet[]>([]);
  const [reopenJobs, setReopenJobs] = useState<Reopen[]>([]);
  const [archive, setArchive] = useState<ArchivedJob[]>([]);
  const [quotes, setQuotes] = useState<Quote[]>([]);
  const [jobQuotes, setJobQuotes] = useState<JobQuote[]>([]);
  const [renames, setRenames] = useState<Rename[]>([]);
  const [quoteIndex, setQuoteIndex] = useState(0);
  const [overdue, setOverdue] = useState<Overdue[]>([]);
  const [board, setBoard] = useState<Board | null>(null);
  const [clients, setClients] = useState<ClientName[]>([]);
  const [materials, setMaterials] = useState<Material[]>([]);
  const [trips, setTrips] = useState<Trip[]>([]);
  const [closeJobs, setCloseJobs] = useState<string[]>([]);
  const [materialAmount, setMaterialAmount] = useState(0);
  // what the keyboard is for: a new job (maybe from a quote), renaming one, or a new quote's client and item
  const [draftFor, setDraftFor] = useState<DraftFor>({ mode: 'new', quote: null });
  const [studioIn, setStudioIn] = useState<string | null>(null);
  const [studioQueue, setStudioQueue] = useState<StudioEntry[]>([]);
  const [priceEdit, setPriceEdit] = useState<PriceEdit | null>(null);
  const [archiveIndex, setArchiveIndex] = useState(0);
  const [officeIndex, setOfficeIndex] = useState(0);
  const [pickPurpose, setPickPurpose] = useState<PickPurpose>('archive');
  const [jobIndex, setJobIndex] = useState(2);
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
  const fromArchive = reopenJobs.map(r => archive.find(a => norm(a.name) === norm(r.job)) ?? { name: r.job, totalSeconds: 0 });
  const allJobs: Job[] = [
    ...jobs,
    ...newJobs.filter(n => !jobs.some(j => norm(j.name) === norm(n))).map(n => ({ name: n, totalSeconds: 0 })),
    ...fromArchive.filter(a => !jobs.some(j => norm(j.name) === norm(a.name))).map(a => ({ name: a.name, totalSeconds: a.totalSeconds, reopened: true })),
  ].filter(j => !hidden.has(norm(j.name)));
  const archived = archive.filter(
    a => !reopenJobs.some(r => norm(r.job) === norm(a.name)) && !allJobs.some(j => norm(j.name) === norm(a.name)) && !closeJobs.some(c => norm(c) === norm(a.name)),
  );
  const now = mono();
  const queuedFor = (name: string) => queue.filter(e => e.job === name).reduce((a, e) => a + e.seconds, 0);
  const sheetTotal = (name: string) => jobs.find(j => j.name === name)?.totalSeconds ?? 0;
  const pendingFor = (name: string) => (pending && pending.session.job === name ? pending.session.accumulatedMs / 1000 : 0);
  const totalFor = (name: string) =>
    sheetTotal(name) + queuedFor(name) + pendingFor(name) + (session && session.job === name ? elapsedMs(session, now) / 1000 : 0);
  // a price set here wins until the sheet has it
  const priceOf = (name: string): number | undefined =>
    prices.find(p => norm(p.job) === norm(name))?.price ?? (jobs.find(j => norm(j.name) === norm(name))?.price || undefined);
  const hoursOf = (j: { name: string; totalSeconds: number }) => formatHours(totalFor(j.name) || j.totalSeconds);
  const priced = (a: ArchivedJob) => priceOf(a.name) ?? a.price;
  // the list screen: done jobs (or every job for a job file, or overdue invoices), each with one short detail so long names fit
  const pickList: PickItem[] =
    pickPurpose === 'summary'
      ? [...allJobs, ...archived].map(j => ({ name: j.name, detail: hoursOf(j) }))
      : pickPurpose === 'change' || pickPurpose === 'deposit'
        ? [...allJobs.map(j => ({ name: j.name, price: priceOf(j.name) })), ...archived.map(a => ({ name: a.name, price: priced(a) }))].map(j => ({
            name: j.name,
            detail: j.price ? money(j.price) : 'NO PRICE',
          }))
      : pickPurpose === 'client'
        ? [{ name: '+ New client', detail: '' }, ...clients.map(c => ({ name: c.name, detail: c.detail }))]
      : pickPurpose === 'overdue'
        ? overdue.map(o => ({ name: o.job || o.client || o.number, detail: `${o.days} DAYS`, invoice: o.number }))
        : pickPurpose === 'paid'
          ? [
              ...[...allJobs, ...archived].filter(a => (a.unpaid ?? 0) > 0).map(a => ({ name: a.name, detail: money(a.unpaid ?? 0) })),
              // quotes still waiting on their deposit: paying one makes the job too
              ...quotes.filter(q => (q.deposit ?? 0) > 0 && !jobQuotes.some(j => j.quote === q.number)).map(q => ({ name: q.job || q.client || q.number, detail: 'QUOTE', quote: q.number })),
            ]
          : pickPurpose === 'close'
            ? archived.map(a => ({ name: a.name, detail: (a.unpaid ?? 0) > 0 ? 'UNPAID' : a.invoiced ? 'PAID' : 'NO INVOICE' }))
            : pickPurpose === 'invoice'
              ? archived.map(a => ({ name: a.name, detail: priced(a) ? money(priced(a)!) : 'NO PRICE' }))
              : archived.map(a => ({ name: a.name, detail: `${priced(a) ? `${money(priced(a)!)} · ` : ''}${hoursOf(a)}` }));
  const archivedJob = (name: string) => archive.find(a => norm(a.name) === norm(name));
  const rows: { name: string; kind: RowKind }[] = [
    { name: studioIn ? 'Clock out' : 'Clock in', kind: 'studio' },
    { name: NEW_JOB, kind: 'new' },
    ...allJobs.map(j => ({ name: j.name, kind: 'job' as RowKind })),
    { name: SHOP, kind: 'shop' },
    { name: ARCHIVE, kind: 'archive' },
    { name: OFFICE, kind: 'office' },
    { name: SYNC_NOW, kind: 'sync' },
  ];
  const safeIndex = Math.min(Math.max(jobIndex, 0), rows.length - 1);
  const row = rows[safeIndex]!;
  const rowKind: Kind = row.kind === 'shop' ? 'shop' : 'job';
  const tasks = tasksFor(rowKind);
  // a job's task list ends with the job's own actions; shop has none
  const taskMenu: string[] = rowKind === 'job' ? [...tasks, ADD_MATERIAL, LOG_MILES, SET_PRICE, RENAME_JOB, MARK_DONE, DELETE_JOB] : [...tasks, LOG_MILES];
  // quotes not yet picked for a job on this device
  const openQuotes = quotes.filter(q => !jobQuotes.some(j => j.quote === q.number));

  const ref = useRef({ screen, rows, row, safeIndex, taskMenu, taskIndex, session, pending, queue, newJobs, deleteJobs, doneJobs, allJobs, draft, confirm, confirmIndex, prices, reopenJobs, studioIn, studioQueue, priceEdit, archived, archiveIndex, officeIndex, jobs, pickPurpose, pickList: [] as PickItem[], openQuotes, quoteIndex, jobQuotes, renames, draftFor, materials, closeJobs, materialAmount, trips, clients });
  ref.current = { screen, rows, row, safeIndex, taskMenu, taskIndex, session, pending, queue, newJobs, deleteJobs, doneJobs, allJobs, draft, confirm, confirmIndex, prices, reopenJobs, studioIn, studioQueue, priceEdit, archived, archiveIndex, officeIndex, jobs, pickPurpose, pickList, openQuotes, quoteIndex, jobQuotes, renames, draftFor, materials, closeJobs, materialAmount, trips, clients };
  const syncing = useRef(false);
  const officeRun = useRef<OfficeRequest | null>(null);
  const syncRef = useRef<(() => Promise<void>) | null>(null);
  const wheelAt = useRef({ at: 0, streak: 0 });
  const loaded = useRef(false);

  const persistList = useCallback((key: 'newJobs' | 'deleteJobs' | 'doneJobs' | 'closeJobs', list: string[]) => {
    ref.current[key] = list;
    if (key === 'newJobs') setNewJobs(list);
    if (key === 'deleteJobs') setDeleteJobs(list);
    if (key === 'doneJobs') setDoneJobs(list);
    if (key === 'closeJobs') setCloseJobs(list);
    void storePut(key, list);
  }, []);

  const savePrices = useCallback((list: PriceSet[]) => {
    ref.current.prices = list;
    setPrices(list);
    void storePut('prices', list);
  }, []);
  const saveReopens = useCallback((list: Reopen[]) => {
    ref.current.reopenJobs = list;
    setReopenJobs(list);
    void storePut('reopenJobs', list);
  }, []);
  const saveJobQuotes = useCallback((list: JobQuote[]) => {
    ref.current.jobQuotes = list;
    setJobQuotes(list);
    void storePut('jobQuotes', list);
  }, []);
  const saveRenames = useCallback((list: Rename[]) => {
    ref.current.renames = list;
    setRenames(list);
    void storePut('renameJobs', list);
  }, []);
  const saveMaterials = useCallback((list: Material[]) => {
    ref.current.materials = list;
    setMaterials(list);
    void storePut('materials', list);
  }, []);
  const saveTrips = useCallback((list: Trip[]) => {
    ref.current.trips = list;
    setTrips(list);
    void storePut('trips', list);
  }, []);
  const saveStudioQueue = useCallback((list: StudioEntry[]) => {
    ref.current.studioQueue = list;
    setStudioQueue(list);
    void storePut('studioQueue', list);
  }, []);
  const saveStudioIn = useCallback((iso: string | null) => {
    ref.current.studioIn = iso;
    setStudioIn(iso);
    if (iso) void storePut('studioIn', iso);
    else void storeDelete('studioIn');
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
      const { queue: q, newJobs: n, deleteJobs: del, doneJobs: done, prices: pr, reopenJobs: ro, studioQueue: st, jobQuotes: jq, renames: rn, materials: mt, closeJobs: cl, trips: tr } = ref.current;
      const run = officeRun.current;
      setStatus(
        run
          ? 'working on it'
          : q.length || n.length || del.length || done.length || pr.length || ro.length || st.length || jq.length || rn.length || mt.length || cl.length || tr.length
            ? 'syncing'
            : 'checking',
      );
      const reply = (await httpJson(
        url,
        'post',
        {
          action: 'sync',
          token,
          entries: q,
          newJobs: n,
          deleteJobs: del,
          doneJobs: done,
          prices: pr,
          reopenJobs: ro,
          studio: st,
          jobQuotes: jq,
          renameJobs: rn,
          materials: mt,
          miles: tr,
          closeJobs: cl,
          run: run?.run,
          job: run?.job,
          method: run?.method,
          invoice: run?.invoice,
          quote: run?.quote,
          quoteNumber: run?.quoteNumber,
          change: run?.change,
          percent: run?.percent,
        },
        run ? 90_000 : 20_000,
      )) as SheetReply;
      if (!reply.ok) throw new Error(reply.error ?? 'sheet refused the request');
      if (reply.received?.length) {
        const got = new Set(reply.received);
        saveQueue(ref.current.queue.filter(e => !got.has(e.id)));
      }
      // the sheet handled every delete, done, price and reopen it was sent
      persistList('deleteJobs', ref.current.deleteJobs.filter(x => !del.includes(x)));
      persistList('doneJobs', ref.current.doneJobs.filter(x => !done.includes(x)));
      savePrices(ref.current.prices.filter(x => !pr.includes(x)));
      saveReopens(ref.current.reopenJobs.filter(x => !ro.includes(x)));
      saveJobQuotes(ref.current.jobQuotes.filter(x => !jq.includes(x)));
      saveRenames(ref.current.renames.filter(x => !rn.includes(x)));
      if (reply.materials?.length) {
        const got = new Set(reply.materials);
        saveMaterials(ref.current.materials.filter(m => !got.has(m.id)));
      }
      if (reply.miles?.length) {
        const got = new Set(reply.miles);
        saveTrips(ref.current.trips.filter(t => !got.has(t.id)));
      }
      if (reply.closed) persistList('closeJobs', ref.current.closeJobs.filter(x => !cl.includes(x)));
      if (reply.overdue) {
        setOverdue(reply.overdue);
        void storePut('overdue', reply.overdue);
      }
      if (reply.board) {
        setBoard(reply.board);
        void storePut('board', reply.board);
      }
      if (reply.clients) {
        setClients(reply.clients);
        void storePut('clients', reply.clients);
      }
      if (reply.quotes) {
        setQuotes(reply.quotes);
        void storePut('quotes', reply.quotes);
      }
      if (reply.studio?.length) {
        const got = new Set(reply.studio);
        saveStudioQueue(ref.current.studioQueue.filter(e => !got.has(e.id)));
      }
      if (reply.archive) {
        setArchive(reply.archive);
        void storePut('archive', reply.archive);
      }
      if (run && reply.ran === run.run) {
        officeRun.current = null;
        const text = run.run === 'report' ? 'CHECK YOUR EMAIL!' : run.run === 'invoices' ? invoiceCheer(reply) : officeCheer(run.run, reply);
        setCheer({ text, until: mono() + 5000 });
      }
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
      const run = officeRun.current;
      if (run) {
        // the sheet usually finishes a slow run anyway: never send it twice, just look again soon
        officeRun.current = null;
        setStatus('still working on the sheet');
        setStatusOk(true);
        setCheer({ text: 'STILL WORKING. CHECK EMAIL SOON', until: mono() + 6000 });
        setTimeout(() => void syncRef.current?.(), 60_000);
      } else {
        setStatus(err instanceof Error ? err.message : 'sync failed');
        setStatusOk(false);
      }
    } finally {
      syncing.current = false;
    }
  }, [persistList, savePrices, saveQueue, saveReopens, saveStudioQueue, saveJobQuotes, saveRenames, saveMaterials, saveTrips]);

  syncRef.current = sync;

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
      const [cachedQuotes, cachedJobQuotes, cachedRenames, cachedOverdue, cachedMaterials, cachedClose] = await Promise.all([
        storeGet<Quote[]>('quotes', []),
        storeGet<JobQuote[]>('jobQuotes', []),
        storeGet<Rename[]>('renameJobs', []),
        storeGet<Overdue[]>('overdue', []),
        storeGet<Material[]>('materials', []),
        storeGet<string[]>('closeJobs', []),
      ]);
      saveTrips(await storeGet<Trip[]>('trips', []));
      setQuotes(cachedQuotes);
      setOverdue(cachedOverdue);
      setBoard(await storeGet<Board | null>('board', null));
      setClients(await storeGet<ClientName[]>('clients', []));
      saveMaterials(cachedMaterials);
      persistList('closeJobs', cachedClose);
      saveJobQuotes(cachedJobQuotes);
      saveRenames(cachedRenames);
      const [cachedJobs, cachedQueue, cachedNew, cachedDel, cachedDone, active, cachedPrices, cachedReopens, cachedArchive, cachedIn, cachedStudio] =
        await Promise.all([
          storeGet<Job[]>('jobs', []),
          storeGet<Entry[]>('queue', []),
          storeGet<string[]>('newJobs', []),
          storeGet<string[]>('deleteJobs', []),
          storeGet<string[]>('doneJobs', []),
          storeGet<Active | null>('active', null),
          storeGet<PriceSet[]>('prices', []),
          storeGet<Reopen[]>('reopenJobs', []),
          storeGet<ArchivedJob[]>('archive', []),
          storeGet<string | null>('studioIn', null),
          storeGet<StudioEntry[]>('studioQueue', []),
        ]);
      setJobs(cachedJobs);
      savePrices(cachedPrices);
      saveReopens(cachedReopens);
      setArchive(cachedArchive);
      saveStudioQueue(cachedStudio);
      ref.current.studioIn = cachedIn;
      setStudioIn(cachedIn);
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
  }, [persistList, savePrices, saveQueue, saveReopens, saveStudioQueue, saveJobQuotes, saveRenames, saveMaterials, saveTrips, sync]);

  // a steady tick redraws the clock and expires the grace window.
  useEffect(() => {
    const id = setInterval(() => {
      setTick(t => t + 1);
      const inAt = ref.current.studioIn;
      if (inAt && dayOf(new Date(inAt)) !== today()) {
        // forgot to clock out: close it at the end of that day, flagged as auto
        const out = endOfLocalDay(new Date(inAt));
        saveStudioQueue([...ref.current.studioQueue, { id: newId(), in: inAt, out: out.toISOString(), auto: true }]);
        saveStudioIn(null);
        void sync();
      }
      const p = ref.current.pending;
      if (p && !withinGrace(p, mono())) {
        ref.current.pending = null;
        setPending(null);
        finalize(p);
      }
    }, 250);
    return () => clearInterval(id);
  }, [finalize, saveStudioIn, saveStudioQueue, sync]);

  // bank the stint so a power loss costs seconds, and log an hourly slice of long stints.
  useEffect(() => {
    const id = setInterval(() => {
      const now = mono();
      const s = ref.current.session;
      if (s && elapsedMs(s, now) >= CHECKPOINT_MS) {
        enqueue(toEntry(s, now, newId(), today(), wallNow().toISOString()));
        const rest: Session = { ...s, loggedMs: (s.loggedMs ?? 0) + elapsedMs(s, now), accumulatedMs: 0, runningSince: s.runningSince === null ? null : now };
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
    const { screen: sc, rows: rs, taskMenu: tm, confirm: cf, priceEdit: pe } = ref.current;
    if (sc === 'jobs') setJobIndex(i => Math.min(rs.length - 1, Math.max(0, i + dir)));
    else if (sc === 'tasks') setTaskIndex(t => Math.min(tm.length - 1, Math.max(0, t + dir)));
    else if (sc === 'confirm') setConfirmIndex(c => Math.min((cf ? CONFIRM_OPTIONS[cf.action].length : 2) - 1, Math.max(0, c + dir)));
    else if (sc === 'archive') setArchiveIndex(a => Math.min(Math.max(0, ref.current.pickList.length - 1), Math.max(0, a + dir)));
    else if (sc === 'office') setOfficeIndex(o => Math.min(OFFICE_ITEMS.length - 1, Math.max(0, o + dir)));
    else if (sc === 'quotes') setQuoteIndex(q => Math.min(ref.current.openQuotes.length, Math.max(0, q + dir)));
    else if (sc === 'price' && pe) {
      // spinning fast moves in bigger jumps
      const t = mono();
      const w = wheelAt.current;
      w.streak = t - w.at < 120 ? w.streak + 1 : 0;
      w.at = t;
      const mult = w.streak >= 10 ? 10 : w.streak >= 4 ? 4 : 1;
      const next = { ...pe, value: Math.max(0, pe.value + dir * pe.step * mult) };
      ref.current.priceEdit = next;
      setPriceEdit(next);
    }
  }, []);

  const openPrice = useCallback((job: string, purpose: PriceEdit['purpose'], start = 0) => {
    const pe: PriceEdit = { job, value: start, step: purpose === 'miles' ? 1 : purpose === 'material' ? 10 : 50, purpose };
    ref.current.priceEdit = pe;
    setPriceEdit(pe);
    setScreen('price');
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
      const rest: Session = { ...s, loggedMs: (s.loggedMs ?? 0) + elapsedMs(s, now), accumulatedMs: 0, runningSince: s.runningSince === null ? null : now };
      ref.current.session = rest;
      setSession(rest);
    }
    say('SENT TO SHEET!');
    void sync();
  }, [enqueue, finalize, say, sync]);

  const openKeyboard = useCallback((value = '', mode: DraftFor = { mode: 'new', quote: null }) => {
    const v = value.trim().replace(/\s+/g, ' ').slice(0, MAX_NAME);
    ref.current.draft = v;
    setDraft(v);
    setDraftError('');
    ref.current.draftFor = mode;
    setDraftFor(mode);
    setScreen('keyboard');
  }, []);

  // + New job: when the sheet has open quotes, ask first which one this job is for
  const startNewJob = useCallback(() => {
    if (!ref.current.openQuotes.length) {
      openKeyboard();
      return;
    }
    setQuoteIndex(0);
    setScreen('quotes');
  }, [openKeyboard]);

  const pickQuote = useCallback(
    (i: number) => {
      const q = i === 0 ? null : ref.current.openQuotes[i - 1];
      openKeyboard(q ? q.job || q.client : '', { mode: 'new', quote: q ?? null });
    },
    [openKeyboard],
  );

  const openJob = useCallback(
    (i: number) => {
      const r = ref.current.rows[i];
      if (!r) return;
      setJobIndex(i);
      if (r.kind === 'sync') pushNow();
      else if (r.kind === 'new') startNewJob();
      else if (r.kind === 'studio') {
        const inAt = ref.current.studioIn;
        const nowIso = wallNow().toISOString();
        if (!inAt) {
          saveStudioIn(nowIso);
          say('CLOCKED IN!');
        } else {
          saveStudioQueue([...ref.current.studioQueue, { id: newId(), in: inAt, out: nowIso, auto: false }]);
          saveStudioIn(null);
          say(`CLOCKED OUT ${clockHM(Date.parse(nowIso) - Date.parse(inAt))}`);
          void sync();
        }
      } else if (r.kind === 'archive') {
        setPickPurpose('archive');
        setArchiveIndex(0);
        setScreen('archive');
      } else if (r.kind === 'office') {
        setOfficeIndex(0);
        setScreen('office');
      } else {
        setTaskIndex(0);
        setScreen('tasks');
      }
    },
    [startNewJob, pushNow, saveStudioIn, saveStudioQueue, say, sync],
  );

  const pickTask = useCallback(
    (ti: number) => {
      const { row: r, taskMenu: tm, pending: p } = ref.current;
      const item = tm[ti];
      if (!item) return;
      if (item === SET_PRICE) {
        openPrice(r.name, 'set', priceOf(r.name) ?? 0);
        return;
      }
      if (item === ADD_MATERIAL) {
        openPrice(r.name, 'material', 0);
        return;
      }
      if (item === LOG_MILES) {
        openPrice(r.name, 'miles', 0);
        return;
      }
      if (item === RENAME_JOB) {
        openKeyboard(r.name, { mode: 'rename', job: r.name });
        return;
      }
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
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [finalize, openKeyboard, openPrice, say, prices, jobs],
  );

  const request = useCallback(
    (req: OfficeRequest) => {
      officeRun.current = req;
      const busy: Record<OfficeRun, string> = {
        report: 'MAKING YOUR PDF...',
        job: 'MAKING JOB FILE...',
        invoices: 'MAKING INVOICE...',
        paid: 'MAKING RECEIPT...',
        quotePaid: 'MAKING JOB + RECEIPT...',
        quote: 'MAKING QUOTE...',
        nudge: 'WRITING REMINDER...',
        change: 'MAKING INVOICE...',
        deposit: 'MAKING INVOICE...',
      };
      say(busy[req.run], 8000);
      setConfirm(null);
      setScreen('jobs');
      void sync();
    },
    [say, sync],
  );

  const runConfirm = useCallback(
    (choice: number) => {
      const c = ref.current.confirm;
      if (!c) return;
      if (c.action === 'deposit') {
        request({ run: 'deposit', job: c.job, percent: DEPOSIT_PERCENTS[choice] ?? 0 });
        return;
      }
      if (c.action === 'quoteDeposit') {
        request({ run: 'quote', quote: { client: c.client ?? '', title: c.job, price: c.amount ?? 0, deposit: choice > 0 ? DEPOSIT_PERCENTS[choice - 1] ?? 0 : 0 } });
        return;
      }
      if (c.action === 'paid') {
        if (c.quote) request({ run: 'quotePaid', quoteNumber: c.quote, method: PAY_METHODS[choice] ?? '' });
        else request({ run: 'paid', job: c.job, method: PAY_METHODS[choice] ?? '' });
        return;
      }
      if (c.action === 'material') {
        // next: what was it (for the tax record), then receipt or not
        openKeyboard('', { mode: 'material', job: c.job, bill: choice === 1 });
        return;
      }
      if (c.action === 'receipt') {
        const amount = ref.current.materialAmount;
        const receipt = choice === 0 ? 'pending' : 'none';
        saveMaterials([...ref.current.materials, { id: newId(), job: c.job, amount, bill: !!c.bill, what: c.what ?? '', receipt }]);
        say(receipt === 'pending' ? `${money(amount)} LOGGED. SEND THE RECEIPT` : `${money(amount)} LOGGED, NO RECEIPT`);
        setConfirm(null);
        setScreen('tasks');
        void sync();
        return;
      }
      if (c.action === 'close') {
        if (choice === 0) {
          setScreen('archive');
          return;
        }
        persistList('closeJobs', [...ref.current.closeJobs.filter(n => norm(n) !== norm(c.job)), c.job]);
        say('CLOSED. FILED AWAY!');
        setConfirm(null);
        setScreen('office');
        void sync();
        return;
      }
      if (c.action === 'archived') {
        if (choice === 0) setScreen('archive');
        else if (choice === 1) request({ run: 'invoices', job: c.job });
        else if (choice === 2) request({ run: 'job', job: c.job });
        else {
          setConfirm({ action: 'reopen', job: c.job });
          setConfirmIndex(0);
        }
        return;
      }
      if (c.action === 'reopen') {
        if (choice === 0) {
          setScreen('archive');
          return;
        }
        if (choice === 2) {
          openPrice(c.job, 'reopen', 0);
          return;
        }
        persistList('doneJobs', ref.current.doneJobs.filter(n => norm(n) !== norm(c.job)));
        saveReopens([...ref.current.reopenJobs.filter(r => norm(r.job) !== norm(c.job)), { job: c.job, bill: false, price: 0 }]);
        say('BACK ON IT!');
        setConfirm(null);
        setJobIndex(2);
        setScreen('jobs');
        void sync();
        return;
      }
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
      setJobIndex(2);
      setScreen('jobs');
      void sync();
    },
    [finalize, openKeyboard, openPrice, persistList, request, saveMaterials, saveQueue, saveReopens, say, sync],
  );

  // knob press on the price dial
  const savePrice = useCallback(() => {
    const pe = ref.current.priceEdit;
    if (!pe) return;
    if (pe.purpose === 'quote' || pe.purpose === 'material' || pe.purpose === 'change' || pe.purpose === 'miles') {
      if (pe.value <= 0) {
        say(pe.purpose === 'miles' ? 'TURN THE KNOB FOR MILES' : 'TURN THE KNOB FOR $', 2500);
        return;
      }
      ref.current.priceEdit = null;
      setPriceEdit(null);
      if (pe.purpose === 'miles') {
        saveTrips([...ref.current.trips, { id: newId(), job: pe.job, miles: pe.value, date: today() }]);
        say(`${pe.value} MILES LOGGED`);
        setScreen('tasks');
        void sync();
      } else if (pe.purpose === 'change') {
        const d = ref.current.draftFor;
        request({ run: 'change', job: pe.job, change: { title: d.mode === 'change' ? ref.current.draft.trim() : '', price: pe.value } });
      } else if (pe.purpose === 'quote') {
        const d = ref.current.draftFor;
        // next: put a deposit (and how to pay it) on the quote, or not
        setConfirm({ action: 'quoteDeposit', job: pe.job, amount: pe.value, client: d.mode === 'quoteItem' ? d.client : '' });
        setConfirmIndex(0);
        setScreen('confirm');
      } else {
        ref.current.materialAmount = pe.value;
        setMaterialAmount(pe.value);
        setConfirm({ action: 'material', job: pe.job });
        setConfirmIndex(0);
        setScreen('confirm');
      }
      return;
    }
    if (pe.purpose === 'reopen') {
      persistList('doneJobs', ref.current.doneJobs.filter(n => norm(n) !== norm(pe.job)));
      saveReopens([...ref.current.reopenJobs.filter(r => norm(r.job) !== norm(pe.job)), { job: pe.job, bill: true, price: pe.value }]);
      say(`EXTRA ${money(pe.value)}!`);
      setConfirm(null);
      setJobIndex(2);
      setScreen('jobs');
    } else {
      savePrices([...ref.current.prices.filter(p => norm(p.job) !== norm(pe.job)), { job: pe.job, price: pe.value }]);
      say(`PRICED ${money(pe.value)}!`);
      setScreen(pe.purpose === 'set' ? 'tasks' : 'jobs');
    }
    ref.current.priceEdit = null;
    setPriceEdit(null);
    void sync();
  }, [persistList, request, savePrices, saveReopens, saveTrips, say, sync]);

  const runOffice = useCallback(
    (i: number) => {
      const item = OFFICE_ITEMS[i];
      if (!item) return;
      if (item.action === 'report') {
        request({ run: 'report' });
        return;
      }
      if (item.action === 'board') {
        setScreen('board');
        void sync();
        return;
      }
      // a returning client is one pick; a new one is typed
      if (item.action === 'quote' && !ref.current.clients.length) {
        openKeyboard('', { mode: 'quoteClient' });
        return;
      }
      if (item.action === 'quote') {
        setPickPurpose('client');
        setArchiveIndex(0);
        setScreen('archive');
        return;
      }
      setPickPurpose(item.action);
      setArchiveIndex(0);
      setScreen('archive');
    },
    [openKeyboard, request, sync],
  );

  const pickArchived = useCallback(
    (i: number) => {
      const { pickList: list, pickPurpose: purpose } = ref.current;
      const a = list[i];
      if (!a) return;
      if (purpose === 'client') {
        if (i === 0) openKeyboard('', { mode: 'quoteClient' });
        else openKeyboard('', { mode: 'quoteItem', client: a.name });
        return;
      }
      if (purpose === 'invoice') request({ run: 'invoices', job: a.name });
      else if (purpose === 'summary') request({ run: 'job', job: a.name });
      else if (purpose === 'overdue') request({ run: 'nudge', invoice: a.invoice });
      else if (purpose === 'change') openKeyboard('', { mode: 'change', job: a.name });
      else if (purpose === 'deposit') {
        if (a.detail === 'NO PRICE') {
          say('SET A PRICE FIRST', 3000);
          return;
        }
        setConfirm({ action: 'deposit', job: a.name });
        setConfirmIndex(0);
        setScreen('confirm');
      } else if (purpose === 'paid' && a.quote) {
        const q = ref.current.openQuotes.find(x => x.number === a.quote);
        setConfirm({ action: 'paid', job: a.name, quote: a.quote, amount: q?.deposit ?? 0 });
        setConfirmIndex(0);
        setScreen('confirm');
      } else if (purpose === 'paid' || purpose === 'close') {
        setConfirm({ action: purpose, job: a.name });
        setConfirmIndex(0);
        setScreen('confirm');
      } else {
        // the Archive row on the job list is for reopening
        setConfirm({ action: 'reopen', job: a.name });
        setConfirmIndex(0);
        setScreen('confirm');
      }
    },
    [request],
  );

  const select = useCallback(() => {
    const { screen: sc, session: s, taskIndex: ti, confirmIndex: ci, safeIndex: si, archiveIndex: ai, officeIndex: oi } = ref.current;
    const now = mono();
    if (sc === 'jobs') openJob(si);
    else if (sc === 'tasks') pickTask(ti);
    else if (sc === 'confirm') runConfirm(ci);
    else if (sc === 'price') savePrice();
    else if (sc === 'archive') pickArchived(ai);
    else if (sc === 'office') runOffice(oi);
    else if (sc === 'board') setScreen('office');
    else if (sc === 'quotes') pickQuote(ref.current.quoteIndex);
    else if (sc === 'timer' && s) {
      const next = togglePause(s, now);
      setSession(next);
      void storePut('active', { job: next.job, task: next.task, kind: next.kind, ms: elapsedMs(next, now) });
    }
  }, [openJob, pickArchived, pickQuote, pickTask, runConfirm, runOffice, savePrice]);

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
      const act = ref.current.confirm?.action;
      setScreen(act === 'quoteDeposit' ? 'office' : act === 'reopen' || act === 'archived' || act === 'paid' || act === 'close' || act === 'deposit' ? 'archive' : 'tasks');
    } else if (sc === 'archive') {
      setScreen(ref.current.pickPurpose === 'archive' ? 'jobs' : 'office');
    } else if (sc === 'board') {
      setScreen('office');
    } else if (sc === 'office' || sc === 'quotes') {
      setScreen('jobs');
    } else if (sc === 'price') {
      const pe = ref.current.priceEdit;
      ref.current.priceEdit = null;
      setPriceEdit(null);
      // a new job just stays unpriced; a reopen goes back to the question
      setScreen(
        pe?.purpose === 'set' || pe?.purpose === 'material' || pe?.purpose === 'miles' ? 'tasks' : pe?.purpose === 'change' ? 'keyboard' : pe?.purpose === 'reopen' ? 'confirm' : pe?.purpose === 'quote' ? 'office' : 'jobs',
      );
    }
  }, []);

  const renameJob = useCallback(
    (from: string, to: string) => {
      const key = norm(from);
      const swap = (n: string) => (norm(n) === key ? to : n);
      // everything waiting on the device follows the new name; the sheet moves the rest
      saveQueue(ref.current.queue.map(e => (norm(e.job) === key ? { ...e, job: to } : e)));
      persistList('newJobs', ref.current.newJobs.map(swap));
      persistList('doneJobs', ref.current.doneJobs.map(swap));
      saveMaterials(ref.current.materials.map(m => ({ ...m, job: swap(m.job) })));
      saveTrips(ref.current.trips.map(t => ({ ...t, job: swap(t.job) })));
      savePrices(ref.current.prices.map(p => ({ ...p, job: swap(p.job) })));
      saveJobQuotes(ref.current.jobQuotes.map(q => ({ ...q, job: swap(q.job) })));
      saveRenames([...ref.current.renames, { from, to }]);
      const renamed = ref.current.jobs.map(j => (norm(j.name) === key ? { ...j, name: to } : j));
      ref.current.jobs = renamed;
      setJobs(renamed);
      void storePut('jobs', renamed);
      const p = ref.current.pending;
      if (p && norm(p.session.job) === key) {
        const moved = { ...p, session: { ...p.session, job: to } };
        ref.current.pending = moved;
        setPending(moved);
        void storePut('active', { job: to, task: p.session.task, kind: p.session.kind, ms: p.session.accumulatedMs });
      }
      say('RENAMED!');
      setScreen('tasks');
      void sync();
    },
    [persistList, savePrices, saveJobQuotes, saveMaterials, saveQueue, saveRenames, saveTrips, say, sync],
  );

  const saveDraft = useCallback(() => {
    const name = ref.current.draft.trim().replace(/\s+/g, ' ');
    const purpose = ref.current.draftFor;
    if (purpose.mode === 'material') {
      if (!name) {
        setDraftError('Type what you bought');
        return;
      }
      setConfirm({ action: 'receipt', job: purpose.job, bill: purpose.bill, what: name });
      setConfirmIndex(0);
      setScreen('confirm');
      return;
    }
    if (purpose.mode === 'change') {
      if (!name) {
        setDraftError('Type what changed');
        return;
      }
      openPrice(purpose.job, 'change', 0);
      return;
    }
    if (purpose.mode === 'quoteClient' || purpose.mode === 'quoteItem') {
      if (!name) {
        setDraftError(purpose.mode === 'quoteClient' ? 'Type the client first' : 'Type what it is for');
        return;
      }
      if (purpose.mode === 'quoteClient') openKeyboard('', { mode: 'quoteItem', client: name });
      else openPrice(name, 'quote', 0);
      return;
    }
    if (!name) {
      setDraftError('Type a name first');
      return;
    }
    if (norm(name) === norm(SHOP) || name.startsWith('+')) {
      setDraftError('Pick a different name');
      return;
    }
    const existing = ref.current.allJobs.findIndex(j => norm(j.name) === norm(name));
    if (purpose.mode === 'rename') {
      if (name === purpose.job) setScreen('tasks');
      else if (existing >= 0 && norm(name) !== norm(purpose.job)) setDraftError('That name is taken');
      else renameJob(purpose.job, name);
      return;
    }
    const quote = purpose.quote;
    if (quote) saveJobQuotes([...ref.current.jobQuotes.filter(q => q.quote !== quote.number), { job: name, quote: quote.number }]);
    if (existing >= 0) {
      if (quote) {
        say('QUOTE LINKED!');
        void sync();
      }
      setJobIndex(existing + 2);
      setScreen('jobs');
      return;
    }
    // a job deleted earlier can come back under the same name with a clean slate
    persistList('deleteJobs', ref.current.deleteJobs.filter(n => norm(n) !== norm(name)));
    persistList('doneJobs', ref.current.doneJobs.filter(n => norm(n) !== norm(name)));
    persistList('newJobs', [...ref.current.newJobs, name]);
    setJobIndex(ref.current.allJobs.length + 2);
    say('NEW JOB! WOO');
    void sync();
    // straight to the price dial (set to the quote's price when there is one); Back skips it
    openPrice(name, 'new', quote ? Math.round(quote.amount) : 0);
  }, [openKeyboard, openPrice, persistList, renameJob, saveJobQuotes, say, sync]);

  const cancelDraft = useCallback(() => {
    const mode = ref.current.draftFor.mode;
    setScreen(mode === 'rename' || mode === 'material' ? 'tasks' : mode === 'quoteClient' || mode === 'quoteItem' ? 'office' : mode === 'change' ? 'archive' : 'jobs');
  }, []);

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
        const pe = ref.current.priceEdit;
        if (ref.current.screen === 'price' && pe) {
          const next = { ...pe, step: STEPS[Number(e.key) - 1]! };
          ref.current.priceEdit = next;
          setPriceEdit(next);
        } else pushNow();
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
    line =
      confirm?.action === 'delete'
        ? 'YOU SURE?!'
        : confirm?.action === 'reopen'
          ? 'BILL IT?'
          : confirm?.action === 'archived'
            ? 'WHAT NOW?'
            : confirm?.action === 'paid'
              ? 'HOW DID THEY PAY?'
              : confirm?.action === 'close'
                ? 'ALL WRAPPED UP?'
                : confirm?.action === 'material'
                  ? 'BILL IT TOO?'
                  : confirm?.action === 'receipt'
                    ? 'GOT A RECEIPT?'
                  : confirm?.action === 'deposit'
                    ? 'HOW MUCH UP FRONT?'
                  : confirm?.action === 'quoteDeposit'
                    ? 'DEPOSIT ON THE QUOTE?'
                  : 'ALL DONE?';
  } else if (screen === 'price') {
    mood = 'happy';
    line = priceEdit?.purpose === 'reopen' ? 'EXTRA WORK $?' : priceEdit?.purpose === 'material' ? 'WHAT DID IT COST?' : priceEdit?.purpose === 'quote' ? 'QUOTE HOW MUCH?' : priceEdit?.purpose === 'change' ? 'EXTRA HOW MUCH?' : priceEdit?.purpose === 'miles' ? 'HOW FAR?' : 'HOW MUCH?';
  } else if (screen === 'archive') line = PICK_LINE[pickPurpose];
  else if (screen === 'office') line = 'PAPERWORK...';
  else if (screen === 'board') line = board && board.overdueCount ? 'SOMEBODY OWES YOU!' : 'HOW WE DOING?';
  else if (screen === 'quotes') line = 'FROM A QUOTE?';
  else if (screen === 'keyboard' && draftFor.mode === 'rename') line = 'NEW NAME?';
  else if (screen === 'keyboard' && draftFor.mode === 'quoteClient') line = 'QUOTE FOR WHO?';
  else if (screen === 'keyboard' && draftFor.mode === 'quoteItem') line = 'QUOTE FOR WHAT?';
  else if (screen === 'keyboard' && draftFor.mode === 'change') line = 'WHAT CHANGED?';
  else if (screen === 'keyboard' && draftFor.mode === 'material') line = 'WHAT DID YOU BUY?';
  const graceLeft = pending ? Math.max(0, Math.ceil((GRACE_MS - (now - pending.leftAt)) / 1000)) : 0;
  const graceShown = !!pending && (screen === 'tasks' || screen === 'jobs');
  if (graceShown && !cheering) line = 'PICK IT AGAIN TO RESUME';
  if (cheering) {
    line = cheering;
    if (mood === 'idle') mood = 'happy';
  }
  if (screen === 'jobs' && !cheering && !graceShown) line = allJobs.length ? 'PICK A JOB!' : 'ADD A JOB!';

  const step = screen === 'jobs' || screen === 'keyboard' || screen === 'archive' || screen === 'office' || screen === 'quotes' || screen === 'board' ? 0 : screen === 'timer' ? 2 : 1;
  const studioMs = studioIn ? wallNow().getTime() - Date.parse(studioIn) : 0;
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
            {studioIn && <span className="bg-[#1d3a6e] px-2 py-0.5 font-bold text-fg">IN {clockHM(studioMs)}</span>}
            {queue.length + studioQueue.length + materials.length + trips.length > 0 && (
              <span className="bg-panel-2 px-2 py-0.5 text-hazard">{queue.length + studioQueue.length + materials.length + trips.length} WAITING</span>
            )}
            <span className={`inline-block h-[10px] w-[10px] ${statusOk ? 'bg-ok' : 'blink-dot bg-bad'}`} />
            <span className="max-w-[190px] truncate uppercase">{status}</span>
          </div>
        </header>
        <div className="hazard h-[5px]" />

        {screen === 'keyboard' ? (
          <div className="flex flex-1 flex-col px-4 pb-2 pt-2">
            <Keyboard
              placeholder={
                draftFor.mode === 'rename' ? 'NEW NAME' : draftFor.mode === 'quoteClient' ? 'CLIENT NAME' : draftFor.mode === 'quoteItem' ? 'WHAT IT IS' : draftFor.mode === 'change' ? 'WHAT CHANGED' : draftFor.mode === 'material' ? 'WHAT YOU BOUGHT' : 'NEW JOB NAME'
              }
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
              {graceShown ? (
                <div className="flex h-[40px] shrink-0 items-center justify-center gap-2 bg-hazard">
                  <span className="blink-dot inline-block h-[12px] w-[12px] bg-bg" />
                  <span className="text-[20px] font-bold text-hazard-ink">RESUME? {graceLeft}S</span>
                </div>
              ) : (
                <div className={`flex h-[40px] shrink-0 items-center justify-center gap-2 ${bright}`}>
                  <span className={`inline-block h-[12px] w-[12px] bg-bg ${state === 'running' ? 'blink-dot' : ''}`} />
                  <span className={`text-[20px] font-bold ${state === 'idle' ? 'text-fg' : 'text-bg'}`}>{banner}</span>
                </div>
              )}
            </aside>

            <main className="plate flex flex-1 flex-col overflow-hidden bg-panel px-4 pb-2 pt-3">
              {screen === 'jobs' && (
                <>
                  <Title text="Jobs" sub={allJobs.length ? `${allJobs.length} ACTIVE` : 'NONE YET'} />
                  <Menu
                    items={rows.map(r => ({
                      label: r.name,
                      detail:
                        r.kind === 'studio'
                          ? studioIn
                            ? clockHM(studioMs)
                            : undefined
                          : r.kind === 'archive'
                            ? String(archived.length)
                            : r.kind === 'office'
                              ? overdue.length
                                ? `${overdue.length} OVERDUE`
                                : undefined
                            : r.kind === 'job' || r.kind === 'shop'
                              ? formatHours(totalFor(r.name))
                              : undefined,
                      tone:
                        r.kind === 'studio'
                          ? studioIn
                            ? 'danger'
                            : 'accent'
                          : r.kind === 'new' || r.kind === 'sync'
                            ? 'accent'
                            : r.kind === 'shop' || r.kind === 'archive' || r.kind === 'office'
                              ? 'quiet'
                              : 'normal',
                    }))}
                    index={safeIndex}
                    onPick={openJob}
                  />
                </>
              )}

              {screen === 'tasks' && (
                <>
                  <Title
                    text={row.name}
                    sub={
                      rowKind === 'shop'
                        ? 'NOT BILLED'
                        : `${priceOf(row.name) ? `${money(priceOf(row.name)!)} · ` : ''}${formatHours(totalFor(row.name))}`
                    }
                  />
                  <Menu
                    items={taskMenu.map(t => ({
                      label: t,
                      detail: t === SET_PRICE ? (priceOf(row.name) ? money(priceOf(row.name)!) : 'NONE') : undefined,
                      tone: t === DELETE_JOB ? 'danger' : t === MARK_DONE || t === SET_PRICE || t === RENAME_JOB || t === ADD_MATERIAL || t === LOG_MILES ? 'accent' : 'normal',
                    }))}
                    index={taskIndex}
                    size={row.name.length > 16 ? 4 : 5}
                    onPick={i => {
                      setTaskIndex(i);
                      pickTask(i);
                    }}
                  />
                </>
              )}

              {screen === 'confirm' && confirm && (
                <>
                  <Title
                    text={
                      confirm.action === 'delete'
                        ? 'Delete job?'
                        : confirm.action === 'reopen'
                          ? 'Reopen job?'
                            : confirm.action === 'archived'
                            ? 'Archived job'
                            : confirm.action === 'paid'
                              ? 'Mark paid'
                              : confirm.action === 'close'
                                ? 'Close job?'
                                : confirm.action === 'material' || confirm.action === 'receipt'
                                  ? `Material ${money(materialAmount)}`
                                  : confirm.action === 'deposit'
                                    ? 'Deposit'
                                  : confirm.action === 'quoteDeposit'
                                    ? `Quote ${money(confirm.amount ?? 0)}`
                                  : 'Mark done?'
                    }
                  />
                  <p className="text-[18px] font-bold uppercase text-fg">{confirm.job}</p>
                  <p className="mb-3 mt-1 text-[15px] leading-snug text-muted">
                    {confirm.action === 'delete'
                      ? `ALL ${formatHours(totalFor(confirm.job)).toUpperCase()} LOGGED WILL BE ERASED. CAN'T BE UNDONE.`
                      : confirm.action === 'reopen'
                        ? 'ORIGINAL HOURS STAY SEPARATE. FREE TOUCH-UP, OR BILL THE EXTRA WORK?'
                        : confirm.action === 'archived'
                          ? `${priceOf(confirm.job) ? `${money(priceOf(confirm.job)!)} · ` : ''}${formatHours(archive.find(a => a.name === confirm.job)?.totalSeconds ?? 0).toUpperCase()} LOGGED. SUMMARY NOW, INVOICE WITHIN THE HOUR.`
                          : confirm.action === 'paid' && confirm.quote
                            ? `${confirm.quote} DEPOSIT · ${money(confirm.amount ?? 0)}. MAKES THE JOB, RECEIPT EMAILED TO YOU.`
                          : confirm.action === 'paid'
                            ? (() => {
                                const owed = archivedJob(confirm.job) ?? allJobs.find(j => norm(j.name) === norm(confirm.job));
                                const nums = (owed?.unpaidNumbers ?? []).map(n => (/-D$/i.test(n) ? 'DEPOSIT' : n));
                                return `${nums.join(', ')} · ${money(owed?.unpaid ?? 0)}. RECEIPT EMAILED TO YOU.`;
                              })()
                            : confirm.action === 'close'
                              ? `${(archivedJob(confirm.job)?.unpaid ?? 0) > 0 ? `STILL UNPAID: ${money(archivedJob(confirm.job)?.unpaid ?? 0)}. ` : ''}LEAVES JOBO. A FINAL JOB FILE IS SAVED IN ITS FOLDER, WHICH MOVES TO JOBS › CLOSED.`
                              : confirm.action === 'material'
                                ? 'ALREADY IN THE JOB PRICE, OR ADD IT TO THE INVOICE?'
                                : confirm.action === 'receipt'
                                  ? 'SEND THE PHOTO OR PDF BY SIRI OR EMAIL, SAME JOB AND AMOUNT. NO RECEIPT? THIS LOG IS THE RECORD.'
                                : confirm.action === 'deposit'
                                  ? `PRICE ${money(priceOf(confirm.job) ?? archivedJob(confirm.job)?.price ?? 0)}. THE FINAL INVOICE SUBTRACTS IT.`
                                : confirm.action === 'quoteDeposit'
                                  ? 'A DEPOSIT PUTS THE AMOUNT AND ZELLE / VENMO ON THE QUOTE.'
                                : 'MOVES TO THE ARCHIVE. HOURS STAY. YOU CAN REOPEN IT ANYTIME.'}
                  </p>
                  <Menu
                    size={confirm.action === 'paid' || confirm.action === 'quoteDeposit' || confirm.action === 'deposit' ? 3 : 5}
                    items={CONFIRM_OPTIONS[confirm.action].map((label, i) => ({
                      label,
                      tone: confirm.action === 'paid' || confirm.action === 'material' || confirm.action === 'receipt' || confirm.action === 'quoteDeposit' ? 'accent' : i === 0 ? 'normal' : confirm.action === 'delete' ? 'danger' : 'accent',
                    }))}
                    index={confirmIndex}
                    onPick={i => {
                      setConfirmIndex(i);
                      runConfirm(i);
                    }}
                  />
                </>
              )}

              {screen === 'price' && priceEdit && (
                <div className="flex flex-1 flex-col">
                  <Title
                    text={
                      priceEdit.purpose === 'reopen' ? 'Extra work' : priceEdit.purpose === 'material' ? 'Material cost' : priceEdit.purpose === 'quote' ? 'Quote price' : priceEdit.purpose === 'change' ? 'Change order' : priceEdit.purpose === 'miles' ? 'Miles' : 'Job price'
                    }
                  />
                  <p className="break-words text-[17px] font-bold uppercase leading-tight text-muted">{priceEdit.job}</p>
                  <p className="mt-2 text-center text-[64px] font-bold leading-none tabular-nums text-hazard">{priceEdit.purpose === 'miles' ? `${priceEdit.value} MI` : money(priceEdit.value)}</p>
                  <div className="mt-5 flex justify-center gap-[8px]">
                    {STEPS.map((st, i) => (
                      <button
                        type="button"
                        key={st}
                        onClick={() => {
                          const next = { ...priceEdit, step: st };
                          ref.current.priceEdit = next;
                          setPriceEdit(next);
                        }}
                        className={`h-[46px] w-[86px] text-[19px] font-bold ${priceEdit.step === st ? 'bg-hazard text-hazard-ink' : 'bg-panel-2 text-fg'}`}
                      >
                        <span className="mr-1 text-[13px] text-dim">{i + 1}</span>
                        {priceEdit.purpose === 'miles' ? st : `$${st}`}
                      </button>
                    ))}
                  </div>
                  <div className="mt-auto flex gap-[8px] pb-1">
                    <button type="button" onClick={() => back()} className="h-[46px] flex-1 bg-panel-2 text-[19px] font-bold text-muted">
                      {priceEdit.purpose === 'new' ? 'SKIP' : 'CANCEL'}
                    </button>
                    <button type="button" onClick={() => savePrice()} className="h-[46px] flex-1 bg-ok text-[19px] font-bold text-bg">
                      {priceEdit.purpose === 'change' ? 'INVOICE IT' : priceEdit.purpose === 'material' || priceEdit.purpose === 'quote' ? 'NEXT' : 'SAVE'}
                    </button>
                  </div>
                </div>
              )}

              {screen === 'archive' && (
                <>
                  <Title text={PICK_TITLE[pickPurpose]} sub={pickPurpose !== 'archive' ? undefined : pickList.length ? 'PICK = REOPEN' : 'EMPTY'} />
                  {pickList.length ? (
                    <Menu
                      items={pickList.map(a => ({ label: a.name, detail: a.detail }))}
                      index={Math.min(archiveIndex, pickList.length - 1)}
                      onPick={i => {
                        setArchiveIndex(i);
                        pickArchived(i);
                      }}
                    />
                  ) : (
                    <p className="text-[18px] text-muted">{PICK_EMPTY[pickPurpose]}</p>
                  )}
                </>
              )}

              {screen === 'quotes' && (
                <>
                  <Title text="From a quote?" sub={`${openQuotes.length} OPEN`} />
                  <QuoteList
                    quotes={openQuotes}
                    index={Math.min(quoteIndex, openQuotes.length)}
                    onPick={i => {
                      setQuoteIndex(i);
                      pickQuote(i);
                    }}
                  />
                </>
              )}

              {screen === 'office' && (
                <>
                  <Title text="Office" sub="EMAILED TO YOU" />
                  <Menu
                    items={OFFICE_ITEMS.map(o => ({
                      label: o.label,
                      detail: o.action === 'overdue' && overdue.length ? String(overdue.length) : undefined,
                      tone: o.action === 'overdue' && overdue.length ? 'danger' : 'accent',
                    }))}
                    index={officeIndex}
                    onPick={i => {
                      setOfficeIndex(i);
                      runOffice(i);
                    }}
                  />
                </>
              )}

              {screen === 'board' && (
                <>
                  <Title text="Job board" sub={board ? 'FROM THE SHEET' : 'SYNCING...'} />
                  <div className="grid flex-1 grid-cols-2 gap-2">
                    <BoardTile label="OWED TO YOU" value={money(board?.owed ?? 0)} sub={`${board?.owedCount ?? 0} UNPAID`} tone={board && board.owed > 0 ? 'accent' : 'normal'} />
                    <BoardTile label="OVERDUE" value={money(board?.overdue ?? 0)} sub={`${board?.overdueCount ?? 0} ${board?.overdueCount === 1 ? 'INVOICE' : 'INVOICES'}`} tone={board && board.overdueCount > 0 ? 'danger' : 'normal'} />
                    <BoardTile label="OPEN QUOTES" value={money(board?.quotes ?? 0)} sub={`${board?.quoteCount ?? 0} WAITING`} tone="normal" />
                    <BoardTile
                      label="THIS WEEK"
                      value={formatHours(board?.weekSeconds ?? 0).toUpperCase()}
                      sub={`JOBS ${formatHours(board?.jobSeconds ?? 0).toUpperCase()} · SHOP ${formatHours(board?.shopSeconds ?? 0).toUpperCase()}`}
                      tone="normal"
                    />
                  </div>
                </>
              )}

              {screen === 'timer' && session && (
                <div className="flex flex-1 flex-col">
                  <Title text={session.job} />
                  <div className="mt-1 flex items-center gap-3">
                    <span className="bg-hazard px-2 py-1 text-[20px] font-bold text-hazard-ink">{session.task.toUpperCase()}</span>
                    {session.kind === 'shop' && <span className="text-[15px] text-muted">NOT BILLED</span>}
                  </div>
                  <p className="mt-5 text-[54px] font-bold leading-none tabular-nums">{formatClock(shownMs(session, now))}</p>
                  <HourMeter ms={shownMs(session, now)} on={!paused} />
                  <p className="mt-auto pb-1 text-[17px] text-muted">
                    {session.kind === 'shop' ? 'SHOP TOTAL' : 'JOB TOTAL'}{' '}
                    <span className="font-bold text-fg">{formatHours(totalFor(session.job)).toUpperCase()}</span>
                  </p>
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
          {screen === 'timer'
            ? 'PRESS = PAUSE · BACK = STOP'
            : screen === 'keyboard'
              ? 'TAP KEYS · BACK = CANCEL'
              : screen === 'price'
                ? priceEdit?.purpose === 'miles'
                  ? 'TURN = MILES · PRESS = SAVE'
                  : 'TURN = $ · PRESS = SAVE'
                : screen === 'quotes'
                  ? 'PRESS = PICK · BACK = JOBS'
                : screen === 'board'
                  ? 'PRESS OR BACK = OFFICE'
                : screen === 'archive' && pickPurpose !== 'archive'
                  ? `PRESS = ${PICK_PRESS[pickPurpose]} · BACK = OFFICE`
                  : 'TOP BUTTONS = SEND TO SHEET'}
        </div>
      </footer>

      {dimmed && <div className="pointer-events-none absolute inset-0 bg-black/40" />}
    </div>
  );
}

// one number on the job board
function BoardTile({ label, value, sub, tone }: { label: string; value: string; sub: string; tone: 'normal' | 'accent' | 'danger' }) {
  const color = tone === 'danger' ? 'text-bad' : tone === 'accent' ? 'text-hazard' : 'text-fg';
  return (
    <div className="flex min-w-0 flex-col justify-between border-[3px] border-edge bg-panel-2 px-3 py-2">
      <span className="text-[13px] text-muted">{label}</span>
      <span className={`whitespace-nowrap font-bold leading-tight tabular-nums ${value.length > 7 ? 'text-[18px]' : 'text-[24px]'} ${color}`}>{value}</span>
      <span className="text-[12px] leading-snug text-muted">{sub}</span>
    </div>
  );
}

function Title({ text, sub }: { text: string; sub?: string }) {
  return (
    // a long name wraps (smaller) instead of being cut off; the sub line drops below it when it has to
    <div className="mb-2 flex shrink-0 flex-wrap items-baseline justify-between gap-x-3 border-b-[3px] border-edge pb-2">
      <h1 className={`min-w-0 break-words font-bold uppercase leading-tight ${text.length > 16 ? 'text-[19px]' : 'text-[24px]'}`}>{text}</h1>
      {sub && <span className="ml-auto text-right text-[15px] uppercase text-muted">{sub}</span>}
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

// quote names can be long, so each row wraps the whole name instead of cutting it off.
// three rows show at a time; row size never changes with the selection.
function QuoteList({ quotes, index, onPick }: { quotes: Quote[]; index: number; onPick: (i: number) => void }) {
  const size = 3;
  const items: (Quote | null)[] = [null, ...quotes];
  const from = Math.max(0, Math.min(index - 1, items.length - size));
  return (
    <div className="flex flex-1 flex-col gap-[6px]">
      {items.slice(from, from + size).map((q, i) => {
        const at = from + i;
        const selected = at === index;
        return (
          <button
            type="button"
            key={q?.number ?? 'none'}
            onClick={() => onPick(at)}
            className={`flex shrink-0 gap-2 px-2 py-[7px] text-left font-bold ${selected ? 'bg-hazard text-hazard-ink' : q ? 'text-fg' : 'text-hazard'}`}
          >
            <span className="w-[18px] shrink-0 pt-[2px] text-[16px]">{selected ? '▶' : ''}</span>
            {q ? (
              <span className="flex min-w-0 flex-1 flex-col gap-[3px]">
                <span className="break-words text-[17px] uppercase leading-[1.25]">{q.job || q.client || q.number}</span>
                <span className={`text-[14px] uppercase tabular-nums ${selected ? '' : 'text-muted'}`}>
                  {[q.amount ? money(q.amount) : '', q.number, q.job && q.client ? q.client : ''].filter(Boolean).join(' · ')}
                </span>
              </span>
            ) : (
              <span className="flex-1 text-[23px] uppercase leading-[30px]">{NO_QUOTE}</span>
            )}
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

// Silkscreen is about 0.74em per character. the row is 46px tall: one line at 23px, or two
// smaller lines, so a long job name is never cut off. size depends on the text, not the selection.
const LABEL_WIDTH = 330;
function labelFit(item: MenuItem): string {
  const room = LABEL_WIDTH - (item.detail ? item.detail.length * 12.6 + 8 : 0);
  const perLine = (px: number) => Math.floor(room / (px * 0.74));
  const n = item.label.length;
  if (n <= perLine(23)) return 'truncate text-[23px]';
  // two lines, with slack for word wrapping
  if (n <= perLine(17) * 2 - 4) return 'text-[17px] leading-[1.15]';
  if (n <= perLine(14) * 2 - 4) return 'text-[14px] leading-[1.15]';
  return 'text-[12px] leading-[1.1]';
}

// a game-style menu: the selection moves a cursor and a highlight bar; text size never changes.
function Menu({ items, index, onPick, size = 5 }: { items: MenuItem[]; index: number; onPick: (i: number) => void; size?: number }) {
  const from = Math.max(0, Math.min(index - Math.floor((size - 1) / 2), items.length - size));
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
            <span className={`min-w-0 flex-1 break-words uppercase ${labelFit(item)}`}>{item.label}</span>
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
