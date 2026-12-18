import { BridgethingClient } from '@bridgething/client';
import { daemonUrl } from './daemon';

// the narrow slice of the bridgething client this app uses, typed from the published docs.
type Result<T> = { ok: true; response: T } | { ok: false; kind: string; error: unknown };

interface Header {
  name: string;
  value: string;
}

interface FetchRequest {
  url: string;
  method: 'GET' | 'POST';
  headers: Header[];
  body: Uint8Array | null;
  timeoutMs?: number;
  redirect: 'follow' | 'manual' | 'error';
}

interface DeviceApi {
  store: {
    get(a: { key: string }): Promise<Result<{ key: string; value?: string | null }>>;
    put(a: { key: string; value: string }): Promise<Result<{ key: string; value?: string | null }>>;
    delete(a: { key: string }): Promise<Result<{ key: string; value?: string | null }>>;
  };
  config: {
    get(a: { key: string }): Promise<Result<{ key: string; value?: string | null }>>;
    onChanged(h: (c: { key: string; value?: string | null }) => void): () => void;
  };
  net: {
    fetch(a: { request: FetchRequest }): Promise<Result<{ response: { status: number; headers: Header[]; body: Uint8Array | number[] } }>>;
  };
  time: {
    get(): Promise<Result<{ time: TimeInfo }>>;
    onChanged(h: (s: { time: TimeInfo }) => void): () => void;
  };
}

export interface TimeInfo {
  tzIana?: string | null;
  locale?: string | null;
  wallClockUnixS?: number | null;
  utcOffsetMinutes?: number | null;
  dstOffsetMinutes?: number | null;
}

let api: DeviceApi | null = null;

export function device(): DeviceApi {
  if (!api) api = new BridgethingClient({ url: daemonUrl() }) as unknown as DeviceApi;
  return api;
}

export async function storeGet<T>(key: string, fallback: T): Promise<T> {
  try {
    const res = await device().store.get({ key });
    if (res.ok && res.response.value) return JSON.parse(res.response.value) as T;
  } catch {
    // a missing or corrupt value falls back
  }
  return fallback;
}

export async function storePut(key: string, value: unknown): Promise<void> {
  try {
    await device().store.put({ key, value: JSON.stringify(value) });
  } catch {
    // storage is best effort; the next save retries
  }
}

export async function storeDelete(key: string): Promise<void> {
  try {
    await device().store.delete({ key });
  } catch {
    // nothing to do
  }
}

export async function configGet(key: string): Promise<string> {
  try {
    const res = await device().config.get({ key });
    if (res.ok && res.response.value) return res.response.value.trim();
  } catch {
    // unset
  }
  return '';
}

export async function httpJson(url: string, method: 'get' | 'post', payload?: unknown, timeoutMs = 20_000): Promise<unknown> {
  const body = payload === undefined ? null : new TextEncoder().encode(JSON.stringify(payload));
  const res = await device().net.fetch({
    request: {
      url,
      // the daemon expects upper-case http methods
      method: method === 'post' ? 'POST' : 'GET',
      // text/plain keeps apps script from rejecting the body
      headers: payload === undefined ? [] : [{ name: 'Content-Type', value: 'text/plain;charset=utf-8' }],
      body,
      timeoutMs,
      redirect: 'follow',
    },
  });
  if (!res.ok) {
    const e = res.error as { error?: string; type?: string; data?: { reason?: string } } | undefined;
    if (res.kind === 'domain') throw new Error(e?.error === 'noGateway' ? 'no phone connected' : `network ${e?.error ?? 'error'}`);
    throw new Error(`network ${e?.type ?? 'protocol'}${e?.data?.reason ? `: ${e.data.reason}` : ''}`);
  }
  const { status, body: bytes } = res.response.response;
  const text = new TextDecoder().decode(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes));
  if (status < 200 || status >= 300) throw new Error(`sheet answered ${status}`);
  try {
    return JSON.parse(text);
  } catch {
    throw new Error('sheet did not answer with JSON; check the script URL and that it is deployed');
  }
}

// the device has no battery-backed clock, so the phone's wall clock and zone decide the date.
let wallOffsetMs = 0;
let zone: string | undefined;

function applyTime(t: TimeInfo): void {
  if (t.wallClockUnixS) wallOffsetMs = t.wallClockUnixS * 1000 - Date.now();
  if (t.tzIana) zone = t.tzIana;
}

export async function initTime(): Promise<void> {
  try {
    const res = await device().time.get();
    if (res.ok) applyTime(res.response.time);
    device().time.onChanged(s => applyTime(s.time));
  } catch {
    // keep the kiosk clock
  }
}

export function wallNow(): Date {
  return new Date(Date.now() + wallOffsetMs);
}

export function today(): string {
  const parts = new Intl.DateTimeFormat('en-CA', {
    timeZone: zone,
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
  }).format(wallNow());
  return parts;
}

// the calendar day of an instant, in the phone's zone (yyyy-mm-dd)
export function dayOf(d: Date): string {
  return new Intl.DateTimeFormat('en-CA', { timeZone: zone, year: 'numeric', month: '2-digit', day: '2-digit' }).format(d);
}

// the last second of the local day an instant falls on
export function endOfLocalDay(d: Date): Date {
  const parts = new Intl.DateTimeFormat('en-US', { timeZone: zone, hour: 'numeric', minute: 'numeric', second: 'numeric', hourCycle: 'h23' }).formatToParts(d);
  const get = (t: string) => Number(parts.find(p => p.type === t)?.value ?? 0);
  const intoDay = get('hour') * 3600 + get('minute') * 60 + get('second');
  return new Date(d.getTime() + (86_399 - intoDay) * 1000);
}
