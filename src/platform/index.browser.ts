/**
 * Browser build of ./index.ts, chosen by the `browser` field of
 * package.json. Same exports: the file system functions throw (file paths
 * are not supported in the browser), the rest works without Node.
 */
import type * as nodeFs from 'fs';

/** Whether this is the browser build. */
export const isBrowser = true;

const NO_FILES = 'file paths are not supported in the browser, pass the bytes';

const unsupported = (): never => {
  throw new Error(NO_FILES);
};
const unsupportedAsync = async (): Promise<never> => unsupported();

export const requireFileSystem = (): void => unsupported();

export const readFileSync: typeof nodeFs.readFileSync = unsupported;
export const realpathSync: typeof nodeFs.realpathSync = Object.assign(
  unsupported,
  { native: unsupported },
);
export const existsSync: typeof nodeFs.existsSync = unsupported;
export const accessSync: typeof nodeFs.accessSync = unsupported;
export const statSync: typeof nodeFs.statSync = unsupported;
export const readdirSync: typeof nodeFs.readdirSync = unsupported;
export const mkdirSync: typeof nodeFs.mkdirSync = unsupported;
export const openSync: typeof nodeFs.openSync = unsupported;
export const fstatSync: typeof nodeFs.fstatSync = unsupported;
export const readSync: typeof nodeFs.readSync = unsupported;
export const closeSync: typeof nodeFs.closeSync = unsupported;

export const readFile: typeof nodeFs.promises.readFile = unsupportedAsync;
export const writeFile: typeof nodeFs.promises.writeFile = unsupportedAsync;
export const readdir: typeof nodeFs.promises.readdir = unsupportedAsync;
export const stat: typeof nodeFs.promises.stat = unsupportedAsync;
export const mkdir: typeof nodeFs.promises.mkdir = unsupportedAsync;
export const copyFile: typeof nodeFs.promises.copyFile = unsupportedAsync;
export const rename: typeof nodeFs.promises.rename = unsupportedAsync;
export const unlink: typeof nodeFs.promises.unlink = unsupportedAsync;
export const rm: typeof nodeFs.promises.rm = unsupportedAsync;

export type Stats = nodeFs.Stats;

export const lazyReadStream = (_file: string): NodeJS.ReadableStream =>
  unsupported();

export const writeStreamToFile = (
  _source: NodeJS.ReadableStream,
  _file: string,
): Promise<void> => unsupportedAsync();

/** No home folder in the browser. */
export const homedir = (): string => '';

export const osPlatform = (): string => 'browser';

export const env = (_name: string): string | undefined => undefined;

/** SHA-1 of `data` (strings as UTF-8), hex. For deduplication, not security. */
export const sha1 = (data: string | Uint8Array): string => {
  const bytes =
    typeof data === 'string' ? new TextEncoder().encode(data) : data;
  // message + 0x80 + zeros + 64-bit length, a multiple of 64 bytes
  const blocks = Math.ceil((bytes.length + 9) / 64);
  const padded = new Uint8Array(blocks * 64);
  padded.set(bytes);
  padded[bytes.length] = 0x80;
  const view = new DataView(padded.buffer);
  const bits = bytes.length * 8;
  view.setUint32(padded.length - 8, Math.floor(bits / 0x100000000));
  view.setUint32(padded.length - 4, bits >>> 0);

  let h0 = 0x67452301;
  let h1 = 0xefcdab89;
  let h2 = 0x98badcfe;
  let h3 = 0x10325476;
  let h4 = 0xc3d2e1f0;
  const w = new Int32Array(80);
  for (let offset = 0; offset < padded.length; offset += 64) {
    for (let i = 0; i < 16; i++) w[i] = view.getInt32(offset + i * 4);
    for (let i = 16; i < 80; i++) {
      const x = w[i - 3] ^ w[i - 8] ^ w[i - 14] ^ w[i - 16];
      w[i] = (x << 1) | (x >>> 31);
    }
    let a = h0;
    let b = h1;
    let c = h2;
    let d = h3;
    let e = h4;
    for (let i = 0; i < 80; i++) {
      let f: number;
      let k: number;
      if (i < 20) {
        f = (b & c) | (~b & d);
        k = 0x5a827999;
      } else if (i < 40) {
        f = b ^ c ^ d;
        k = 0x6ed9eba1;
      } else if (i < 60) {
        f = (b & c) | (b & d) | (c & d);
        k = 0x8f1bbcdc;
      } else {
        f = b ^ c ^ d;
        k = 0xca62c1d6;
      }
      const t = (((a << 5) | (a >>> 27)) + f + e + k + w[i]) | 0;
      e = d;
      d = c;
      c = (b << 30) | (b >>> 2);
      b = a;
      a = t;
    }
    h0 = (h0 + a) | 0;
    h1 = (h1 + b) | 0;
    h2 = (h2 + c) | 0;
    h3 = (h3 + d) | 0;
    h4 = (h4 + e) | 0;
  }
  return [h0, h1, h2, h3, h4]
    .map((h) => (h >>> 0).toString(16).padStart(8, '0'))
    .join('');
};

/** Used for file paths only (fs archives), which the browser lacks. */
export const sha256 = (_data: string | Uint8Array): string => unsupported();

/**
 * A random UUID (v4). `crypto.randomUUID` exists only in secure contexts
 * (HTTPS, localhost); `getRandomValues` everywhere.
 */
export const randomUUID = (): string => {
  if (typeof globalThis.crypto.randomUUID === 'function') {
    return globalThis.crypto.randomUUID();
  }
  const bytes = globalThis.crypto.getRandomValues(new Uint8Array(16));
  bytes[6] = (bytes[6] & 0x0f) | 0x40;
  bytes[8] = (bytes[8] & 0x3f) | 0x80;
  const hex = Array.from(bytes, (b) => b.toString(16).padStart(2, '0'));
  return [
    hex.slice(0, 4),
    hex.slice(4, 6),
    hex.slice(6, 8),
    hex.slice(8, 10),
    hex.slice(10, 16),
  ]
    .map((part) => part.join(''))
    .join('-');
};

/** A value that follows an async call tree (AsyncLocalStorage). */
export type AsyncContext<T> = {
  run<R>(store: T, fn: () => R): R;
  getStore(): T | undefined;
};

/**
 * The browser has no AsyncLocalStorage, so it cannot tell which async run
 * a continuation belongs to. A value is seen while `fn` runs synchronously
 * (nested calls see the innermost) and, when `fn` returns a promise, until
 * it settles, but only while no other run with a different value is
 * pending: runs that overlap in time (two Automizer instances rendering at
 * once) see none, instead of each other's. For link schemes that means
 * the defaults only, for the logger the console.
 */
export const createAsyncContext = <T>(): AsyncContext<T> => {
  // runs on the call stack now: nested properly
  const sync: T[] = [];
  // runs whose promise has not settled
  const pending: T[] = [];
  const same = (a: T, b: T): boolean =>
    a === b ||
    (Array.isArray(a) &&
      Array.isArray(b) &&
      a.length === b.length &&
      a.every((x, i) => x === b[i]));
  return {
    getStore() {
      if (sync.length) return sync[sync.length - 1];
      const [first] = pending;
      return pending.every((store) => same(store, first)) ? first : undefined;
    },
    run<R>(store: T, fn: () => R): R {
      sync.push(store);
      let result: R;
      try {
        result = fn();
      } finally {
        sync.pop();
      }
      const then = (result as { then?: unknown })?.then;
      if (typeof then !== 'function') return result;
      pending.push(store);
      const done = () => {
        const i = pending.indexOf(store);
        if (i >= 0) pending.splice(i, 1);
      };
      (result as PromiseLike<unknown>).then(done, done);
      return result;
    },
  };
};
