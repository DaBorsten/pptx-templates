/**
 * Everything the library needs from Node besides `path` and `buffer`: the
 * file system, the home folder, hashes and async context.
 *
 * Bundlers that honor the `browser` field of package.json swap this file
 * for index.browser.ts, which has the same exports: the file system
 * functions throw there, the rest works without Node. Code in `src/` imports
 * Node's `fs`, `os`, `crypto`, `stream` and `async_hooks` only through this
 * module (the CLI and the template linter's config and watch mode excepted,
 * which only run in Node).
 */
import { AsyncLocalStorage } from 'async_hooks';
import { createHash, randomUUID as nodeRandomUUID } from 'crypto';
import fs from 'fs';
import os from 'os';
import { Readable } from 'stream';
import { pipeline } from 'stream/promises';

/** Whether this is the browser build (index.browser.ts). */
export const isBrowser = false;

/**
 * Throws in the browser ("file paths are not supported in the browser,
 * pass the bytes"); call it before working with a path the user gave.
 */
export const requireFileSystem = (): void => {};

export const readFileSync = fs.readFileSync;
export const realpathSync = fs.realpathSync;
export const existsSync = fs.existsSync;
export const accessSync = fs.accessSync;
export const statSync = fs.statSync;
export const readdirSync = fs.readdirSync;
export const mkdirSync = fs.mkdirSync;
export const openSync = fs.openSync;
export const fstatSync = fs.fstatSync;
export const readSync = fs.readSync;
export const closeSync = fs.closeSync;

export const readFile = fs.promises.readFile;
export const writeFile = fs.promises.writeFile;
export const readdir = fs.promises.readdir;
export const stat = fs.promises.stat;
export const mkdir = fs.promises.mkdir;
export const copyFile = fs.promises.copyFile;
export const rename = fs.promises.rename;
export const unlink = fs.promises.unlink;
export const rm = fs.promises.rm;

export type Stats = fs.Stats;

/**
 * A stream of a file's bytes that opens the file only when it is first
 * read: zipping a folder of thousands of files must not open them all at
 * once (EMFILE).
 */
export const lazyReadStream = (file: string): NodeJS.ReadableStream =>
  Readable.from(
    (async function* () {
      yield* fs.createReadStream(file);
    })(),
    { objectMode: false },
  );

/**
 * Writes `source` to `file`; settles when the file is complete or on an
 * error of either stream.
 */
export const writeStreamToFile = (
  source: NodeJS.ReadableStream,
  file: string,
): Promise<void> => pipeline(source, fs.createWriteStream(file));

/** The user's home folder. */
export const homedir = (): string => os.homedir();

/** Operating system as Node's `process.platform` names it. */
export const osPlatform = (): string => process.platform;

/** An environment variable, undefined in the browser. */
export const env = (name: string): string | undefined => process.env[name];

/** SHA-1 of `data` (strings as UTF-8), hex. For deduplication, not security. */
export const sha1 = (data: string | Uint8Array): string =>
  createHash('sha1').update(data).digest('hex');

/** SHA-256 of `data` (strings as UTF-8), hex. Only used for file paths. */
export const sha256 = (data: string | Uint8Array): string =>
  createHash('sha256').update(data).digest('hex');

/** A random UUID (v4). */
export const randomUUID = (): string => nodeRandomUUID();

/** A value that follows an async call tree (AsyncLocalStorage). */
export type AsyncContext<T> = {
  run<R>(store: T, fn: () => R): R;
  getStore(): T | undefined;
};

export const createAsyncContext = <T>(): AsyncContext<T> =>
  new AsyncLocalStorage<T>();
