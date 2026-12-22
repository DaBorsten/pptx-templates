import { Buffer } from 'buffer';
import { isBrowser } from '../../platform';

/**
 * Whether two byte arrays hold the same bytes, four at a time. The
 * `buffer` package that stands in for Node's in the browser copies both
 * arguments before it compares them.
 */
export const equalWords = (a: Uint8Array, b: Uint8Array): boolean => {
  if (a.length !== b.length) return false;
  if (a === b) return true;
  const n = a.length;
  let i = 0;
  const offset = a.byteOffset & 3;
  if (n >= 64 && offset === (b.byteOffset & 3)) {
    const head = (4 - offset) & 3;
    for (; i < head; i++) if (a[i] !== b[i]) return false;
    const words = (n - head) >>> 2;
    const x = new Int32Array(a.buffer, a.byteOffset + head, words);
    const y = new Int32Array(b.buffer, b.byteOffset + head, words);
    for (let k = 0; k < words; k++) if (x[k] !== y[k]) return false;
    i = head + words * 4;
  }
  for (; i < n; i++) if (a[i] !== b[i]) return false;
  return true;
};

/** Whether two byte arrays hold the same bytes; Node compares natively. */
export const bytesEqual = (a: Uint8Array, b: Uint8Array): boolean =>
  isBrowser
    ? equalWords(a, b)
    : a.length === b.length && Buffer.compare(a, b) === 0;
