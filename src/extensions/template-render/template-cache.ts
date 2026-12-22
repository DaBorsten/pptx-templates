import { Buffer } from 'buffer';
import { XmlParseCache } from '../../helper/xml-parse-cache';
import { keepReads } from '../../helper/archive/jszip-fast-read';
import { assertZipLimits, Limits, loadZip, xmlSizeOf } from '../limits';
import type JSZip from 'jszip';
import { packPptx, type PackCache, type Packed } from './zip-pack';
import { bytesEqual } from '../bytes';
import {
  crc32,
  deflateRawSupported,
  deflateRaw,
  generatePptx,
} from './zip-writer';
import { loadSlideStyles, type SlideStyles } from '../text-flow';

export type CachedTemplate = {
  bytes: Buffer;
  zip: JSZip;
  /** Bytes of its XML parts, unpacked. */
  xmlSize: number;
  parseCache: XmlParseCache;
  countStyles: typeof loadSlideStyles;
  pack: typeof generatePptx;
};

// JSZip keeps views of the input. Compare against a private snapshot so
// even an in-place edit or a different view of the same buffer is safe.
const templates = new WeakMap<ArrayBufferLike, CachedTemplate>();

// Templates given as a path. The file is read and compared on every render, so nobody else holds its bytes.
const files = new Map<string, CachedTemplate>();

/**
 * Templates given as bytes, by their size and the CRC of their end (the
 * zip's directory), so that a new buffer with the same bytes (a template
 * fetched or read again for each render) finds the template opened
 * before; the bytes are compared in full. Weakly: a template here is kept
 * by the buffers it was rendered from (`templates`).
 */
const byContent = new Map<string, WeakRef<CachedTemplate>>();

// The directory's last entries and its end record tell templates apart;
// the comparison of all bytes decides.
const contentKey = (content: Buffer): string =>
  `${content.length}:${crc32(content.subarray(Math.max(0, content.length - 4096)))}`;

/**
 * Unpacked XML all kept templates have together. A small zip can inflate to
 * the 64 MB `limits` allow, and a parsed part takes about 25 times its size,
 * up to 80 times if it consists of tiny tags.
 */
const MAX_KEPT_XML = 4 * 1024 ** 2;

/** Templates kept, by path and by buffer together. */
const MAX_TEMPLATES = 16;

/** A path, or the buffers of one template, newest first. */
type Key = string | WeakRef<ArrayBufferLike>[];

/**
 * What both maps hold, the last used one at the end. Buffers weakly: a
 * template is gone with its last buffer.
 */
let recent: { key: Key; xmlSize: number }[] = [];

/** Forgets content keys of `template`, and of templates gone already. */
const unlink = (template?: CachedTemplate): void => {
  for (const [key, ref] of byContent) {
    const known = ref.deref();
    if (!known || known === template) byContent.delete(key);
  }
};

const drop = (key: Key): void => {
  if (typeof key === 'string') {
    files.delete(key);
    return;
  }
  for (const ref of key) {
    const buffer = ref.deref();
    if (!buffer) continue;
    unlink(templates.get(buffer));
    templates.delete(buffer);
  }
};

/** Drops a template its trust check rejected. */
export const forgetTemplate = (
  content: Buffer,
  file?: string,
  key = file === undefined ? contentKey(content) : undefined,
): void => {
  if (file === undefined) {
    const template = templates.get(content.buffer);
    templates.delete(content.buffer);
    if (!template || byContent.get(key)?.deref() === template) {
      byContent.delete(key);
    }
  } else files.delete(file);
  recent = recent.filter((entry) => {
    if (typeof entry.key === 'string') return entry.key !== file;
    entry.key = entry.key.filter((ref) => {
      const buffer = ref.deref();
      return buffer && (file !== undefined || buffer !== content.buffer);
    });
    return entry.key.length > 0;
  });
};

const keep = (
  template: CachedTemplate,
  content: Buffer,
  file: string | undefined,
  key: string | undefined,
): void => {
  forgetTemplate(content, file, key);
  if (template.xmlSize > MAX_KEPT_XML) return;
  const { xmlSize } = template;
  if (file === undefined) {
    // one entry per template: earlier buffers still in use keep it as well
    const index = recent.findIndex(
      ({ key }) =>
        typeof key !== 'string' &&
        key.some((ref) => templates.get(ref.deref()) === template),
    );
    const buffers =
      index < 0
        ? []
        : (recent.splice(index, 1)[0].key as WeakRef<ArrayBufferLike>[]);
    templates.set(content.buffer, template);
    unlink();
    byContent.set(key, new WeakRef(template));
    recent.push({ key: [new WeakRef(content.buffer), ...buffers], xmlSize });
  } else {
    files.set(file, template);
    recent.push({ key: file, xmlSize });
  }
  let xml = 0;
  let first = recent.length;
  while (
    first > 0 &&
    recent.length - first < MAX_TEMPLATES &&
    xml + recent[first - 1].xmlSize <= MAX_KEPT_XML
  ) {
    xml += recent[--first].xmlSize;
  }
  recent.splice(0, first).forEach(({ key }) => drop(key));
};

type Kept = Packed & { content: Buffer | string };

const sameContent = (a: Buffer | string, b: Buffer | string): boolean =>
  typeof a === 'string' || typeof b === 'string' ? a === b : bytesEqual(a, b);

// Reuse compression only after rendering and comparing the exact bytes.
// Each render builds its own map, publishing it only on success. A racing
// render can affect the hit rate but cannot change another deck's output.
const packer = (): typeof generatePptx => {
  let previous = new Map<string, Kept>();
  return async (zip, template) => {
    const last = previous;
    const next = new Map<string, Kept>();
    let remaining = 1024 * 1024;
    let slots = 512;
    const carry = (name: string, entry: Kept): void => {
      if (entry.content.length > remaining || !slots) return;
      slots--;
      remaining -= entry.content.length;
      next.set(name, entry);
    };
    // not only XML: chart copies bring embedded workbooks, which
    // PowerPoint stores and the output deflates
    const cache: PackCache = {
      get(name, content) {
        const known = last.get(name);
        if (!known || !sameContent(known.content, content)) return undefined;
        carry(name, known);
        return { crc: known.crc, size: known.size, data: known.data };
      },
      set(name, content, packed) {
        if (content.length > remaining || !slots) return;
        // bytes may be a view of a buffer someone else changes later
        const own =
          typeof content === 'string' ? content : Buffer.from(content);
        carry(name, { ...packed, content: own });
      },
    };
    const result = await packPptx(zip, deflateRaw, crc32, template, cache);
    previous = next;
    return result;
  };
};

/** A template opened from another buffer with the same bytes. */
const sameBytes = (
  content: Buffer,
  key: string,
): CachedTemplate | undefined => {
  const template = byContent.get(key)?.deref();
  return template && bytesEqual(template.bytes, content) ? template : undefined;
};

export const cachedTemplate = async (
  content: Buffer,
  limits?: Limits,
  /** The path `content` was read from. */
  file?: string,
): Promise<CachedTemplate | undefined> => {
  // Avoid retaining a second copy of large media-heavy presentations.
  if (content.length > 16 * 1024 ** 2) return undefined;
  const known =
    file === undefined ? templates.get(content.buffer) : files.get(file);
  const key = file === undefined ? contentKey(content) : undefined;
  const cached =
    known && bytesEqual(known.bytes, content)
      ? known
      : key === undefined
        ? undefined
        : sameBytes(content, key);
  if (cached) {
    await assertZipLimits(cached.zip, limits);
    // Rendered parts are parsed as well: a server that renders for weeks
    // must not fill the cache with them.
    if (cached.parseCache.keptChars > 2 * cached.xmlSize) {
      cached.parseCache = new XmlParseCache();
    }
    keep(cached, content, file, key);
    return cached;
  }
  // a file's bytes are ours already
  const bytes = file === undefined ? Buffer.from(content) : content;
  const zip = await loadZip(bytes, limits);
  const xmlSize = await xmlSizeOf(zip);
  if (xmlSize <= MAX_KEPT_XML) keepReads(zip);
  // XmlParseCache returns fresh documents. Limits, trust checks, expression
  // budgets, slide selection and all data-dependent work run on every call.
  const styles = new Map<string, SlideStyles>();
  let stylesOf: unknown;
  const template: CachedTemplate = {
    bytes,
    zip,
    xmlSize,
    parseCache: new XmlParseCache(),
    // Only the counting pass reads the original layout, master and theme.
    // Font resolution and line breaks depend on the current render.
    async countStyles(archive, path) {
      const known = styles.get(path);
      if (known) return known;
      const result = await loadSlideStyles(archive, path);
      // The slides of one render share their documents, those of another
      // render are further copies: keep one set.
      if (stylesOf !== archive) styles.clear();
      stylesOf = archive;
      if (styles.size < 8) styles.set(path, result);
      return result;
    },
    pack: deflateRawSupported() ? packer() : generatePptx,
  };
  keep(template, content, file, key);
  return template;
};
