import { Buffer } from 'buffer';
import { XmlParseCache } from '../../helper/xml-parse-cache';
import { keepReads } from '../../helper/archive/jszip-fast-read';
import { assertZipLimits, Limits, loadZip, xmlSizeOf } from '../limits';
import type JSZip from 'jszip';
import { packPptx } from './zip-pack';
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
 * Unpacked XML all kept templates have together. A small zip can inflate to
 * the 64 MB `limits` allow, and a parsed part takes about 25 times its size,
 * up to 80 times if it consists of tiny tags.
 */
const MAX_KEPT_XML = 4 * 1024 ** 2;

/** Templates kept, by path and by buffer together. */
const MAX_TEMPLATES = 16;

type Key = string | WeakRef<ArrayBufferLike>;

/**
 * What both maps hold, the last used one at the end. Buffers weakly: a
 * template is gone with its buffer.
 */
let recent: { key: Key; xmlSize: number }[] = [];

const drop = (key: Key): void => {
  if (typeof key === 'string') files.delete(key);
  else if (key.deref()) templates.delete(key.deref());
};

/** Drops a template its trust check rejected. */
export const forgetTemplate = (content: Buffer, file?: string): void => {
  if (file === undefined) templates.delete(content.buffer);
  else files.delete(file);
  recent = recent.filter(({ key }) =>
    typeof key === 'string'
      ? key !== file
      : key.deref() && (file !== undefined || key.deref() !== content.buffer),
  );
};

const keep = (
  template: CachedTemplate,
  content: Buffer,
  file: string | undefined,
): void => {
  forgetTemplate(content, file);
  if (template.xmlSize > MAX_KEPT_XML) return;
  if (file === undefined) {
    templates.set(content.buffer, template);
  } else {
    files.set(file, template);
  }
  const { xmlSize } = template;
  recent.push({ key: file ?? new WeakRef(content.buffer), xmlSize });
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

type Parts = Map<string, { bytes: Buffer; compressed: Buffer }>;

// Reuse compression only after rendering and comparing the exact bytes.
// Each render builds its own map, publishing it only on success. A racing
// render can affect the hit rate but cannot change another deck's output.
const packer = (): typeof generatePptx => {
  let previous: Parts = new Map();
  return async (zip) => {
    const last = previous;
    const next: Parts = new Map();
    let remaining = 1024 * 1024;
    let slots = 512;
    const result = await packPptx(
      zip,
      async (bytes, name) => {
        if (
          !/\.(xml|rels)$/i.test(name) ||
          bytes.length > remaining ||
          !slots
        ) {
          return deflateRaw(bytes);
        }
        slots--;
        remaining -= bytes.length;
        const known = last.get(name);
        const entry = known?.bytes.equals(bytes)
          ? known
          : { bytes: Buffer.from(bytes), compressed: await deflateRaw(bytes) };
        next.set(name, entry);
        return entry.compressed;
      },
      crc32,
    );
    previous = next;
    return result;
  };
};

export const cachedTemplate = async (
  content: Buffer,
  limits?: Limits,
  /** The path `content` was read from. */
  file?: string,
): Promise<CachedTemplate | undefined> => {
  // Avoid retaining a second copy of large media-heavy presentations.
  if (content.length > 16 * 1024 ** 2) return undefined;
  const cached =
    file === undefined ? templates.get(content.buffer) : files.get(file);
  if (cached && cached.bytes.equals(content)) {
    await assertZipLimits(cached.zip, limits);
    // Rendered parts are parsed as well: a server that renders for weeks
    // must not fill the cache with them.
    if (cached.parseCache.keptChars > 2 * cached.xmlSize) {
      cached.parseCache = new XmlParseCache();
    }
    keep(cached, content, file);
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
  keep(template, content, file);
  return template;
};
