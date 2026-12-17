import JSZip from 'jszip';

/**
 * How much memory and time a template and its data may cost, so that an
 * untrusted template (an upload) cannot hang or crash the page or the
 * server. Every limit can be raised; `Infinity` turns it off.
 */
export type Limits = {
  /**
   * Bytes of one XML part, by its zip header. XML takes up to ~36 times
   * its size once parsed: 30 MB of `<a:x/>` (74 KB deflated) took 5.5 GB.
   * Default 16 MB.
   */
  xmlPartSize?: number;
  /** Bytes of all XML parts together, by the zip headers. Default 64 MB. */
  xmlTotalSize?: number;
  /** Bytes of all parts together, by the zip headers. Default 4 GB. */
  totalSize?: number;
  /** Entries of the zip. Default 100,000. */
  entries?: number;
  /**
   * Evaluation steps of all template expressions of one deck together; a
   * loop runs its expressions many times. Default 50 million.
   */
  evaluationSteps?: number;
  /**
   * Characters and list items all template expressions of one deck produce
   * together. Default 100 million.
   */
  evaluationOutput?: number;
  /** Copies `flow()` may make of one slide (renderDeck). Default 1000. */
  flowPages?: number;
};

export const DEFAULT_LIMITS: Required<Limits> = {
  xmlPartSize: 16 * 1024 ** 2,
  xmlTotalSize: 64 * 1024 ** 2,
  totalSize: 4 * 1024 ** 3,
  entries: 100_000,
  evaluationSteps: 50_000_000,
  evaluationOutput: 100_000_000,
  flowPages: 1000,
};

/** The defaults with the limits given; `undefined` keeps a default. */
export const limitsOf = (limits?: Limits): Required<Limits> => {
  const result = { ...DEFAULT_LIMITS };
  for (const key of Object.keys(DEFAULT_LIMITS) as (keyof Limits)[]) {
    const value = limits?.[key];
    if (value === undefined) continue;
    if (typeof value !== 'number' || Number.isNaN(value) || value < 0) {
      throw new Error(
        `limits.${key}: ${String(value)} is not a number of at least 0 (Infinity turns it off)`,
      );
    }
    result[key] = value;
  }
  return result;
};

const XML_PART = /\.(xml|rels|vml)$/i;

const sizeOf = (file: JSZip.JSZipObject): number => {
  const size = (file as unknown as { _data?: { uncompressedSize?: unknown } })
    ._data?.uncompressedSize;
  if (!Number.isInteger(size)) return 0; // written by this library, not loaded
  // JSZip reads the header size as signed: 2 GiB and more come out negative
  return (size as number) < 0 ? 2 ** 32 + (size as number) : (size as number);
};

const tooMuch = (what: string, key: keyof Limits, limit: number) =>
  new Error(
    `${what}, more than limits.${key} (${limit}) allows. ` +
      'Raise it if you trust the template (zip bomb?)',
  );

/**
 * Throws when the zip headers of `zip` give more than `limits` allow. Read
 * before anything is inflated; reading never inflates past a header's size
 * (Node: zlib's maxOutputLength, browser: a counted stream).
 */
export const assertZipLimits = (zip: JSZip, limits?: Limits): void => {
  const max = limitsOf(limits);
  const files = Object.values(zip.files);
  if (files.length > max.entries) {
    throw tooMuch(`${files.length} zip entries`, 'entries', max.entries);
  }
  let total = 0;
  let xml = 0;
  for (const file of files) {
    const size = sizeOf(file);
    total += size;
    if (!XML_PART.test(file.name)) continue;
    xml += size;
    if (size > max.xmlPartSize) {
      throw tooMuch(
        `${file.name}: ${size} bytes of XML`,
        'xmlPartSize',
        max.xmlPartSize,
      );
    }
  }
  if (xml > max.xmlTotalSize) {
    throw tooMuch(`${xml} bytes of XML`, 'xmlTotalSize', max.xmlTotalSize);
  }
  if (total > max.totalSize) {
    throw tooMuch(`${total} bytes in all`, 'totalSize', max.totalSize);
  }
};

/** Bytes of all XML parts of a loaded zip, by the zip headers. */
export const xmlSizeOf = (zip: JSZip): number =>
  Object.values(zip.files)
    .filter((file) => XML_PART.test(file.name))
    .reduce((sum, file) => sum + sizeOf(file), 0);

/** `JSZip.loadAsync(content)`, then assertZipLimits. */
export const loadZip = async (
  content: Parameters<typeof JSZip.loadAsync>[0],
  limits?: Limits,
): Promise<JSZip> => {
  const zip = await JSZip.loadAsync(content);
  assertZipLimits(zip, limits);
  return zip;
};
