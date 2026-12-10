import { Buffer } from 'buffer';
import path from 'path';
import {
  env,
  homedir,
  isBrowser,
  osPlatform,
  readdirSync,
  requireFileSystem,
  Stats,
  statSync,
} from '../../platform';
import { log } from '../../helper/logger';
import { FontFace, FontFaceInfo, readFontInfo } from './font-file';

const FONT_FILE = /\.(ttf|otf|ttc)$/i;

/**
 * A font for `flow()`: the path of a font file (.ttf, .otf, .ttc) or a
 * folder of them, or the contents of a font file with a name for messages.
 */
export type FontSource =
  string | { name: string; data: Uint8Array | ArrayBuffer };

/**
 * Fonts with the same metrics under another name. A server without the
 * Microsoft fonts usually has these (LibreOffice ships them), and text set in
 * them breaks exactly like in the original.
 */
const METRIC_ALIASES: Record<string, string[]> = {
  arial: ['liberation sans', 'arimo'],
  helvetica: ['liberation sans', 'arimo', 'arial'],
  'times new roman': ['liberation serif', 'tinos'],
  times: ['liberation serif', 'tinos', 'times new roman'],
  'courier new': ['liberation mono', 'cousine'],
  courier: ['liberation mono', 'cousine', 'courier new'],
  calibri: ['carlito'],
  cambria: ['caladea'],
  'liberation sans': ['arial', 'arimo'],
  'liberation serif': ['times new roman', 'tinos'],
  'liberation mono': ['courier new', 'cousine'],
  carlito: ['calibri'],
  caladea: ['cambria'],
};

/** Used, with a warning, when a font is not installed at all. */
const FALLBACK = [
  'liberation sans',
  'arial',
  'arimo',
  'helvetica',
  'dejavu sans',
  'noto sans',
];

export const systemFontFolders = (): string[] => {
  // a browser lets no page read its fonts
  if (isBrowser) return [];
  const home = homedir();
  switch (osPlatform()) {
    case 'win32':
      return [
        path.join(env('WINDIR') ?? 'C:\\Windows', 'Fonts'),
        path.join(env('LOCALAPPDATA') ?? '', 'Microsoft', 'Windows', 'Fonts'),
      ];
    case 'darwin':
      return [
        '/System/Library/Fonts',
        '/Library/Fonts',
        path.join(home, 'Library', 'Fonts'),
      ];
    default:
      return [
        '/usr/share/fonts',
        '/usr/local/share/fonts',
        path.join(home, '.fonts'),
        path.join(home, '.local', 'share', 'fonts'),
      ];
  }
};

const listFontFiles = (entry: string, depth = 0): string[] => {
  let stat: Stats;
  try {
    stat = statSync(entry);
  } catch {
    return [];
  }
  if (stat.isFile()) return FONT_FILE.test(entry) ? [entry] : [];
  if (!stat.isDirectory() || depth > 6) return [];
  let names: string[];
  try {
    names = readdirSync(entry).sort();
  } catch {
    return [];
  }
  return names.flatMap((name) =>
    listFontFiles(path.join(entry, name), depth + 1),
  );
};

/*
 * Font files never change while a process runs, so their names and parsed
 * metrics are cached for the whole process. This is a read-only cache of
 * file contents, not state of an Automizer instance.
 */
const infoCache = new Map<string, FontFaceInfo[]>();
const faceCache = new Map<string, FontFace>();
/**
 * The font files of the system font folders. Listing them takes a stat()
 * per file (hundreds on Windows) and every render with flow() may need
 * them, so they are listed once per process. Fonts installed while the
 * process runs are found after a restart, as by most applications.
 *
 * The `fonts` folders a caller passes are listed by each FontRegistry
 * (each render) instead: a caller may add font files to them at any time.
 */
let systemFontFiles: string[] | undefined;

const listSystemFontFiles = (): string[] => {
  systemFontFiles ??= systemFontFolders().flatMap((entry) =>
    listFontFiles(entry),
  );
  return systemFontFiles;
};

const infoOf = (file: string): FontFaceInfo[] => {
  let info = infoCache.get(file);
  if (!info) {
    try {
      info = readFontInfo(file);
    } catch {
      info = []; // not a readable font: skip
    }
    infoCache.set(file, info);
  }
  return info;
};

/**
 * Fonts given as bytes, cached per data object (a browser preview renders
 * often with the same fonts): the faces by `name`, the loaded faces by
 * `name#index`. Gone with the data.
 */
type ByteFontCache = {
  info: Map<string, FontFaceInfo[]>;
  faces: Map<string, FontFace>;
};
const byteFontCache = new WeakMap<object, ByteFontCache>();

const byteCacheOf = (data: object): ByteFontCache => {
  let cache = byteFontCache.get(data);
  if (!cache) {
    cache = { info: new Map(), faces: new Map() };
    byteFontCache.set(data, cache);
  }
  return cache;
};

const toBuffer = (data: Uint8Array | ArrayBuffer): Buffer =>
  data instanceof Uint8Array
    ? Buffer.from(data.buffer, data.byteOffset, data.byteLength)
    : Buffer.from(data);

const byteInfoOf = (font: Exclude<FontSource, string>): FontFaceInfo[] => {
  const cache = byteCacheOf(font.data).info;
  let info = cache.get(font.name);
  if (!info) {
    try {
      info = FontFace.describe(toBuffer(font.data), font.name);
    } catch (error) {
      throw new Error(
        `flow(): font "${font.name}" is not a font file: ` +
          (error as Error).message,
        { cause: error },
      );
    }
    cache.set(font.name, info);
  }
  return info;
};

/** `data`: the bytes of a font given as bytes, else read from info.file. */
const faceOf = (
  info: FontFaceInfo,
  data?: Uint8Array | ArrayBuffer,
): FontFace => {
  const key = `${info.file}#${info.index}`;
  const cache = data ? byteCacheOf(data).faces : faceCache;
  let face = cache.get(key);
  if (!face) {
    try {
      face = FontFace.load(info, data && toBuffer(data));
    } catch (error) {
      throw new Error(
        `flow(): cannot read font ${info.file}: ${(error as Error).message}`,
        { cause: error },
      );
    }
    cache.set(key, face);
  }
  return face;
};

/** Finds the font file for a typeface name, bold and italic. */
export class FontRegistry {
  private ownIndex?: FontFaceInfo[];
  private index?: FontFaceInfo[];
  private readonly resolved = new Map<string, FontFace>();
  private readonly warned = new Set<string>();
  /** The bytes of the faces of fonts given as bytes. */
  private readonly data = new Map<FontFaceInfo, Uint8Array | ArrayBuffer>();

  /**
   * @param folders Font files or folders, or fonts as bytes, searched in
   *   this order. The system font folders are appended unless `system` is
   *   false (default: true in Node, false in the browser, which has none).
   */
  constructor(
    private readonly folders: FontSource[] = [],
    private readonly system = !isBrowser,
  ) {}

  /** The faces of `folders` only, listed once per registry. */
  private ownFaces(): FontFaceInfo[] {
    this.ownIndex ??= this.folders.flatMap((entry) => {
      if (typeof entry === 'string') {
        requireFileSystem();
        return listFontFiles(entry).flatMap(infoOf);
      }
      const info = byteInfoOf(entry);
      info.forEach((face) => this.data.set(face, entry.data));
      return info;
    });
    return this.ownIndex;
  }

  /** The faces of `folders`, then those of the system font folders. */
  private faces(): FontFaceInfo[] {
    this.index ??= this.system
      ? [...this.ownFaces(), ...listSystemFontFiles().flatMap(infoOf)]
      : this.ownFaces();
    return this.index;
  }

  private find(
    family: string,
    bold: boolean,
    italic: boolean,
  ): FontFaceInfo | undefined {
    const score = (f: FontFaceInfo) =>
      (f.bold === bold ? 2 : 0) + (f.italic === italic ? 1 : 0);
    // Style first; then the legacy name ("Arial", not "Arial Narrow" with
    // the typographic family "Arial"), normal width, the weight closest to
    // 400 or 700. The first face wins a full tie.
    const rank = (f: FontFaceInfo) => [
      score(f),
      f.legacyFamilies?.includes(family) ? 1 : 0,
      f.width === 5 ? 1 : 0,
      -Math.abs((f.weight || (f.bold ? 700 : 400)) - (bold ? 700 : 400)),
    ];
    const better = (a: FontFaceInfo, b: FontFaceInfo) => {
      const ra = rank(a);
      const rb = rank(b);
      const i = ra.findIndex((v, k) => v !== rb[k]);
      return i !== -1 && ra[i] > rb[i];
    };
    const best = (faces: FontFaceInfo[]) => {
      const candidates = faces.filter((f) => f.families.includes(family));
      if (!candidates.length) return undefined;
      return candidates.reduce((b, f) => (better(f, b) ? f : b));
    };
    // The system fonts come after `folders` and only replace a face that
    // does not match exactly: reading them (hundreds of files on Windows)
    // is needed only then
    const own = best(this.ownFaces());
    if (own && score(own) === 3 && own.legacyFamilies.includes(family)) {
      return own;
    }
    return best(this.faces());
  }

  /** The face to measure a typeface with; never undefined (falls back). */
  face(typeface: string, bold = false, italic = false): FontFace {
    const family = typeface.trim().toLowerCase();
    const key = `${family}|${bold}|${italic}`;
    const cached = this.resolved.get(key);
    if (cached) return cached;

    let info = this.find(family, bold, italic);
    for (const alias of METRIC_ALIASES[family] ?? []) {
      if (info) break;
      info = this.find(alias, bold, italic);
    }
    if (!info) {
      for (const fallback of FALLBACK) {
        info = this.find(fallback, bold, italic);
        if (info) break;
      }
      info ??= this.ownFaces()[0] ?? this.faces()[0];
      if (!info) {
        throw new Error(
          `flow(): no font to measure "${typeface}" with. ` +
            (isBrowser
              ? 'Pass the fonts as bytes in the `fonts` option.'
              : 'Pass the font files or their folder in the `fonts` option.'),
        );
      }
      if (!this.warned.has(family)) {
        this.warned.add(family);
        log.warn(
          `flow(): font "${typeface}" not found, measuring with ` +
            `"${info.families[0]}" instead. Pass its file in the \`fonts\` ` +
            'option for exact results.',
        );
      }
    }
    const face = faceOf(info, this.data.get(info));
    this.resolved.set(key, face);
    return face;
  }
}
