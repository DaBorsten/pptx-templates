import { Buffer } from 'buffer';
import {
  CornerRadius,
  ImageBorder,
  ShapeAdjustments,
  ShapePreset,
} from '../shape-geometry/types';
import type { FlowCache, FlowPlan, FlowShown } from '../text-flow/flow';
import type { FontSource } from '../text-flow/fonts';
import type { Limits } from '../limits';

/** Values (and functions) the expressions in template tags can reference. */
export type TemplateData = Record<string, unknown>;

export type RenderTemplateOptions = {
  /** Default: '{{' */
  openingTag?: string;
  /** Default: '}}' */
  closingTag?: string;
  /**
   * docx-templates spelling of the delimiters: one string for both sides
   * (`'+++'`) or `[opening, closing]`. `openingTag`/`closingTag` win.
   */
  cmdDelimiter?: string | [string, string];
  /** Throw on unknown identifiers instead of treating them as undefined. */
  strict?: boolean;
  /**
   * Let `match`, `matchAll` and `search` take a string pattern
   * (`name.match('^A')`). The string is compiled to a regular expression,
   * and a crafted one can block the process for minutes, so set this only
   * for templates you trust. A `RegExp` from the data always works.
   * Default: false
   */
  allowStringPatterns?: boolean;
  /**
   * Link schemes allowed on top of http, https, mailto and tel, for
   * `{{LINK}}` and `<a href>` in `{{HTML}}`. `'file'` also allows targets
   * without a scheme (relative paths, `C:\…`, `\\host\share`).
   * Default: none
   */
  allowedLinkSchemes?: string[];
  /**
   * How much a template may cost (zip sizes, evaluation steps and output
   * of a deck, flow() copies); see `Limits`. Each limit can be raised,
   * `Infinity` turns it off. The slides of one deck share the first
   * render's evaluation limits.
   */
  limits?: Limits;
  /**
   * Extra names (helpers, constants) for expressions, looked up after `data`,
   * so `data` can shadow them.
   */
  additionalJsContext?: Record<string, unknown>;
  /** Throw when an insertion evaluates to null or undefined. Default: false */
  rejectNullish?: boolean;
  /**
   * Called when a command fails to evaluate; its return value is used as the
   * command's result (inserted text, IF condition, FOR list, …).
   */
  errorHandler?: (error: Error, command: string) => unknown;
  /**
   * `false`: keep going after an evaluation error and throw one error listing
   * all failed commands at the end. Default: true (throw on the first error).
   */
  failFast?: boolean;
  /** Turn `\n` in inserted values into line breaks. Default: true */
  processLineBreaks?: boolean;
  /**
   * Replace typographic quotes from AutoCorrect with straight ones before a
   * command is parsed, as docx-templates does: `“ ” „` → `"`, `‘ ’ ‚` → `'`.
   * This applies to the whole command, also to quotes inside a string
   * (`'Ada’s'` then ends after `Ada`). Default: false
   */
  fixSmartQuotes?: boolean;
  /**
   * Folder that file paths in `{{IMAGE …}}` values are read from:
   * `{ "logo": "images/logo.png" }` with `{{IMAGE logo}}`. Paths cannot
   * leave it. Without it, a path is an error. The CLI uses the folder of
   * the data file.
   */
  imageRoot?: string;
  /**
   * Font files (.ttf, .otf, .ttc) or folders that `flow()` measures text
   * with, or fonts as bytes: `{ name: 'Carlito', data }`. They are searched
   * first, then the system font folders. Fonts with the same metrics stand
   * in for missing ones (Liberation Sans for Arial, Carlito for Calibri, …).
   * In the browser, only bytes.
   */
  fonts?: FontSource[];
  /**
   * Whether `flow()` searches the system font folders after `fonts`.
   * Default: true in Node, false in the browser. Pass `false` (and the
   * fonts as bytes) where a server and a browser must break the same lines.
   */
  systemFonts?: boolean;
  /**
   * What `flow()` does with entries that fit into none of its text boxes:
   * log a warning (`'warn'`, default) or throw (`'error'`). `flowRest(list)`
   * returns them in the template.
   */
  flowOverflow?: 'warn' | 'error';
  /**
   * When the entries of `flow()` need more than one slide: which of these
   * slides to render, 0-based. `countFlowPages` tells how many there are;
   * `renderDeck` adds them by itself. Default: 0, the first one.
   */
  flowPage?: number;
  /** Called with the number of slides the `flow()` lists of a slide need. */
  onFlowPages?: (pages: number) => void;
  /**
   * A `new FlowCache()` shared by the renders of one template slide with
   * one set of data (`countFlowPages` and each `flowPage`): the list is
   * measured once instead of once per copy. `renderDeck` does this by
   * itself.
   */
  flowCache?: FlowCache;
  /**
   * The entries that earlier slides show with `flow()`: `flowContinue(list)`
   * leaves them out. `renderDeck` passes it by itself. Without it,
   * `flowContinue(list)` is the whole list.
   */
  flowShown?: FlowShown;
  /** Called with the distribution of each `flow()` list of the slide. */
  onFlowPlan?: (plan: FlowPlan, list: unknown) => void;
};

export type TemplateCommandType =
  | 'INS'
  | 'IF'
  | 'ELSE-IF'
  | 'ELSE'
  | 'END-IF'
  | 'FOR'
  | 'END-FOR'
  | 'EXEC'
  | 'ALIAS'
  | 'HTML'
  | 'LINK'
  | 'IMAGE'
  | 'HIDE-SLIDE';

/**
 * IMAGE options that a shape filled through its alt text decides itself
 * (size and rotation); renderer and lint reject them there.
 */
export const FILL_FIXED_OPTIONS = ['width', 'height', 'rotation'] as const;

/** Value of an `{{IMAGE …}}` tag (docx-templates compatible). */
export type TemplateImage = {
  /**
   * Image contents: Buffer, ArrayBuffer, base64 string, data URL, or a
   * file path relative to the `imageRoot` option (`images/logo.png`).
   */
  data: Buffer | ArrayBuffer | Uint8Array | string;
  /**
   * '.png', '.jpg', '.jpeg' or '.gif'. Optional: taken from a data URL or
   * file path, else from the first bytes of the data.
   */
  extension?: string;
  /** Width in cm. Omit both: fit into the shape, keeping the aspect ratio. */
  width?: number;
  /** Height in cm. Only one of width/height: the other keeps the aspect. */
  height?: number;
  /** Alternative text. */
  alt?: string;
  /** Rotation in degrees, clockwise. */
  rotation?: number;
  /**
   * Shape the picture is cropped to ("Crop to Shape"): any DrawingML preset
   * geometry, e.g. 'roundRect', 'ellipse', 'heart'. Defaults to 'rect', or to
   * 'roundRect' when `cornerRadius` is given.
   */
  shape?: ShapePreset;
  /**
   * Corner radius on the shorter side of the picture: a number in cm, or a
   * string like '10%', '12px', '4pt'. '50%' is the maximum. Only for the
   * rounded shapes ('roundRect', 'round1Rect', 'round2SameRect',
   * 'round2DiagRect', 'snipRoundRect').
   */
  cornerRadius?: CornerRadius;
  /** Raw adjust values of the shape, e.g. `{ adj: 25000 }`. Win over `cornerRadius`. */
  shapeAdjustments?: ShapeAdjustments;
  /** Border along the outline of the shape: hex `color`, `width` in pt. */
  border?: ImageBorder;
};

export type TemplateCommand = {
  /** 1-based slide number (file name based: ppt/slides/slide<N>.xml). */
  slide: number;
  /** Name of the shape that holds the command. */
  shape?: string;
  /** The tag as written, e.g. `{{IF user.vip}}`. */
  raw: string;
  type: TemplateCommandType;
  /** The command without keyword, e.g. `user.vip`. */
  code: string;
};

export type ListTemplateCommandsOptions = Pick<
  RenderTemplateOptions,
  'openingTag' | 'closingTag' | 'cmdDelimiter' | 'limits'
>;
