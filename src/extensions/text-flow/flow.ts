import { serializeXml } from '../../helper/xml-serializer';
import { XmlElement } from '../../types/xml-types';
import { log } from '../../helper/logger';
import { FontRegistry, FontSource } from './fonts';
import {
  joinStacks,
  measureParagraph,
  Stack,
  stackHeight,
  stackOf,
} from './layout';
import {
  BoxGeometry,
  groupOf,
  groupScale,
  ShapeStyles,
  SlideStyles,
} from './styles';

/** What the template renderer provides to `flow()`. */
export type FlowHost = {
  /**
   * Renders a detached copy of a text body in which `flow()` returns
   * `entries`, without side effects on the slide; returns its paragraphs
   * (none if nothing is left of the template). `page` (0-based): the slide
   * it is measured for, which `flowPage` gives. `starts` gets the index
   * of the first paragraph of each entry, nothing if they are not known.
   */
  renderCopy(
    body: XmlElement,
    entries: unknown[],
    page: number,
    starts?: number[],
  ): Promise<XmlElement[]>;
  /**
   * What the text of a box can depend on besides its entries: the slide
   * (`flowPage`), the place of an entry in the box (`$idx`, a counter).
   */
  dependsOn(body: XmlElement): { page: boolean; place: boolean };
  /**
   * Boxes with the same key render and measure alike, so they share one
   * measurement; undefined measures the box by itself.
   */
  measureKey?(body: XmlElement): string | undefined;
  /** Layout, master, theme and presentation defaults of the slide. */
  styles(): Promise<SlideStyles>;
};

export type FlowOptions = {
  /** Font files or folders, or fonts as bytes, searched before the system fonts. */
  fonts?: FontSource[];
  /**
   * Whether the system fonts are searched after `fonts`. Default: true in
   * Node, false in the browser.
   */
  systemFonts?: boolean;
  /** Entries that fit nowhere: log a warning (default) or throw. */
  flowOverflow?: 'warn' | 'error';
  /**
   * 0-based: which of the slides the list needs is rendered. Without it,
   * the first one, and entries that need more slides count as overflow.
   */
  flowPage?: number;
  /** Called with the number of slides the lists of the slide need. */
  onFlowPages?: (pages: number) => void;
  /** Keeps the distribution for the other copies of the slide. */
  flowCache?: FlowCache;
  /** Called with the distribution of each list (renderDeck: flowContinue). */
  onFlowPlan?: (plan: FlowPlan, list: unknown) => void;
};

type Box = {
  body: XmlElement;
  name: string;
  geometry: BoxGeometry;
  /** Its text on a slide (page). */
  on(page: number): Promise<Measured>;
};

/** The text of a box on one page. */
type Measured = {
  /** Paragraphs that are not part of the loop, before and after it. */
  head: Stack;
  tail: Stack;
  /** Paragraphs of an entry behind those in the box, `taken`. */
  entry(index: number, taken: number[]): Promise<Stack>;
  /**
   * All paragraphs with these entries in the box, if where an entry stands
   * matters (`$idx`, a counter); else undefined, the sum is exact.
   */
  exact(indexes: number[]): Promise<Stack | undefined>;
};

const NOTHING = stackOf([]);

/** `{ measure: false }`: entries are counted only. */
const UNMEASURED: Measured = {
  head: NOTHING,
  tail: NOTHING,
  entry: async () => NOTHING,
  exact: async () => undefined,
};

/**
 * Measures the text of a box, each entry when it is needed: a list spreads
 * over many pages, and most of its entries are never tried on most of them.
 */
class Measurement implements Measured {
  head = NOTHING;
  tail = NOTHING;
  private fixed: XmlElement[] = [];
  /** Paragraphs of `fixed` before the loop; unknown until an entry shows. */
  private split?: number;
  private readonly firsts = new Map<
    number,
    { stack: Stack; paragraphs: number }
  >();
  private readonly others = new Map<number, Stack>();
  /** Entries rendered together, each measured at its place in the box. */
  private run?: { indexes: number[]; stacks: Stack[] };
  /** How many entries to render together: as many as the last box took. */
  private runLength = 8;

  constructor(
    private readonly name: string,
    private readonly list: unknown[],
    /** The text of an entry depends on its place in the box. */
    private readonly place: boolean,
    private readonly render: (
      entries: unknown[],
      starts?: number[],
    ) => Promise<XmlElement[]>,
    private readonly measure: (paragraphs: XmlElement[]) => Stack,
  ) {}

  static async open(
    ...args: ConstructorParameters<typeof Measurement>
  ): Promise<Measurement> {
    const measurement = new Measurement(...args);
    // Without entries: the paragraphs around the loop
    measurement.fixed = await measurement.render([]);
    measurement.head = measurement.measure(measurement.fixed);
    return measurement;
  }

  async entry(index: number, taken: number[]): Promise<Stack> {
    if (!taken.length || !this.place) {
      return (await this.first(index)).stack;
    }
    const inRun = await this.fromRun(index, taken);
    if (inRun) return inRun;
    const [first] = taken;
    let stack = this.others.get(index);
    if (!stack) {
      // What it adds behind another entry, such as a line between the two
      const { paragraphs } = await this.first(first);
      const both = await this.render([this.list[first], this.list[index]]);
      stack = this.measure(this.loopOf(both).slice(paragraphs));
      this.others.set(index, stack);
    }
    return stack;
  }

  async exact(indexes: number[]): Promise<Stack | undefined> {
    if (!this.place) return undefined;
    this.runLength = Math.max(8, indexes.length + 1);
    // Text behind the loop can depend on the number of entries
    if (this.split === this.fixed.length && this.isRun(indexes, true)) {
      return this.run.stacks
        .slice(0, indexes.length)
        .reduce(joinStacks, this.head);
    }
    return this.measure(await this.render(indexes.map((i) => this.list[i])));
  }

  private isRun(indexes: number[], measured = false): boolean {
    const { run } = this;
    return (
      !!run &&
      (!measured || run.stacks.length >= indexes.length) &&
      indexes.every((i, at) => run.indexes[at] === i)
    );
  }

  /**
   * The entry at its place, rendered together with `taken` and the entries
   * that follow. Undefined behind an entry that was left out: rendering all
   * of `taken` again for each of those would take quadratic time.
   */
  private async fromRun(
    index: number,
    taken: number[],
  ): Promise<Stack | undefined> {
    const at = taken.length;
    if (at === 1 ? this.run?.indexes[0] !== taken[0] : this.isRunEnd(taken)) {
      const length = Math.max(this.runLength, 2 * at);
      const indexes = [...taken];
      for (let i = index; i < this.list.length && indexes.length < length;) {
        indexes.push(i++);
      }
      this.run = await this.measureRun(indexes);
    }
    return this.isRun(taken) && this.run.indexes[at] === index
      ? this.run.stacks[at]
      : undefined;
  }

  private isRunEnd(taken: number[]): boolean {
    return this.run?.indexes.length === taken.length && this.isRun(taken);
  }

  private async measureRun(indexes: number[]): Promise<Measurement['run']> {
    const starts: number[] = [];
    const rendered = await this.render(
      indexes.map((i) => this.list[i]),
      starts,
    );
    this.loopOf(rendered);
    if (starts.length !== indexes.length || starts[0] !== this.split) {
      // not tried again for this box: entries are measured in pairs
      return { indexes: [indexes[0], -1], stacks: [] };
    }
    const end = rendered.length - (this.fixed.length - this.split);
    const stacks = starts.map((start, i) =>
      this.measure(rendered.slice(start, starts[i + 1] ?? end)),
    );
    return { indexes, stacks };
  }

  private async first(index: number) {
    let first = this.firsts.get(index);
    if (!first) {
      const loop = this.loopOf(await this.render([this.list[index]]));
      first = { stack: this.measure(loop), paragraphs: loop.length };
      this.firsts.set(index, first);
    }
    return first;
  }

  /** The loop's output: it sits between a common head and a common tail. */
  private loopOf(rendered: XmlElement[]): XmlElement[] {
    const { fixed } = this;
    if (this.split === undefined) {
      const fixedXml = fixed.map(serializeXml);
      const renderedXml = rendered.map(serializeXml);
      const added = rendered.length - fixed.length;
      const split = Array.from({ length: fixed.length + 1 }, (_, k) => k).find(
        (k) =>
          added >= 0 &&
          fixedXml.every((x, i) => renderedXml[i < k ? i : i + added] === x),
      );
      if (split === undefined) {
        throw new Error(
          `flow(): in "${this.name}", put {{FOR …}} and {{END-FOR}} into ` +
            'paragraphs of their own, around whole paragraphs',
        );
      }
      // An entry that renders nothing does not show where the loop is
      if (!added) return [];
      this.split = split;
      this.head = this.measure(fixed.slice(0, split));
      this.tail = this.measure(fixed.slice(split));
    }
    return rendered.slice(
      this.split,
      rendered.length - (fixed.length - this.split),
    );
  }
}

/**
 * Boxes that take the same entries: the flow boxes of one list inside one
 * PowerPoint group (a card), or a single box outside of groups.
 */
type Slot = {
  boxes: Box[];
  /** The p:grpSp of a card. */
  group?: XmlElement;
  /** Top left corner on the slide, in points (reading order). */
  x: number;
  y: number;
};

/**
 * Where the entries of a list go. It names a box by its position among the
 * flow boxes of the slide, so it holds for every copy of the slide.
 */
export type FlowPlan = {
  list: unknown[];
  /** Per slide (page): the entries of each box. */
  pages: Map<number, number[]>[];
  /** Per page: the index of the first entry after it. */
  ends: number[];
  /** Indexes of the entries that fit into no box, ascending. */
  unplaced: number[];
  /** Names of the boxes, for messages. */
  names: string[];
};

/**
 * Measuring a list takes most of the time of `flow()`. A cache passed as
 * `flowCache` to every render of one template slide (`countFlowPages` and
 * the `flowPage` copies) lets them share one measurement. A render whose
 * boxes, limits, text around the loop or list differ measures again; what
 * `flowPage` changes is part of the one measurement. Use
 * one cache per template slide and set of data.
 */
export class FlowCache {
  /** @internal */
  readonly plans = new Map<string, FlowPlan>();
}

const isObject = (value: unknown): value is object =>
  (typeof value === 'object' && value !== null) || typeof value === 'function';

/** The list a `flowContinue()` result was taken from. */
const continuedFrom = new WeakMap<object, object>();

/** The list of the data that `list` stands for. */
const originOf = (list: unknown): object | undefined =>
  isObject(list) ? (continuedFrom.get(list) ?? list) : undefined;

const count = (counts: Map<unknown, number>, entry: unknown): void => {
  counts.set(entry, (counts.get(entry) ?? 0) + 1);
};

/**
 * The entries that `flow()` lists of earlier slides of a deck show, for
 * `flowContinue(list)`. `renderDeck` keeps one by itself. Objects are
 * compared with `===`, wherever they were shown. Strings and numbers count
 * only for the same list (the array of the data, or a `flowContinue()` of
 * it); of equal ones, as many are skipped as were shown.
 */
export class FlowShown {
  private readonly objects = new Map<unknown, number>();
  /** Strings, numbers, …: per list of the data. */
  private readonly values = new Map<object | undefined, Map<unknown, number>>();

  /**
   * Marks `entries` as shown; `list` is the list `flow()` got, for the
   * strings and numbers among them.
   */
  add(entries: Iterable<unknown>, list?: unknown): void {
    const origin = originOf(list);
    for (const entry of entries) {
      if (isObject(entry)) {
        count(this.objects, entry);
      } else {
        if (!this.values.has(origin)) this.values.set(origin, new Map());
        count(this.values.get(origin), entry);
      }
    }
  }

  /** The entries of `list` that are not shown yet, in their order. */
  continue(list: unknown): unknown[] {
    if (list === null || list === undefined) return [];
    if (typeof (list as Iterable<unknown>)[Symbol.iterator] !== 'function') {
      throw new Error('flowContinue() needs a list');
    }
    const origin = originOf(list);
    const values = this.values.get(origin);
    const used = new Map<unknown, number>();
    const result = Array.from(list as Iterable<unknown>).filter((entry) => {
      const shown = (isObject(entry) ? this.objects : values)?.get(entry) ?? 0;
      const skipped = used.get(entry) ?? 0;
      if (skipped >= shown) return true;
      used.set(entry, skipped + 1);
      return false;
    });
    if (origin) continuedFrom.set(result, origin);
    return result;
  }

  /** A copy that later `add` calls on this one do not change. */
  clone(): FlowShown {
    const copy = new FlowShown();
    this.objects.forEach((n, entry) => copy.objects.set(entry, n));
    this.values.forEach((counts, origin) =>
      copy.values.set(origin, new Map(counts)),
    );
    return copy;
  }
}

/** The entries a plan puts onto one of its pages (0-based). */
export const flowPlanEntries = (plan: FlowPlan, page: number): unknown[] => {
  const indexes = new Set([...(plan.pages[page]?.values() ?? [])].flat());
  return [...indexes].sort((a, b) => a - b).map((i) => plan.list[i]);
};

const isPlainObject = (value: unknown): value is Record<string, unknown> => {
  if (typeof value !== 'object' || value === null) return false;
  const proto = Object.getPrototypeOf(value);
  return proto === Object.prototype || proto === null;
};

/** Values compared per list before it counts as different. */
const MAX_COMPARED = 1_000_000;

/**
 * Whether two lists hold the same data: `items.map(i => ({ … }))` in a tag
 * builds new objects for every copy of the slide. Nested deeper than 10
 * levels (or a cycle), or too large, they count as different and are
 * measured again.
 */
export const sameData = (a: unknown, b: unknown): boolean => {
  let left = MAX_COMPARED;
  const same = (x: unknown, y: unknown, depth: number): boolean => {
    if (Object.is(x, y)) return true;
    if (!depth || --left < 0) return false;
    if (Array.isArray(x) && Array.isArray(y)) {
      return (
        x.length === y.length && x.every((v, i) => same(v, y[i], depth - 1))
      );
    }
    if (!isPlainObject(x) || !isPlainObject(y)) return false;
    const keys = Object.keys(x);
    return (
      keys.length === Object.keys(y).length &&
      keys.every((k) => Object.hasOwn(y, k) && same(x[k], y[k], depth - 1))
    );
  };
  return same(a, b, 10);
};

const TOLERANCE = 0.01;
const EMU_PER_PT = 12700;

const childOf = (parent: XmlElement | undefined, tagName: string) => {
  for (let n = parent?.firstChild; n; n = n.nextSibling) {
    if ((n as XmlElement).tagName === tagName) return n as XmlElement;
  }
  return undefined;
};

const emuAttr = (el: XmlElement | undefined, name: string): number =>
  Number(el?.getAttribute(name) ?? 0) / EMU_PER_PT;

/**
 * A point in the coordinates of `shape`'s parent, mapped onto the slide
 * through the transforms of the groups around it.
 */
const toSlide = (
  shape: XmlElement,
  point: { x: number; y: number },
): { x: number; y: number } => {
  let { x, y } = point;
  for (let group = groupOf(shape); group; group = groupOf(group)) {
    const xfrm = childOf(childOf(group, 'p:grpSpPr'), 'a:xfrm');
    if (!xfrm) continue;
    const off = childOf(xfrm, 'a:off');
    const chOff = childOf(xfrm, 'a:chOff');
    const scale = groupScale(group);
    x = emuAttr(off, 'x') + (x - emuAttr(chOff, 'x')) * scale.x;
    y = emuAttr(off, 'y') + (y - emuAttr(chOff, 'y')) * scale.y;
  }
  return { x, y };
};

/** String literals of an expression, the last one possibly not closed. */
const STRINGS =
  /'(?:\\[\s\S]|[^'\\])*(?:'|\\?$)|"(?:\\[\s\S]|[^"\\])*(?:"|\\?$)|`(?:\\[\s\S]|[^`\\])*(?:`|\\?$)/g;

/** A `flow(…)` call: its argument as written, and without extra whitespace. */
export type FlowCall = {
  source: string;
  key: string;
  /** Source of the second argument: at most this many entries per box. */
  limit?: string;
  /** Source of the third argument, such as `{ measure: false }`. */
  options?: string;
};

/** `source` without the whitespace that is not part of a string. */
const keyOf = (source: string): string => {
  let key = '';
  let end = 0;
  for (const { 0: string, index } of source.matchAll(STRINGS)) {
    key += source.slice(end, index).replace(/\s+/g, '') + string;
    end = index + string.length;
  }
  return key + source.slice(end).replace(/\s+/g, '');
};

/**
 * Calls of `flow(…)` (or `flowRest(…)`) in a text, and those directly
 * inside one of them. Deeper ones are left out: `flow(flow(flow(…` would
 * take time and memory in the square of its length.
 */
export const flowArguments = (
  text: string,
  name = 'flow',
  nested = true,
): FlowCall[] => {
  const args: FlowCall[] = [];
  if (!text.includes(name)) return args;
  const pattern = new RegExp(`(^|[^\\w$.])${name}\\s*\\(`, 'g');
  // What is in quotes is text: "Cash flow (EUR)" is no call
  const code = text.replace(STRINGS, (string) => '"'.repeat(string.length));
  while (pattern.exec(code)) {
    let depth = 1;
    let i = pattern.lastIndex;
    const start = i;
    const commas: number[] = [];
    for (; i < code.length && depth > 0; i++) {
      const c = code[i];
      if (c === '(' || c === '[' || c === '{') depth++;
      else if (c === ')' || c === ']' || c === '}') depth--;
      else if (c === ',' && depth === 1) commas.push(i);
    }
    const end = i - 1;
    const source = text.slice(start, commas[0] ?? end).trim();
    const limit =
      commas.length > 0
        ? text.slice(commas[0] + 1, commas[1] ?? end).trim()
        : '';
    const options =
      commas.length > 1
        ? text.slice(commas[1] + 1, commas[2] ?? end).trim()
        : '';
    args.push({
      source,
      key: keyOf(source),
      ...(limit ? { limit } : {}),
      ...(options ? { options } : {}),
    });
    if (nested)
      args.push(...flowArguments(text.slice(start, end), name, false));
    pattern.lastIndex = end;
  }
  return args;
};

const shapeName = (body: XmlElement): string => {
  const shape = body.parentNode as XmlElement;
  const cNvPr = shape?.getElementsByTagName('p:cNvPr')[0];
  return cNvPr?.getAttribute('name') || 'text box';
};

type Measurements = Map<
  number | 'all',
  Map<string | XmlElement, Promise<Measurement>>
>;

type PageLimits = (page: number) => Promise<Map<XmlElement, number>>;

/**
 * Distributes the entries of a list over the text boxes that call
 * `flow(list)`: the boxes are filled in reading order (left to right, then
 * top to bottom), each entry goes as a whole into the first box that still
 * has room for it. Heights are measured with the fonts' real metrics.
 */
export class TextFlow {
  /** Flow boxes (their p:txBody) and the source of their flow() argument. */
  private readonly keys = new Map<XmlElement, string>();
  /** Position of each flow box among the flow boxes of the slide. */
  private readonly indexes = new Map<XmlElement, number>();
  /** Each box as it is in the template: its shape and the groups around. */
  private readonly fingerprints = new Map<XmlElement, string>();
  private readonly plans = new Map<string, Promise<FlowPlan>>();
  private readonly resolved = new Map<string, FlowPlan>();
  private readonly fonts: FontRegistry;

  constructor(
    boxes: Map<XmlElement, string>,
    private readonly host: FlowHost,
    private readonly options: FlowOptions = {},
  ) {
    boxes.forEach((key, body) => {
      this.keys.set(body, key);
      this.indexes.set(body, this.indexes.size);
      if (options.flowCache) {
        this.fingerprints.set(body, this.fingerprint(body));
      }
    });
    this.fonts = new FontRegistry(options.fonts ?? [], options.systemFonts);
  }

  /** The sources of the flow() lists, one per group of boxes. */
  groups(): string[] {
    return [...new Set(this.keys.values())];
  }

  /**
   * Computes where the entries of `list` go, for the boxes of `flow(key)`.
   * A `flowRest()` list that is no group's falls back to the only group.
   * Must be awaited before `entries()`/`rest()`, which are synchronous.
   */
  async prepare(
    key: string,
    list: unknown,
    /** The number of entries per box, which can differ per page. */
    limits: PageLimits = async () => new Map(),
    /** Boxes of `flow(list, n, { measure: false })`. */
    unmeasured = new Set<XmlElement>(),
  ): Promise<void> {
    const groups = this.groups();
    const group = groups.includes(key)
      ? key
      : groups.length === 1
        ? groups[0]
        : undefined;
    if (group === undefined) {
      throw new Error(`flowRest(${key}): no flow(${key}) on the slide`);
    }
    if (!this.plans.has(group)) {
      const entries = this.toList(list);
      this.plans.set(
        group,
        this.plan(group, entries, limits, unmeasured).then((plan) => {
          this.reportOverflow(group, plan);
          this.resolved.set(group, plan);
          this.options.onFlowPlan?.(plan, list);
          this.options.onFlowPages?.(this.pages);
          return plan;
        }),
      );
    }
    await this.plans.get(group);
  }

  /** The entries of `list` that go into the text box `body`. */
  entries(body: XmlElement | undefined, list: unknown): unknown[] {
    const key = body && this.keys.get(body);
    if (key === undefined) {
      throw new Error(
        'flow() works only in the loop of a text box, not in a table',
      );
    }
    const plan = this.resolved.get(key);
    if (!plan) throw new Error(`flow(${key}) was not prepared`);
    const entries = this.toList(list);
    const page = plan.pages[this.page];
    return (page?.get(this.indexes.get(body)) ?? []).map((i) =>
      i < entries.length ? entries[i] : plan.list[i],
    );
  }

  /**
   * The entries of `list` that neither the rendered slide nor one before it
   * shows: they are on the next slides, or on none (they fit into no box).
   */
  rest(list: unknown): unknown[] {
    const entries = this.toList(list);
    const plans = [...this.resolved.values()];
    const plan =
      plans.find(
        (p) =>
          p.list.length === entries.length &&
          p.list.every((e, i) => e === entries[i]),
      ) ?? (plans.length === 1 ? plans[0] : undefined);
    if (!plan) {
      throw new Error('flowRest(): no flow() over this list on the slide');
    }
    const end = plan.ends[Math.min(this.page, plan.ends.length - 1)] ?? 0;
    return [
      ...plan.unplaced.filter((i) => i < end),
      ...Array.from({ length: plan.list.length - end }, (_, i) => end + i),
    ].map((i) => (i < entries.length ? entries[i] : plan.list[i]));
  }

  /** How many slides the lists need (the longest one counts). */
  get pages(): number {
    const counts = [...this.resolved.values()].map((p) => p.pages.length);
    return Math.max(1, ...counts);
  }

  /**
   * The flow box of the card `shape` is in: a box in the nearest group
   * around `shape` that has one. Its entries are the card's entries.
   */
  boxOfCard(shape: XmlElement): XmlElement | undefined {
    for (let group = groupOf(shape); group; group = groupOf(group)) {
      for (const body of this.keys.keys()) {
        if (groupOf(body.parentNode as XmlElement) === group) return body;
      }
    }
    return undefined;
  }

  /**
   * Cards (PowerPoint groups with flow boxes) that stay empty on the
   * rendered slide, such as the last columns of the last slide.
   */
  emptyGroups(): XmlElement[] {
    const used = new Map<XmlElement, boolean>();
    this.keys.forEach((key, body) => {
      const group = groupOf(body.parentNode as XmlElement);
      if (!group) return;
      const plan = this.resolved.get(key);
      const page = plan?.pages[this.page];
      const filled = !plan || !!page?.get(this.indexes.get(body))?.length;
      used.set(group, (used.get(group) ?? false) || filled);
    });
    return [...used].filter(([, filled]) => !filled).map(([group]) => group);
  }

  private get page(): number {
    return this.options.flowPage ?? 0;
  }

  private toList(value: unknown): unknown[] {
    if (value === null || value === undefined) return [];
    if (typeof (value as Iterable<unknown>)[Symbol.iterator] !== 'function') {
      throw new Error('flow() needs a list');
    }
    return Array.from(value as Iterable<unknown>);
  }

  private bodiesOf(key: string): XmlElement[] {
    return [...this.keys].filter(([, k]) => k === key).map(([body]) => body);
  }

  /** The shape of a box and the transforms of the groups around it. */
  private fingerprint(body: XmlElement): string {
    const shape = body.parentNode as XmlElement;
    const parts = [serializeXml(shape)];
    for (let group = groupOf(shape); group; group = groupOf(group)) {
      const properties = childOf(group, 'p:grpSpPr');
      parts.push(properties ? serializeXml(properties) : '');
    }
    return parts.join('\n');
  }

  /**
   * The plan of a list: from the cache if another copy of the slide has
   * distributed the same entries over the same boxes, else computed.
   */
  private async plan(
    key: string,
    list: unknown[],
    limits: PageLimits,
    unmeasured: Set<XmlElement>,
  ): Promise<FlowPlan> {
    const cache = this.options.flowCache;
    if (!cache) return this.computePlan(key, list, limits, unmeasured);

    // Everything the distribution depends on, besides the entries: the
    // boxes, their limits and the paragraphs around the loop. Those of the
    // first page, for every copy: all of them have to share one plan
    const parts = [key];
    const limitOf = await limits(0);
    for (const body of this.bodiesOf(key)) {
      const measured = !unmeasured.has(body);
      const fixed = measured ? await this.host.renderCopy(body, [], 0) : [];
      parts.push(
        String(this.indexes.get(body)),
        String(limitOf.get(body) ?? ''),
        String(measured),
        this.fingerprints.get(body),
        ...fixed.map((p) => serializeXml(p)),
      );
    }
    const signature = parts.join('\n');
    const cached = cache.plans.get(signature);
    // With the list of this render: flowRest(list) finds its plan by it
    if (cached && sameData(cached.list, list)) return { ...cached, list };
    const plan = await this.computePlan(key, list, limits, unmeasured);
    cache.plans.set(signature, plan);
    return plan;
  }

  private async computePlan(
    key: string,
    list: unknown[],
    limits: PageLimits,
    unmeasured: Set<XmlElement>,
  ): Promise<FlowPlan> {
    const bodies = this.bodiesOf(key);
    const styles = await this.host.styles();
    /** Per page, by measureKey: boxes that are the same share one. */
    const measurements: Measurements = new Map();
    let limitOf = await limits(0);
    const boxes = bodies.map((body) =>
      unmeasured.has(body)
        ? this.unmeasuredBox(body, styles, limitOf)
        : this.measuredBox(body, list, styles, measurements),
    );
    const slots = this.slotsOf(boxes);
    const perPage = bodies.some((body) => this.host.dependsOn(body).page);

    /**
     * The entries in each box of `slot` with `entry` below `filled`;
     * undefined if it does not fit. In a card, the part of an entry has to
     * fit into every box.
     */
    const add = async (
      slot: Slot,
      page: number,
      entry: number,
      taken: number[] = [],
      filled?: Stack[],
    ): Promise<Stack[] | undefined> => {
      const result: Stack[] = [];
      for (const [b, box] of slot.boxes.entries()) {
        const text = await box.on(page);
        const part = await text.entry(entry, taken);
        const entries = filled ? joinStacks(filled[b], part) : part;
        const all = joinStacks(joinStacks(text.head, entries), text.tail);
        if (stackHeight(all) > box.geometry.height + TOLERANCE) {
          return undefined;
        }
        result.push(entries);
      }
      return result;
    };
    /** How many of `taken` fit once each is measured at its place. */
    const fitting = async (slot: Slot, page: number, taken: number[]) => {
      const fits = async (n: number) => {
        for (const box of slot.boxes) {
          const all = await (await box.on(page)).exact(taken.slice(0, n));
          if (all && stackHeight(all) > box.geometry.height + TOLERANCE) {
            return false;
          }
        }
        return true;
      };
      let good = Math.min(1, taken.length);
      let bad = taken.length + 1;
      for (let n = taken.length; good + 1 < bad; n = (good + bad) >> 1) {
        if (await fits(n)) good = n;
        else bad = n;
      }
      return good;
    };
    /**
     * Whether an entry fits into an empty slot of `page`, or of the next one
     * if the text around the loop can leave more room there.
     */
    const placeable = async (entry: number, page: number) => {
      for (const p of perPage ? [page, page + 1] : [page]) {
        for (const slot of slots) if (await add(slot, p, entry)) return true;
      }
      return false;
    };

    const pages: Map<number, number[]>[] = [];
    const ends: number[] = [];
    const unplaced: number[] = [];
    let next = 0;
    // Fill the slots, then the same slots on the next slide, … until all
    // entries are placed. The next entry fits into an empty slot of a slide,
    // or of the one after it: two slides take one at least.
    do {
      const page = pages.length;
      if (perPage && page) {
        limitOf = await limits(page);
        measurements.delete(page - 1);
      }
      const onPage = new Map<number, number[]>();
      for (const slot of slots) {
        const taken: number[] = [];
        let filled: Stack[] | undefined;
        const limit = Math.min(
          ...slot.boxes.map((b) => limitOf.get(b.body) ?? Infinity),
        );
        while (next < list.length && taken.length < limit) {
          const more = await add(slot, page, next, taken, filled);
          if (more) {
            filled = more;
            taken.push(next++);
          } else if (await placeable(next, page)) {
            break; // too large for this slot: tries the next one
          } else {
            unplaced.push(next++);
          }
        }
        const count = await fitting(slot, page, taken);
        if (count < taken.length) {
          next = taken[count];
          taken.length = count;
          while (unplaced[unplaced.length - 1] > next) unplaced.pop();
        }
        slot.boxes.forEach((box) =>
          onPage.set(this.indexes.get(box.body), taken),
        );
      }
      // No slide more for entries that fit nowhere
      while (next < list.length && !(await placeable(next, page + 1))) {
        unplaced.push(next++);
      }
      pages.push(onPage);
      ends.push(next);
    } while (next < list.length);

    return { list, pages, ends, unplaced, names: boxes.map((b) => b.name) };
  }

  /** Entries this render leaves out: a warning, or an error. */
  private reportOverflow(key: string, plan: FlowPlan): void {
    const { list, pages, ends, unplaced } = plan;
    const later =
      this.options.flowPage === undefined
        ? list.length - ends[0] - unplaced.filter((i) => i >= ends[0]).length
        : 0;
    if (!unplaced.length && !later) return;
    const where = `the text boxes ${plan.names.map((n) => `"${n}"`).join(', ')}`;
    const numbers =
      unplaced
        .slice(0, 5)
        .map((i) => i + 1)
        .join(', ') + (unplaced.length > 5 ? ', …' : '');
    const message = [
      unplaced.length &&
        `flow(${key}): ${unplaced.length} of ${list.length} entries fit into none ` +
          `of ${where} and are left out (entry ${numbers}).`,
      later &&
        `flow(${key}): ${later} of ${list.length} entries do not fit into ${where}; ` +
          `the list needs ${pages.length} slides. flowRest(…) returns the entries ` +
          'that are left, renderDeck adds the slides (see countFlowPages).',
    ]
      .filter(Boolean)
      .join(' ');
    if (this.options.flowOverflow === 'error') throw new Error(message);
    log.warn(message);
  }

  /**
   * The slots in reading order: left to right, of slots on top of each
   * other the upper one first. Boxes in one group form one slot.
   */
  private slotsOf(boxes: Box[]): Slot[] {
    const slots = new Map<XmlElement, Slot>();
    for (const box of boxes) {
      const shape = box.body.parentNode as XmlElement;
      const group = groupOf(shape);
      const { x, y } = toSlide(shape, box.geometry);
      const slot = slots.get(group ?? box.body);
      if (slot) {
        slot.boxes.push(box);
        slot.x = Math.min(slot.x, x);
        slot.y = Math.min(slot.y, y);
      } else {
        slots.set(group ?? box.body, { boxes: [box], group, x, y });
      }
    }
    return [...slots.values()].sort((a, b) =>
      Math.abs(a.x - b.x) > 1 ? a.x - b.x : a.y - b.y,
    );
  }

  /** A box of `{ measure: false }`: only its position counts. */
  private unmeasuredBox(
    body: XmlElement,
    slide: SlideStyles,
    limits: Map<XmlElement, number>,
  ): Box {
    const name = shapeName(body);
    if (!limits.has(body)) {
      throw new Error(
        `flow(): "${name}" has { measure: false } without a number of ` +
          'entries per box, such as flow(projects, 1, { measure: false })',
      );
    }
    const geometry = new ShapeStyles(
      body.parentNode as XmlElement,
      slide,
      this.fonts,
    ).geometry();
    return {
      body,
      name,
      geometry: {
        ...(geometry ?? { x: 0, y: 0, width: 0 }),
        height: Infinity,
      },
      on: async () => UNMEASURED,
    };
  }

  private measuredBox(
    body: XmlElement,
    list: unknown[],
    slide: SlideStyles,
    measurements: Measurements,
  ): Box {
    const name = shapeName(body);
    const styles = new ShapeStyles(
      body.parentNode as XmlElement,
      slide,
      this.fonts,
    );
    const geometry = styles.geometry();
    if (!geometry) {
      throw new Error(
        `flow(): "${name}" has no position and size of its own ` +
          '(a placeholder that inherits them is not supported)',
      );
    }
    const unsupported = styles.unsupported();
    if (unsupported)
      throw new Error(
        `flow(): "${name}" has ${unsupported}, which flow() cannot measure`,
      );

    const key = this.host.measureKey?.(body) ?? body;
    const depends = this.host.dependsOn(body);
    const measure = (paragraphs: XmlElement[]) =>
      stackOf(
        styles
          .paragraphs(paragraphs)
          .map((p) => measureParagraph(p, geometry.width)),
      );
    return {
      body,
      name,
      geometry,
      on: (page) => {
        const shared = depends.page ? page : 'all';
        if (!measurements.has(shared)) measurements.set(shared, new Map());
        const known = measurements.get(shared);
        if (!known.has(key)) {
          known.set(
            key,
            Measurement.open(
              name,
              list,
              depends.place,
              (entries, starts) =>
                this.host.renderCopy(body, entries, page, starts),
              measure,
            ),
          );
        }
        return known.get(key);
      },
    };
  }
}
