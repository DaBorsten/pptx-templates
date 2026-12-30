import { serializeXml } from '../../helper/xml-serializer';
import {
  elementsByTagName,
  firstElementByTagName,
} from '../../helper/xml-find';
import { XmlDocument, XmlElement } from '../../types/xml-types';
import { XmlHelper } from '../../helper/xml-helper';
import { MultiTextHelper } from '../../helper/multitext-helper';
import { HtmlToMultiTextHelper } from '../../helper/html-to-multitext-helper';
import { RenderTemplateOptions, TemplateData } from './types';
import {
  chargeOutput,
  EvaluateOptions,
  expandedSize,
  ExpressionBudget,
  MAX_EXPRESSION_LENGTH,
  newExpressionBudget,
  parseStatements,
  TemplateExpression,
  TemplateScope,
} from './expression';
import {
  fixSmartQuotes,
  isAltTextTemplate,
  isTableMarker,
  ParsedCommand,
  parseCommand,
  resolveAlias,
  tagSyntax,
} from './commands';
import {
  fillWithImage,
  groupScale,
  ImageTarget,
  loadImage,
  placeImages,
} from './images';
import { cloneXml } from './clone';
import { flowArguments, FlowShown, SlideStyles, TextFlow } from '../text-flow';
import { log } from '../../helper/logger';
import { assertLinkScheme, runWithLinkSchemes } from '../link-scheme';

/** Access to the slide beyond its XML, resolved on first use. */
export type RenderContext = {
  nextRelId: (root: XmlElement) => string;
  /** The slide's <Relationships> element (LINK, HTML links, IMAGE). */
  relations?: () => Promise<XmlElement | undefined>;
  /** Archive + root template to write media files to (IMAGE). */
  images?: () => Promise<ImageTarget | undefined>;
  /** Layout, master and theme of the slide (text measurement of flow()). */
  styles?: () => Promise<SlideStyles | undefined>;
  /**
   * The render only counts the slides of flow() lists (countFlowPages) and
   * is thrown away: IMAGE values are evaluated, but no picture is loaded
   * or placed. Pictures do not change where the text goes.
   */
  countOnly?: boolean;
  /** Shared by the renders of one deck; without it, one per renderer. */
  budget?: ExpressionBudget;
};

/**
 * Renders docx-templates style logic written directly into slide text:
 *
 *   {{name}}  {{= expr}}  {{INS expr}}
 *   {{IF expr}} … {{ELSE-IF expr}} … {{ELSE}} … {{END-IF}}
 *   {{FOR item IN items}} … {{$item.name}} … {{$idx}} … {{END-FOR}}
 *   {{EXEC total = 0}}  {{! total = total + 1}}
 *   {{ALIAS name INS user.firstName}} … {{*name}}
 *   {{HTML expr}}  {{LINK ({ url, label })}}
 *
 * A text body is flattened into one token stream (runs, line breaks,
 * paragraph boundaries, tags), so blocks may sit inside a paragraph or span
 * several paragraphs. Paragraphs that only hold control tags are dropped.
 * In tables, a block that is not closed within its cell spans table rows and
 * repeats/removes whole rows.
 */

type Expr = Pick<TemplateExpression, 'source' | 'evaluate'>;
type Statement = { assign?: string; expr: Expr };

type Directive =
  | { type: 'insert' | 'html' | 'link' | 'image'; expr: Expr }
  | { type: 'if' | 'elseif'; expr: Expr }
  | { type: 'for'; variable: string; expr: Expr }
  | { type: 'exec'; statements: Statement[] }
  | { type: 'else' | 'endif' | 'endfor' | 'alias' }
  | { type: 'hideslide'; tag: string };

type DirectiveType = Directive['type'];

type TagToken = {
  kind: 'tag';
  run: XmlElement;
  tag: string;
  directive: Directive;
};

type TextToken =
  | { kind: 'text'; run: XmlElement; text: string }
  | { kind: 'node'; node: XmlElement }
  | { kind: 'break'; paragraph: XmlElement }
  | TagToken;

type Block<T> =
  | { kind: 'item'; item: T }
  | {
      kind: 'if';
      branches: { expr?: Expr; tag: string; body: Block<T>[] }[];
    }
  | {
      kind: 'for';
      variable: string;
      expr: Expr;
      tag: string;
      body: Block<T>[];
    };

type BodyTokens = {
  tokens: TextToken[];
  /** Source paragraphs that contain structural tags and nothing else. */
  controlOnly: Set<XmlElement>;
  /** The first source paragraph (a table row is written to a clone). */
  first?: XmlElement;
};

/** A row, or a tag of the row level (then without `row`). */
type RowToken = {
  row?: XmlElement;
  cells?: (BodyTokens | undefined)[];
  tag?: string;
  directive?: Directive;
};

type OutputParagraph = {
  source: XmlElement;
  nodes: XmlElement[];
  /** Ready-made paragraph (HTML output); written as is. */
  raw?: XmlElement;
  /** Remainder of a paragraph split by HTML; dropped when empty. */
  continuation?: boolean;
};

type Link = { target: string; internal: boolean };

/** Tags that open, split or close a block. */
const BLOCK_TYPES: DirectiveType[] = [
  'if',
  'elseif',
  'else',
  'endif',
  'for',
  'endfor',
];
/** Tags that leave nothing in their own paragraph. */
const STRUCTURAL_TYPES: DirectiveType[] = [
  ...BLOCK_TYPES,
  'exec',
  'alias',
  'hideslide',
  'html',
  'image',
];
/** Tags that work in alt text (renderAltTexts). */
const ALT_TEXT_TYPES: DirectiveType[] = [...BLOCK_TYPES, 'exec', 'image'];
/** Tags that keep a table row; IMAGE for the error it gives in a cell. */
const CONTENT_TYPES: DirectiveType[] = ['insert', 'html', 'link', 'image'];
const OPENING_TYPES: DirectiveType[] = ['if', 'for'];
const CLOSING_TYPES: DirectiveType[] = ['endif', 'endfor'];

/** Children of <a:rPr>, schema order (CT_TextCharacterProperties). */
const RPR_CHILD_ORDER = [
  'a:ln',
  'a:noFill',
  'a:solidFill',
  'a:gradFill',
  'a:blipFill',
  'a:pattFill',
  'a:grpFill',
  'a:effectLst',
  'a:effectDag',
  'a:highlight',
  'a:uLnTx',
  'a:uLn',
  'a:uFillTx',
  'a:uFill',
  'a:latin',
  'a:ea',
  'a:cs',
  'a:sym',
  'a:hlinkClick',
  'a:hlinkMouseOver',
  'a:rtl',
  'a:extLst',
];

const REL_TYPE_HYPERLINK =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';
const REL_TYPE_SLIDE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide';

const textControl = (token: TextToken) =>
  token.kind === 'tag' ? token : undefined;

/** `node` is still in `root` (not removed while rendering). */
const isWithin = (node: XmlElement, root: XmlDocument | XmlElement) => {
  for (let n: unknown = node; n; n = (n as XmlElement).parentNode) {
    if (n === root) return true;
  }
  return false;
};

const isThenable = (value: unknown): value is PromiseLike<unknown> =>
  !!value && typeof (value as PromiseLike<unknown>).then === 'function';

class Scope implements TemplateScope {
  constructor(
    private readonly vars: Record<string, unknown>,
    private readonly parent?: Scope,
    private readonly writable = true,
  ) {}

  lookup(name: string): { found: boolean; value?: unknown } {
    if (this.vars && Object.prototype.hasOwnProperty.call(this.vars, name)) {
      return { found: true, value: this.vars[name] };
    }
    return this.parent ? this.parent.lookup(name) : { found: false };
  }

  /**
   * Updates the nearest writable scope that defines `name`, else defines it
   * here. The user's data and additionalJsContext are never written.
   */
  assign(name: string, value: unknown): void {
    if (!this.assignExisting(name, value)) this.vars[name] = value;
  }

  /** Own variables, to undo the EXECs of a trial render. */
  snapshot(): Record<string, unknown> {
    return { ...this.vars };
  }

  restore(snapshot: Record<string, unknown>): void {
    Object.keys(this.vars).forEach((key) => delete this.vars[key]);
    Object.assign(this.vars, snapshot);
  }

  private assignExisting(name: string, value: unknown): boolean {
    if (
      this.writable &&
      Object.prototype.hasOwnProperty.call(this.vars, name)
    ) {
      this.vars[name] = value;
      return true;
    }
    return this.parent?.assignExisting(name, value) ?? false;
  }
}

export class TemplateRenderError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'TemplateRenderError';
  }
}

const expressions = new WeakMap<
  EvaluateOptions['budget'],
  Map<string, TemplateExpression>
>();

/** FOR iterations one renderer may run; nesting multiplies, so cap the total. */
const MAX_LOOP_ITERATIONS = 200_000;

/** Output characters charged per XML element a loop repeats. */
const ELEMENT_COST = 20;

/** XML elements of a template node, itself included. */
const elementCounts = new WeakMap<XmlElement, number>();
const elementCount = (element: XmlElement): number => {
  let count = elementCounts.get(element);
  if (count === undefined) {
    count = 1 + elementsByTagName(element, '*').length;
    elementCounts.set(element, count);
  }
  return count;
};

export class TemplateRenderer {
  private loopIterations = 0;
  /** FOR loops around what is being written. */
  private loopDepth = 0;
  private readonly opening: string;
  private readonly tagPattern: RegExp;
  private readonly evaluation: EvaluateOptions;
  private readonly root: Scope;
  private readonly aliases = new Map<string, string>();
  private readonly errors: string[] = [];
  private readonly links = new Map<string, string>();
  private relationsPromise?: Promise<XmlElement | undefined>;
  private imageTargetPromise?: Promise<ImageTarget | undefined>;
  /** IMAGE values per shape text body, placed once the body is written. */
  private readonly pendingImages = new Map<
    XmlElement,
    { tag: string; image: ReturnType<typeof loadImage> }[]
  >();
  /** flow(): the text boxes it fills and the body being rendered. */
  private textFlow?: TextFlow;
  /** flow(): the argument source of each list (group key → source). */
  private readonly flowSources = new Map<string, string>();
  /** flow(list, n): the limit per box, as the expression `n`. */
  private readonly flowLimits = new Map<XmlElement, Expr>();
  /** flow(list, n, options): the options per box, as an expression. */
  private readonly flowOptions = new Map<XmlElement, Expr>();
  /** flow(): each box tokenized once, for all its measuring copies. */
  private readonly copySources = new Map<
    XmlElement,
    { tokens: BodyTokens; blocks: Block<TextToken>[] }
  >();
  private currentBody?: XmlElement;
  /** Rendering an alt text (renderAltTexts). */
  private inAltText = false;
  /** Set while a copy of a body is rendered to measure it. */
  private flowOverride?: () => unknown[];
  /** Called while measuring, before each entry of a loop over flow(). */
  private onFlowEntry?: (index: number) => void;
  /** The slide (0-based) that is measured for, instead of `flowPage`. */
  private measuredPage?: number;

  constructor(
    data: TemplateData,
    private readonly options: RenderTemplateOptions = {},
    private readonly context: RenderContext,
  ) {
    const syntax = tagSyntax(options);
    this.opening = syntax.opening;
    this.tagPattern = syntax.pattern;
    this.evaluation = {
      strict: options.strict ?? false,
      allowStringPatterns: options.allowStringPatterns ?? false,
      budget: context.budget ?? newExpressionBudget(options.limits),
    };
    // Built-in helpers; additionalJsContext and data can shadow them.
    // eslint-disable-next-line @typescript-eslint/no-this-alias
    const self = this;
    const builtins = new Scope(
      {
        flow: (list: unknown) => this.flowEntries(list),
        flowRest: (list: unknown) => this.flowRest(list),
        // the entries no earlier slide of the deck shows (renderDeck)
        flowContinue: (list: unknown) =>
          (options.flowShown ?? new FlowShown()).continue(list),
        // 1-based number of this slide among the slides a list needs
        get flowPage() {
          return (self.measuredPage ?? options.flowPage ?? 0) + 1;
        },
        get flowPages() {
          return self.textFlow?.pages ?? 1;
        },
      },
      undefined,
      false,
    );
    const jsContext = new Scope(
      options.additionalJsContext ?? {},
      builtins,
      false,
    );
    this.root = new Scope({}, new Scope(data ?? {}, jsContext, false));
  }

  async render(element: XmlDocument | XmlElement): Promise<void> {
    this.collectAliases(element);
    const targets = this.findTargets(element);
    this.setupFlow(targets);
    // Collected before the text is rendered: alt text written while
    // rendering (IMAGE … alt from the data) is content, not a template
    const altTexts = this.altTextHolders(element);

    for (const target of targets) {
      this.currentBody = target.tagName === 'p:txBody' ? target : undefined;
      if (target.tagName === 'a:tbl') {
        await this.renderTable(target);
      } else if (this.containsTag(target)) {
        const bodyTokens = this.tokenizeBody(target);
        await this.writeBody(
          target,
          bodyTokens,
          this.parse(bodyTokens.tokens, textControl),
          this.root,
        );
        await this.placePendingImages(target);
      }
    }

    // flow() cards left without an entry (the last slide of a list)
    this.textFlow
      ?.emptyGroups()
      .forEach((group) => group.parentNode?.removeChild(group));

    await this.renderAltTexts(
      altTexts.filter((cNvPr) => isWithin(cNvPr, element)),
    );

    if (this.errors.length) {
      throw new TemplateRenderError(
        `Template rendering failed with ${this.errors.length} error(s):\n` +
          this.errors.map((e) => `- ${e}`).join('\n'),
      );
    }
  }

  private hideSlideWarned = false;

  /** `{{HIDE-SLIDE …}}` outside the speaker notes: removed, not applied. */
  private warnHideSlide(tag: string): void {
    if (this.hideSlideWarned) return;
    this.hideSlideWarned = true;
    log.warn(
      `${tag} is ignored: HIDE-SLIDE works only in the speaker notes of a ` +
        'slide. Move it there.',
    );
  }

  /*
   * flow(): entries of a list spread over several text boxes
   */

  /** Finds the text boxes that call flow(…), before anything is rendered. */
  private setupFlow(targets: XmlElement[]): void {
    const boxes = new Map<XmlElement, string>();
    targets
      .filter((t) => t.tagName === 'p:txBody' && this.containsTag(t))
      .forEach((body) => {
        const text = this.joinedText(body);
        const keys = new Set<string>();
        for (const match of text.matchAll(this.tagPattern)) {
          this.flowCalls(match[1], match[0]).forEach((call) => {
            keys.add(call.key);
            if (keys.size > 1) {
              const names = [...keys].map((key) =>
                key.length > 60 ? `${key.slice(0, 60)}…` : key,
              );
              throw new TemplateRenderError(
                `flow() over different lists in one text box: ${names.join(', ')}`,
              );
            }
            this.flowSources.set(call.key, call.source);
            if (call.limit) {
              this.flowLimits.set(body, this.compile(call.limit, match[0]));
            }
            if (call.options) {
              this.flowOptions.set(body, this.compile(call.options, match[0]));
            }
          });
        }
        if (!keys.size) return;
        // The loop must repeat whole paragraphs to be measured
        const inline = this.childElements(body, 'a:p').some((p) => {
          const tokens = this.tokenizeParagraph(p);
          const tags = tokens.filter((t) => t.kind === 'tag') as TagToken[];
          return (
            tags.some(
              ({ tag }) =>
                this.flowCalls(tag.replace(this.tagPattern, '$1'), tag).length,
            ) &&
            tokens.some(
              (t) =>
                (t.kind === 'text' && t.text.trim() !== '') ||
                (t.kind === 'tag' &&
                  !STRUCTURAL_TYPES.includes(t.directive.type)),
            )
          );
        });
        if (inline) {
          throw new TemplateRenderError(
            'flow(): put {{FOR … IN flow(…)}} and {{END-FOR}} into paragraphs ' +
              'of their own, around whole paragraphs',
          );
        }
        boxes.set(body, [...keys][0]);
      });
    if (!boxes.size) return;

    this.textFlow = new TextFlow(
      boxes,
      {
        renderCopy: (body, entries, page, starts) =>
          this.atPage(page, () => this.renderCopy(body, entries, starts)),
        dependsOn: (body) => this.flowDependsOn(body),
        measureKey: (body) => this.flowMeasureKey(body),
        styles: async () => (await this.context.styles?.()) ?? {},
      },
      {
        fonts: this.options.fonts,
        systemFonts: this.options.systemFonts,
        flowOverflow: this.options.flowOverflow,
        flowPage: this.options.flowPage,
        onFlowPages: this.options.onFlowPages,
        onFlowPlan: this.options.onFlowPlan,
        flowCache: this.options.flowCache,
      },
    );
  }

  /**
   * The flow() calls a tag makes where it stands: those of the command a
   * `{{*name}}` refers to, none in the ALIAS that defines it. None in an
   * unknown alias or code too long to be parsed: parseDirective reports it.
   */
  private flowCalls(
    inner: string,
    tag: string,
  ): ReturnType<typeof flowArguments> {
    let code: string;
    try {
      code = resolveAlias(inner, this.aliases, tag);
      if (code.length > MAX_EXPRESSION_LENGTH) return [];
      if (!code.includes('flow')) return [];
      if (parseCommand(code, tag).type === 'ALIAS') return [];
    } catch {
      return [];
    }
    return flowArguments(code);
  }

  private flowEntries(list: unknown): unknown[] {
    if (this.flowOverride) return this.flowOverride();
    if (this.inAltText && !this.currentBody) {
      throw new Error(
        'flow() in alt text works only on a shape in a card: a group ' +
          'with a text box that loops over flow(…)',
      );
    }
    if (!this.textFlow) {
      throw new Error(
        'flow() works only in the loop of a text box, not in a table',
      );
    }
    return this.textFlow.entries(this.currentBody, list);
  }

  private flowRest(list: unknown): unknown[] {
    if (this.flowOverride || !this.textFlow) return [];
    return this.textFlow.rest(list);
  }

  /**
   * Expressions are evaluated synchronously, so the distribution of a list
   * is computed (asynchronously) before a command that calls flow() or
   * flowRest() runs; both then just look it up.
   */
  private withFlow(expr: Expr, tag: string): Expr {
    if (!this.textFlow) return expr;
    const calls = [
      ...flowArguments(expr.source),
      ...flowArguments(expr.source, 'flowRest'),
    ];
    // flowPages needs every list distributed
    if (/(^|[^\w$.])flowPages\b/.test(expr.source)) {
      this.flowSources.forEach((source, key) => calls.push({ source, key }));
    }
    if (!calls.length) return expr;
    const lists = calls.map((call) => ({
      key: call.key,
      expr: this.compile(call.source, tag),
    }));
    return {
      source: expr.source,
      evaluate: (scope, options) => {
        if (this.flowOverride) return expr.evaluate(scope, options);
        return (async () => {
          for (const list of lists) {
            let value = list.expr.evaluate(scope, options);
            if (isThenable(value)) value = await value;
            await this.textFlow.prepare(
              list.key,
              value,
              (page) =>
                this.atPage(page, () => this.flowLimitValues(scope, options)),
              // the same for all pages: they share one plan
              await this.atPage(0, () => this.flowUnmeasured(scope, options)),
            );
          }
          return expr.evaluate(scope, options);
        })();
      },
    };
  }

  /** Runs `fn` with `flowPage` being that of another slide of the list. */
  private async atPage<T>(page: number, fn: () => Promise<T>): Promise<T> {
    const saved = this.measuredPage;
    this.measuredPage = page;
    try {
      return await fn();
    } finally {
      this.measuredPage = saved;
    }
  }

  /** See FlowHost. An alias counts in every box: more is measured, not less. */
  private flowDependsOn(body: XmlElement): { page: boolean; place: boolean } {
    const text = [
      ...elementsByTagName(body, 'a:t').map((t) => t.textContent),
      ' ',
      ...this.aliases.values(),
    ].join('');
    return {
      page: /flowPage(?!s)/.test(text),
      place:
        /\$idx|EXEC\s|!\s*(?:\w+\s+)?[\p{L}_$][\p{L}\p{N}_$]*\s*=(?!=)/iu.test(
          text,
        ),
    };
  }

  /** flow(list, n): the number `n` of each box that has one. */
  private async flowLimitValues(
    scope: Parameters<Expr['evaluate']>[0],
    options: Parameters<Expr['evaluate']>[1],
  ): Promise<Map<XmlElement, number>> {
    const limits = new Map<XmlElement, number>();
    for (const [body, expr] of this.flowLimits) {
      let value = expr.evaluate(scope, options);
      if (isThenable(value)) value = await value;
      if (Array.isArray(value)) value = this.format(value);
      const limit = Number(value);
      if (!Number.isInteger(limit) || limit < 1) {
        throw new Error(
          `flow(…, ${expr.source}): the number of entries per text box ` +
            `must be a whole number of at least 1, not ${String(value)}`,
        );
      }
      limits.set(body, limit);
    }
    return limits;
  }

  /** flow(list, n, { measure: false }): the boxes that are not measured. */
  private async flowUnmeasured(
    scope: Parameters<Expr['evaluate']>[0],
    options: Parameters<Expr['evaluate']>[1],
  ): Promise<Set<XmlElement>> {
    const unmeasured = new Set<XmlElement>();
    for (const [body, expr] of this.flowOptions) {
      let value = expr.evaluate(scope, options);
      if (isThenable(value)) value = await value;
      if (value === null || typeof value !== 'object') {
        throw new Error(
          `flow(…, …, ${expr.source}): the options must be an object, ` +
            `such as { measure: false }, not ${String(value)}`,
        );
      }
      if ((value as { measure?: unknown }).measure === false) {
        unmeasured.add(body);
      }
    }
    return unmeasured;
  }

  /**
   * Renders a detached copy of a text body with flow() returning `entries`
   * and returns its paragraphs, none if only the obligatory empty one is
   * left. EXEC assignments and collected errors of this trial render are
   * undone; the real render repeats them. `starts`: see FlowHost.
   */
  private async renderCopy(
    body: XmlElement,
    entries: unknown[],
    starts?: number[],
  ): Promise<XmlElement[]> {
    // Tokens and blocks of the box are only read while writing, so one
    // tokenized copy serves every entry. Each render writes into a body
    // with the box's properties and a paragraph for writeBody to replace.
    let source = this.copySources.get(body);
    if (!source) {
      const tokens = this.tokenizeBody(cloneXml(body, true) as XmlElement);
      source = { tokens, blocks: this.parse(tokens.tokens, textControl) };
      this.copySources.set(body, source);
    }
    const copy = cloneXml(body, false) as XmlElement;
    this.childElements(body)
      .filter((child) => child.tagName !== 'a:p')
      .forEach((child) => copy.appendChild(cloneXml(child, true)));
    copy.appendChild(body.ownerDocument.createElement('a:p'));
    const saved = {
      override: this.flowOverride,
      current: this.currentBody,
      errors: this.errors.length,
      vars: this.root.snapshot(),
    };
    this.flowOverride = () => entries;
    this.currentBody = copy;
    try {
      const written = await this.writeBody(
        copy,
        source.tokens,
        source.blocks,
        this.root,
        starts,
      );
      return written ? this.childElements(copy, 'a:p') : [];
    } finally {
      this.pendingImages.delete(copy);
      this.onFlowEntry = undefined;
      this.flowOverride = saved.override;
      this.currentBody = saved.current;
      this.errors.length = saved.errors;
      this.root.restore(saved.vars);
    }
  }

  /**
   * flow(): boxes with the same key render and measure the same, so one
   * measurement serves all of them: the shape as it is, without its
   * position and its id and name, and the scale of the groups around it.
   * Undefined where a measuring render has effects beyond its result, which
   * measuring each box repeats: an errorHandler is called per error, and
   * HTML links add a relationship per render. Tags that do not parse are left to the full measurement.
   */
  private flowMeasureKey(body: XmlElement): string | undefined {
    if (this.options.errorHandler) return undefined;
    const text = elementsByTagName(body, 'a:t')
      .map((t) => t.textContent)
      .join('');
    for (const match of text.matchAll(this.tagPattern)) {
      try {
        const resolved = resolveAlias(match[1], this.aliases, match[0]);
        const command = parseCommand(
          this.options.fixSmartQuotes ? fixSmartQuotes(resolved) : resolved,
          match[0],
        );
        if (command.type === 'HTML') return undefined;
      } catch {
        return undefined;
      }
    }
    const { sx, sy } = groupScale(body.parentNode as XmlElement);
    const shape = cloneXml(body.parentNode as XmlElement, true);
    const childOf = (parent: XmlElement | undefined, tagName: string) =>
      parent && this.childElements(parent, tagName)[0];
    const off = childOf(childOf(childOf(shape, 'p:spPr'), 'a:xfrm'), 'a:off');
    off?.setAttribute('x', '0');
    off?.setAttribute('y', '0');
    const cNvPr = childOf(childOf(shape, 'p:nvSpPr'), 'p:cNvPr');
    cNvPr?.removeAttribute('id');
    cNvPr?.removeAttribute('name');
    return `${sx} ${sy} ${serializeXml(shape)}`;
  }

  /** Shape text bodies and tables, in document order. */
  private findTargets(element: XmlDocument | XmlElement): XmlElement[] {
    const targets: XmlElement[] = [];
    const isTarget = (el: XmlElement) =>
      el.tagName === 'a:tbl' || el.tagName === 'p:txBody';
    const visit = (parent: XmlDocument | XmlElement) => {
      this.childElements(parent as XmlElement).forEach((child) => {
        if (isTarget(child)) targets.push(child);
        else visit(child);
      });
    };
    if (isTarget(element as XmlElement)) targets.push(element as XmlElement);
    else visit(element);
    return targets;
  }

  private containsTag(element: XmlElement): boolean {
    return this.joinedText(element).includes(this.opening);
  }

  /**
   * The text of the runs. `textContent` also has the whitespace of indented
   * XML between them, which would split a tag.
   */
  private joinedText(element: XmlElement): string {
    return elementsByTagName(element, 'a:t')
      .map((t) => t.textContent)
      .join('');
  }

  /** ALIAS definitions apply everywhere, so collect them up front. */
  private collectAliases(element: XmlDocument | XmlElement): void {
    elementsByTagName(element, 'a:p').forEach((paragraph) => {
      const text = elementsByTagName(paragraph, 'a:t')
        .map((t) => t.textContent)
        .join('');
      for (const match of text.matchAll(this.tagPattern)) {
        let command: ParsedCommand;
        try {
          command = parseCommand(match[1], match[0]);
        } catch {
          continue; // reported where the tag is rendered
        }
        if (command.type === 'ALIAS') {
          this.aliases.set(command.name, command.code);
        }
      }
    });
  }

  /*
   * Tokenizing
   */

  private tokenizeBody(body: XmlElement): BodyTokens {
    const tokens: TextToken[] = [];
    const controlOnly = new Set<XmlElement>();

    this.childElements(body, 'a:p').forEach((paragraph, index) => {
      if (index > 0) tokens.push({ kind: 'break', paragraph });
      const paragraphTokens = this.tokenizeParagraph(paragraph);
      // one by one: too many arguments overflow the call stack
      paragraphTokens.forEach((token) => tokens.push(token));

      const isStructural = (t: TextToken) =>
        t.kind === 'tag' && STRUCTURAL_TYPES.includes(t.directive.type);
      const onlyStructural = paragraphTokens.every(
        (t) => isStructural(t) || (t.kind === 'text' && t.text.trim() === ''),
      );
      if (paragraphTokens.some(isStructural) && onlyStructural) {
        controlOnly.add(paragraph);
      }
    });

    return { tokens, controlOnly, first: this.childElements(body, 'a:p')[0] };
  }

  /**
   * PowerPoint splits text into runs at will (spell check, edits, styling),
   * so a tag like `{{user.name}}` often spans several <a:r>. Consecutive runs
   * are joined; each tag takes the formatting of the run it starts in.
   */
  private tokenizeParagraph(paragraph: XmlElement): TextToken[] {
    const tokens: TextToken[] = [];
    let segment: XmlElement[] = [];
    const flush = () => {
      this.tokenizeRuns(segment).forEach((token) => tokens.push(token));
      segment = [];
    };

    this.childElements(paragraph).forEach((child) => {
      if (child.tagName === 'a:r') {
        segment.push(child);
      } else if (
        child.tagName !== 'a:pPr' &&
        child.tagName !== 'a:endParaRPr'
      ) {
        flush();
        tokens.push({ kind: 'node', node: child });
      }
    });
    flush();

    return tokens;
  }

  private tokenizeRuns(runs: XmlElement[]): TextToken[] {
    const texts = runs.map((run) => this.runText(run));
    const full = texts.join('');
    const starts: number[] = [];
    texts.reduce((offset, text) => {
      starts.push(offset);
      return offset + text.length;
    }, 0);
    // Offsets only grow, so the search goes on where it stopped
    let r = 0;
    const runAt = (offset: number) => {
      while (r + 1 < runs.length && starts[r + 1] <= offset) r++;
      return r;
    };

    const tokens: TextToken[] = [];
    const pushText = (from: number, to: number) => {
      // Plain text keeps its original run boundaries and formatting.
      while (from < to) {
        const at = runAt(from);
        const end = Math.min(to, starts[at] + texts[at].length);
        tokens.push({
          kind: 'text',
          run: runs[at],
          text: full.slice(from, end),
        });
        from = end;
      }
    };

    let last = 0;
    for (const match of full.matchAll(this.tagPattern)) {
      // Stays in the text (pushed with what follows) for setTable's expand
      if (isTableMarker(match[1])) continue;
      pushText(last, match.index);
      tokens.push({
        kind: 'tag',
        run: runs[runAt(match.index)],
        tag: match[0],
        directive: this.parseDirective(match[1], match[0]),
      });
      last = match.index + match[0].length;
    }
    pushText(last, full.length);

    // An empty run (<a:t/>) still carries formatting; keep it.
    if (!tokens.length && runs.length) {
      runs.forEach((run) => tokens.push({ kind: 'node', node: run }));
    }
    return tokens;
  }

  private parseDirective(inner: string, tag: string): Directive {
    let command: ParsedCommand;
    try {
      const resolved = resolveAlias(inner, this.aliases, tag);
      if (resolved.length > MAX_EXPRESSION_LENGTH) {
        throw new Error(
          `A tag of more than ${MAX_EXPRESSION_LENGTH} characters`,
        );
      }
      command = parseCommand(
        this.options.fixSmartQuotes ? fixSmartQuotes(resolved) : resolved,
        tag,
      );
    } catch (error) {
      // An empty tag or unknown alias is handled like a syntax error
      if (!this.handlesErrors) throw this.tagged(error, tag);
      return {
        type: 'insert',
        expr: {
          source: inner,
          evaluate: () => {
            throw error;
          },
        },
      };
    }
    const compile = (source: string) => this.compile(source, tag);

    switch (command.type) {
      case 'IF':
        return { type: 'if', expr: compile(command.code) };
      case 'ELSE-IF':
        return { type: 'elseif', expr: compile(command.code) };
      case 'ELSE':
        return { type: 'else' };
      case 'END-IF':
        return { type: 'endif' };
      case 'FOR':
        return {
          type: 'for',
          variable: command.name,
          expr: compile(command.code),
        };
      case 'END-FOR':
        return { type: 'endfor' };
      case 'ALIAS':
        return { type: 'alias' };
      case 'HIDE-SLIDE':
        // Only the speaker notes decide (renderDeck); here it is removed
        return { type: 'hideslide', tag };
      case 'EXEC':
        return {
          type: 'exec',
          statements: this.compileStatements(command.code, tag),
        };
      case 'HTML':
        return { type: 'html', expr: compile(command.code) };
      case 'LINK':
        return { type: 'link', expr: compile(command.code) };
      case 'IMAGE':
        return { type: 'image', expr: compile(command.code) };
      case 'INS':
        return { type: 'insert', expr: compile(command.code) };
    }
  }

  /**
   * A syntax error fails right away - unless errors are handled
   * (errorHandler, failFast: false); then it fails when evaluated.
   */
  private compile(source: string, tag: string): Expr {
    try {
      return this.withFlow(this.expression(source), tag);
    } catch (error) {
      if (!this.handlesErrors) throw this.tagged(error, tag);
      return {
        source,
        evaluate: () => {
          throw error;
        },
      };
    }
  }

  /** Parsed once per deck: its slides share the budget. */
  private expression(source: string): TemplateExpression {
    const { budget } = this.evaluation;
    let known = expressions.get(budget);
    if (!known) expressions.set(budget, (known = new Map()));
    let expression = known.get(source);
    if (!expression) {
      expression = new TemplateExpression(source);
      known.set(source, expression);
    }
    return expression;
  }

  private compileStatements(source: string, tag: string): Statement[] {
    try {
      return parseStatements(source).map((statement) => ({
        ...statement,
        expr: this.withFlow(statement.expr, tag),
      }));
    } catch (error) {
      if (!this.handlesErrors) throw this.tagged(error, tag);
      return [{ expr: this.compile(source, tag) }];
    }
  }

  private get handlesErrors(): boolean {
    return !!this.options.errorHandler || this.options.failFast === false;
  }

  private tagged(error: unknown, tag: string): Error {
    const message = error instanceof Error ? error.message : String(error);
    return new TemplateRenderError(this.withTag(tag, message));
  }

  /** Some messages name the tag themselves. */
  private withTag(tag: string, message: string): string {
    if (message.includes(tag)) return message;
    const name = tag.length > 500 ? `${tag.slice(0, 60)}…` : tag;
    return `${name}: ${message}`;
  }

  /**
   * Evaluates one command. Promises are awaited, so data functions may be
   * async. Errors go to errorHandler, are collected (failFast: false) or
   * reject the render.
   */
  private async value(tag: string, fn: () => unknown): Promise<unknown> {
    try {
      let result = fn();
      if (isThenable(result)) result = await result;
      return result;
    } catch (error) {
      const err = error instanceof Error ? error : new Error(String(error));
      if (this.options.errorHandler) {
        return this.options.errorHandler(err, tag);
      }
      if (this.options.failFast === false) {
        this.errors.push(this.withTag(tag, err.message));
        return undefined;
      }
      throw this.tagged(err, tag);
    }
  }

  /*
   * Parsing & evaluating blocks (shared by text bodies and table rows)
   */

  private parse<T>(
    items: T[],
    control: (item: T) => { tag: string; directive: Directive } | undefined,
  ): Block<T>[] {
    const root: Block<T>[] = [];
    type Open = { block: Block<T>; tag: string; body: Block<T>[] };
    const stack: Open[] = [];
    const current = () => (stack.length ? stack[stack.length - 1].body : root);

    items.forEach((item) => {
      const tag = control(item);
      const directive = tag?.directive;
      if (!directive || !BLOCK_TYPES.includes(directive.type)) {
        current().push({ kind: 'item', item });
        return;
      }

      const top = stack[stack.length - 1];
      switch (directive.type) {
        case 'if': {
          const body: Block<T>[] = [];
          const block: Block<T> = {
            kind: 'if',
            branches: [{ expr: directive.expr, tag: tag.tag, body }],
          };
          current().push(block);
          stack.push({ block, tag: tag.tag, body });
          break;
        }
        case 'for': {
          const body: Block<T>[] = [];
          const block: Block<T> = {
            kind: 'for',
            variable: directive.variable,
            expr: directive.expr,
            tag: tag.tag,
            body,
          };
          current().push(block);
          stack.push({ block, tag: tag.tag, body });
          break;
        }
        case 'elseif':
        case 'else': {
          if (top?.block.kind !== 'if') {
            throw new TemplateRenderError(
              `${tag.tag} without a matching {{IF …}}`,
            );
          }
          const branches = top.block.branches;
          if (!branches[branches.length - 1].expr) {
            throw new TemplateRenderError(
              `${tag.tag} after {{ELSE}} in ${top.tag}`,
            );
          }
          const body: Block<T>[] = [];
          branches.push({
            expr: directive.type === 'elseif' ? directive.expr : undefined,
            tag: tag.tag,
            body,
          });
          top.body = body;
          break;
        }
        case 'endif':
        case 'endfor': {
          const expected = directive.type === 'endif' ? 'if' : 'for';
          if (top?.block.kind !== expected) {
            throw new TemplateRenderError(
              `${tag.tag} without a matching ${expected.toUpperCase()}` +
                (top ? ` (open: ${top.tag})` : ''),
            );
          }
          stack.pop();
          break;
        }
      }
    });

    if (stack.length) {
      throw new TemplateRenderError(
        `Unclosed template block ${stack[stack.length - 1].tag}`,
      );
    }
    return root;
  }

  private async evaluate<T>(
    blocks: Block<T>[],
    scope: Scope,
    emit: (item: T, scope: Scope) => Promise<void>,
  ): Promise<void> {
    for (const block of blocks) {
      if (block.kind === 'item') {
        await emit(block.item, scope);
      } else if (block.kind === 'if') {
        for (const branch of block.branches) {
          const pass =
            !branch.expr ||
            (await this.value(branch.tag, () =>
              branch.expr.evaluate(scope, this.evaluation),
            ));
          if (pass) {
            await this.evaluate(branch.body, scope, emit);
            break;
          }
        }
      } else {
        const value = await this.value(block.tag, () => {
          const list = block.expr.evaluate(scope, this.evaluation);
          if (isThenable(list))
            return list.then((v) => this.toList(v, block.expr));
          return this.toList(list, block.expr);
        });
        const entries = Array.isArray(value) ? value : [];
        const onEntry =
          this.onFlowEntry && flowArguments(block.expr.source).length
            ? this.onFlowEntry
            : undefined;
        for (let idx = 0; idx < entries.length; idx++) {
          if (++this.loopIterations > MAX_LOOP_ITERATIONS) {
            throw new TemplateRenderError(
              `More than ${MAX_LOOP_ITERATIONS} FOR iterations ("${block.expr.source}")`,
            );
          }
          onEntry?.(idx);
          const loopScope = new Scope(
            {
              [block.variable]: entries[idx],
              [`$${block.variable}`]: entries[idx],
              $idx: idx,
            },
            scope,
          );
          this.loopDepth++;
          try {
            await this.evaluate(block.body, loopScope, emit);
          } finally {
            this.loopDepth--;
          }
        }
      }
    }
  }

  private toList(value: unknown, expr: Expr): unknown[] {
    if (value === null || value === undefined) return [];
    if (typeof (value as Iterable<unknown>)[Symbol.iterator] !== 'function') {
      throw new Error(`"${expr.source}" is not a list`);
    }
    return Array.from(value as Iterable<unknown>);
  }

  /*
   * Writing text bodies
   */

  /** Resolves to false if nothing was left to write. */
  private async writeBody(
    body: XmlElement,
    bodyTokens: BodyTokens,
    blocks: Block<TextToken>[],
    scope: Scope,
    /** See FlowHost.renderCopy. */
    starts?: number[],
  ): Promise<boolean> {
    const sourceParagraphs = this.childElements(body, 'a:p');
    const first = sourceParagraphs[0];
    if (!first) return false;

    // The source paragraph, not its clone in a repeated table row: that is
    // the one `controlOnly` knows.
    const firstSource = bodyTokens.first ?? first;
    const paragraphs: OutputParagraph[] = [{ source: firstSource, nodes: [] }];
    const current = () => paragraphs[paragraphs.length - 1];

    // How many paragraphs there were before each entry
    const before: number[] = [];
    let isOneLoop = true;
    if (starts) {
      this.onFlowEntry = (index) => {
        isOneLoop &&= index === before.length;
        before.push(paragraphs.length);
      };
    }

    await this.evaluate(blocks, scope, async (token, tokenScope) => {
      switch (token.kind) {
        case 'break':
          if (!bodyTokens.controlOnly.has(token.paragraph)) {
            this.chargeRepeated(
              1,
              ...this.childElements(token.paragraph, 'a:pPr'),
            );
          }
          paragraphs.push({ source: token.paragraph, nodes: [] });
          break;
        case 'node':
          this.chargeRepeated(0, token.node);
          current().nodes.push(cloneXml(token.node, true) as XmlElement);
          break;
        case 'text':
          if (this.loopDepth) this.charge(token.text.length);
          this.createRuns(token.run, token.text).forEach((node) =>
            current().nodes.push(node),
          );
          break;
        case 'tag':
          await this.emitTag(token, tokenScope, body, paragraphs);
          break;
      }
    });

    let kept: OutputParagraph[] = [];
    let entry = 0;
    paragraphs.forEach((p, i) => {
      for (; isOneLoop && before[entry] === i; entry++) {
        starts.push(kept.length);
      }
      if (
        p.raw ||
        !(bodyTokens.controlOnly.has(p.source) || p.continuation) ||
        p.nodes.some(
          (n) => n.tagName !== 'a:r' || this.runText(n).trim() !== '',
        )
      ) {
        kept.push(p);
      }
    });
    // entries that wrote nothing at the end
    for (; isOneLoop && entry < before.length; entry++) {
      starts.push(kept.length);
    }
    // A text body needs at least one paragraph.
    const written = kept.length > 0;
    if (!written) kept = [{ source: firstSource, nodes: [] }];

    sourceParagraphs.forEach((p) => body.removeChild(p));
    kept.forEach((p) => body.appendChild(p.raw ?? this.createParagraph(p)));
    return written;
  }

  private async emitTag(
    token: TagToken,
    scope: Scope,
    body: XmlElement,
    paragraphs: OutputParagraph[],
  ): Promise<void> {
    const { directive, tag, run } = token;
    const current = paragraphs[paragraphs.length - 1];
    const evaluate = (expr: Expr) =>
      this.value(tag, () => expr.evaluate(scope, this.evaluation));

    switch (directive.type) {
      case 'insert': {
        let text: string | undefined;
        const fallback = await this.value(tag, async () => {
          const before = this.budget.output;
          const result = await directive.expr.evaluate(scope, this.evaluation);
          if (
            this.options.rejectNullish &&
            (result === null || result === undefined)
          ) {
            throw new Error(`"${directive.expr.source}" is ${result}`);
          }
          text = this.formatCharged(result, before);
        });
        this.createRuns(run, text ?? this.format(fallback)).forEach((node) =>
          current.nodes.push(node),
        );
        break;
      }
      case 'hideslide':
        this.warnHideSlide(directive.tag);
        break;
      case 'exec':
        await this.runExec(directive.statements, scope, tag);
        break;
      case 'html': {
        const convert = async (html: string) =>
          html
            ? this.htmlParagraphs(
                body,
                current.source,
                run,
                html,
                await this.relations(),
              )
            : undefined;
        let failed = true;
        let generated: XmlElement[] | undefined;
        const fallback = await this.value(tag, async () => {
          const before = this.budget.output;
          const result = await directive.expr.evaluate(scope, this.evaluation);
          generated = await convert(this.formatCharged(result, before));
          failed = false;
        });
        if (failed) generated = await convert(this.format(fallback));
        if (!generated) break;
        // what is before the tag; dropped when that is nothing
        current.continuation = true;
        generated.forEach((raw) =>
          paragraphs.push({ source: current.source, nodes: [], raw }),
        );
        paragraphs.push({
          source: current.source,
          nodes: [],
          continuation: true,
        });
        break;
      }
      case 'link': {
        const create = async (value: unknown, before?: number) => {
          if (value === null || value === undefined || value === '') return [];
          const { link, label } = this.toLink(value, before);
          const relations = await this.relations();
          if (!relations) {
            throw new Error('LINK needs the slide relationships');
          }
          const relId = this.linkRelation(relations, link);
          const created = this.createRuns(run, label);
          created
            .filter((n) => n.tagName === 'a:r')
            .forEach((r) => this.setHyperlink(r, relId, link.internal));
          return created;
        };
        let runs: XmlElement[] | undefined;
        const fallback = await this.value(tag, async () => {
          const before = this.budget.output;
          runs = await create(
            await directive.expr.evaluate(scope, this.evaluation),
            before,
          );
        });
        if (!runs) {
          // errorHandler may return another link, or only a text
          try {
            runs = await create(fallback);
          } catch {
            runs = this.createRuns(run, this.format(fallback));
          }
        }
        runs.forEach((node) => current.nodes.push(node));
        break;
      }
      case 'image': {
        const value = await evaluate(directive.expr);
        if (value === null || value === undefined || value === '') break;
        // a measuring copy (flowOverride) never places its pictures
        if (this.flowOverride || this.context.countOnly) break;
        const image = await this.value(tag, async () => {
          if (body.tagName !== 'p:txBody') {
            throw new Error('IMAGE is not supported inside table cells');
          }
          if (!(await this.imageTarget())) {
            throw new Error(
              'IMAGE needs slide.modify(modify.renderTemplate(…)); ' +
                'modifyElement() callbacks cannot add media files',
            );
          }
          return loadImage(value, this.options.imageRoot);
        });
        if (!image || typeof image !== 'object' || !('content' in image)) break;
        const pending = this.pendingImages.get(body) ?? [];
        pending.push({ tag, image: image as ReturnType<typeof loadImage> });
        this.pendingImages.set(body, pending);
        break;
      }
    }
  }

  private imageTarget(): Promise<ImageTarget | undefined> {
    this.imageTargetPromise ??= this.context.images
      ? this.context.images()
      : Promise.resolve(undefined);
    return this.imageTargetPromise;
  }

  /**
   * The alt text of a picture or shape as a small template: `{{IMAGE …}}`,
   * optionally inside IF and FOR blocks and with EXEC, and nothing else.
   * The picture it yields fills the shape (fillWithImage). Rendered after
   * the text, so EXEC variables apply; in a flow() card, flow(list) gives
   * the entries of that card. No picture (no IMAGE reached, or null,
   * undefined, '') keeps the picture that is there (a backup). Only alt
   * texts of tags with an IMAGE among them count (isAltTextTemplate).
   */
  private altTextHolders(element: XmlDocument | XmlElement): XmlElement[] {
    const commandType = (inner: string, tag: string) => {
      try {
        return parseCommand(resolveAlias(inner, this.aliases, tag), tag).type;
      } catch {
        return undefined;
      }
    };
    return elementsByTagName(element, 'p:cNvPr').filter((cNvPr) =>
      isAltTextTemplate(
        cNvPr.getAttribute('descr') ?? '',
        this.tagPattern,
        commandType,
      ),
    );
  }

  private async renderAltTexts(holders: XmlElement[]): Promise<void> {
    for (const cNvPr of holders) {
      const descr = cNvPr.getAttribute('descr');
      const shape = cNvPr.parentNode?.parentNode as XmlElement;
      const matches = [...descr.matchAll(this.tagPattern)];
      const first = matches[0][0];
      type AltTag = { tag: string; directive: Directive };
      let blocks: Block<AltTag>[];
      // The tag never reaches the output, also not after an error
      // (errorHandler, continueOnError)
      cNvPr.removeAttribute('descr');
      try {
        const tags = matches.map((match) => {
          const directive = this.parseDirective(match[1], match[0]);
          if (!ALT_TEXT_TYPES.includes(directive.type)) {
            throw this.tagged(
              new Error(
                'only IMAGE, IF, ELSE-IF, ELSE, FOR and EXEC work in alt text',
              ),
              match[0],
            );
          }
          return { tag: match[0], directive };
        });
        blocks = this.parse(tags, (tag) => tag);
      } catch (error) {
        await this.fail(first, error);
        continue;
      }

      const images: { tag: string; value: unknown }[] = [];
      const saved = { body: this.currentBody, altText: this.inAltText };
      this.currentBody = this.textFlow?.boxOfCard(shape);
      this.inAltText = true;
      try {
        await this.evaluate(
          blocks,
          this.root,
          async ({ tag, directive }, scope) => {
            if (directive.type === 'exec') {
              await this.runExec(directive.statements, scope, tag);
            } else if (directive.type === 'image') {
              const value = await this.value(tag, () =>
                directive.expr.evaluate(scope, this.evaluation),
              );
              if (value !== null && value !== undefined && value !== '') {
                images.push({ tag, value });
              }
            }
          },
        );
      } finally {
        this.currentBody = saved.body;
        this.inAltText = saved.altText;
      }
      if (!images.length || this.context.countOnly) continue;
      const { tag, value } = images[0];
      if (images.length > 1) {
        const error = new Error(
          `the alt text yields ${images.length} pictures; a shape holds one`,
        );
        await this.fail(images[1].tag, error);
        continue;
      }

      const image = await this.value(tag, async () => {
        if (!(await this.imageTarget())) {
          throw new Error(
            'IMAGE needs slide.modify(modify.renderTemplate(…)); ' +
              'modifyElement() callbacks cannot add media files',
          );
        }
        return loadImage(value, this.options.imageRoot);
      });
      if (!image || typeof image !== 'object' || !('content' in image))
        continue;
      const loaded = image as ReturnType<typeof loadImage>;
      try {
        const holder = await fillWithImage(
          await this.imageTarget(),
          shape,
          loaded,
        );
        if (loaded.spec.alt) {
          holder
            .getElementsByTagName('p:cNvPr')[0]
            ?.setAttribute('descr', XmlHelper.sanitizeAttr(loaded.spec.alt));
        }
      } catch (error) {
        await this.fail(tag, error);
      }
    }
  }

  /** An error at `tag`, handled as in value(): errorHandler, collected or thrown. */
  private async fail(tag: string, error: unknown): Promise<void> {
    await this.value(tag, () => {
      throw error;
    });
  }

  private async runExec(
    statements: Statement[],
    scope: Scope,
    tag: string,
  ): Promise<void> {
    for (const statement of statements) {
      const value = await this.value(tag, () =>
        statement.expr.evaluate(scope, this.evaluation),
      );
      if (statement.assign) scope.assign(statement.assign, value);
    }
  }

  /** Pictures go where the shape is; a shape left without text is removed. */
  private async placePendingImages(body: XmlElement): Promise<void> {
    const images = this.pendingImages.get(body);
    if (!images?.length) return;
    this.pendingImages.delete(body);
    const shape = body.parentNode as XmlElement;
    const text = elementsByTagName(body, 'a:t')
      .map((t) => t.textContent)
      .join('');
    try {
      await placeImages(
        await this.imageTarget(),
        shape,
        images.map(({ image }) => image),
        text.trim() === '',
      );
    } catch (error) {
      await this.fail(images[0].tag, error);
    }
  }

  private createParagraph(output: OutputParagraph): XmlElement {
    const paragraph = cloneXml(output.source, false) as XmlElement;
    const pPr = this.childElements(output.source, 'a:pPr')[0];
    const endParaRPr = this.childElements(output.source, 'a:endParaRPr')[0];
    if (pPr) paragraph.appendChild(cloneXml(pPr, true));
    output.nodes.forEach((node) => paragraph.appendChild(node));
    if (endParaRPr) paragraph.appendChild(cloneXml(endParaRPr, true));
    return paragraph;
  }

  /** Clone a run with new text; line breaks become <a:br/>. */
  private createRuns(template: XmlElement, text: string): XmlElement[] {
    if (text === '') return [];
    this.chargeRepeated(1, template);
    const doc = template.ownerDocument;
    const rPr = this.childElements(template, 'a:rPr')[0];
    const nodes: XmlElement[] = [];
    const lines =
      this.options.processLineBreaks === false
        ? [text]
        : text.split(/\r\n|\n|\v/); // \v: PowerPoint's soft line break

    lines.forEach((line, index) => {
      if (index > 0) {
        this.chargeRepeated(1, template);
        const br = doc.createElement('a:br');
        if (rPr) br.appendChild(cloneXml(rPr, true));
        nodes.push(br as unknown as XmlElement);
      }
      if (line === '') return;
      // the template's own text is not copied: <a:t> gets the new text
      const run = cloneXml(template, false) as XmlElement;
      let t: XmlElement | undefined;
      for (let child = template.firstChild; child; child = child.nextSibling) {
        const isText =
          !t && child.nodeType === 1 && (child as XmlElement).tagName === 'a:t';
        const copy = cloneXml(child, !isText) as XmlElement;
        if (isText) t = copy;
        run.appendChild(copy);
      }
      if (!t) {
        // no <a:t> of its own: as before (a nested one, or the error)
        const copy = cloneXml(template, true) as XmlElement;
        t = copy.getElementsByTagName('a:t')[0];
        while (t.firstChild) t.removeChild(t.firstChild);
        t.appendChild(doc.createTextNode(XmlHelper.sanitizeText(line)));
        nodes.push(copy);
        return;
      }
      t.appendChild(doc.createTextNode(XmlHelper.sanitizeText(line)));
      nodes.push(run);
    });
    return nodes;
  }

  private get budget(): ExpressionBudget {
    return this.evaluation.budget;
  }

  private charge(size: number): void {
    chargeOutput(this.budget, size);
  }

  /**
   * Charges elements a loop writes again. The template's own size is
   * limited already, so nothing is charged outside of loops.
   */
  private chargeRepeated(extra: number, ...elements: XmlElement[]): void {
    if (!this.loopDepth) return;
    const count = elements.reduce((sum, el) => sum + elementCount(el), extra);
    this.charge(count * ELEMENT_COST);
  }

  /**
   * The text of a value, charged as output as far as the expression has not
   * paid for it: `before` is the budget before it was evaluated.
   */
  private formatCharged(value: unknown, before: number): string {
    // without a limit both are Infinity
    const paid = before - this.budget.output || 0;
    const size = Math.max(paid, expandedSize(value));
    this.charge(size - paid);
    const text = this.format(value);
    this.charge(Math.max(0, text.length - size));
    return text;
  }

  private format(value: unknown): string {
    if (value === null || value === undefined) return '';
    if (Array.isArray(value))
      return value.map((v) => this.format(v)).join(', ');
    return String(value);
  }

  /*
   * HTML and hyperlinks
   */

  private relations(): Promise<XmlElement | undefined> {
    this.relationsPromise ??= this.context.relations
      ? this.context.relations()
      : Promise.resolve(undefined);
    return this.relationsPromise;
  }

  /**
   * Converts HTML with the library's html → MultiText pipeline. The tag's
   * run provides the default size and color.
   */
  private htmlParagraphs(
    body: XmlElement,
    source: XmlElement,
    run: XmlElement,
    html: string,
    relations?: XmlElement,
  ): XmlElement[] {
    const doc = body.ownerDocument;
    const host = doc.createElement('p:sp') as unknown as XmlElement;
    const scratch = cloneXml(body, false) as XmlElement;
    ['a:bodyPr', 'a:lstStyle'].forEach((name) =>
      this.childElements(body, name).forEach((child) =>
        scratch.appendChild(cloneXml(child, true)),
      ),
    );
    const paragraph = cloneXml(source, false) as XmlElement;
    paragraph.appendChild(cloneXml(run, true));
    scratch.appendChild(paragraph);
    host.appendChild(scratch);

    // The html pipeline wants a <body>; template values are usually fragments.
    const document = /<body[\s>]/i.test(html)
      ? html
      : `<html><body>${html}</body></html>`;
    runWithLinkSchemes(this.options.allowedLinkSchemes, () =>
      new MultiTextHelper(host, relations, this.context.nextRelId).run(
        new HtmlToMultiTextHelper().run(document),
      ),
    );
    return this.childElements(scratch, 'a:p');
  }

  private toLink(
    value: unknown,
    before = this.budget.output,
  ): { link: Link; label: string } {
    const spec =
      value !== null && typeof value === 'object'
        ? (value as { url?: unknown; label?: unknown })
        : { url: value };
    const given = spec.url;
    // Turned into text once: an object could be another link after the check
    const url = Array.isArray(given)
      ? this.formatCharged(given, before)
      : typeof given === 'object' && given !== null
        ? String(given)
        : given;
    if (url === null || url === undefined || url === '') {
      throw new Error('LINK needs a url, e.g. {{LINK ({ url, label })}}');
    }
    const internal = typeof url === 'number';
    if (internal && !(Number.isInteger(url) && url >= 1)) {
      throw new Error(
        `LINK to slide ${url}: a slide number is a whole number from 1`,
      );
    }
    if (!internal)
      assertLinkScheme(String(url), this.options.allowedLinkSchemes);
    const target = internal ? `../slides/slide${url}.xml` : String(url);
    const label = this.formatCharged(spec.label ?? url, before);
    return { link: { target, internal }, label };
  }

  private linkRelation(relations: XmlElement, link: Link): string {
    const key = `${link.internal}:${link.target}`;
    const known = this.links.get(key);
    if (known) return known;

    const root =
      relations.tagName === 'Relationships'
        ? relations
        : (relations.ownerDocument.documentElement as unknown as XmlElement);
    const id = this.context.nextRelId(root);
    const rel = root.ownerDocument.createElement('Relationship');
    rel.setAttribute('Id', id);
    rel.setAttribute(
      'Type',
      link.internal ? REL_TYPE_SLIDE : REL_TYPE_HYPERLINK,
    );
    rel.setAttribute('Target', XmlHelper.sanitizeAttr(link.target));
    if (!link.internal) rel.setAttribute('TargetMode', 'External');
    root.appendChild(rel);

    this.links.set(key, id);
    return id;
  }

  private setHyperlink(
    run: XmlElement,
    relId: string,
    internal: boolean,
  ): void {
    const doc = run.ownerDocument;
    let rPr = this.childElements(run, 'a:rPr')[0];
    if (!rPr) {
      rPr = doc.createElement('a:rPr') as unknown as XmlElement;
      rPr.setAttribute('lang', 'en-US');
      run.insertBefore(rPr, run.firstChild);
    }
    this.childElements(rPr, 'a:hlinkClick').forEach((h) => rPr.removeChild(h));
    const hlink = doc.createElement('a:hlinkClick') as unknown as XmlElement;
    hlink.setAttribute('r:id', relId);
    if (internal) hlink.setAttribute('action', 'ppaction://hlinksldjump');
    XmlHelper.insertInSchemaOrder(rPr, hlink, RPR_CHILD_ORDER);
  }

  /*
   * Tables: blocks left open inside a cell span (and repeat) table rows.
   */

  private async renderTable(table: XmlElement): Promise<void> {
    if (!this.containsTag(table)) return;
    const rows = this.childElements(table, 'a:tr');
    const rowTokens: RowToken[] = [];

    rows.forEach((row) => {
      let hasContent = false;
      const rowTags: TagToken[] = [];
      const allTags: TagToken[] = [];

      const cells = this.childElements(row, 'a:tc').map((cell) => {
        const body = this.childElements(cell, 'a:txBody')[0];
        if (!body) return undefined;
        const bodyTokens = this.tokenizeBody(body);
        this.rowLevelTags(bodyTokens.tokens).forEach((t) => rowTags.push(t));
        for (const token of bodyTokens.tokens) {
          if (token.kind === 'tag') allTags.push(token);
          hasContent ||=
            (token.kind === 'tag' &&
              CONTENT_TYPES.includes(token.directive.type)) ||
            (token.kind === 'text' && token.text.trim() !== '') ||
            (token.kind === 'node' && token.node.tagName === 'a:fld');
        }
        return bodyTokens;
      });

      const rowToken = ({ tag, directive }: TagToken): RowToken => ({
        tag,
        directive,
      });
      // Nothing but control tags: no row, but the tags still apply
      if (!hasContent && allTags.length) {
        allTags.forEach((t) => rowTokens.push(rowToken(t)));
        return;
      }

      const { before, after } = this.aroundRow(rowTags);
      const moved = new Set<TextToken>([...before, ...after]);
      cells.forEach((cell) => {
        if (cell) cell.tokens = cell.tokens.filter((t) => !moved.has(t));
      });
      before.forEach((t) => rowTokens.push(rowToken(t)));
      rowTokens.push({ row, cells });
      after.forEach((t) => rowTokens.push(rowToken(t)));
    });

    const output: XmlElement[] = [];
    await this.evaluate(
      this.parse(rowTokens, (t) =>
        t.directive ? { tag: t.tag, directive: t.directive } : undefined,
      ),
      this.root,
      async (token, scope) => {
        if (!token.row) {
          await this.runRowTag(token, scope);
          return;
        }
        this.chargeRepeated(0, token.row);
        const row = cloneXml(token.row, true) as XmlElement;
        const cells = this.childElements(row, 'a:tc');
        for (let c = 0; c < cells.length; c++) {
          const bodyTokens = token.cells[c];
          const body = this.childElements(cells[c], 'a:txBody')[0];
          if (!bodyTokens || !body) continue;
          await this.writeBody(
            body,
            bodyTokens,
            this.parse(bodyTokens.tokens, textControl),
            scope,
          );
        }
        output.push(row);
      },
    );

    const anchor = rows[rows.length - 1].nextSibling;
    rows.forEach((row) => table.removeChild(row));
    output.forEach((row, r) => {
      table.insertBefore(row, anchor);
      const rowId = row.getElementsByTagName('a16:rowId')[0];
      if (rowId) rowId.setAttribute('val', String(10000 + r));
    });
    this.updateFrameHeight(table, output);
  }

  /** EXEC and HIDE-SLIDE between rows; ALIAS is collected up front. */
  private async runRowTag(token: RowToken, scope: Scope): Promise<void> {
    const { directive, tag } = token;
    if (directive.type === 'exec') {
      await this.runExec(directive.statements, scope, tag);
    } else if (directive.type === 'hideslide') {
      this.warnHideSlide(directive.tag);
    }
  }

  /**
   * Block tags that are not closed (or opened) within the same cell, and the
   * EXECs that are not inside a block of the cell, in document order.
   */
  private rowLevelTags(tokens: TextToken[]): TagToken[] {
    const stack: TagToken[] = [];
    const closers: TagToken[] = [];
    /** EXECs outside of a block closed so far, and the blocks open there. */
    const execs: { token: TagToken; depth: number }[] = [];

    tokens.forEach((token) => {
      if (token.kind !== 'tag') return;
      const type = token.directive.type;
      if (OPENING_TYPES.includes(type)) {
        stack.push(token);
      } else if (CLOSING_TYPES.includes(type)) {
        if (!stack.length) {
          closers.push(token);
          return;
        }
        stack.pop();
        while (execs[execs.length - 1]?.depth > stack.length) execs.pop();
      } else if (type === 'exec') {
        execs.push({ token, depth: stack.length });
      } else if ((type === 'else' || type === 'elseif') && !stack.length) {
        throw new TemplateRenderError(
          `${token.tag} cannot span table rows; use it inside a cell`,
        );
      }
    });

    const found = new Set<TextToken>([
      ...stack,
      ...closers,
      ...execs.map(({ token }) => token),
    ]);
    return tokens.filter((t): t is TagToken => found.has(t));
  }

  /**
   * Which of the row-level tags apply before the row and which after it; an
   * EXEC in neither runs where it is in its cell.
   */
  private aroundRow(tags: TagToken[]) {
    const isOneOf = (types: DirectiveType[]) => (t: TagToken) =>
      types.includes(t.directive.type);
    const isOpener = isOneOf(OPENING_TYPES);
    const isCloser = isOneOf(CLOSING_TYPES);
    const first = tags.findIndex(isOpener);
    const last = tags.map(isOpener).lastIndexOf(true);
    // Closers before the row's first opener end a block from an earlier
    // row; they must not close the block this row opens. An EXEC before an
    // opener may set what it reads.
    const before = tags
      .slice(0, last + 1)
      .filter((t, i) => i < first || !isCloser(t));
    const between = tags.slice(first, last + 1).filter(isCloser);
    // Without an opener, all closers end blocks this row still belongs to
    const rest = tags.slice(last + 1);
    const close = rest.findIndex(isCloser);
    const after = close < 0 ? [] : rest.slice(close);
    return { before, after: [...between, ...after] };
  }

  private updateFrameHeight(table: XmlElement, rows: XmlElement[]): void {
    let frame = table.parentNode as XmlElement;
    while (frame && frame.tagName !== 'p:graphicFrame') {
      frame = frame.parentNode as XmlElement;
    }
    const ext = frame
      ?.getElementsByTagName('p:xfrm')[0]
      ?.getElementsByTagName('a:ext')[0];
    if (!ext) return;
    const height = rows.reduce(
      (sum, row) => sum + Number(row.getAttribute('h') || 0),
      0,
    );
    if (height > 0) ext.setAttribute('cy', String(height));
  }

  /*
   * DOM utilities
   */

  private childElements(parent: XmlElement, tagName?: string): XmlElement[] {
    const children: XmlElement[] = [];
    for (let node = parent.firstChild; node; node = node.nextSibling) {
      if (node.nodeType !== 1) continue;
      const element = node as XmlElement;
      if (!tagName || element.tagName === tagName) children.push(element);
    }
    return children;
  }

  private runText(run: XmlElement): string {
    return firstElementByTagName(run, 'a:t')?.textContent ?? '';
  }
}
