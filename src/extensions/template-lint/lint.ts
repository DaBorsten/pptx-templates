import { Buffer } from 'buffer';
import { readFileSync } from '../../platform';
import { loadZip } from '../limits';
import { readText } from '../template-render/zip-text';
import { parseXml } from '../../helper/xml-parse-cache';
import { XmlDocument, XmlElement } from '../../types/xml-types';
import {
  fixSmartQuotes,
  isAltTextTemplate,
  isTableMarker,
  parseCommand,
  resolveAlias,
  tagSyntax,
} from '../template-logic/commands';
import {
  parseStatements,
  SourceRange,
  TemplateExpression,
  TemplateExpressionError,
} from '../template-logic/expression';
import { FILL_FIXED_OPTIONS } from '../template-logic/types';
import { flowArguments } from '../text-flow';
import { DataModel, Known, suggest } from './data-model';
import {
  LintTemplateOptions,
  TemplateLintIssue,
  TemplateLintResult,
} from './types';
import { autocorrectHint } from './hints';
import {
  DataUsageLocation,
  DataUsageRecorder,
  TemplateDataUsage,
} from './usage';
import { DataSkeletonRecorder, TemplateDataSkeleton } from './skeleton';

/** Helpers renderTemplate provides itself (see text-flow). */
const BUILTIN_HELPERS: Record<string, unknown> = {
  flow: (list: unknown) => list,
  flowRest: (): unknown[] => [],
  flowContinue: (list: unknown) => list,
  flowPage: 1,
  flowPages: 1,
};

/** Commands that work in alt text (renderAltTexts). */
const ALT_TEXT_COMMANDS = [
  'IMAGE',
  'IF',
  'ELSE-IF',
  'ELSE',
  'END-IF',
  'FOR',
  'END-FOR',
  'EXEC',
];

/** Commands that may share a paragraph with `{{FOR … IN flow(…)}}`. */
const FLOW_LINE_COMMANDS = [
  'IF',
  'ELSE-IF',
  'ELSE',
  'END-IF',
  'FOR',
  'END-FOR',
  'EXEC',
  'ALIAS',
  'HIDE-SLIDE',
  'HTML',
  'IMAGE',
];

/** One stretch of runs: a tag must sit within it (renderer tokenizing). */
type Segment = { text: string; paragraph: XmlElement; cell?: number };
type Container = { kind: 'shape' | 'table' | 'alt'; segments: Segment[] };
type OpenBlock = {
  type: 'IF' | 'FOR';
  tag: string;
  cell?: number;
  shape?: string;
  hasElse: boolean;
  vars: [string, Known][];
  /** Data path of each loop variable (for data usage); undefined: none. */
  paths: [string, DataPath | undefined][];
};

/** Keys from the data root; `[]` stands for every entry of a list. */
type DataPath = string[];

/** How a tag uses a path, beyond reading it. */
export type PathUse = {
  /** The path is called as a function (`euro(…)`). */
  called?: boolean;
  /** Operand of `- * / %` (`'number'`) or of `+` (`'add'`). */
  operand?: 'number' | 'add';
};

/** Collects the data paths the tags read (usage, data skeleton). */
export type UsageSink = {
  record(
    keys: string[],
    whole: boolean,
    location: DataUsageLocation,
    use?: PathUse,
  ): void;
  /** `{{FOR x IN keys}}` iterates over this path. */
  recordList?(keys: string[]): void;
  /** `{{IMAGE keys}}` places the value at this path as a picture. */
  recordImage?(keys: string[]): void;
};

type IssueInput = Omit<TemplateLintIssue, 'part' | 'slide'>;

const ANY: Known = { kind: 'any' };

const children = (
  parent: XmlElement | XmlDocument,
  tagName?: string,
): XmlElement[] => {
  const result: XmlElement[] = [];
  for (let node = parent?.firstChild; node; node = node.nextSibling) {
    if (
      node.nodeType === 1 &&
      (!tagName || (node as XmlElement).tagName === tagName)
    ) {
      result.push(node as XmlElement);
    }
  }
  return result;
};

const descendants = (
  parent: XmlElement | XmlDocument,
  tagName: string,
): XmlElement[] =>
  Array.from(
    parent.getElementsByTagName(tagName) as unknown as ArrayLike<XmlElement>,
  );

const shapeOf = (node: XmlElement): XmlElement | undefined => {
  for (
    let n = node.parentNode as XmlElement;
    n;
    n = n.parentNode as XmlElement
  ) {
    if (['p:sp', 'p:pic', 'p:graphicFrame'].includes(n.tagName)) return n;
  }
  return undefined;
};

const shapeName = (shape?: XmlElement): string | undefined =>
  shape && descendants(shape, 'p:cNvPr')[0]?.getAttribute('name');

/** Same rule as renderTemplate's IMAGE placement (`shapeFrame` in images.ts). */
const hasOwnFrame = (shape?: XmlElement): boolean => {
  const xfrm = children(children(shape, 'p:spPr')[0], 'a:xfrm')[0];
  return !!children(xfrm, 'a:off')[0] && !!children(xfrm, 'a:ext')[0];
};

/** Paragraph → stretches of consecutive runs, as the renderer tags them. */
const segmentsOf = (paragraph: XmlElement, cell?: number): Segment[] => {
  const segments: Segment[] = [];
  let text = '';
  const flush = () => {
    if (text) segments.push({ text, paragraph, cell });
    text = '';
  };
  children(paragraph).forEach((child) => {
    if (child.tagName === 'a:r') {
      text += descendants(child, 'a:t')
        .map((t) => t.textContent)
        .join('');
    } else if (child.tagName !== 'a:pPr' && child.tagName !== 'a:endParaRPr') {
      flush();
    }
  });
  flush();
  return segments;
};

/** Shape text bodies and tables in document order (renderer `findTargets`). */
const containersOf = (doc: XmlDocument): Container[] => {
  const containers: Container[] = [];
  const visit = (parent: XmlElement | XmlDocument) => {
    children(parent).forEach((child) => {
      if (child.tagName === 'p:txBody') {
        containers.push({
          kind: 'shape',
          segments: children(child, 'a:p').flatMap((p) => segmentsOf(p)),
        });
      } else if (child.tagName === 'a:tbl') {
        let cell = 0;
        const segments = children(child, 'a:tr').flatMap((row) =>
          children(row, 'a:tc').flatMap((tc) => {
            cell++;
            return children(tc, 'a:txBody').flatMap((body) =>
              children(body, 'a:p').flatMap((p) => segmentsOf(p, cell)),
            );
          }),
        );
        containers.push({ kind: 'table', segments });
      } else {
        visit(child);
      }
    });
  };
  visit(doc);
  // {{IMAGE …}} in alt text, rendered after all text (renderAltTexts)
  descendants(doc, 'p:cNvPr').forEach((cNvPr) => {
    const descr = cNvPr.getAttribute('descr');
    if (descr) {
      containers.push({
        kind: 'alt',
        segments: [{ text: descr, paragraph: cNvPr }],
      });
    }
  });
  return containers;
};

const resolvePath = (base: string, target: string): string => {
  if (target.startsWith('/')) return target.slice(1);
  const parts = base.split('/').slice(0, -1);
  target.split('/').forEach((segment) => {
    if (segment === '..') parts.pop();
    else if (segment !== '.') parts.push(segment);
  });
  return parts.join('/');
};

const OTHER_PARTS: {
  pattern: RegExp;
  describe: (n: string) => string;
  hint: string;
}[] = [
  {
    pattern: /^ppt\/slideLayouts\/slideLayout(\d+)\.xml$/,
    describe: (n) => `slide layout ${n}`,
    hint:
      'renderTemplate renders the slide XML only. Text of the layout is not ' +
      'part of it and stays as it is. Put the tag on the slide itself.',
  },
  {
    pattern: /^ppt\/slideMasters\/slideMaster(\d+)\.xml$/,
    describe: (n) => `slide master ${n}`,
    hint:
      'renderTemplate renders the slide XML only. Text of the master is not ' +
      'part of it and stays as it is. Put the tag on the slide itself.',
  },
  {
    pattern: /^ppt\/notesSlides\/notesSlide(\d+)\.xml$/,
    describe: () => 'speaker notes',
    hint:
      'renderTemplate does not render speaker notes. Only {{HIDE-SLIDE …}} ' +
      'works there.',
  },
  {
    pattern: /^ppt\/charts\/chart(\d+)\.xml$/,
    describe: (n) => `chart ${n}`,
    hint:
      'Chart titles, labels and data are not rendered. Fill charts with ' +
      'modify.setChartData and friends.',
  },
  {
    pattern: /^ppt\/diagrams\/data(\d+)\.xml$/,
    describe: (n) => `SmartArt ${n}`,
    hint: 'SmartArt text is not rendered.',
  },
];

class TemplateLinter {
  readonly issues: TemplateLintIssue[] = [];
  private readonly syntax: ReturnType<typeof tagSyntax>;
  private readonly model: DataModel;
  private readonly seen = new Set<string>();
  private readonly fixQuotes: boolean;
  /** Names from additionalJsContext: helpers, not data. */
  private readonly extraNames: Set<string>;
  private readonly data?: Record<string, unknown>;
  /** `flow` is a name of the data or context, not the built-in helper. */
  private readonly ownFlow: boolean;
  /** Where the current tag is, for data usage. */
  private location: DataUsageLocation;

  constructor(
    options: LintTemplateOptions,
    private readonly usage?: UsageSink,
  ) {
    this.syntax = tagSyntax(options);
    this.fixQuotes = options.fixSmartQuotes ?? false;
    this.data = options.data;
    // Built-in helpers count like additionalJsContext: names, not data
    const helpers = { ...BUILTIN_HELPERS, ...options.additionalJsContext };
    this.extraNames = new Set(Object.keys(helpers));
    this.model = new DataModel(options.data, options.schema, helpers);
    this.ownFlow =
      Object.hasOwn(options.additionalJsContext ?? {}, 'flow') ||
      new DataModel(options.data, options.schema).root('flow').kind !==
        'missing';
  }

  private report(
    part: string,
    slide: number | undefined,
    issue: IssueInput,
  ): void {
    // The same finding in the same shape once is enough (e.g. in loops)
    const key = [part, issue.shape, issue.rule, issue.message].join('\u0000');
    if (this.seen.has(key)) return;
    this.seen.add(key);
    this.issues.push({
      severity: issue.severity,
      rule: issue.rule,
      message: issue.message,
      ...(issue.hint && { hint: issue.hint }),
      part,
      ...(slide !== undefined && { slide }),
      ...(issue.shape !== undefined && { shape: issue.shape }),
      ...(issue.tag !== undefined && { tag: issue.tag }),
      ...(issue.range && { range: issue.range }),
    });
  }

  /** The current tag as the renderer sees it (same length as the raw tag). */
  private tagText = '';
  /** Where the command's code starts in `tagText`; -1 if not in it (alias). */
  private codeStart = -1;

  private enterTag(raw: string): void {
    // Non-breaking spaces count as spaces, as in parseCommand
    const text = raw.split(String.fromCharCode(0xa0)).join(' ');
    this.tagText = this.fixQuotes ? fixSmartQuotes(text) : text;
    this.codeStart = -1;
  }

  private enterCode(code: string): void {
    this.codeStart = code ? this.tagText.lastIndexOf(code) : -1;
  }

  /** A range in an expression's source → the same characters in the tag. */
  private locate(source: string, range?: SourceRange): SourceRange | undefined {
    if (!range || this.codeStart < 0) return undefined;
    const offset = this.tagText.indexOf(source, this.codeStart);
    if (offset < 0) return undefined;
    return {
      start: offset + range.start,
      end: offset + Math.max(range.end, range.start + 1),
    };
  }

  /** The renderer's steps: resolve an alias, fix quotes if asked, classify. */
  private parse(inner: string, aliases: Map<string, string>, raw: string) {
    const resolved = resolveAlias(inner, aliases, raw);
    return parseCommand(
      this.fixQuotes ? fixSmartQuotes(resolved) : resolved,
      raw,
    );
  }

  /** Template tags in `text`; setTable's `{{each:…}}` markers are not. */
  private tagsIn(text: string): { raw: string; inner: string }[] {
    return Array.from(text.matchAll(this.syntax.pattern), (m) => ({
      raw: m[0],
      inner: m[1],
    })).filter((tag) => !isTableMarker(tag.inner));
  }

  /**
   * Splits off the alt texts the renderer leaves as they are (not
   * isAltTextTemplate): one with a tag in it gets a warning, as the tag
   * most likely was meant to work.
   */
  private altTextTemplates(
    all: Container[],
    report: (issue: IssueInput) => void,
  ): Container[] {
    // ALIAS definitions in the text, which the renderer knows by then
    const aliases = new Map<string, string>();
    all
      .filter((container) => container.kind !== 'alt')
      .flatMap((container) => container.segments)
      .flatMap((segment) => this.tagsIn(segment.text))
      .forEach(({ raw, inner }) => {
        try {
          const command = this.parse(inner, aliases, raw);
          if (command.type === 'ALIAS') {
            aliases.set(command.name, command.code);
          }
        } catch {
          // reported at the tag
        }
      });
    const commandType = (inner: string, raw: string) => {
      try {
        return this.parse(inner, aliases, raw).type;
      } catch {
        return undefined;
      }
    };
    const { opening, closing, pattern } = this.syntax;
    return all.filter((container) => {
      if (container.kind !== 'alt') return true;
      const { text, paragraph } = container.segments[0];
      if (isAltTextTemplate(text, pattern, commandType)) return true;
      const [first] = this.tagsIn(text);
      if (first) {
        report({
          severity: 'warning',
          rule: 'unsupported-location',
          shape: shapeName(shapeOf(paragraph)),
          tag: first.raw,
          message:
            'This alt text stays as it is: tags in alt text work only when ' +
            'it holds nothing but tags, with an IMAGE among them',
          hint:
            `Remove the other text (a description for screen readers goes into ` +
            `${opening}IMAGE ({ data: …, alt: "…" })${closing}), or remove the tag.`,
        });
      }
      return false;
    });
  }

  /** Where flow() does not work: the rules of the renderer's setupFlow. */
  private checkFlow(
    { kind, segments }: Container,
    aliases: Map<string, string>,
    report: (issue: IssueInput) => void,
  ): void {
    const parsed = segments.map((segment) => ({
      ...segment,
      name: shapeName(shapeOf(segment.paragraph)),
      tags: this.tagsIn(segment.text).map(({ raw, inner }) => {
        try {
          const { type, code } = this.parse(inner, aliases, raw);
          // An ALIAS only names a command; `*name` counts where it stands
          const calls = type === 'ALIAS' ? [] : flowArguments(code);
          return { raw, type, code, calls };
        } catch {
          return undefined; // reported at the tag
        }
      }),
    }));
    const issue = (
      name: string | undefined,
      raw: string,
      message: string,
      hint: string,
      rule: IssueInput['rule'] = 'unsupported-location',
    ) =>
      report({
        severity: 'error',
        rule,
        shape: name,
        tag: raw,
        range: { start: 0, end: raw.length },
        message,
        hint,
      });

    if (kind === 'table') {
      if (this.ownFlow) return;
      for (const { name, tags } of parsed) {
        const tag = tags.find(
          (t) =>
            t &&
            t.type !== 'ALIAS' &&
            t.type !== 'HIDE-SLIDE' &&
            flowArguments(t.code).length,
        );
        if (tag) {
          issue(
            name,
            tag.raw,
            'flow() works only in the loop of a text box, not in a table',
            'Loop over the list itself, or use text boxes instead of the table.',
          );
        }
      }
      return;
    }

    let list: string | undefined;
    for (const { name, paragraph, tags } of parsed) {
      for (const tag of tags) {
        for (const { key, limit } of tag?.calls ?? []) {
          list ??= key;
          if (key !== list) {
            issue(
              name,
              tag.raw,
              `flow() over different lists in one text box: ${list}, ${key}`,
              'Give each list text boxes of its own.',
            );
          }
          // Only what is wrong whatever the data: options, or a number
          if (
            limit?.startsWith('{') ||
            (/^-?\d[\d.]*$/.test(limit ?? '') &&
              !(Number.isInteger(Number(limit)) && Number(limit) >= 1))
          ) {
            issue(
              name,
              tag.raw,
              'The second argument of flow() is the number of entries per text ' +
                `box, a whole number of at least 1, not ${limit}`,
              'For example flow(items, 1) or flow(items, 1, { measure: false }).',
              'syntax',
            );
          }
        }
      }
      const tag = tags.find((t) => t?.calls.length);
      if (!tag) continue;
      const line = parsed.filter((s) => s.paragraph === paragraph);
      const inline = line.some(
        (s) =>
          s.tags.some((t) => t && !FLOW_LINE_COMMANDS.includes(t.type)) ||
          s.text
            .replace(this.syntax.pattern, (raw, inner) =>
              isTableMarker(inner) ? raw : '',
            )
            .trim() !== '',
      );
      if (inline) {
        issue(
          name,
          tag.raw,
          'flow() works only in a FOR loop around whole paragraphs',
          'Put {{FOR … IN flow(…)}} and {{END-FOR}} into paragraphs of their own.',
        );
      }
    }
  }

  /** Alt text that is a template: on a picture or shape. */
  private checkAltText(
    segment: Segment,
    report: (issue: Omit<IssueInput, 'shape'>) => void,
  ): void {
    const holder = segment.paragraph.parentNode?.parentNode as XmlElement;
    if (holder && !['p:sp', 'p:pic'].includes(holder.tagName)) {
      report({
        severity: 'error',
        rule: 'unsupported-location',
        message: `IMAGE in alt text works on pictures, placeholders and shapes, not on <${holder.tagName}>`,
        hint: 'Write the tag into the alt text of a picture or shape.',
      });
    }
  }

  lintSlide(part: string, slide: number, doc: XmlDocument): void {
    const report = (issue: IssueInput) => this.report(part, slide, issue);
    const containers = this.altTextTemplates(containersOf(doc), report);
    const allTags = containers.flatMap((c) =>
      c.segments.flatMap((s) => this.tagsIn(s.text)),
    );

    // ALIAS and EXEC names apply to the whole render call: collect up front
    const aliases = new Map<string, string>();
    const execNames = new Set<string>();
    // Data path behind an EXEC name, set where the EXEC runs
    const execPaths = new Map<string, DataPath | undefined>();
    allTags.forEach(({ raw, inner }) => {
      try {
        const command = this.parse(inner, aliases, raw);
        if (command.type === 'ALIAS') aliases.set(command.name, command.code);
        if (command.type === 'EXEC') {
          parseStatements(command.code).forEach((s) => {
            if (!s.assign) return;
            execNames.add(s.assign);
            execPaths.set(s.assign, undefined);
          });
        }
      } catch {
        // reported below, at the tag
      }
    });

    containers.forEach((container) => {
      if (container.kind !== 'alt') this.checkFlow(container, aliases, report);
      const stack: OpenBlock[] = [];
      const where = container.kind === 'table' ? 'table' : 'shape';

      container.segments.forEach((segment) => {
        const shape = shapeOf(segment.paragraph);
        const name = shapeName(shape);
        this.checkDelimiters(segment.text, (issue) =>
          report({ ...issue, shape: name }),
        );
        if (container.kind === 'alt') {
          this.checkAltText(segment, (issue) =>
            report({ ...issue, shape: name }),
          );
        }

        for (const { raw, inner } of this.tagsIn(segment.text)) {
          // Without a more precise range, the whole tag is marked
          const tagReport = (issue: Omit<IssueInput, 'shape' | 'tag'>) =>
            report({
              ...issue,
              shape: name,
              tag: raw,
              range: issue.range ?? { start: 0, end: raw.length },
            });
          this.enterTag(raw);
          this.location = {
            part,
            slide,
            ...(name !== undefined && { shape: name }),
          };
          let command: ReturnType<typeof parseCommand>;
          try {
            command = this.parse(inner, aliases, raw);
            this.enterCode(command.code);
          } catch (error) {
            const unknownAlias = /unknown alias/.test((error as Error).message);
            tagReport({
              severity: 'error',
              rule: unknownAlias ? 'unknown-alias' : 'syntax',
              message: (error as Error).message,
              hint: unknownAlias
                ? 'Define it on the same slide with {{ALIAS name command}}.'
                : undefined,
            });
            continue;
          }

          if (
            container.kind === 'alt' &&
            !ALT_TEXT_COMMANDS.includes(command.type)
          ) {
            tagReport({
              severity: 'error',
              rule: 'unsupported-location',
              message: `${raw} does not work in alt text; only IMAGE, IF, FOR and EXEC do`,
              hint: 'Put the tag into the text of a shape.',
            });
            continue;
          }

          const loopVars = new Map(stack.flatMap((block) => block.vars));
          const paths = new Map([
            ...execPaths,
            ...stack.flatMap((block) => block.paths),
          ]);
          /** `asValue`: output or passed on, rather than tested. */
          const check = (code: string, asValue = true) => {
            const expr = this.checkExpression(
              code,
              loopVars,
              execNames,
              tagReport,
            );
            if (expr) this.recordUsage(expr, paths, asValue);
            return expr;
          };

          switch (command.type) {
            case 'IF': {
              check(command.code, false);
              stack.push({
                type: 'IF',
                tag: raw,
                cell: segment.cell,
                shape: name,
                hasElse: false,
                vars: [],
                paths: [],
              });
              break;
            }
            case 'FOR': {
              const expr = check(command.code, false);
              const listPath = this.dataPathOf(expr?.listPath(), paths);
              const entryPath = listPath && [...listPath, '[]'];
              if (listPath) this.usage?.recordList?.(listPath);
              const element = this.loopElement(expr, loopVars, execNames);
              if (!element) {
                tagReport({
                  severity: 'warning',
                  rule: 'not-a-list',
                  message: `"${command.code}" is not a list in the example data`,
                  range: this.locate(command.code, {
                    start: 0,
                    end: command.code.length,
                  }),
                });
              }
              const known = element ?? ANY;
              stack.push({
                type: 'FOR',
                tag: raw,
                cell: segment.cell,
                shape: name,
                hasElse: false,
                vars: [
                  [command.name, known],
                  [`$${command.name}`, known],
                  ['$idx', { kind: 'value', value: 0 }],
                ],
                paths: [
                  [command.name, entryPath],
                  [`$${command.name}`, entryPath],
                  ['$idx', undefined],
                ],
              });
              break;
            }
            case 'ELSE-IF':
            case 'ELSE': {
              if (command.type === 'ELSE-IF') check(command.code, false);
              const top = stack[stack.length - 1];
              if (top?.type !== 'IF') {
                tagReport({
                  severity: 'error',
                  rule: 'unmatched-tag',
                  message: top
                    ? `${raw} inside ${top.tag}, but without a matching {{IF …}}`
                    : `${raw} without a matching {{IF …}}`,
                });
              } else if (
                container.kind === 'table' &&
                top.cell !== segment.cell
              ) {
                tagReport({
                  severity: 'error',
                  rule: 'unsupported-location',
                  message: `${raw} cannot span table rows; use it inside a cell`,
                  hint: `Put ${top.tag}, ${raw} and {{END-IF}} into the same cell.`,
                });
              } else if (top.hasElse) {
                tagReport({
                  severity: 'error',
                  rule: 'unmatched-tag',
                  message: `${raw} after {{ELSE}} in ${top.tag}`,
                });
              } else if (command.type === 'ELSE') {
                top.hasElse = true;
              }
              break;
            }
            case 'END-IF':
            case 'END-FOR': {
              this.close(
                stack,
                command.type === 'END-IF' ? 'IF' : 'FOR',
                raw,
                where,
                tagReport,
              );
              break;
            }
            case 'EXEC': {
              try {
                parseStatements(command.code).forEach((statement) => {
                  this.checkReferences(
                    statement.expr,
                    loopVars,
                    execNames,
                    tagReport,
                  );
                  // `x = kunde.name`: what x reads, kunde.name provides
                  const alias = statement.assign && statement.expr.path();
                  this.recordUsage(statement.expr, paths, !alias);
                  if (statement.assign) {
                    const target = this.dataPathOf(alias || undefined, paths);
                    execPaths.set(statement.assign, target);
                    paths.set(statement.assign, target);
                  }
                });
              } catch (error) {
                this.syntaxError(command.code, error, tagReport);
              }
              break;
            }
            case 'ALIAS':
              break;
            case 'HIDE-SLIDE':
              tagReport({
                severity: 'warning',
                rule: 'unsupported-location',
                message: `${raw} is ignored here: HIDE-SLIDE works only in the speaker notes`,
                hint: 'Move the tag into the speaker notes of the slide. renderTemplate removes it from the slide text.',
              });
              break;
            case 'IMAGE': {
              const expr = check(command.code);
              for (const ref of expr?.imageSources() ?? []) {
                const imagePath = this.dataPathOf(ref, paths);
                if (imagePath) this.usage?.recordImage?.(imagePath);
              }
              if (segment.cell !== undefined) {
                tagReport({
                  severity: 'error',
                  rule: 'unsupported-location',
                  message: 'IMAGE is not supported inside table cells',
                  hint: 'Put the tag into a text box or shape on top of the table.',
                });
              } else if (container.kind === 'alt') {
                // Location checked by checkAltText; size and rotation
                // come from the shape it fills
                const fixed = (expr?.imageOptionKeys() ?? []).filter((key) =>
                  (FILL_FIXED_OPTIONS as readonly string[]).includes(key),
                );
                [...new Set(fixed)].forEach((key) =>
                  tagReport({
                    severity: 'error',
                    rule: 'unsupported-location',
                    message: `IMAGE in alt text fills the shape; "${key}" is not supported there`,
                    hint: 'Size and rotation come from the shape: remove the option, or resize the shape in PowerPoint.',
                  }),
                );
              } else if (!hasOwnFrame(shape)) {
                tagReport({
                  severity: 'error',
                  rule: 'unsupported-location',
                  message:
                    'IMAGE needs a shape with its own position and size; ' +
                    'this one inherits them from the layout',
                  hint:
                    'Write the tag into the alt text of the placeholder ' +
                    'instead (it then fills the placeholder), move or resize ' +
                    'the placeholder once in PowerPoint, or use a text box.',
                });
              }
              break;
            }
            default:
              check(command.code);
          }
        }
      });

      stack.forEach((block) =>
        report({
          severity: 'error',
          rule: 'unclosed-block',
          message: `${block.tag} is not closed with {{END-${block.type}}} in this ${where}`,
          hint:
            where === 'table'
              ? `Add {{END-${block.type}}} later in the same table.`
              : `Add {{END-${block.type}}} in the same shape: a block cannot continue in another shape.`,
          shape: block.shape,
          tag: block.tag,
          range: { start: 0, end: block.tag.length },
        }),
      );
    });
  }

  /** Pops the innermost block of `type`; reports what does not fit. */
  private close(
    stack: OpenBlock[],
    type: 'IF' | 'FOR',
    raw: string,
    where: string,
    report: (issue: Omit<IssueInput, 'shape' | 'tag'>) => void,
  ): void {
    const index = stack.map((b) => b.type).lastIndexOf(type);
    if (index === -1) {
      const top = stack[stack.length - 1];
      report({
        severity: 'error',
        rule: 'unmatched-tag',
        message:
          `${raw} without a matching {{${type} …}} in this ${where}` +
          (top ? ` (open: ${top.tag})` : ''),
      });
      return;
    }
    stack.splice(index + 1).forEach((inner) =>
      report({
        severity: 'error',
        rule: 'unclosed-block',
        message: `${inner.tag} is not closed before ${raw}`,
        hint: `Add {{END-${inner.type}}} before ${raw}.`,
      }),
    );
    stack.pop();
  }

  /** `{{` without `}}` and vice versa: such text is left as it is. */
  private checkDelimiters(
    text: string,
    report: (issue: IssueInput) => void,
  ): void {
    const { opening, closing } = this.syntax;
    // Complete tags become … so they do not count (and show as … in excerpts)
    const rest = text.replace(this.syntax.pattern, '…');
    const hint =
      'A tag has to be in one line: it cannot span paragraphs or line ' +
      'breaks (Shift+Enter). Check both delimiters.';
    // Some text around the stray delimiter, with the delimiter marked
    const excerpt = (index: number, delimiter: string) => {
      const from = Math.max(0, index - 15);
      const slice = rest.slice(from, index + 25);
      const start = index - from - (slice.length - slice.trimStart().length);
      return {
        tag: slice.trim(),
        range: { start, end: start + delimiter.length },
      };
    };

    const open = rest.indexOf(opening);
    if (open !== -1) {
      report({
        severity: 'error',
        rule: 'unterminated-tag',
        message:
          opening === closing
            ? `Unpaired "${opening}"; the text stays as it is`
            : `"${opening}" without "${closing}"; the text stays as it is`,
        hint,
        ...excerpt(open, opening),
      });
      return;
    }
    const close = rest.indexOf(closing);
    if (close !== -1 && opening !== closing) {
      report({
        severity: 'error',
        rule: 'unterminated-tag',
        message: `"${closing}" without "${opening}"; the text stays as it is`,
        hint,
        ...excerpt(close, closing),
      });
    }
  }

  private checkExpression(
    code: string,
    loopVars: Map<string, Known>,
    execNames: Set<string>,
    report: (issue: Omit<IssueInput, 'shape' | 'tag'>) => void,
  ): TemplateExpression | undefined {
    let expr: TemplateExpression;
    try {
      expr = new TemplateExpression(code);
    } catch (error) {
      this.syntaxError(code, error, report);
      return undefined;
    }
    this.checkReferences(expr, loopVars, execNames, report);
    return expr;
  }

  private syntaxError(
    code: string,
    error: unknown,
    report: (issue: Omit<IssueInput, 'shape' | 'tag'>) => void,
  ): void {
    const message = (error as Error).message;
    const failed = error instanceof TemplateExpressionError ? error : undefined;
    report({
      severity: 'error',
      rule: 'syntax',
      message,
      hint: autocorrectHint(code, message, this.fixQuotes),
      range: failed && this.locate(failed.expression, failed.range),
    });
  }

  /** The data path a reference reads; undefined if it is not data. */
  private dataPathOf(
    ref: { name: string; path: string[] } | undefined,
    paths: Map<string, DataPath | undefined>,
  ): DataPath | undefined {
    if (!ref) return undefined;
    if (paths.has(ref.name)) {
      const base = paths.get(ref.name);
      return base && [...base, ...ref.path];
    }
    const inData =
      !!this.data && Object.prototype.hasOwnProperty.call(this.data, ref.name);
    if (this.extraNames.has(ref.name) && !inData) return undefined;
    return [ref.name, ...ref.path];
  }

  private recordUsage(
    expr: TemplateExpression,
    paths: Map<string, DataPath | undefined>,
    asValue: boolean,
  ): void {
    if (!this.usage) return;
    for (const ref of expr.references(asValue)) {
      const path = this.dataPathOf(ref, paths);
      if (path) {
        this.usage.record(path, !!ref.whole, this.location, {
          called: ref.called,
          operand: ref.operand,
        });
      }
    }
  }

  private lookup(
    name: string,
    loopVars: Map<string, Known>,
    execNames: Set<string>,
  ) {
    if (loopVars.has(name)) return loopVars.get(name);
    if (execNames.has(name)) return ANY;
    return this.model.root(name);
  }

  private checkReferences(
    expr: TemplateExpression,
    loopVars: Map<string, Known>,
    execNames: Set<string>,
    report: (issue: Omit<IssueInput, 'shape' | 'tag'>) => void,
  ): void {
    // Rejected by the renderer only when evaluated, so check without data too
    for (const { key, range } of expr.forbiddenKeys()) {
      report({
        severity: 'error',
        rule: 'syntax',
        message: `Access to "${key}" is not allowed`,
        hint: 'Keys like constructor, prototype or __proto__ are blocked for safety.',
        range: this.locate(expr.source, range),
      });
    }
    if (!this.model.enabled) return;
    for (const ref of expr.references()) {
      let known = this.lookup(ref.name, loopVars, execNames);
      if (known.kind === 'missing') {
        const guess = suggest(ref.name, known.candidates);
        report({
          severity: 'warning',
          rule: 'unknown-variable',
          message:
            `"${ref.name}" is not in the data` +
            (guess ? ` (did you mean "${guess}"?)` : ''),
          hint:
            'Unknown names evaluate to undefined. Add the name to the data, ' +
            'or define it with {{EXEC …}} or {{FOR … IN …}}.',
          range: this.locate(expr.source, ref.ranges[0]),
        });
        continue;
      }
      for (let i = 0; i < ref.path.length; i++) {
        const next = this.model.member(known, ref.path[i]);
        if (next.kind === 'missing') {
          const owner = [ref.name, ...ref.path.slice(0, i)].join('.');
          const guess = suggest(ref.path[i], next.candidates);
          report({
            severity: 'warning',
            rule: 'unknown-property',
            message:
              `"${ref.path[i]}" does not exist on "${owner}" (${next.owner})` +
              (guess ? `; did you mean "${guess}"?` : ''),
            range: this.locate(expr.source, ref.ranges[i + 1]),
          });
          break;
        }
        known = next;
      }
    }
  }

  /** Entry type of a FOR loop; undefined if the data says "not a list". */
  private loopElement(
    expr: TemplateExpression | undefined,
    loopVars: Map<string, Known>,
    execNames: Set<string>,
  ): Known | undefined {
    const path = expr?.listPath();
    if (!path || !this.model.enabled) return ANY;
    let known = this.lookup(path.name, loopVars, execNames);
    for (const key of path.path) {
      if (known.kind === 'missing') return ANY;
      known = this.model.member(known, key);
    }
    return known.kind === 'missing' ? ANY : this.model.element(known);
  }

  /**
   * Speaker notes: `{{HIDE-SLIDE …}}` is checked like an expression; any
   * other tag is reported as not rendered (lintOtherPart).
   */
  lintNotes(part: string, slide: number | undefined, doc: XmlDocument): void {
    const others: string[] = [];
    descendants(doc, 'a:p').forEach((paragraph) => {
      const text = descendants(paragraph, 'a:t')
        .map((t) => t.textContent)
        .join('');
      const rest = text.replace(this.syntax.pattern, (raw, inner) => {
        let command: ReturnType<typeof parseCommand>;
        try {
          command = this.parse(inner, new Map(), raw);
        } catch {
          return raw;
        }
        if (command.type !== 'HIDE-SLIDE') return raw;
        this.enterTag(raw);
        this.enterCode(command.code);
        this.location = { part, ...(slide !== undefined && { slide }) };
        const report = (issue: Omit<IssueInput, 'shape' | 'tag'>) =>
          this.report(part, slide, {
            ...issue,
            tag: raw,
            range: issue.range ?? { start: 0, end: raw.length },
          });
        if (command.code) {
          const expr = this.checkExpression(
            command.code,
            new Map(),
            new Set(),
            report,
          );
          if (expr) this.recordUsage(expr, new Map(), false);
        }
        return '';
      });
      others.push(rest);
    });
    this.lintOtherPart(part, slide, others);
  }

  lintOtherPart(
    part: string,
    slide: number | undefined,
    texts: string[],
  ): void {
    const kind = OTHER_PARTS.find((p) => p.pattern.test(part));
    if (!kind) return;
    const tags = texts.flatMap((text) => this.tagsIn(text).map((t) => t.raw));
    if (!tags.length) return;
    const n = kind.pattern.exec(part)[1];
    const shown = tags.slice(0, 3).join(', ') + (tags.length > 3 ? ', …' : '');
    this.report(part, slide, {
      severity: 'warning',
      rule: 'unsupported-location',
      message: `${tags.length} tag(s) in ${kind.describe(n)} are not rendered: ${shown}`,
      hint: kind.hint,
      tag: tags[0],
    });
  }
}

/**
 * Checks the template tags of a .pptx before rendering: syntax errors,
 * unclosed or unmatched IF/FOR blocks, tags that cannot be rendered where
 * they are (layouts, masters, notes, charts, IMAGE in tables), and - with
 * example `data` or a JSON `schema` - names and property paths that do not
 * exist in the data.
 *
 * @param pptx Path to a .pptx file or its contents.
 */
export const lintTemplate = async (
  pptx: string | Buffer | Uint8Array | ArrayBuffer,
  options: LintTemplateOptions = {},
): Promise<TemplateLintResult> => {
  const issues = (await runLinter(pptx, options)).issues;
  return {
    issues,
    errorCount: issues.filter((i) => i.severity === 'error').length,
    warningCount: issues.filter((i) => i.severity === 'warning').length,
  };
};

/**
 * Which fields of the data the tags of a .pptx read, and - with example
 * `data` or a JSON `schema` - which fields no tag reads and which read
 * paths do not exist. Loop variables and EXEC names are traced back to the
 * data (`{{FOR p IN produkte}}…{{p.preis}}` reads `produkte[].preis`).
 *
 * @param pptx Path to a .pptx file or its contents.
 */
export const templateDataUsage = async (
  pptx: string | Buffer | Uint8Array | ArrayBuffer,
  options: LintTemplateOptions = {},
): Promise<TemplateDataUsage> => collectDataUsage([pptx], options);

/** Data usage of several decks together: `unused` is what none of them reads. */
export const collectDataUsage = async (
  decks: (string | Buffer | Uint8Array | ArrayBuffer)[],
  options: LintTemplateOptions = {},
): Promise<TemplateDataUsage> => {
  const usage = new DataUsageRecorder(options.data, options.schema);
  for (const pptx of decks) await runLinter(pptx, options, usage);
  return usage.result();
};

/**
 * Example data for one or more templates: every path their tags read, with
 * a placeholder value, combined over all decks. A starting point for the
 * data file of `lint --data` and for trying `renderTemplate`.
 *
 * @param pptx Path(s) to .pptx files or their contents.
 */
export const templateDataSkeleton = async (
  pptx:
    | string
    | Buffer
    | Uint8Array
    | ArrayBuffer
    | (string | Buffer | Uint8Array | ArrayBuffer)[],
  options: Omit<LintTemplateOptions, 'data' | 'schema'> = {},
): Promise<TemplateDataSkeleton> => {
  const decks = Array.isArray(pptx) ? pptx : [pptx];
  // Without data, every name counts as data, except the helpers
  const lintOptions: LintTemplateOptions = {
    ...options,
    data: undefined,
    schema: undefined,
  };
  const recorder = new DataSkeletonRecorder();
  let errorCount = 0;
  for (const deck of decks) {
    const linter = await runLinter(deck, lintOptions, recorder);
    errorCount += linter.issues.filter((i) => i.severity === 'error').length;
  }
  return recorder.result(errorCount);
};

const runLinter = async (
  pptx: string | Buffer | Uint8Array | ArrayBuffer,
  options: LintTemplateOptions,
  usage?: UsageSink,
): Promise<TemplateLinter> => {
  const content = typeof pptx === 'string' ? readFileSync(pptx) : pptx;
  const zip = await loadZip(content, options.limits);
  const linter = new TemplateLinter(options, usage);

  const slides = Object.keys(zip.files)
    .map((name) => ({
      name,
      match: /^ppt\/slides\/slide(\d+)\.xml$/.exec(name),
    }))
    .filter((s) => s.match)
    .map((s) => ({ name: s.name, slide: Number(s.match[1]) }))
    .sort((a, b) => a.slide - b.slide);

  // Parts a slide refers to (notes, charts, SmartArt) → its number
  const slideOfPart = new Map<string, number>();
  for (const { name, slide } of slides) {
    const relsPath = name.replace(
      /slides\/(slide\d+\.xml)$/,
      'slides/_rels/$1.rels',
    );
    const rels = await readText(zip, relsPath);
    if (!rels) continue;
    descendants(parseXml(rels), 'Relationship').forEach((rel) => {
      if (rel.getAttribute('TargetMode') === 'External') return;
      // A relationship without Target is broken, but not the linter's topic
      if (!rel.getAttribute('Target')) return;
      const target = resolvePath(name, rel.getAttribute('Target'));
      if (!slideOfPart.has(target)) slideOfPart.set(target, slide);
    });
  }

  for (const { name, slide } of slides) {
    linter.lintSlide(name, slide, parseXml(await readText(zip, name)));
  }

  const others = Object.keys(zip.files)
    .filter((name) => OTHER_PARTS.some((p) => p.pattern.test(name)))
    .sort((a, b) => a.localeCompare(b, 'en', { numeric: true }));
  for (const name of others) {
    const doc = parseXml(await readText(zip, name));
    if (/^ppt\/notesSlides\//.test(name)) {
      linter.lintNotes(name, slideOfPart.get(name), doc);
      continue;
    }
    // A tag can be split over the runs of a paragraph
    const texts = [
      ...descendants(doc, 'a:p').flatMap((p) =>
        segmentsOf(p).map((segment) => segment.text),
      ),
      ...descendants(doc, 'c:v').map((v) => v.textContent),
    ];
    linter.lintOtherPart(name, slideOfPart.get(name), texts);
  }
  return linter;
};
