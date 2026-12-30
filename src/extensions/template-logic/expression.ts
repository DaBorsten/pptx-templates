/**
 * Small expression language for template tags
 * (`{{IF user.age >= 18}}`, `{{price.toFixed(2)}}`,
 * `{{FOR p IN projects.filter(p => p.active)}}`, …).
 *
 * Deliberately no `eval`/`vm`: a template comes from a .pptx file, so it is
 * treated as untrusted input. Supported: literals (incl. object and array
 * literals), identifiers, member access (`a.b`, `a[0]`, `a['b']`, `a?.b`),
 * calls of functions reachable from the data, arrow functions
 * (`x => x.name`, `(a, b) => a - b`), unary `! - +`, `* / %`, `+ -`,
 * comparisons, `== != === !==`, `&& || ??` and the ternary `? :`.
 * Prototype-reaching keys are rejected. Methods of the data still run, so
 * `items.pop()` changes the caller's array (see docs/template-logic.md).
 */

import { Limits, limitsOf } from '../limits';

export type TemplateScope = {
  lookup(name: string): { found: boolean; value?: unknown };
};

/** Character offsets in the expression source; `end` is exclusive. */
export type SourceRange = { start: number; end: number };

type Token = (
  | { type: 'num'; value: number }
  | { type: 'str'; value: string }
  | { type: 'id'; value: string }
  | { type: 'op'; value: string }
) &
  SourceRange;

type Node =
  | { type: 'lit'; value: unknown; range?: SourceRange }
  | { type: 'id'; name: string; range?: SourceRange }
  | { type: 'member'; object: Node; property: Node; optional?: boolean }
  | { type: 'call'; callee: Node; args: Node[] }
  | { type: 'unary'; op: string; arg: Node }
  | { type: 'binary'; op: string; left: Node; right: Node }
  | { type: 'cond'; test: Node; then: Node; else: Node }
  | { type: 'array'; items: Node[] }
  | { type: 'object'; entries: { key: Node; value: Node }[] }
  | { type: 'arrow'; params: string[]; body: Node };

const OPERATORS = [
  '===',
  '!==',
  '==',
  '!=',
  '=>',
  '<=',
  '>=',
  '&&',
  '||',
  '??',
  '?.',
  '<',
  '>',
  '+',
  '-',
  '*',
  '/',
  '%',
  '!',
  '?',
  ':',
  '.',
  ',',
  '(',
  ')',
  '[',
  ']',
  '{',
  '}',
];

/**
 * Strings use straight quotes only (`'Ada'`, `"Ada"`). Typographic quotes
 * from PowerPoint's AutoCorrect (`’Ada’`, `“Ada”`) are a syntax error; turn
 * off "Straight quotes" with "smart quotes" in the AutoCorrect options.
 */
export const isQuote = (char: string): boolean => char === "'" || char === '"';

/** Whether `char` ends a string opened with `open`. */
export const closesQuote = (open: string, char: string): boolean =>
  char === open;

/** A Map: a plain object would also "contain" `constructor`, `__proto__`, … */
const LITERALS = new Map<string, unknown>([
  ['true', true],
  ['false', false],
  ['null', null],
  ['undefined', undefined],
]);

/** `\n`, `\t`, `\r` in a string; any other escaped character is itself. */
const ESCAPES: Record<string, string> = { n: '\n', t: '\t', r: '\r' };

const FORBIDDEN_KEYS = [
  'constructor',
  'prototype',
  '__proto__',
  '__defineGetter__',
  '__defineSetter__',
  '__lookupGetter__',
  '__lookupSetter__',
];

/** Keys that could reach prototypes; expressions may not access them. */
export const isForbiddenKey = (key: string): boolean =>
  FORBIDDEN_KEYS.includes(key);

/** Functions that compile code from a string; never callable. */
const CODE_CONSTRUCTORS: unknown[] = [
  Function,
  eval,
  Object.getPrototypeOf(async (): Promise<void> => undefined).constructor,
  Object.getPrototypeOf(function* (): Generator<number> {
    yield 0;
  }).constructor,
  Object.getPrototypeOf(async function* (): AsyncGenerator<number> {
    yield 0;
  }).constructor,
];

/** `fn.call(…)` and friends would hide the real callee from the checks. */
const INDIRECT_CALLS: unknown[] = [
  Function.prototype.call,
  Function.prototype.apply,
  Function.prototype.bind,
];

/** Compile their string argument to a RegExp, which may backtrack forever. */
const REGEX_FROM_STRING: unknown[] = [
  String.prototype.match,
  String.prototype.matchAll,
  String.prototype.search,
];

/** Longest string `repeat`, `padStart` and `padEnd` may build. */
const MAX_STRING_LENGTH = 1_000_000;

/** Compare up to text × pattern characters in one native call. */
const TEXT_SEARCH = new Set<unknown>([
  String.prototype.includes,
  String.prototype.indexOf,
  String.prototype.lastIndexOf,
  String.prototype.split,
  String.prototype.replace,
  String.prototype.replaceAll,
]);

/** Compare a text with every text of the list, in one native call. */
const LIST_SEARCH = new Set<unknown>([
  Array.prototype.includes,
  Array.prototype.indexOf,
  Array.prototype.lastIndexOf,
]);

/** Write out lists inside the list. */
const LIST_EXPANSION = new Set<unknown>([
  Array.prototype.flat,
  Array.prototype.join,
  Array.prototype.toString,
  Array.prototype.toLocaleString,
  Array.prototype.concat,
]);

const methodsOf = (prototype: object, names?: string[]) =>
  (names ?? Object.getOwnPropertyNames(prototype))
    .filter((key) => key !== 'constructor')
    .map((key) => (prototype as Record<string, unknown>)[key])
    .filter((value) => typeof value === 'function');

const LIST_METHODS = new Set<unknown>(methodsOf(Array.prototype));

const TEXT_METHODS = new Set<unknown>(methodsOf(String.prototype));

/**
 * Methods that do not go through the whole list or text they are called on;
 * what `slice` and `substring` return is charged as output.
 */
const DIRECT_ACCESS = new Set<unknown>([
  ...methodsOf(Array.prototype, ['at', 'pop', 'push', 'slice']),
  ...methodsOf(String.prototype, [
    'at',
    'charAt',
    'charCodeAt',
    'codePointAt',
    'slice',
    'substr',
    'substring',
  ]),
  ...methodsOf(Map.prototype, ['get', 'has', 'set', 'delete']),
  ...methodsOf(Set.prototype, ['has', 'add', 'delete']),
]);

/** Change the object they are given, which may be `Object` itself. */
const CHANGES_ARGUMENT = new Set<unknown>([
  Object.assign,
  Object.freeze,
  Object.seal,
  Object.preventExtensions,
]);

/** Checked by checkCall; wrapped when read as a value (a native callback). */
const GUARDED_CALLS = new Set<unknown>([
  ...CHANGES_ARGUMENT,
  ...REGEX_FROM_STRING,
  RegExp.prototype.compile,
  String.prototype.repeat,
  String.prototype.padStart,
  String.prototype.padEnd,
  ...TEXT_SEARCH,
  ...LIST_METHODS,
]);

/**
 * Reach prototypes and property descriptors past the key checks
 * (`getOwnPropertyDescriptor(proto, 'constructor')`); never callable.
 */
const REFLECTION: unknown[] = [
  Object.getPrototypeOf,
  Object.setPrototypeOf,
  Object.getOwnPropertyDescriptor,
  Object.getOwnPropertyDescriptors,
  Object.defineProperty,
  Object.defineProperties,
  ...Object.getOwnPropertyNames(Reflect)
    .map((key) => (Reflect as unknown as Record<string, unknown>)[key])
    .filter((value) => typeof value === 'function'),
];

/** Never a value inside an expression: read, returned or passed on. */
const UNSAFE_VALUES = new Set<unknown>([
  ...CODE_CONSTRUCTORS,
  ...INDIRECT_CALLS,
  ...REFLECTION,
]);

/** Nodes one evaluate() may visit, arrow bodies included. */
const MAX_STEPS = 1_000_000;
/** Characters and list items one evaluate() may produce in total. */
const MAX_OUTPUT = 20_000_000;
/** Characters or list items a native call reads for one step. */
const READS_PER_STEP = 256;
/** Texts up to this length (ids, hashes) cost no more to compare than to read. */
const SHORT_TEXT = 64;
/** Longest expression that is parsed; nesting is quadratic for some scans. */
export const MAX_EXPRESSION_LENGTH = 10_000;

/**
 * Items and characters of a list written out, lists inside it included.
 * Each list is counted once, so `a = [a, a]` repeated stays cheap here. A
 * list inside itself has no end.
 */
export const expandedSize = (
  value: unknown,
  known = new Map<unknown, number>(),
): number => {
  if (typeof value === 'string') return value.length;
  if (!Array.isArray(value)) return 0;
  let size = known.get(value);
  if (size !== undefined) return size;
  known.set(value, Infinity);
  size = value.length;
  for (const item of value) {
    if (typeof item === 'string') size += item.length;
    else if (Array.isArray(item)) size += expandedSize(item, known);
  }
  known.set(value, size);
  return size;
};

/** Characters or items a native call can go through in `value`. */
const readSize = (value: unknown): number => {
  if (typeof value === 'string' || Array.isArray(value)) return value.length;
  return ArrayBuffer.isView(value) ? value.byteLength : 0;
};

const isCollection = (
  value: unknown,
): value is Map<unknown, unknown> | Set<unknown> =>
  value instanceof Map || value instanceof Set;

/** Functions written in a template. */
const templateFunctions = new WeakSet<object>();

/** Objects and lists written in a template (`{ … }`, `[ … ]`). */
const templateObjects = new WeakSet<object>();

/** An optional chain that met null: the rest of the chain is skipped. */
const SKIPPED = Symbol('skipped');

/** What evaluate() may still spend; shared by passing the same object. */
export type ExpressionBudget = { steps: number; output: number };
type CallBudget = ExpressionBudget & { shared?: ExpressionBudget };
// Only set during a synchronous evaluate() (or an arrow called after it) and
// restored after it, so concurrent Automizer instances never see each
// other's budget.
let budget: CallBudget | undefined;

const EXHAUSTED =
  'The template has used up its evaluation steps or output ' +
  '(too many or too large loops); raise limits.evaluationSteps or ' +
  'limits.evaluationOutput if you trust it';

/** Charges output that no expression produced, such as repeated text. */
export const chargeOutput = (shared: ExpressionBudget, size: number): void => {
  if ((shared.output -= size) < 0) throw new Error(EXHAUSTED);
};

/**
 * A budget for many evaluate() calls: a template's expressions each have
 * MAX_STEPS and MAX_OUTPUT, but a loop runs them many times (200,000 FOR
 * iterations of a 1M-character string took hours and gigabytes).
 */
export const newExpressionBudget = (limits?: Limits): ExpressionBudget => {
  const max = limitsOf(limits);
  return { steps: max.evaluationSteps, output: max.evaluationOutput };
};

/** A name read by an expression, plus the static property path after it. */
export type ExpressionReference = {
  name: string;
  path: string[];
  /** Where the name (index 0) and each key of `path` (index i + 1) are. */
  ranges: (SourceRange | undefined)[];
  /**
   * The value itself is used: it is the result, passed to a function or put
   * into a list or object. False where it is only tested or compared
   * (`a > 1`, `!a`, the condition of `a ? b : c`).
   */
  whole?: boolean;
  /** The value is called: `euro(…)`, `kunde.format()`. */
  called?: boolean;
  /**
   * The value is an operand of a calculation: `'number'` for `- * / %` and
   * the unary sign (a number), `'add'` for `+` (a number or text).
   */
  operand?: 'number' | 'add';
};

const rangeOf = (token: Token): SourceRange => ({
  start: token.start,
  end: token.end,
});

/** `a`, `a.b`, `a['b']`, `a[0]`, `a?.b` → name + keys; else undefined. */
const staticPath = (node: Node): ExpressionReference | undefined => {
  if (node.type === 'id') {
    return { name: node.name, path: [], ranges: [node.range] };
  }
  if (node.type !== 'member' || node.property.type !== 'lit') return undefined;
  const parent = staticPath(node.object);
  return (
    parent && {
      name: parent.name,
      path: [...parent.path, String(node.property.value)],
      ranges: [...parent.ranges, node.property.range],
    }
  );
};

export type EvaluateOptions = {
  /** Throw on unknown names instead of treating them as undefined. */
  strict?: boolean;
  /** Let `match`, `matchAll` and `search` compile a string to a RegExp. */
  allowStringPatterns?: boolean;
  /**
   * Spent by this call and every other call given the same object, on top
   * of the limits of one call.
   */
  budget?: ExpressionBudget;
};

export class TemplateExpressionError extends Error {
  /** The expression that failed. */
  readonly expression: string;
  /** Where in `expression` it failed, for syntax errors. */
  readonly range?: SourceRange;

  constructor(message: string, expression: string, range?: SourceRange) {
    super(`${message} in template expression "${expression}"`);
    this.name = 'TemplateExpressionError';
    this.expression = expression;
    this.range = range;
  }
}

class ArrowScope implements TemplateScope {
  constructor(
    private readonly vars: Record<string, unknown>,
    private readonly parent: TemplateScope,
  ) {}

  lookup(name: string): { found: boolean; value?: unknown } {
    if (Object.prototype.hasOwnProperty.call(this.vars, name)) {
      return { found: true, value: this.vars[name] };
    }
    return this.parent.lookup(name);
  }
}

export class TemplateExpression {
  readonly source: string;
  private readonly ast: Node;
  private tokens: Token[];
  private pos = 0;

  constructor(source: string) {
    if (source.length > MAX_EXPRESSION_LENGTH) {
      throw new TemplateExpressionError(
        `More than ${MAX_EXPRESSION_LENGTH} characters`,
        `${source.slice(0, 50)}…`,
      );
    }
    this.source = source;
    this.tokens = this.tokenize(source);
    if (!this.tokens.length) this.fail('Empty expression');
    this.ast = this.parseExpression();
    if (this.pos < this.tokens.length) {
      this.fail(`Unexpected "${this.tokens[this.pos].value}"`);
    }
    this.tokens = undefined;
  }

  /** `options` as a boolean is `strict`. */
  evaluate(
    scope: TemplateScope,
    options: EvaluateOptions | boolean = {},
  ): unknown {
    const shared = typeof options === 'object' ? options.budget : undefined;
    if (shared && shared.output < 0) this.exhausted();
    const outer = budget;
    budget = { steps: MAX_STEPS, output: MAX_OUTPUT, shared };
    try {
      return this.evaluateNode(
        this.ast,
        scope,
        typeof options === 'boolean' ? { strict: options } : options,
      );
    } finally {
      budget = outer;
    }
  }

  private exhausted(): never {
    this.fail(EXHAUSTED);
  }

  /**
   * The names the expression reads from its scope, each with the static
   * property path after it (`user.name.toUpperCase()` → `user`,
   * `['name', 'toUpperCase']`). Arrow parameters are not included; a path
   * stops at the first computed key (`a[i].b` → `a`, plus `i`).
   *
   * @param asValue Whether the expression's result is used as a value
   * (output, assignment) rather than tested (`IF`); sets `whole`.
   */
  references(asValue = true): ExpressionReference[] {
    const refs: ExpressionReference[] = [];
    const visit = (
      node: Node,
      bound: string[],
      whole: boolean,
      operand?: 'number' | 'add',
    ): void => {
      const path = staticPath(node);
      if (path) {
        if (!bound.includes(path.name)) {
          refs.push({ ...path, whole, ...(operand && { operand }) });
        }
        return;
      }
      switch (node.type) {
        case 'member':
          // `a[i]`: which entry is read is open, so all of `a` may be
          visit(node.object, bound, true);
          visit(node.property, bound, false);
          return;
        case 'call': {
          const callee = staticPath(node.callee);
          if (callee) {
            if (!bound.includes(callee.name)) {
              refs.push({ ...callee, whole: false, called: true });
            }
          } else {
            visit(node.callee, bound, false);
          }
          node.args.forEach((arg) => visit(arg, bound, true));
          return;
        }
        case 'unary':
          visit(
            node.arg,
            bound,
            false,
            node.op === '-' || node.op === '+' ? 'number' : undefined,
          );
          return;
        case 'binary': {
          // `a || b`, `a ?? b`: the result is one of the operands
          const passes = ['&&', '||', '??'].includes(node.op) && whole;
          const operand = ['-', '*', '/', '%', '**'].includes(node.op)
            ? 'number'
            : node.op === '+'
              ? 'add'
              : undefined;
          visit(node.left, bound, passes, operand);
          visit(node.right, bound, passes, operand);
          return;
        }
        case 'cond':
          visit(node.test, bound, false);
          visit(node.then, bound, whole);
          visit(node.else, bound, whole);
          return;
        case 'array':
          node.items.forEach((item) => visit(item, bound, true));
          return;
        case 'object':
          node.entries.forEach((entry) => {
            visit(entry.key, bound, false);
            visit(entry.value, bound, true);
          });
          return;
        case 'arrow':
          visit(node.body, [...bound, ...node.params], true);
          return;
      }
    };
    visit(this.ast, [], asValue);
    return refs;
  }

  /**
   * Blocked keys the expression uses with a fixed name, wherever they are:
   * `a.constructor`, `'x'.constructor`, `x => x.__proto__`,
   * `{ constructor: 1 }`. Computed keys (`a[k]`) show only when evaluated.
   */
  forbiddenKeys(): { key: string; range?: SourceRange }[] {
    const found: { key: string; range?: SourceRange }[] = [];
    const check = (node: Node): void => {
      if (node.type !== 'lit') return visit(node);
      const key = String(node.value);
      if (isForbiddenKey(key)) found.push({ key, range: node.range });
    };
    const visit = (node: Node): void => {
      switch (node.type) {
        case 'member':
          visit(node.object);
          check(node.property);
          return;
        case 'call':
          visit(node.callee);
          node.args.forEach(visit);
          return;
        case 'unary':
          visit(node.arg);
          return;
        case 'binary':
          visit(node.left);
          visit(node.right);
          return;
        case 'cond':
          visit(node.test);
          visit(node.then);
          visit(node.else);
          return;
        case 'array':
          node.items.forEach(visit);
          return;
        case 'object':
          node.entries.forEach((entry) => {
            check(entry.key);
            visit(entry.value);
          });
          return;
        case 'arrow':
          visit(node.body);
          return;
      }
    };
    visit(this.ast);
    return found;
  }

  /** The expression as a plain path (`order.items`), else undefined. */
  path(): ExpressionReference | undefined {
    return staticPath(this.ast);
  }

  /**
   * The list a `{{FOR … IN …}}` runs over: the path itself, or that of a
   * list with the same entries: the argument of `flow(list)` and
   * `flowContinue(list)`, `list.slice(…)`.
   */
  listPath(): ExpressionReference | undefined {
    let node = this.ast;
    while (node.type === 'call') {
      const { callee, args } = node;
      if (
        callee.type === 'id' &&
        ['flow', 'flowContinue'].includes(callee.name) &&
        args.length
      ) {
        node = args[0];
      } else if (
        callee.type === 'member' &&
        callee.property.type === 'lit' &&
        callee.property.value === 'slice'
      ) {
        node = callee.object;
      } else break;
    }
    return staticPath(node);
  }

  /**
   * Paths an `{{IMAGE …}}` value can come from: the value itself
   * (`logo`), the `data` of an object (`({ data: logo, width: 4 })`) and
   * both branches of `a ? b : c`, `a ?? b` and `a || b`.
   */
  imageSources(): ExpressionReference[] {
    const found: ExpressionReference[] = [];
    const visit = (node: Node) => {
      const ref = staticPath(node);
      if (ref) {
        found.push(ref);
      } else if (node.type === 'object') {
        const data = node.entries.find(
          (e) => e.key.type === 'lit' && e.key.value === 'data',
        );
        if (data) visit(data.value);
      } else if (node.type === 'cond') {
        visit(node.then);
        visit(node.else);
      } else if (
        node.type === 'binary' &&
        (node.op === '??' || node.op === '||')
      ) {
        visit(node.left);
        visit(node.right);
      }
    };
    visit(this.ast);
    return found;
  }

  /**
   * Option names an `{{IMAGE …}}` value sets: the static keys of its
   * object literal (`({ data: logo, width: 4 })` → `data`, `width`), also
   * in both branches of `a ? b : c`, `a ?? b` and `a || b`.
   */
  imageOptionKeys(): string[] {
    const keys: string[] = [];
    const visit = (node: Node) => {
      if (node.type === 'object') {
        node.entries.forEach(({ key }) => {
          if (key.type === 'lit') keys.push(String(key.value));
        });
      } else if (node.type === 'cond') {
        visit(node.then);
        visit(node.else);
      } else if (
        node.type === 'binary' &&
        (node.op === '??' || node.op === '||')
      ) {
        visit(node.left);
        visit(node.right);
      }
    };
    visit(this.ast);
    return keys;
  }

  /**
   * While parsing, the error points at the current token (or the end of
   * the source); the tokenizer passes its own range.
   */
  private fail(message: string, range?: SourceRange): never {
    const end = this.source.length;
    const at =
      range ??
      (this.tokens
        ? (this.tokens[this.pos] ?? { start: end, end })
        : undefined);
    throw new TemplateExpressionError(
      message,
      this.source,
      at && { start: at.start, end: at.end },
    );
  }

  /*
   * Tokenizer
   */

  private tokenize(source: string): Token[] {
    const tokens: Token[] = [];
    let i = 0;
    while (i < source.length) {
      const char = source[i];
      if (/\s/.test(char)) {
        i++;
        continue;
      }
      const start = i;
      if (isQuote(char)) {
        let value = '';
        i++;
        while (i < source.length && !closesQuote(char, source[i])) {
          if (source[i] === '\\' && i + 1 < source.length) {
            const escaped = source[i + 1];
            value += Object.prototype.hasOwnProperty.call(ESCAPES, escaped)
              ? ESCAPES[escaped]
              : escaped;
            i += 2;
          } else {
            value += source[i++];
          }
        }
        if (i >= source.length) {
          this.fail('Unterminated string', { start, end: source.length });
        }
        i++;
        tokens.push({ type: 'str', value, start, end: i });
        continue;
      }
      const num = /^(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][+-]?\d+)?/.exec(
        source.slice(i),
      );
      if (num) {
        i += num[0].length;
        tokens.push({ type: 'num', value: Number(num[0]), start, end: i });
        continue;
      }
      const id = /^[\p{L}_$][\p{L}\p{N}_$]*/u.exec(source.slice(i));
      if (id) {
        i += id[0].length;
        tokens.push({ type: 'id', value: id[0], start, end: i });
        continue;
      }
      const op = OPERATORS.find(
        (o) =>
          source.startsWith(o, i) &&
          // `a?.5:1` is a condition, as in JavaScript
          !(o === '?.' && /\d/.test(source.charAt(i + 2))),
      );
      if (!op) {
        this.fail(`Unexpected character "${char}"`, { start, end: start + 1 });
      }
      i += op.length;
      tokens.push({ type: 'op', value: op, start, end: i });
    }
    return tokens;
  }

  /*
   * Parser (recursive descent)
   */

  private peekOp(...ops: string[]): string | undefined {
    return this.opAt(this.pos, ...ops);
  }

  private opAt(pos: number, ...ops: string[]): string | undefined {
    const token = this.tokens[pos];
    return token?.type === 'op' && ops.includes(token.value)
      ? token.value
      : undefined;
  }

  private expectOp(op: string): void {
    if (!this.peekOp(op)) this.fail(`Expected "${op}"`);
    this.pos++;
  }

  private parseExpression(): Node {
    return this.parseArrow() ?? this.parseTernary();
  }

  /** `x => body` or `(a, b) => body`; undefined when not an arrow. */
  private parseArrow(): Node | undefined {
    const token = this.tokens[this.pos];
    if (token?.type === 'id' && this.opAt(this.pos + 1, '=>')) {
      this.pos += 2;
      return {
        type: 'arrow',
        params: [token.value],
        body: this.parseExpression(),
      };
    }
    if (!this.peekOp('(')) return undefined;

    const params: string[] = [];
    let p = this.pos + 1;
    while (!this.opAt(p, ')')) {
      const param = this.tokens[p];
      if (param?.type !== 'id') return undefined;
      params.push(param.value);
      p++;
      if (this.opAt(p, ',')) p++;
      else if (!this.opAt(p, ')')) return undefined;
    }
    if (!this.opAt(p + 1, '=>')) return undefined;
    this.pos = p + 2;
    return { type: 'arrow', params, body: this.parseExpression() };
  }

  private parseTernary(): Node {
    const test = this.parseBinary(0);
    if (!this.peekOp('?')) return test;
    this.pos++;
    const thenNode = this.parseExpression();
    this.expectOp(':');
    return { type: 'cond', test, then: thenNode, else: this.parseExpression() };
  }

  private static readonly PRECEDENCE = [
    ['??'],
    ['||'],
    ['&&'],
    ['==', '!=', '===', '!=='],
    ['<', '>', '<=', '>='],
    ['+', '-'],
    ['*', '/', '%'],
  ];

  private parseBinary(level: number): Node {
    if (level >= TemplateExpression.PRECEDENCE.length) return this.parseUnary();
    let left = this.parseBinary(level + 1);
    let op: string;
    while ((op = this.peekOp(...TemplateExpression.PRECEDENCE[level]))) {
      this.pos++;
      left = { type: 'binary', op, left, right: this.parseBinary(level + 1) };
    }
    return left;
  }

  private parseUnary(): Node {
    const op = this.peekOp('!', '-', '+');
    if (op) {
      this.pos++;
      return { type: 'unary', op, arg: this.parseUnary() };
    }
    return this.parsePostfix();
  }

  private parsePostfix(): Node {
    let node = this.parsePrimary();
    for (;;) {
      const op = this.peekOp('.', '?.', '[', '(');
      if (op === '.' || op === '?.') {
        this.pos++;
        if (op === '?.' && this.peekOp('[')) {
          this.pos++;
          const property = this.parseExpression();
          this.expectOp(']');
          node = { type: 'member', object: node, property, optional: true };
          continue;
        }
        const token = this.tokens[this.pos++];
        if (token?.type !== 'id') {
          this.fail('Expected property name', token && rangeOf(token));
        }
        node = {
          type: 'member',
          object: node,
          property: { type: 'lit', value: token.value, range: rangeOf(token) },
          optional: op === '?.',
        };
      } else if (op === '[') {
        this.pos++;
        const property = this.parseExpression();
        this.expectOp(']');
        node = { type: 'member', object: node, property };
      } else if (op === '(') {
        this.pos++;
        node = { type: 'call', callee: node, args: this.parseList(')') };
      } else {
        return node;
      }
    }
  }

  /** Comma separated expressions up to (and consuming) `close`. */
  private parseList(close: string): Node[] {
    const items: Node[] = [];
    while (!this.peekOp(close)) {
      items.push(this.parseExpression());
      if (!this.peekOp(close)) this.expectOp(',');
    }
    this.pos++;
    return items;
  }

  private parsePrimary(): Node {
    const token = this.tokens[this.pos++];
    if (!token) this.fail('Unexpected end');
    const range = rangeOf(token);
    if (token.type === 'num' || token.type === 'str') {
      return { type: 'lit', value: token.value, range };
    }
    if (token.type === 'id') {
      return LITERALS.has(token.value)
        ? { type: 'lit', value: LITERALS.get(token.value), range }
        : { type: 'id', name: token.value, range };
    }
    switch (token.value) {
      case '(': {
        const node = this.parseExpression();
        this.expectOp(')');
        return node;
      }
      case '[':
        return { type: 'array', items: this.parseList(']') };
      case '{':
        return this.parseObject();
    }
    this.fail(`Unexpected "${token.value}"`, range);
  }

  private parseObject(): Node {
    const entries: { key: Node; value: Node }[] = [];
    while (!this.peekOp('}')) {
      const token = this.tokens[this.pos++];
      let key: Node;
      if (
        token?.type === 'id' ||
        token?.type === 'str' ||
        token?.type === 'num'
      ) {
        key = {
          type: 'lit',
          value: String(token.value),
          range: rangeOf(token),
        };
      } else if (token?.type === 'op' && token.value === '[') {
        key = this.parseExpression();
        this.expectOp(']');
      } else {
        this.fail('Expected property name', token && rangeOf(token));
      }
      // Shorthand `{ name }`
      const value: Node =
        token.type === 'id' && (this.peekOp(',') || this.peekOp('}'))
          ? { type: 'id', name: token.value, range: rangeOf(token) }
          : (this.expectOp(':'), this.parseExpression());
      entries.push({ key, value });
      if (!this.peekOp('}')) this.expectOp(',');
    }
    this.pos++;
    return { type: 'object', entries };
  }

  /*
   * Evaluation
   */

  private evaluateNode(
    node: Node,
    scope: TemplateScope,
    options: EvaluateOptions,
    /** Evaluated as part of a longer chain, which SKIPPED ends as well. */
    inChain = false,
  ): unknown {
    const skipped = inChain ? SKIPPED : undefined;
    const evaluate = (n: Node) => this.evaluateNode(n, scope, options);
    if (budget?.shared && --budget.shared.steps < 0) this.exhausted();
    if (budget && --budget.steps < 0) {
      this.fail(`More than ${MAX_STEPS} evaluation steps`);
    }
    switch (node.type) {
      case 'lit':
        return node.value;
      case 'id': {
        const result = scope.lookup(node.name);
        if (!result.found && options.strict) {
          this.fail(`"${node.name}" is not defined`);
        }
        return result.value;
      }
      case 'member': {
        const object = this.evaluateNode(node.object, scope, options, true);
        if (
          object === SKIPPED ||
          (node.optional && (object === null || object === undefined))
        ) {
          return skipped;
        }
        return this.getMember(object, evaluate(node.property), options);
      }
      case 'call': {
        let thisArg: unknown;
        let fn: unknown;
        if (node.callee.type === 'member') {
          thisArg = this.evaluateNode(node.callee.object, scope, options, true);
          if (
            thisArg === SKIPPED ||
            (node.callee.optional &&
              (thisArg === null || thisArg === undefined))
          ) {
            return skipped;
          }
          fn = this.getMember(
            thisArg,
            evaluate(node.callee.property),
            options,
            true,
          );
        } else {
          fn = this.evaluateNode(node.callee, scope, options, true);
          if (fn === SKIPPED) return skipped;
        }
        if (typeof fn !== 'function') this.fail('Not a function');
        const args = node.args.map(evaluate);
        this.checkCall(fn, thisArg, args, options);
        return this.checkResult(this.charge(fn.apply(thisArg, args)));
      }
      case 'unary': {
        const arg = evaluate(node.arg) as number;
        if (node.op === '!') return !arg;
        this.checkOperand(arg);
        return node.op === '-' ? -arg : +arg;
      }
      case 'cond':
        return evaluate(node.test) ? evaluate(node.then) : evaluate(node.else);
      case 'binary':
        return this.charge(this.evaluateBinary(node, evaluate));
      case 'array': {
        const result = node.items.map(evaluate);
        templateObjects.add(result);
        return result;
      }
      case 'object': {
        const result: Record<string, unknown> = {};
        templateObjects.add(result);
        node.entries.forEach((entry) => {
          const key = this.checkKey(evaluate(entry.key));
          result[key] = evaluate(entry.value);
        });
        return this.checkThenable(result);
      }
      case 'arrow': {
        const created = budget;
        const arrow = (...args: unknown[]) => {
          const vars: Record<string, unknown> = {};
          node.params.forEach((param, i) => (vars[param] = args[i]));
          const outer = budget;
          // called after its evaluate(): by String(value), a data function…
          budget ??= created;
          try {
            return this.charge(
              this.evaluateNode(
                node.body,
                new ArrowScope(vars, scope),
                options,
              ),
            );
          } finally {
            budget = outer;
          }
        };
        templateFunctions.add(arrow);
        return arrow;
      }
    }
  }

  private evaluateBinary(
    node: Extract<Node, { type: 'binary' }>,
    evaluate: (n: Node) => unknown,
  ): unknown {
    // Typed as number only to satisfy the compiler: the operators keep their
    // JavaScript semantics at runtime ('a' + 'b', 'a' < 'b', …).
    const left = evaluate(node.left) as number;
    if (node.op === '&&') return left && evaluate(node.right);
    if (node.op === '||') return left || evaluate(node.right);
    if (node.op === '??') return left ?? evaluate(node.right);
    const right = evaluate(node.right) as number;
    if (node.op !== '===' && node.op !== '!==') {
      this.checkOperand(left);
      this.checkOperand(right);
    } else if (typeof left === 'string' && typeof right === 'string') {
      this.spend(
        Math.min((left as string).length, (right as string).length) /
          READS_PER_STEP,
      );
    }
    switch (node.op) {
      case '===':
        return left === right;
      case '!==':
        return left !== right;
      case '==':
        return left == right;
      case '!=':
        return left != right;
      case '<':
        return left < right;
      case '>':
        return left > right;
      case '<=':
        return left <= right;
      case '>=':
        return left >= right;
      case '+':
        return left + right;
      case '-':
        return left - right;
      case '*':
        return left * right;
      case '/':
        return left / right;
      case '%':
        return left % right;
    }
  }

  /**
   * Calls a template may not make: compiling code, hiding the callee behind
   * call/apply/bind, building a RegExp from a string (catastrophic
   * backtracking blocks the process; `allowStringPatterns` permits it),
   * building huge strings and searching for free. May replace `args` by the
   * strings and numbers it checked: an object could turn into another value
   * at the call.
   */
  private checkCall(
    fn: unknown,
    thisArg: unknown,
    args: unknown[],
    options: EvaluateOptions,
  ): void {
    if (CODE_CONSTRUCTORS.includes(fn)) {
      this.fail('Calling the Function constructor is not allowed');
    }
    if (INDIRECT_CALLS.includes(fn)) {
      this.fail('call, apply and bind are not allowed');
    }
    if (REFLECTION.includes(fn)) {
      this.fail(
        'Reflection (getPrototypeOf, property descriptors, Reflect) is not allowed',
      );
    }
    if (
      CHANGES_ARGUMENT.has(fn) &&
      (typeof args[0] === 'function' ||
        (typeof args[0] === 'object' && args[0] !== null)) &&
      !templateObjects.has(args[0])
    ) {
      this.fail(
        'Object.assign, freeze, seal and preventExtensions work only on an ' +
          'object written in the template, e.g. Object.assign({}, a, b),',
      );
    }
    // Lists are gone through below, and a native callee reads all it gets,
    // whatever it returns and whoever it calls back.
    const isNative = !templateFunctions.has(fn as object);
    for (const arg of args) {
      if (isNative || typeof arg !== 'string') {
        this.spend(readSize(arg) / READS_PER_STEP);
      }
    }
    if (isNative && !DIRECT_ACCESS.has(fn)) {
      this.spend(
        (isCollection(thisArg) ? thisArg.size : readSize(thisArg)) /
          READS_PER_STEP,
      );
    }
    // a native callee would call these itself (`list.map(F.call, F)`)
    for (const arg of args) this.checkResult(arg);
    if (
      !options.allowStringPatterns &&
      REGEX_FROM_STRING.includes(fn) &&
      !(args[0] instanceof RegExp)
    ) {
      this.fail(
        'match, matchAll and search need a RegExp from the data, or the ' +
          'allowStringPatterns option (for plain text use includes, ' +
          'indexOf or startsWith)',
      );
    }
    // Legacy, but still there: recompiles a RegExp from the data in place
    if (!options.allowStringPatterns && fn === RegExp.prototype.compile) {
      this.fail(
        'compile is not allowed: it rebuilds a RegExp from a string ' +
          '(the allowStringPatterns option permits it)',
      );
    }
    if (LIST_METHODS.has(fn)) {
      // `length: 9e15` on any other object would never end
      if (!Array.isArray(thisArg) && !ArrayBuffer.isView(thisArg)) {
        this.fail('A list method on something that is not a list');
      }
      if (LIST_EXPANSION.has(fn)) this.checkExpansion([thisArg, ...args]);
      else args.forEach((arg) => this.checkExpansion(arg));
      if (LIST_SEARCH.has(fn)) {
        this.chargeComparisons(thisArg as ArrayLike<unknown>, args[0]);
      }
      if (fn === Array.prototype.join && args[0] !== undefined) {
        args[0] = String(args[0]);
        const { length } = thisArg as ArrayLike<unknown>;
        if (length * (args[0] as string).length > MAX_OUTPUT) {
          this.fail(
            `More than ${MAX_OUTPUT} characters or list items produced`,
          );
        }
      }
    } else if (
      TEXT_METHODS.has(fn) ||
      !['object', 'function', 'undefined'].includes(typeof thisArg)
    ) {
      // a method of a string or number turns lists into text, a text method
      // also the object it is called on (`list.every(''.concat, [])`)
      [thisArg, ...args].forEach((value) => this.checkExpansion(value));
    }
    const pads =
      fn === String.prototype.padStart || fn === String.prototype.padEnd;
    const builds = pads || fn === String.prototype.repeat;
    if ((builds || TEXT_SEARCH.has(fn)) && typeof thisArg === 'object') {
      this.fail('A text method on something that is not text');
    }
    if (builds) {
      args[0] = Number(args[0]);
      const length = (args[0] as number) * (pads ? 1 : String(thisArg).length);
      if (length > MAX_STRING_LENGTH) {
        this.fail(`A string longer than ${MAX_STRING_LENGTH} characters`);
      }
    }
    if (TEXT_SEARCH.has(fn) && !(args[0] instanceof RegExp)) {
      if (args[0] !== undefined) args[0] = String(args[0]);
      this.spend(
        (String(thisArg).length * Math.max(1, String(args[0]).length)) /
          READS_PER_STEP,
      );
    }
  }

  /**
   * Texts of the same length are compared up to their first difference: one
   * within the first characters costs no more than a short text.
   */
  private chargeComparisons(list: ArrayLike<unknown>, text: unknown): void {
    if (typeof text !== 'string' || text.length <= SHORT_TEXT) return;
    const start = text.slice(0, SHORT_TEXT);
    let same = 0;
    for (let i = 0; i < list.length; i++) {
      const item = list[i];
      if (
        typeof item === 'string' &&
        item.length === text.length &&
        item.startsWith(start)
      ) {
        same++;
      }
    }
    this.spend((same * (text.length - SHORT_TEXT)) / READS_PER_STEP);
  }

  /** Charges the steps of work a native call does. */
  private spend(steps: number): void {
    if (!budget) return;
    const whole = Math.floor(steps);
    if (budget.shared && (budget.shared.steps -= whole) < 0) this.exhausted();
    if ((budget.steps -= whole) < 0) {
      this.fail(`More than ${MAX_STEPS} evaluation steps`);
    }
  }

  /**
   * Before a list is turned into text or flattened: lists inside lists
   * (`a = [a, a]` 30 times) are written out once per occurrence.
   */
  private checkExpansion(value: unknown): void {
    if (!Array.isArray(value)) return;
    const size = expandedSize(value);
    if (size > MAX_OUTPUT) {
      this.fail(`More than ${MAX_OUTPUT} characters or list items produced`);
    }
    this.spend(size / READS_PER_STEP);
  }

  /** Before an operator that reads text, or turns a list into text. */
  private checkOperand(value: unknown): void {
    if (typeof value === 'string') this.spend(value.length / READS_PER_STEP);
    else this.checkExpansion(value);
  }

  /**
   * An object with a `then` written in the template would be awaited like a
   * promise, and never settle if it calls nothing.
   */
  private checkThenable<T>(value: T): T {
    if (
      typeof value === 'object' &&
      value !== null &&
      templateFunctions.has((value as { then?: object }).then)
    ) {
      this.fail('A function named "then" is not allowed');
    }
    return value;
  }

  /**
   * Counts strings and lists an expression produces against MAX_OUTPUT, so
   * doubling (`a.concat(a)`, `s + s`) or a huge `map` stops before it
   * exhausts memory. Lists count their length plus their strings' lengths.
   */
  private charge<T>(value: T): T {
    if (!budget) return value;
    let size = 0;
    if (typeof value === 'string') {
      size = value.length;
    } else if (Array.isArray(value)) {
      size = value.length;
      for (const item of value) {
        if (typeof item === 'string') size += item.length;
      }
    }
    if (budget.shared && (budget.shared.output -= size) < 0) this.exhausted();
    budget.output -= size;
    if (budget.output < 0) {
      this.fail(`More than ${MAX_OUTPUT} characters or list items produced`);
    }
    return value;
  }

  /**
   * Rejects a forbidden native reached without a member read, e.g. found in
   * a list (`Object.values(…).find(…)`). Raw match/repeat/… count too: read
   * as a member they would have been wrapped.
   */
  private checkResult<T>(value: T): T {
    const unsafe = (item: unknown) =>
      typeof item === 'function' &&
      (UNSAFE_VALUES.has(item) || GUARDED_CALLS.has(item));
    if (unsafe(value) || (Array.isArray(value) && value.some(unsafe))) {
      this.fail('A built-in function that is not allowed as a value');
    }
    return this.checkThenable(value);
  }

  private checkKey(property: unknown): string {
    this.checkExpansion(property);
    const key = String(property);
    if (isForbiddenKey(key)) {
      this.fail(`Access to "${key}" is not allowed`);
    }
    return key;
  }

  private getMember(
    object: unknown,
    property: unknown,
    options: EvaluateOptions,
    directCall = false,
  ): unknown {
    const key = this.checkKey(property);
    if (object === null || object === undefined) return undefined;
    const value = (object as Record<string, unknown>)[key];
    // Rejected when read, not only when called: as a callback
    // (`list.map(fn.call, fn)`) they would never pass checkCall.
    if (INDIRECT_CALLS.includes(value)) {
      this.fail('call, apply and bind are not allowed');
    }
    if (CODE_CONSTRUCTORS.includes(value)) {
      this.fail('Calling the Function constructor is not allowed');
    }
    if (REFLECTION.includes(value)) {
      this.fail(
        'Reflection (getPrototypeOf, property descriptors, Reflect) is not allowed',
      );
    }
    // Passed to a native callback (`list.map(''.match, text)`), these would
    // run without checkCall; the wrapper checks every call.
    // A direct member call already checks and charges the result once.
    if (
      !directCall &&
      typeof value === 'function' &&
      (GUARDED_CALLS.has(value) ||
        TEXT_METHODS.has(value) ||
        ArrayBuffer.isView(object) ||
        isCollection(object))
    ) {
      const fn = value as (...args: unknown[]) => unknown;
      // eslint-disable-next-line @typescript-eslint/no-this-alias
      const self = this;
      return function (this: unknown, ...args: unknown[]) {
        self.checkCall(fn, this, args, options);
        return self.checkResult(self.charge(fn.apply(this, args)));
      };
    }
    return value;
  }
}

/**
 * Splits `a = 1; b = a + 1` at top-level semicolons (outside strings and
 * brackets) and separates assignments from plain expressions.
 */
export const parseStatements = (
  source: string,
): { assign?: string; expr: TemplateExpression }[] => {
  const parts: string[] = [];
  let depth = 0;
  let quote: string | undefined;
  let start = 0;
  for (let i = 0; i < source.length; i++) {
    const char = source[i];
    if (quote) {
      if (char === '\\') i++;
      else if (closesQuote(quote, char)) quote = undefined;
    } else if (isQuote(char)) {
      quote = char;
    } else if ('([{'.includes(char)) {
      depth++;
    } else if (')]}'.includes(char)) {
      depth--;
    } else if (char === ';' && depth === 0) {
      parts.push(source.slice(start, i));
      start = i + 1;
    }
  }
  parts.push(source.slice(start));

  return parts
    .map((part) => part.trim())
    .filter(Boolean)
    .map((part) => {
      const m =
        /^(?:(?:let|const|var)\s+)?([\p{L}_$][\p{L}\p{N}_$]*)\s*=(?![=>])([\s\S]*)$/u.exec(
          part,
        );
      return m
        ? { assign: m[1], expr: new TemplateExpression(m[2].trim()) }
        : { expr: new TemplateExpression(part) };
    });
};
