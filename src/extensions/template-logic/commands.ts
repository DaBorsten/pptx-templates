import { escapeRegExp as escape } from '../regexp-escape';
import { RenderTemplateOptions, TemplateCommandType } from './types';

export type ParsedCommand = {
  type: TemplateCommandType;
  /** The command without keyword. */
  code: string;
  /** FOR: loop variable; ALIAS: alias name. */
  name?: string;
};

const IDENT = '[\\p{L}_$][\\p{L}\\p{N}_$]*';

/** An operator that needs a value before it: no command's code starts so. */
const CONTINUES_EXPRESSION = /^(?:[+\-*/%<>=&|?:.,)\]]|!=)/;

/**
 * `{{each:row}}`: a marker for `modify.setTable`'s `expand` (nested
 * tables), not a template command. It is never a valid expression, so
 * renderTemplate leaves it as text for setTable, and the linter skips it.
 */
export const isTableMarker = (inner: string): boolean =>
  /^each:[^\s{}]+$/.test(inner.trim());

/** Resolved delimiters plus a global regex matching one tag. */
export const tagSyntax = (
  options?: Pick<
    RenderTemplateOptions,
    'openingTag' | 'closingTag' | 'cmdDelimiter'
  >,
) => {
  const delimiter = options?.cmdDelimiter;
  const [open, close] = Array.isArray(delimiter)
    ? delimiter
    : [delimiter, delimiter];
  const opening = options?.openingTag ?? open ?? '{{';
  const closing = options?.closingTag ?? close ?? '}}';
  // an empty opening tag would match everywhere, `(?!)` never
  if (!opening || !closing) {
    throw new Error('The opening and closing tag must not be empty');
  }
  return {
    opening,
    closing,
    // A tag never contains the opening tag, so an unclosed one scans only to
    // the next opening tag, not to the end of the text (quadratic).
    pattern: new RegExp(
      `${escape(opening)}((?:(?!${escape(opening)})[\\s\\S])*?)${escape(closing)}`,
      'g',
    ),
  };
};

/**
 * An alt text is a template only when it holds nothing but tags and one
 * of them is an IMAGE. Any other alt text (`Preis {{ in Euro`,
 * `Foto: {{IMAGE foto}}`, `{{name}}`) stays as it is, as it did before
 * alt texts were rendered. `commandType` gives the command of a tag, or
 * undefined if it does not parse.
 */
export const isAltTextTemplate = (
  descr: string,
  pattern: RegExp,
  commandType: (inner: string, tag: string) => string | undefined,
): boolean => {
  const matches = [...descr.matchAll(pattern)];
  return (
    matches.length > 0 &&
    descr.replace(pattern, '').trim() === '' &&
    matches.some((match) => commandType(match[1], match[0]) === 'IMAGE')
  );
};

const FOR = new RegExp(`^FOR\\s+\\$?(${IDENT})\\s+IN\\s+([\\s\\S]+)$`, 'iu');
const ALIAS = new RegExp(`^ALIAS\\s+(${IDENT})\\s+([\\s\\S]+)$`, 'iu');
const REFERENCE = new RegExp(`^\\s*\\*(${IDENT})\\s*$`, 'u');

/**
 * Classifies the inside of a tag (`IF a > 1`, `= name`, `item.price`, …),
 * following the docx-templates command set. `*alias` references must be
 * resolved by the caller before.
 */
export const parseCommand = (inner: string, tag: string): ParsedCommand => {
  const content = inner.replace(/\u00A0/g, ' ').trim();
  if (!content) throw new Error(`Empty template tag ${tag}`);
  let m: RegExpExecArray;

  if ((m = /^IF\s+([\s\S]+)$/i.exec(content))) {
    return { type: 'IF', code: m[1].trim() };
  }
  if ((m = /^ELSE[-\s]?IF\s+([\s\S]+)$/i.exec(content))) {
    return { type: 'ELSE-IF', code: m[1].trim() };
  }
  if (/^ELSE$/i.test(content)) return { type: 'ELSE', code: '' };
  if (/^END-?IF\b/i.test(content)) return { type: 'END-IF', code: '' };
  if ((m = FOR.exec(content))) {
    return { type: 'FOR', name: m[1], code: m[2].trim() };
  }
  if (/^END-?FOR\b/i.test(content)) return { type: 'END-FOR', code: '' };
  // `{{HIDE-SLIDE cond}}` in the speaker notes; without a condition: always
  if ((m = /^HIDE-SLIDE(?:\s+([\s\S]*))?$/i.exec(content))) {
    return { type: 'HIDE-SLIDE', code: (m[1] ?? '').trim() };
  }
  if ((m = /^(?:EXEC\s+|!)([\s\S]+)$/i.exec(content))) {
    return { type: 'EXEC', code: m[1].trim() };
  }
  if ((m = ALIAS.exec(content))) {
    return { type: 'ALIAS', name: m[1], code: m[2].trim() };
  }
  // `{{link + 1}}`, `{{image ? 'a' : 'b'}}`: data called like a command. What
  // follows continues an expression, so the tag is an insertion.
  if (
    (m = /^(HTML|LINK|IMAGE)\s+([\s\S]+)$/i.exec(content)) &&
    !CONTINUES_EXPRESSION.test(m[2])
  ) {
    return {
      type: m[1].toUpperCase() as 'HTML' | 'LINK' | 'IMAGE',
      code: m[2].trim(),
    };
  }
  if ((m = /^(?:=|INS\s)([\s\S]+)$/i.exec(content))) {
    return { type: 'INS', code: m[1].trim() };
  }
  return { type: 'INS', code: content };
};

/**
 * docx-templates' `fixSmartQuotes`: typographic quotes from AutoCorrect
 * become straight ones, in the whole command.
 */
export const fixSmartQuotes = (command: string): string =>
  command.replace(/[“”„]/g, '"').replace(/[‘’‚]/g, "'");

/** `*name` → the aliased command; anything else unchanged. */
export const resolveAlias = (
  inner: string,
  aliases: Map<string, string>,
  tag: string,
): string => {
  const m = REFERENCE.exec(inner);
  if (!m) return inner;
  const command = aliases.get(m[1]);
  if (command === undefined) {
    throw new Error(`${tag}: unknown alias "${m[1]}"`);
  }
  return command;
};
