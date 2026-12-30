import { createAsyncContext, isBrowser } from '../../platform';

/** Schemes an external hyperlink may use without opting in. */
export const DEFAULT_LINK_SCHEMES = ['http', 'https', 'mailto', 'tel'];

// Static helpers write links without an Automizer instance, so the opt-in
// travels with the async call tree, like the logger (helper/logger.ts).
const extraSchemes = createAsyncContext<string[]>();

/**
 * Runs `fn` with `schemes` allowed on top of the defaults and of any
 * enclosing call. `undefined` keeps what the enclosing call allows.
 */
export const runWithLinkSchemes = <T>(
  schemes: string[] | undefined,
  fn: () => T,
): T =>
  schemes?.length
    ? extraSchemes.run(
        // without repeats: the browser compares the values of runs
        [...new Set([...(extraSchemes.getStore() ?? []), ...schemes])],
        fn,
      )
    : fn();

/**
 * runWithLinkSchemes for what starts a run of its own (an Automizer, the
 * check of a template). Always a run, also without schemes: the browser
 * cannot tell the enclosing run from others at the same time, and would
 * allow what the only one with schemes allows. There, `fn` gets `schemes`
 * only; in Node also those of the enclosing call.
 */
export const startWithLinkSchemes = <T>(
  schemes: string[] | undefined,
  fn: () => T,
): T =>
  isBrowser
    ? extraSchemes.run([...new Set(schemes)], fn)
    : runWithLinkSchemes(schemes, fn);

/**
 * Throws unless `target` uses an allowed scheme. A target without a scheme
 * (relative path, `C:\…`, `\\host\share`) opens a file, so it needs `file`.
 */
export const assertLinkScheme = (
  target: string | number,
  extra: string[] = [],
): void => {
  // Office and browsers skip whitespace and control characters: "java\tscript:"
  // eslint-disable-next-line no-control-regex
  const url = String(target).replace(/[\x00-\x20]/g, '');
  const match = /^([a-z][a-z0-9+.-]*):/i.exec(url);
  // a one-letter "scheme" is a drive letter
  const scheme = match && match[1].length > 1 ? match[1].toLowerCase() : 'file';
  const allowed = [
    ...DEFAULT_LINK_SCHEMES,
    ...(extraSchemes.getStore() ?? []),
    ...extra,
  ].map((s) => s.toLowerCase().replace(/:$/, ''));
  if (!allowed.includes(scheme)) {
    throw new Error(
      `Hyperlink "${String(target).slice(0, 100)}": scheme "${scheme}" is not allowed. ` +
        `Allowed: ${allowed.join(', ')}. Add it to allowedLinkSchemes if you trust it.`,
    );
  }
};
