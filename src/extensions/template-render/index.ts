import { Buffer } from 'buffer';
import { readFile } from '../../platform';
import JSZip from 'jszip';
import { limitsOf, loadZip } from '../limits';
import {
  assertSafeTemplate,
  findTemplateRisks,
  TemplateFinding,
  UntrustedTemplateOptions,
} from '../untrusted-template';
import type { Limits } from '../limits';
import ArchiveJszip from '../../helper/archive/archive-jszip';
import Archive from '../../helper/archive/archive';
import { budgetOf, shareBudget } from '../template-logic/budget';
import { PptPaths } from '../../helper/ppt-paths';
import { removeUnreachableParts, retargetSlideLinks } from './prune';
import { generatePptx } from './zip-writer';
import {
  cachedTemplate,
  forgetTemplate,
  type CachedTemplate,
} from './template-cache';
import { readText } from './zip-text';
import type {
  RenderTemplateOptions,
  TemplateData,
} from '../template-logic/types';
import { FlowCache, FlowPlan, flowPlanEntries, FlowShown } from '../text-flow';
import {
  evaluateHideConditions,
  hideSlideConditions,
  stripHideSlideTagsInDeck,
  withSlideNumber,
} from '../hide-slide';

export type RenderDeckOptions = RenderTemplateOptions & {
  /**
   * 1-based numbers of the slides to keep, in this order. Default: every
   * slide of the deck, in its order.
   */
  slides?: number[];
  /**
   * The template comes from an untrusted source (an upload): reject it if
   * it holds macros, ActiveX, OLE objects, linked files, external links
   * with a scheme not allowed, or actions that start programs. `true`
   * checks for all of them; `{ allow: ['oleObjects', …] }` keeps the kinds
   * listed. Without it, everything in the template is kept as it is.
   */
  untrustedTemplate?: boolean | UntrustedTemplateOptions;
};

// not instanceof: an ArrayBuffer may come from another realm (an iframe)
const toBuffer = (pptx: Buffer | Uint8Array | ArrayBuffer): Buffer =>
  Buffer.isBuffer(pptx)
    ? pptx
    : ArrayBuffer.isView(pptx)
      ? Buffer.from(pptx.buffer, pptx.byteOffset, pptx.byteLength)
      : Buffer.from(pptx);

type DeckSlide = {
  number: number;
  page?: number;
  flowCache?: FlowCache;
  /** What the slides before it show, for flowContinue(). */
  flowShown?: FlowShown;
};

const loadContent = async (
  pptx: string | Buffer | Uint8Array | ArrayBuffer,
): Promise<Buffer> =>
  typeof pptx === 'string' ? readFile(pptx) : toBuffer(pptx);

type SelectSlides = (available: number[]) => Promise<DeckSlide[]> | DeckSlide[];

/** Renders `slides` of a deck into a new deck (renderDeck's engine). */
async function buildDeck(
  content: Buffer,
  /** `content`, loaded: shared by the root and the source template. */
  loaded: JSZip,
  /** Shares the parse cache and evaluation budget with the output. */
  counting: ArchiveJszip,
  data: TemplateData,
  renderOptions: RenderTemplateOptions,
  select: SelectSlides,
  pack = generatePptx,
): Promise<Buffer> {
  // Loaded here, through the package entry: upstream helpers import
  // src/index.ts, so loading automizer.ts or the template logic first (as
  // the CLI does) breaks on the import cycle
  const {
    default: Automizer,
    CallbackError,
    XmlRelationshipHelper,
    modify,
    TemplateRenderError,
  } = await import('../../index');
  const pres = new Automizer({
    removeExistingSlides: true,
    limits: renderOptions.limits,
    // the template's own slides leave the archive in removeUnreachableParts
    verbosity: 0,
  })
    .loadRoot(content)
    .load(content, 'deck');
  // Loading a zip reads the whole file byte by byte (JSZip); the deck is
  // loaded once, and each archive gets its own list of the same parts
  usePreloaded(pres.rootTemplate.archive, loaded);
  usePreloaded(pres.getTemplate('deck').archive, loaded);
  // the slides counted are the ones the deck gets: parsed once
  const source = pres.getTemplate('deck').archive;
  shareParseCache(counting.parseCache, pres.rootTemplate.archive);
  shareParseCache(counting.parseCache, source);
  shareBudget(counting, pres.rootTemplate.archive, renderOptions);

  // getAllSlideNumbers sorts by part number, even after a slide was moved.
  const { XmlTemplateHelper } =
    await import('../../helper/xml-template-helper');
  const helper = new XmlTemplateHelper(source);
  const targets = await XmlRelationshipHelper.getRelationshipItems(
    source,
    helper.path,
    (element, slides) => {
      if (element.getAttribute('TargetMode') === 'External') return;
      // Strict and Transitional OOXML use different relationship namespaces.
      if (element.getAttribute('Type')?.endsWith('/slide')) {
        slides.push(XmlRelationshipHelper.parseRelationTarget(element));
      }
    },
  );
  const available = (await helper.filterVisibleSlides(targets)).map(
    (s) => s.number,
  );
  const slides = await select(available);
  const missing = slides
    .map((s) => s.number)
    .filter((n) => !available.includes(n));
  if (missing.length) {
    throw new Error(
      `The deck has no slide ${missing.join(', ')} (slides: ${available.join(', ')})`,
    );
  }

  for (const { number, page, flowCache, flowShown } of slides) {
    pres.addSlide('deck', number, (slide) => {
      const render = modify.renderTemplate(data, {
        ...renderOptions,
        ...(flowCache ? { flowCache } : {}),
        ...(flowShown ? { flowShown } : {}),
        ...(page === undefined ? {} : { flowPage: page }),
      });
      slide.modify(async (document, context) => {
        try {
          await render(document, context);
        } catch (error) {
          const message =
            error instanceof Error ? error.message : String(error);
          throw new TemplateRenderError(`slide ${number}: ${message}`);
        }
      });
    });
  }

  try {
    const zip = await pres.getJSZip();
    await retargetSlideLinks(
      zip,
      loaded,
      slides.map((s) => s.number),
    );
    await removeUnreachableParts(zip);
    // HIDE-SLIDE has been applied
    await stripHideSlideTagsInDeck(zip, renderOptions);
    return await pack(zip, loaded);
  } catch (error) {
    // Automizer wraps callback errors; the tag error is what users need
    if (error instanceof CallbackError && error.cause instanceof Error) {
      throw error.cause;
    }
    throw error;
  }
}

/** Lets an archive copy parts the cache has parsed already. */
const shareParseCache = (
  cache: Archive['parseCache'],
  archive: unknown,
): void => {
  if (archive instanceof Archive) archive.parseCache = cache;
};

/**
 * Lets a not yet opened jszip archive use a copy of `zip` instead of
 * loading its file again. The copy shares the parts, which JSZip never
 * changes in place (zip.file() and zip.remove() replace or drop them).
 */
const usePreloaded = (archive: unknown, zip: JSZip): void => {
  if (!(archive instanceof ArchiveJszip) || archive.archive) return;
  const copy = new JSZip();
  Object.keys(zip.files).forEach(
    (name) => (copy.files[name] = zip.files[name]),
  );
  archive.archive = copy;
};

/** Whether a slide of the deck calls flow() (cheap text check). */
const usesFlow = async (
  { zip, archive }: CountDeck,
  number: number,
): Promise<boolean> => {
  const xml = await readText(zip, PptPaths.slide(number));
  if (!xml) return false;
  // The XML parser resolves character references and CDATA in a:t.
  // Read the same text here so the fast path cannot miss an encoded call.
  if (xml.includes('&#') || xml.includes('<![CDATA[')) {
    const doc = archive.parseXml(xml);
    const decoded = Array.from(doc.getElementsByTagName('a:t'))
      .map((t) => t.textContent)
      .join('');
    return /flow\s*\(/.test(decoded);
  }
  // Runs joined: a tag can be split across several a:t
  const text = [...xml.matchAll(/<a:t(?:\s[^<>]*)?>([^<]*)<\/a:t>/g)]
    .map((m) => m[1])
    .join('');
  return /flow\s*\(/.test(text);
};

/**
 * What `renderDeck` with `untrustedTemplate` would reject in a template:
 * macros, ActiveX, OLE objects, linked files, links with a scheme not
 * allowed, program actions, a DTD; the kinds in `allow` left out. An empty
 * list: the template is safe to render with these options. Throws for a
 * template above `limits`.
 *
 * @param pptx Path to a .pptx file or its contents.
 */
export const checkTemplate = async (
  pptx: string | Buffer | Uint8Array | ArrayBuffer,
  options: UntrustedTemplateOptions & {
    allowedLinkSchemes?: string[];
    limits?: Limits;
  } = {},
): Promise<TemplateFinding[]> =>
  findTemplateRisks(
    await loadZip(await loadContent(pptx), options.limits),
    options,
    options.allowedLinkSchemes,
  );

/**
 * How many slides the `flow()` lists of one template slide need with this
 * data: render the slide that many times, with `flowPage: 0`, `1`, ….
 * `renderDeck` does this by itself.
 *
 * @param pptx Path to a .pptx file or its contents.
 * @param slide 1-based number of the slide in the template.
 */
export const countFlowPages = async (
  pptx: string | Buffer | Uint8Array | ArrayBuffer,
  slide: number,
  data: TemplateData,
  options: RenderTemplateOptions = {},
): Promise<number> => {
  const content = await loadContent(pptx);
  return flowPagesOf(
    openCountDeck(content, await loadZip(content, options.limits)),
    slide,
    data,
    options,
  );
};

/**
 * The deck opened once for countFlowPages: layouts, masters and themes are
 * parsed once and shared by the counts of all its slides.
 */
type CountDeck = {
  zip: JSZip;
  archive: ArchiveJszip;
  countStyles?: CachedTemplate['countStyles'];
};

const openCountDeck = (content: Buffer, zip: JSZip): CountDeck => {
  const archive = new ArchiveJszip(content, { mode: 'jszip' });
  // the zip is loaded already
  archive.archive = zip;
  return { zip, archive };
};

/**
 * countFlowPages with the deck loaded already. Renders the slide by itself,
 * the way slide.modify() gets it in renderDeck (same slide XML, layout,
 * master and theme), without building a deck: the slide is rendered into
 * a copy that is thrown away.
 */
const flowPagesOf = async (
  deck: CountDeck,
  slide: number,
  data: TemplateData,
  options: RenderTemplateOptions,
): Promise<number> => {
  if (!(await usesFlow(deck, slide))) return 1;
  // Loaded here, through the package entry (see buildDeck)
  const { modify, TemplateRenderError } = await import('../../index');
  const slidePath = PptPaths.slide(slide);
  const document = deck.archive.parseXml(await readText(deck.zip, slidePath));
  let pages = 1;
  const render = modify.renderTemplate(data, {
    ...options,
    // the overflow is what is being counted, not an error
    flowOverflow: 'warn',
    flowPage: Number.MAX_SAFE_INTEGER,
    onFlowPages: (count) => (pages = Math.max(pages, count)),
  });
  try {
    await render(document, {
      targetArchive: deck.archive,
      targetPath: slidePath,
      // no pictures: they do not change where the text goes
      countOnly: true,
      countStyles: deck.countStyles,
    });
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    throw new TemplateRenderError(`slide ${slide}: ${message}`);
  }
  return pages;
};

/**
 * Renders the tags of every slide of a template with one set of data and
 * returns the new .pptx: `renderTemplate` applied to each slide, the masters
 * and layouts of the template kept as they are.
 *
 * A failing tag rejects with a `TemplateRenderError` whose message starts
 * with the slide number ("slide 2: {{euro(p.preis)}}: Not a function …").
 *
 * A slide whose `flow()` lists do not fit is repeated as often as needed,
 * each copy with the next entries (`flowPage` 1, 2, … in the template).
 *
 * A slide with `{{HIDE-SLIDE condition}}` in its speaker notes is left out
 * when the condition is true; the tag itself is removed from the notes.
 *
 * `flowContinue(list)` in a template is `list` without the entries that
 * `flow()` shows on the slides before it, hidden copies not counted.
 *
 * @param pptx Path to a .pptx file or its contents.
 */
export const renderDeck = async (
  pptx: string | Buffer | Uint8Array | ArrayBuffer,
  data: TemplateData,
  options: RenderDeckOptions = {},
): Promise<Buffer> => {
  const { slides, untrustedTemplate, ...renderOptions } = options;
  const content = await loadContent(pptx);
  const file = typeof pptx === 'string' ? pptx : undefined;
  const cached = await cachedTemplate(content, renderOptions.limits, file);
  const zip = cached?.zip ?? (await loadZip(content, renderOptions.limits));
  if (untrustedTemplate) {
    try {
      await assertSafeTemplate(
        zip,
        untrustedTemplate === true ? {} : untrustedTemplate,
        renderOptions.allowedLinkSchemes,
      );
    } catch (error) {
      forgetTemplate(content, file);
      throw error;
    }
  }
  const deck = openCountDeck(content, zip);
  if (cached) {
    deck.countStyles = cached.countStyles;
    deck.archive.parseCache = cached.parseCache;
  }
  return buildDeck(
    content,
    zip,
    deck.archive,
    data,
    renderOptions,
    async (available) => {
      const result: DeckSlide[] = [];
      // The copies of a slide share the measurement of its lists
      const caches = new Map<number, FlowCache>();
      // flowContinue(): the entries of the flow() lists on the slides so far
      const shown = new FlowShown();
      for (const number of slides ?? available) {
        if (!caches.has(number)) caches.set(number, new FlowCache());
        const flowCache = caches.get(number);
        const flowShown = shown.clone();
        const slideOptions = { ...renderOptions, flowShown };
        const exists = available.includes(number);
        // {{HIDE-SLIDE …}} in the notes, evaluated per copy of the slide
        const hide = exists
          ? await hideSlideConditions(zip, number, renderOptions)
          : [];
        const hidden = async (page: number, pages: number) => {
          try {
            return await evaluateHideConditions(
              hide,
              data,
              slideOptions,
              renderOptions.flowPage ?? page,
              pages,
              budgetOf(deck.archive, renderOptions),
            );
          } catch (error) {
            throw withSlideNumber(error, number);
          }
        };
        // Hidden whatever flowPage is: no need to measure its lists
        const perPage = hide.some((c) => /\bflowPages?\b/.test(c.code));
        if (hide.length && !perPage && (await hidden(0, 1))) continue;

        // a slide whose flow() lists need more room repeats. Measured also
        // with a fixed flowPage: flowContinue() needs what the slide shows
        const plans: { plan: FlowPlan; list: unknown }[] = [];
        const counted = exists
          ? await flowPagesOf(deck, number, data, {
              ...slideOptions,
              flowCache,
              onFlowPlan: (plan, list) => plans.push({ plan, list }),
            })
          : 1;
        const pages = renderOptions.flowPage === undefined ? counted : 1;
        // data with a huge list would make a deck of as many slides
        const { flowPages } = limitsOf(renderOptions.limits);
        if (pages > flowPages) {
          throw new Error(
            `slide ${number}: flow() needs ${pages} slides, more than ` +
              `limits.flowPages (${flowPages}) allows`,
          );
        }
        for (let page = 0; page < pages; page++) {
          if (perPage && (await hidden(page, counted))) continue;
          result.push({
            number,
            page: pages > 1 ? page : undefined,
            flowCache,
            flowShown,
          });
          const onSlide = renderOptions.flowPage ?? page;
          plans.forEach(({ plan, list }) =>
            shown.add(flowPlanEntries(plan, onSlide), list),
          );
        }
      }
      return result;
    },
    cached?.pack,
  );
};
