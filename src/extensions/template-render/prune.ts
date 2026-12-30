import { posix } from 'path';
import JSZip from 'jszip';
import { readText } from './zip-text';
import { PptPaths } from '../../helper/ppt-paths';

/**
 * The relationships of a rels part loaded from the template, resolved from
 * `part`: a kept template's layouts and masters bring the same ones to
 * every render. A loaded part never changes, writing it makes a new object.
 */
const loadedRelations = new WeakMap<
  object,
  Map<string, { relation: Relationship; target: string | undefined }[]>
>();

/**
 * Loaded rels parts without a link to a slide: most of a template's, and
 * every render asks again. A changed part is a new object.
 */
const withoutSlideLinks = new WeakSet<JSZip.JSZipObject>();

const isLoadedPart = (file: JSZip.JSZipObject | undefined): boolean =>
  (file as unknown as { _data?: { compressedContent?: unknown } })?._data
    ?.compressedContent instanceof Uint8Array;

/**
 * The cleanup of renderDeck: removes every part of the package that no
 * relationship reaches any more, starting from `_rels/.rels`. These are the
 * template's own slides (removeExistingSlides only drops them from the slide
 * list) with their notes, charts, embeddings and pictures.
 *
 * It replaces Automizer's `cleanup` option there, which parses every slide
 * once more to find the pictures it uses; this reads the `.rels` parts as
 * text only. Like `cleanup`, a picture counts as used only where its
 * relationship id appears in the part (a replaced picture leaves its
 * relationship behind).
 */
export const removeUnreachableParts = async (zip: JSZip): Promise<void> => {
  const relsOf = memo(relsPathOf);
  const resolveTarget = memo(targetOf);
  const relationsOf = async (part: string, relsPath: string) => {
    const file = zip.files[relsPath];
    const loaded = isLoadedPart(file);
    const known = loaded ? loadedRelations.get(file)?.get(part) : undefined;
    if (known) return known;
    const result = parseRelationships(
      (await readText(zip, relsPath)) ?? '',
    ).map((relation) => ({
      relation,
      target: relation.external
        ? undefined
        : resolveTarget(part, relation.target),
    }));
    if (loaded) {
      const byPart = loadedRelations.get(file) ?? new Map();
      byPart.set(part, result);
      loadedRelations.set(file, byPart);
    }
    return result;
  };
  const files = new PartNames(
    Object.keys(zip.files).filter((name) => !zip.files[name].dir),
  );
  const reachable = new Set<string>(['[Content_Types].xml']);
  const queue: string[] = [''];

  while (queue.length) {
    const part = queue.shift();
    const relsPath = files.find(relsOf(part));
    if (!relsPath) continue;
    reachable.add(relsPath);
    const relations = await relationsOf(part, relsPath);
    // the picture ids the part uses, read only if it relates to pictures
    let used: Set<string> | undefined;
    for (const { relation, target: resolved } of relations) {
      if (relation.external) continue;
      const target = files.find(resolved);
      if (!target || reachable.has(target)) continue;
      if (relation.image && part) {
        used ??= usedIds(
          (await readText(zip, part)) ?? '',
          relations.map((r) => r.relation),
        );
        if (!used.has(relation.id)) continue;
      }
      reachable.add(target);
      queue.push(target);
    }
  }

  files.names
    .filter((file) => !reachable.has(file))
    .forEach((file) => zip.remove(file));
  await removeContentTypeOverrides(zip, new PartNames([...reachable]));
};

/** The part names of a package. OPC compares them without regard to case. */
class PartNames {
  private readonly exact: Set<string>;
  private readonly lower: Map<string, string>;

  constructor(readonly names: string[]) {
    this.exact = new Set(names);
    this.lower = new Map(names.map((name) => [name.toLowerCase(), name]));
  }

  /** The name as the zip has it. */
  find(name: string | undefined): string | undefined {
    if (name === undefined || this.exact.has(name)) return name;
    return this.lower.get(name.toLowerCase());
  }
}

/** The ids of picture `relations` that `content` has between quotes. */
const usedIds = (content: string, relations: Relationship[]): Set<string> => {
  const ids = new Set(relations.filter((r) => r.image).map((r) => r.id));
  const used = new Set<string>();
  // a quote may end one value and start the next: apostrophes in text
  for (const [match] of content.matchAll(/["'][^"']*(?=["'])/g)) {
    const id = match.slice(1);
    if (ids.has(id)) used.add(id);
  }
  return used;
};

/**
 * Points the slide links of the deck at slides of the output.
 * They are written as `../slides/slide3.xml`, the part of the template,
 * which renderDeck does not keep: the link reached the template's slide 3
 * unrendered, with its notes and media, also when `slides` left it out.
 *
 * - A link the render added (`{{LINK 3}}`, `<a href="3">`) goes to the 3rd
 *   slide of the output, as documented; without one the render fails.
 * - A link of the template (a jump button) goes to the first copy of the
 *   template slide it pointed at; without one it is removed. The same goes
 *   for links of every other part: layouts, masters, notes, SmartArt, the
 *   slides listed in the outline view (`viewProps.xml`).
 *
 * @param template The template as loaded.
 * @param sources The template slide of each output slide, in order.
 */
export const retargetSlideLinks = async (
  zip: JSZip,
  template: JSZip,
  sources: number[],
): Promise<void> => {
  const relsOf = memo(relsPathOf);
  const resolveTarget = memo(targetOf);
  const presentation = 'ppt/presentation.xml';
  const presRels = parseRelationships(
    (await readText(zip, relsOf(presentation))) ?? '',
  );
  const xml = (await readText(zip, presentation)) ?? '';
  const slides = [...xml.matchAll(/<p:sldId\b[^<>]*>/g)].map(([tag]) => {
    const id = attribute(tag, 'r:id');
    const relation = presRels.find((r) => r.id === id);
    return relation && resolveTarget(presentation, relation.target);
  });
  const slideNumber = (target: string | undefined) =>
    Number(/slide(\d+)\.xml$/i.exec(target ?? '')?.[1]);
  const isSlideLink = (tag: string) =>
    /\/relationships\/slide$/.test(attribute(tag, 'Type') ?? '') &&
    attribute(tag, 'TargetMode') !== 'External';

  const firstCopy = new Map<number, string>();
  sources.forEach((source, index) => {
    if (!firstCopy.has(source)) firstCopy.set(source, slides[index]);
  });
  for (const [index, slide] of slides.entries()) {
    if (!slide) continue;
    const relsPath = relsOf(slide);
    const rels = await readText(zip, relsPath);
    if (rels === undefined) continue;
    // the template slide's own slide links: id → template slide number
    const source = PptPaths.slide(sources[index]);
    const own = new Map(
      parseRelationshipTags((await readText(template, relsOf(source))) ?? '')
        .filter(isSlideLink)
        .map((tag) => [
          attribute(tag, 'Id'),
          slideNumber(resolveTarget(source, attribute(tag, 'Target') ?? '')),
        ]),
    );
    const removed: string[] = [];
    const result = rels.replace(RELATIONSHIP, (tag) => {
      if (!isSlideLink(tag)) return tag;
      const target = resolveTarget(slide, attribute(tag, 'Target') ?? '');
      const id = attribute(tag, 'Id');
      let to: string | undefined;
      if (own.has(id)) {
        to = firstCopy.get(own.get(id));
        if (!to) {
          removed.push(id);
          return '';
        }
      } else {
        // New links always name a position, even if a part has the same number.
        const number = slideNumber(target);
        to = slides[number - 1];
        if (!to) {
          throw new Error(
            `slide ${index + 1}: a link to slide ${number || target}, but ` +
              `the deck has ${slides.length} slide${slides.length === 1 ? '' : 's'}`,
          );
        }
      }
      return withTarget(tag, `../slides/${posix.basename(to)}`);
    });
    if (result === rels) continue;
    zip.file(relsPath, result);
    await removeLinks(zip, slide, removed);
  }

  const kept = new Set(slides);
  for (const relsPath of Object.keys(zip.files)) {
    const [, folder, file] =
      /^(.*\/)_rels\/([^/]+)\.rels$/i.exec(relsPath) ?? [];
    const part = folder + file;
    // the slides: done above, or template slides nothing reaches any more
    if (!file || part === presentation || /^ppt\/slides\//i.test(part))
      continue;
    const relsFile = zip.files[relsPath];
    if (withoutSlideLinks.has(relsFile)) continue;
    const rels = (await readText(zip, relsPath)) ?? '';
    // the type ends so, unless a character reference encodes a part of it
    if (!/\/slide["']|&#/.test(rels)) {
      if (isLoadedPart(relsFile)) withoutSlideLinks.add(relsFile);
      continue;
    }
    const removed: string[] = [];
    const result = rels.replace(RELATIONSHIP, (tag) => {
      if (!isSlideLink(tag)) return tag;
      const target = resolveTarget(part, attribute(tag, 'Target') ?? '');
      if (kept.has(target)) return tag; // the notes of an output slide
      const to = firstCopy.get(slideNumber(target));
      if (to) return withTarget(tag, `/${to}`);
      removed.push(attribute(tag, 'Id'));
      return '';
    });
    if (result === rels) continue;
    zip.file(relsPath, result);
    await removeLinks(zip, part, removed);
  }
};

const withTarget = (relationship: string, target: string): string =>
  relationship.replace(
    /(\sTarget\s*=\s*)("[^"]*"|'[^']*')/,
    (_, name) => `${name}"${target}"`,
  );

const removeLinks = async (
  zip: JSZip,
  part: string,
  ids: string[],
): Promise<void> => {
  const xml = ids.length ? await readText(zip, part) : undefined;
  if (xml !== undefined) zip.file(part, withoutLinks(xml, ids));
};

/**
 * `xml` without the links (hlinkClick, hlinkHover, hlinkMouseOver) and the
 * outline view's slides (p:sld) that use `ids`.
 */
const withoutLinks = (xml: string, ids: string[]): string => {
  const removed = new Set(ids);
  return xml.replace(
    // up to the next link at most, links do not nest: one that never ends (in
    // a comment) must not be searched to the end of the text again and again
    /(<(a:hlink(?:Click|Hover|MouseOver)|p:sld)\b[^<>]*?)(?:\/>|>(?:(?!<(?:a:hlink(?:Click|Hover|MouseOver)|p:sld)\b)[\s\S])*?<\/\2>)/g,
    (link, tag) => (removed.has(attribute(tag, 'r:id')) ? '' : link),
  );
};

// any XML name, not only \w: `a-b:Relationship`
const PREFIX = `(?:[^\\s<>/:!?"'=]+:)?`;

// without `<`: a tag that never ends must not be searched to the end of the
// text again and again
const RELATIONSHIP = new RegExp(`<${PREFIX}Relationship\\b[^<>]*>`, 'g');
const OVERRIDE = new RegExp(`<${PREFIX}Override\\b[^<>]*>`, 'g');

const parseRelationshipTags = (xml: string): string[] =>
  [...xml.matchAll(RELATIONSHIP)].map(([tag]) => tag);

type Relationship = {
  id: string;
  target: string;
  external: boolean;
  image: boolean;
};

const attributePattern = (name: string) =>
  new RegExp(`\\s${name}\\s*=\\s*("([^"]*)"|'([^']*)')`);

const ATTRIBUTES = {
  Id: attributePattern('Id'),
  Target: attributePattern('Target'),
  TargetMode: attributePattern('TargetMode'),
  Type: attributePattern('Type'),
  PartName: attributePattern('PartName'),
  'r:id': attributePattern('r:id'),
};

const attribute = (
  tag: string,
  name: keyof typeof ATTRIBUTES,
): string | undefined => {
  const match = ATTRIBUTES[name].exec(tag);
  return match ? decodeEntities(match[2] ?? match[3]) : undefined;
};

const decodeEntities = (value: string): string =>
  value.replace(/&(amp|lt|gt|quot|apos|#x[0-9a-f]+|#\d+);/gi, (m, e) => {
    switch (e.toLowerCase()) {
      case 'amp':
        return '&';
      case 'lt':
        return '<';
      case 'gt':
        return '>';
      case 'quot':
        return '"';
      case 'apos':
        return "'";
      default:
        return String.fromCodePoint(
          e[1].toLowerCase() === 'x'
            ? parseInt(e.slice(2), 16)
            : parseInt(e.slice(1), 10),
        );
    }
  });

const parseRelationships = (xml: string): Relationship[] =>
  parseRelationshipTags(xml).map((tag) => ({
    id: attribute(tag, 'Id') ?? '',
    target: attribute(tag, 'Target') ?? '',
    external: attribute(tag, 'TargetMode') === 'External',
    image: /\/image$/.test(attribute(tag, 'Type') ?? ''),
  }));

/**
 * `fn` with its results kept: a deck resolves the same few targets from
 * the same parts hundreds of times, and `path-browserify` takes its time.
 */
const memo = <R>(
  fn: (part: string, target?: string) => R,
): ((part: string, target?: string) => R) => {
  // by part, then by target: no separator a name could contain
  const known = new Map<string, Map<string | undefined, R>>();
  return (part, target) => {
    let byTarget = known.get(part);
    if (!byTarget) known.set(part, (byTarget = new Map()));
    if (byTarget.has(target)) return byTarget.get(target) as R;
    const result = fn(part, target);
    byTarget.set(target, result);
    return result;
  };
};

/** `ppt/slides/slide1.xml` → `ppt/slides/_rels/slide1.xml.rels`. */
const relsPathOf = (part: string): string =>
  part
    ? posix.join(posix.dirname(part), '_rels', `${posix.basename(part)}.rels`)
    : '_rels/.rels';

/** The part a relationship of `source` points at, as a zip path. */
const targetOf = (source: string, target: string): string | undefined => {
  if (!target) return undefined;
  let path = target.split('#')[0];
  try {
    path = decodeURIComponent(path);
  } catch {
    // not percent-encoded
  }
  const resolved = path.startsWith('/')
    ? posix.normalize(path.slice(1))
    : posix.normalize(posix.join(posix.dirname(source) || '.', path));
  return resolved.startsWith('../') ? undefined : resolved;
};

/** Drops the content types of parts that are not in the package. */
const removeContentTypeOverrides = async (
  zip: JSZip,
  files: PartNames,
): Promise<void> => {
  const xml = await readText(zip, '[Content_Types].xml');
  if (xml === undefined) return;
  let changed = false;
  const result = xml.replace(OVERRIDE, (tag) => {
    const name = attribute(tag, 'PartName');
    if (!name) return tag;
    let part = name.replace(/^\//, '');
    try {
      part = decodeURIComponent(part);
    } catch {
      // not percent-encoded
    }
    if (files.find(part)) return tag;
    changed = true;
    return '';
  });
  if (changed) zip.file('[Content_Types].xml', result);
};
