import { PptPaths } from '../../helper/ppt-paths';
import { XmlHelper } from '../../helper/xml-helper';
import { log } from '../../helper/logger';
import { elementsByTagName as elements } from '../../helper/xml-find';
import type IArchive from '../../interfaces/iarchive';
import type { RootPresTemplate } from '../../interfaces/root-pres-template';
import type { XmlDocument, XmlElement } from '../../types/xml-types';

/** A link to another slide that was copied from a template. */
export type SlideLink = {
  /** The part with the link in the output. */
  part: string;
  id: string;
  target: string;
  sourceArchive: IArchive;
};

/** What a slide of the output was copied from. */
type AddedSlide = {
  sourceTemplate: { file: unknown };
  sourceArchive: IArchive;
  sourceNumber: number;
  targetNumber: number;
};

const P14 = 'http://schemas.microsoft.com/office/powerpoint/2010/main';
const HYPERLINKS = ['a:hlinkClick', 'a:hlinkHover', 'a:hlinkMouseOver'];

const slideNumber = (target: string | null): number => {
  if (!target) return NaN;
  try {
    return Number(
      /(?:^|\/)slide(\d+)\.xml$/i.exec(decodeURIComponent(target))?.[1],
    );
  } catch {
    return NaN;
  }
};

/** Sections are an extension; their prefix can be any. */
const sectionEntries = (xml: XmlDocument): XmlElement[] =>
  elements(xml, 'p:extLst')
    .flatMap((list) => elements(list, '*'))
    .filter((el) => el.localName === 'sldId' && el.namespaceURI === P14);

/** Slide numbers by the relationship id `p:sldId` uses. */
const slideNumbersById = async (
  archive: IArchive,
): Promise<Map<string, number>> =>
  new Map(
    elements(
      await XmlHelper.getXmlFromArchive(archive, PptPaths.presentationRels),
      'Relationship',
    )
      .filter((rel) => rel.getAttribute('Type').endsWith('/slide'))
      .map((rel) => [
        rel.getAttribute('Id'),
        slideNumber(rel.getAttribute('Target')),
      ]),
  );

/** Has the slide links of a part copied from a template retargeted later. */
export const recordSlideLinks = async (
  sourceArchive: IArchive,
  archive: IArchive,
  part: string,
): Promise<void> => {
  const relsFile = PptPaths.relsOf(part);
  if (!archive.fileExists(relsFile)) return;
  const rels = await XmlHelper.getXmlFromArchive(archive, relsFile);
  for (const rel of elements(rels, 'Relationship')) {
    if (!rel.getAttribute('Type').endsWith('/slide')) continue;
    archive.contentTracker?.slideLinks.push({
      part,
      id: rel.getAttribute('Id'),
      target: rel.getAttribute('Target'),
      sourceArchive,
    });
  }
};

/**
 * Points the slide links copied from templates at the first copy of the
 * slide they were made for: slides are numbered anew in the output. Runs
 * once all slides are written, a link can go to a later slide.
 *
 * If that slide was not added, the link keeps its number, like
 * `addHyperlink(2)`; without a slide of that number it is removed.
 */
export const retargetCopiedSlideLinks = async (
  root: RootPresTemplate,
  links: SlideLink[],
): Promise<void> => {
  if (!links.length) return;
  const archive = root.archive;
  const added = root.slides as unknown as AddedSlide[];
  const inOutput = new Set((await slideNumbersById(archive)).values());
  const firstCopy = new Map<IArchive, Map<number, number>>();
  for (const slide of added) {
    let copies = firstCopy.get(slide.sourceArchive);
    if (!copies) {
      copies = new Map();
      firstCopy.set(slide.sourceArchive, copies);
    }
    if (!copies.has(slide.sourceNumber)) {
      copies.set(slide.sourceNumber, slide.targetNumber);
    }
  }
  const byPart = new Map<string, Map<string, SlideLink>>();
  for (const link of links) {
    let byId = byPart.get(link.part);
    if (!byId) {
      byId = new Map();
      byPart.set(link.part, byId);
    }
    byId.set(link.id, link);
  }

  for (const [part, linksOfPart] of byPart) {
    const relsFile = PptPaths.relsOf(part);
    // SmartArt that was removed again
    if (!archive.fileExists(relsFile)) continue;
    const rels = await XmlHelper.getXmlFromArchive(archive, relsFile);
    const missing = new Set<string>();
    for (const rel of elements(rels, 'Relationship')) {
      const id = rel.getAttribute('Id');
      const target = rel.getAttribute('Target');
      // a target set by a callback stays as it is
      const link = linksOfPart.get(id);
      if (!link || link.target !== target) continue;
      const number = slideNumber(target);
      const copy = firstCopy.get(link.sourceArchive)?.get(number);
      if (copy || inOutput.has(number)) {
        const dir = part.slice(0, part.lastIndexOf('/') + 1);
        rel.setAttribute(
          'Target',
          PptPaths.relativeTarget(dir, PptPaths.slide(copy ?? number)),
        );
      } else {
        missing.add(id);
        XmlHelper.remove(rel);
      }
    }
    XmlHelper.writeXmlToArchive(archive, relsFile, rels);
    await archive.flushXml(relsFile);

    if (missing.size) {
      log.warn(`${part}: removed a link to a slide that is not in the output`);
      const xml = await XmlHelper.getXmlFromArchive(archive, part);
      HYPERLINKS.flatMap((tag) => elements(xml, tag))
        .filter((link) => missing.has(link.getAttribute('r:id')))
        .forEach((link) => XmlHelper.remove(link));
      XmlHelper.writeXmlToArchive(archive, part, xml);
      await archive.flushXml(part);
    }
  }
};

/**
 * Hands the places of the root's slides in custom shows and sections over to
 * their copies, before `removeExistingSlides` drops them. Slides have copies
 * if the root was loaded as a template, too (`renderDeck`). The entries of
 * the others are removed by `renumberSections` and
 * `removeStaleSlideReferences`.
 *
 * @param count The first `count` slides of the list are the root's own.
 */
export const moveToCopies = async (
  root: RootPresTemplate,
  xml: XmlDocument,
  count: number,
): Promise<void> => {
  const inShows = elements(xml, 'p:custShow').flatMap((show) =>
    elements(show, 'p:sld'),
  );
  const inSections = sectionEntries(xml);
  if (!inShows.length && !inSections.length) return;

  const listed = elements(xml, 'p:sldId');
  const numbers = await slideNumbersById(root.archive);
  const added = root.slides as unknown as AddedSlide[];
  // new entries have no id until they are numbered
  let nextId = Math.max(
    256,
    ...listed.map((slide) => Number(slide.getAttribute('id')) + 1),
  );
  const copies = listed.slice(count);
  copies
    .filter((slide) => !slide.getAttribute('id'))
    .forEach((slide) => slide.setAttribute('id', String(nextId++)));

  const move = (entry: XmlElement, own: XmlElement, attribute: string) => {
    const number = numbers.get(own.getAttribute('r:id'));
    let hasCopy = false;
    copies.forEach((copy, i) => {
      if (
        added[i]?.sourceTemplate.file !== root.file ||
        added[i].sourceNumber !== number
      ) {
        return;
      }
      const moved = entry.cloneNode(true) as XmlElement;
      moved.setAttribute(attribute, copy.getAttribute(attribute));
      entry.parentNode.insertBefore(moved, entry);
      hasCopy = true;
    });
    if (hasCopy) XmlHelper.remove(entry);
  };
  const own = (attribute: string) =>
    new Map(
      listed
        .slice(0, count)
        .map((slide) => [slide.getAttribute(attribute), slide]),
    );
  const byRelId = own('r:id');
  const byId = own('id');
  for (const entry of inShows) {
    const slide = byRelId.get(entry.getAttribute('r:id'));
    if (slide) move(entry, slide, 'r:id');
  }
  for (const entry of inSections) {
    const slide = byId.get(entry.getAttribute('id'));
    if (slide) move(entry, slide, 'id');
  }
};

/** Gives section entries the new slide ids, drops those without a slide. */
export const renumberSections = (
  xml: XmlDocument,
  newIds: Map<string, string>,
): void => {
  for (const entry of sectionEntries(xml)) {
    const id = newIds.get(entry.getAttribute('id'));
    if (id) entry.setAttribute('id', id);
    else XmlHelper.remove(entry);
  }
};

/**
 * Removes slides that are not in the slide list from custom shows and the
 * outline view: PowerPoint refuses a deck that names a missing slide there.
 */
export const removeStaleSlideReferences = async (
  xml: XmlDocument,
  _i: number,
  archive: IArchive,
): Promise<void> => {
  const listed = new Set(
    elements(xml, 'p:sldId').map((slide) => slide.getAttribute('r:id')),
  );
  await removeStaleShows(xml, listed, archive);
  await removeStaleOutline(listed, archive);
};

const removeStaleShows = async (
  xml: XmlDocument,
  listed: Set<string>,
  archive: IArchive,
): Promise<void> => {
  const shows = elements(xml, 'p:custShow');
  const removed = new Set<string>();
  for (const show of shows) {
    const slides = elements(show, 'p:sld');
    const stale = slides.filter((s) => !listed.has(s.getAttribute('r:id')));
    stale.forEach((slide) => XmlHelper.remove(slide));
    if (stale.length && stale.length === slides.length) {
      removed.add(show.getAttribute('id'));
      XmlHelper.remove(show);
    }
  }
  if (!removed.size) return;
  if (removed.size === shows.length) {
    elements(xml, 'p:custShowLst').forEach((list) => XmlHelper.remove(list));
  }

  // "Set Up Slide Show" can have one of them selected
  if (!archive.fileExists(PptPaths.presProps)) return;
  await XmlHelper.removeIf({
    archive,
    file: PptPaths.presProps,
    tag: 'p:custShow',
    clause: (_xml, show) => removed.has(show.getAttribute('id')),
  });
};

/** `p:outlineViewPr` lists the slides that are expanded or collapsed. */
const removeStaleOutline = async (
  listed: Set<string>,
  archive: IArchive,
): Promise<void> => {
  const relsFile = PptPaths.relsOf(PptPaths.viewProps);
  if (!archive.fileExists(relsFile)) return;
  const numbers = await slideNumbersById(archive);
  const inDeck = new Set([...listed].map((id) => numbers.get(id)));
  const stale = new Set<string>();
  await XmlHelper.removeIf({
    archive,
    file: relsFile,
    tag: 'Relationship',
    clause: (_xml, rel) => {
      const isStale =
        rel.getAttribute('Type').endsWith('/slide') &&
        !inDeck.has(slideNumber(rel.getAttribute('Target')));
      if (isStale) stale.add(rel.getAttribute('Id'));
      return isStale;
    },
  });
  if (!stale.size) return;
  const view = await XmlHelper.getXmlFromArchive(archive, PptPaths.viewProps);
  for (const list of elements(view, 'p:sldLst')) {
    const slides = elements(list, 'p:sld');
    const gone = slides.filter((s) => stale.has(s.getAttribute('r:id')));
    gone.forEach((slide) => XmlHelper.remove(slide));
    if (gone.length === slides.length) XmlHelper.remove(list);
  }
  XmlHelper.writeXmlToArchive(archive, PptPaths.viewProps, view);
};
