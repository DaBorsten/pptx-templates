import { PptPaths } from '../../helper/ppt-paths';
import { elementsByTagName } from '../../helper/xml-find';
import { XmlHelper } from '../../helper/xml-helper';
import { XmlRelationshipHelper } from '../../helper/xml-relationship-helper';
import type IArchive from '../../interfaces/iarchive';
import type { XmlElement } from '../../types/xml-types';

/** Elements with a part of their own, and the attributes naming it. */
const REFERENCES: [string, string[]][] = [
  ['c:chart', ['r:id']],
  ['cx:chart', ['r:id']],
  ['p:oleObj', ['r:id']],
  ['dgm:relIds', ['r:dm', 'r:lo', 'r:qs', 'r:cs']],
];

/**
 * Folders of parts made for one element. A walk over relationships must not
 * leave them: SmartArt can link to a slide, and that leads to its master.
 */
const OWN_PART =
  /^ppt\/(charts|diagrams|embeddings|drawings)\/|^ppt\/theme\/themeOverride/i;

const resolve = (part: string, target: string): string =>
  PptPaths.resolveTarget(part.slice(0, part.lastIndexOf('/') + 1), target);

/** The internal relationships of a part. */
const relationsOf = async (
  archive: IArchive,
  part: string,
): Promise<XmlElement[]> => {
  const rels = PptPaths.relsOf(part);
  if (!archive.fileExists(rels)) return [];
  const xml = await XmlHelper.getXmlFromArchive(archive, rels);
  return Array.from(xml.getElementsByTagName('Relationship')).filter(
    (rel) => rel.getAttribute('TargetMode') !== 'External',
  );
};

/** The parts of the archive that relate to each part. */
const ownersOfParts = async (
  archive: IArchive,
): Promise<Map<string, Set<string>>> => {
  const types = await XmlHelper.getXmlFromArchive(
    archive,
    PptPaths.contentTypes,
  );
  const owners = new Map<string, Set<string>>();
  for (const item of Array.from(types.getElementsByTagName('Override'))) {
    const part = item.getAttribute('PartName').slice(1);
    for (const rel of await relationsOf(archive, part)) {
      const target = resolve(part, rel.getAttribute('Target'));
      owners.set(target, (owners.get(target) ?? new Set()).add(part));
    }
  }
  return owners;
};

/**
 * Removes the charts, SmartArt and embedded objects of an element that left
 * `slide`, with their workbooks and styles: the numbers of a chart that was
 * removed, or filled with other data, must not stay in the file. Parts
 * another element of the slide uses stay, and so do pictures: other parts
 * can share them, `cleanup` removes unused ones.
 *
 * @param slide Path of the slide, layout or master the element was on.
 * @param isShared Whether other parts can use the element's parts: true for
 * a master modified in place, whose parts are not copies made for it.
 */
export const dropPartsOf = async (
  archive: IArchive,
  slide: string,
  element: XmlElement,
  isShared: boolean,
): Promise<void> => {
  const references = REFERENCES.flatMap(([tag, attributes]) =>
    elementsByTagName(element, tag).flatMap((el) =>
      attributes.map((name) => el.getAttribute(name)),
    ),
  ).filter(Boolean);
  if (!references.length) return;

  const used = await XmlRelationshipHelper.getReferencedIds(archive, slide);
  const ids = new Set(references.filter((id) => !used.has(id)));
  if (!ids.size) return;

  const slideRels = await relationsOf(archive, slide);
  if (!slideRels.length) return;
  const partOf = (rel: XmlElement) =>
    resolve(slide, rel.getAttribute('Target'));
  // the data part of a SmartArt names its drawing by an id of the slide
  for (const rel of slideRels) {
    const part = partOf(rel);
    if (
      ids.has(rel.getAttribute('Id')) &&
      rel.getAttribute('Type').endsWith('/diagramData') &&
      archive.fileExists(part)
    ) {
      const data = await XmlHelper.getXmlFromArchive(archive, part);
      const ext = elementsByTagName(data, 'dsp:dataModelExt')[0];
      if (ext) ids.add(ext.getAttribute('relId'));
    }
  }

  const owners = isShared ? await ownersOfParts(archive) : undefined;
  const gone = new Set<string>();
  const collect = async (part: string, from: string): Promise<void> => {
    if (gone.has(part) || !OWN_PART.test(part)) return;
    const others = [...(owners?.get(part) ?? [])];
    if (others.some((owner) => owner !== from && !gone.has(owner))) return;
    if (!archive.fileExists(part)) return;
    gone.add(part);
    for (const rel of await relationsOf(archive, part)) {
      await collect(resolve(part, rel.getAttribute('Target')), part);
    }
  };
  for (const id of ids) {
    const rel = slideRels.find((r) => r.getAttribute('Id') === id);
    if (!rel) continue;
    const same = slideRels.filter((r) => partOf(r) === partOf(rel));
    if (!same.some((r) => used.has(r.getAttribute('Id')))) {
      await collect(partOf(rel), slide);
      same.forEach((r) => XmlHelper.remove(r));
    } else {
      XmlHelper.remove(rel);
    }
  }
  const relsFile = PptPaths.relsOf(slide);
  XmlHelper.writeXmlToArchive(
    archive,
    relsFile,
    await XmlHelper.getXmlFromArchive(archive, relsFile),
  );

  for (const part of gone) {
    const rels = PptPaths.relsOf(part);
    if (archive.fileExists(rels)) await archive.remove(rels);
    await archive.remove(part);
  }
  await XmlHelper.removeIf({
    archive,
    file: PptPaths.contentTypes,
    tag: 'Override',
    clause: (_xml, item) => gone.has(item.getAttribute('PartName').slice(1)),
  });
};
