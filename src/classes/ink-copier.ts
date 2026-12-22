import { FileHelper } from '../helper/file-helper';
import { PptPaths } from '../helper/ppt-paths';
import { XmlHelper } from '../helper/xml-helper';
import { XmlRelationshipHelper } from '../helper/xml-relationship-helper';
import IArchive from '../interfaces/iarchive';
import { RootPresTemplate } from '../interfaces/root-pres-template';
import { XmlElement } from '../types/xml-types';
import type HasShapes from './has-shapes';

/** An ink drawing: `p:contentPart` with a `customXml` relationship. */
const CONTENT_PART = 'p:contentPart';

export const hasInk = (element: XmlElement): boolean =>
  element.getElementsByTagName(CONTENT_PART).length > 0;

const inkRelations = async (
  archive: IArchive,
  relsPath: string,
  parts: XmlElement[],
): Promise<XmlElement[]> => {
  const ids = parts.map((part) => part.getAttribute('r:id'));
  const xml = await XmlHelper.getXmlFromArchive(archive, relsPath);
  return Array.from(xml.getElementsByTagName('Relationship')).filter(
    (rel) =>
      ids.includes(rel.getAttribute('Id')) &&
      rel.getAttribute('Type').endsWith('/customXml') &&
      rel.getAttribute('TargetMode') !== 'External',
  );
};

/** Copies the part `rel` refers to; returns the target of the copy. */
const copyInkPart = async (
  rel: XmlElement,
  sourcePart: string,
  sourceArchive: IArchive,
  targetTemplate: RootPresTemplate,
): Promise<string | undefined> => {
  const partDir = sourcePart.slice(0, sourcePart.lastIndexOf('/') + 1);
  const source = PptPaths.resolveTarget(partDir, rel.getAttribute('Target'));
  if (!sourceArchive.fileExists(source)) return undefined;
  const target = PptPaths.ink(targetTemplate.incrementCounter('ink'));
  const { archive } = targetTemplate;
  await FileHelper.zipCopy(sourceArchive, source, archive, target);
  await XmlRelationshipHelper.copyContentType(
    sourceArchive,
    source,
    archive,
    target,
  );
  return PptPaths.relativeTarget(partDir, target);
};

/**
 * Copies the ink of an added slide, master or layout. The relationships keep
 * their ids: a modified element is a clone of the source with its ids.
 */
export const copyInk = async (host: HasShapes): Promise<void> => {
  const { sourceArchive, targetArchive, targetRelsPath } = host;
  const xml = await XmlHelper.getXmlFromArchive(targetArchive, host.targetPath);
  const parts = Array.from(xml.getElementsByTagName(CONTENT_PART));
  if (!parts.length) return;

  for (const rel of await inkRelations(targetArchive, targetRelsPath, parts)) {
    const target = await copyInkPart(
      rel,
      host.sourcePath,
      sourceArchive,
      host.targetTemplate,
    );
    if (target) rel.setAttribute('Target', target);
  }
  XmlHelper.writeXmlToArchive(
    targetArchive,
    targetRelsPath,
    await XmlHelper.getXmlFromArchive(targetArchive, targetRelsPath),
  );
};

/** Copies the ink inside an element that is added to another slide. */
export const copyInkOfElement = async (
  element: XmlElement,
  sourceArchive: IArchive,
  sourcePart: string,
  targetTemplate: RootPresTemplate,
  targetRelsPath: string,
): Promise<void> => {
  const parts = Array.from(element.getElementsByTagName(CONTENT_PART));
  const relations = await inkRelations(
    sourceArchive,
    PptPaths.relsOf(sourcePart),
    parts,
  );
  for (const part of parts) {
    const rel = relations.find(
      (relation) => relation.getAttribute('Id') === part.getAttribute('r:id'),
    );
    const target =
      rel &&
      (await copyInkPart(rel, sourcePart, sourceArchive, targetTemplate));
    if (!target) continue;
    const { archive } = targetTemplate;
    const id = await XmlRelationshipHelper.getNextRelId(
      archive,
      targetRelsPath,
    );
    await XmlHelper.append(
      XmlRelationshipHelper.createRelationshipChild(archive, targetRelsPath, {
        Id: id,
        Type: rel.getAttribute('Type'),
        Target: target,
      }),
    );
    part.setAttribute('r:id', id);
  }
};
