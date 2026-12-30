import type { ContentTypeRegistry } from '../../classes/content-type-registry';
import { FileHelper } from '../../helper/file-helper';
import { last } from '../../helper/general-helper';
import { PptPaths } from '../../helper/ppt-paths';
import { XmlHelper } from '../../helper/xml-helper';
import { XmlRelationshipHelper } from '../../helper/xml-relationship-helper';
import type IArchive from '../../interfaces/iarchive';
import type { RootPresTemplate } from '../../interfaces/root-pres-template';
import type { XmlDocument, XmlElement } from '../../types/xml-types';

const RELATIONSHIPS =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NOTES_MASTER = `${RELATIONSHIPS}/notesMaster`;
const DIR = 'ppt/notesMasters';

/**
 * Relates a copied notes page to the notes master of the output. A deck has
 * one at most: if the root has none, that of the source is copied with its
 * theme.
 */
export const useNotesMaster = async (
  sourceArchive: IArchive,
  root: RootPresTemplate,
  contentTypes: ContentTypeRegistry,
  notesRels: string,
): Promise<void> => {
  const target = root.archive;
  const masterOf = async (rels: string) =>
    (
      await XmlRelationshipHelper.getTargetsByRelationshipType(
        target,
        rels,
        NOTES_MASTER,
      )
    )[0];
  const used = await masterOf(notesRels);
  if (!used) return;
  let file = (await masterOf(PptPaths.presentationRels))?.filename;
  if (!file) {
    file = used.filename;
    if (!sourceArchive.fileExists(`${DIR}/${file}`)) return;
    await copyNotesMaster(sourceArchive, root, contentTypes, file);
  }

  const xml = await XmlHelper.getXmlFromArchive(target, notesRels);
  Array.from(xml.getElementsByTagName('Relationship'))
    .filter((rel) => rel.getAttribute('Type') === NOTES_MASTER)
    .forEach((rel) => rel.setAttribute('Target', `../notesMasters/${file}`));
  XmlHelper.writeXmlToArchive(target, notesRels, xml);
};

const copyNotesMaster = async (
  sourceArchive: IArchive,
  root: RootPresTemplate,
  contentTypes: ContentTypeRegistry,
  file: string,
): Promise<void> => {
  const target = root.archive;
  const master = `${DIR}/${file}`;
  const masterRels = PptPaths.relsOf(master);
  const copyPart = async (from: string, to: string, suffix: string) => {
    await FileHelper.zipCopy(sourceArchive, from, target, to);
    await XmlRelationshipHelper.copyPartRels(
      sourceArchive,
      from,
      target,
      to,
      suffix,
    );
  };
  await copyPart(master, master, 'notesMaster');
  await XmlHelper.append(
    XmlHelper.createContentTypeChild(target, {
      PartName: PptPaths.partName(master),
      ContentType:
        'application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml',
    }),
  );

  if (target.fileExists(masterRels)) {
    const rels = await XmlHelper.getXmlFromArchive(target, masterRels);
    for (const rel of Array.from(rels.getElementsByTagName('Relationship'))) {
      if (rel.getAttribute('Type') !== `${RELATIONSHIPS}/theme`) continue;
      const number = root.incrementCounter('themes');
      const theme = `${PptPaths.themeDir}/${last(rel.getAttribute('Target').split('/'))}`;
      await copyPart(theme, PptPaths.theme(number), `theme-${number}`);
      await contentTypes.appendThemeToContentType(number);
      rel.setAttribute('Target', PptPaths.relative.theme(number));
    }
    XmlHelper.writeXmlToArchive(target, masterRels, rels);
  }

  const relId = await contentTypes.getNextPresentationRelId(target);
  await XmlHelper.append(
    XmlRelationshipHelper.createRelationshipChild(
      target,
      PptPaths.presentationRels,
      { Id: relId, Type: NOTES_MASTER, Target: `notesMasters/${file}` },
    ),
  );
  await XmlHelper.modifyXmlInArchive(target, PptPaths.presentation, [
    (xml: XmlDocument) => {
      const list = xml.createElement('p:notesMasterIdLst') as XmlElement;
      const entry = xml.createElement('p:notesMasterId');
      entry.setAttribute('r:id', relId);
      list.appendChild(entry);
      XmlHelper.insertInSchemaOrder(xml.documentElement as XmlElement, list, [
        'p:sldMasterIdLst',
        'p:notesMasterIdLst',
      ]);
    },
  ]);
};
