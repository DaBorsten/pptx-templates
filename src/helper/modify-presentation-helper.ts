import { XmlHelper } from './xml-helper';
import { XmlRelationshipHelper } from './xml-relationship-helper';
import { PptPaths } from './ppt-paths';
import { FileHelper } from './file-helper';
import IArchive from '../interfaces/iarchive';
import { XmlDocument, XmlElement } from '../types/xml-types';
import { partsOfMastersAndLayouts } from '../extensions/master-parts';
import {
  layoutsInOrder,
  masterPart,
  rememberInOrder,
} from '../extensions/master-ids';
import { renumberSections } from '../extensions/slide-references';

export default class ModifyPresentationHelper {
  /**
   * Get Collection of slides
   */
  static getSlidesCollection = (xml: XmlDocument) => {
    return xml.getElementsByTagName('p:sldId');
  };
  static getSlideMastersCollection = (xml: XmlDocument) => {
    return xml.getElementsByTagName('p:sldMasterId');
  };

  /**
   * Pass an array of slide numbers to define a target sort order.
   * First slide starts by 1.
   * @param order Array of slide numbers, starting by 1
   */
  static sortSlides = (order: number[]) => (xml: XmlDocument) => {
    const slides = ModifyPresentationHelper.getSlidesCollection(xml);
    XmlHelper.sortCollection(
      slides,
      order.map((number) => number - 1),
    );
  };

  /**
   * Pass an array of slide numbers to remove from slide sortation.
   * @param numbers Array of slide numbers, starting by 1
   */
  static removeSlides = (numbers: number[]) => (xml: XmlDocument) => {
    // a snapshot: the live collection moves up with every removed slide
    XmlHelper.collectionToArray(
      ModifyPresentationHelper.getSlidesCollection(xml),
    ).forEach((slide, i) => {
      if (numbers.includes(i + 1)) {
        XmlHelper.remove(slide);
      }
    });
  };

  /**
   * Set ids to prevent corrupted pptx.
   * Must start with 256 and increment by one. Sections name slides by id.
   */
  static normalizeSlideIds = (xml: XmlDocument) => {
    const slides = ModifyPresentationHelper.getSlidesCollection(xml);
    const firstId = 256;
    const newIds = new Map<string, string>();
    XmlHelper.modifyCollection(slides, (slide: XmlElement, i) => {
      newIds.set(slide.getAttribute('id'), String(firstId + i));
      slide.setAttribute('id', String(firstId + i));
    });
    renumberSections(xml, newIds);
  };

  /**
   * Smallest id PowerPoint accepts for `p:sldMasterId` / `p:sldLayoutId`
   * (ids below 2^31 trigger the repair prompt; see #85).
   */
  static readonly MIN_SLIDE_MASTER_ID = 2147483648;

  /**
   * Update slideMaster ids to prevent corrupted pptx.
   * - Take first slideMaster id from presentation.xml to start (raised to
   *   `MIN_SLIDE_MASTER_ID` if it is lower),
   * - then update incremental ids of each p:sldLayoutId in the master part
   *   the entry's relationship points at (starting by slideMasterId + 1)
   * - and update next slideMaster id with previous p:sldLayoutId + 1
   *
   * p:sldMasterId-ids and p:sldLayoutId-ids need to be in a row, otherwise
   * PowerPoint will complain on any p:sldLayoutId-id lower than its
   * corresponding slideMaster-id. omg.
   */
  static normalizeSlideMasterIds = async (
    xml: XmlDocument,
    i: number,
    archive: IArchive,
  ) => {
    const slides = ModifyPresentationHelper.getSlideMastersCollection(xml);
    // The list entries and the master part numbers do not line up once a
    // master has been removed: resolve each entry through its relationship.
    const masterTargets =
      await XmlRelationshipHelper.getTargetsByRelationshipType(
        archive,
        PptPaths.presentationRels,
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster',
      );
    let currentId: number;
    await XmlHelper.modifyCollectionAsync(
      slides,
      async (slide: XmlElement, i) => {
        const masterTarget = masterTargets.find(
          (target) => target.rId === slide.getAttribute('r:id'),
        );
        const masterId = masterTarget ? masterTarget.number : i + 1;
        if (i === 0) {
          currentId = Math.max(
            Number(slide.getAttribute('id')) || 0,
            ModifyPresentationHelper.MIN_SLIDE_MASTER_ID,
          );
          // leave room for the ids of all masters and layouts (unsignedInt)
          if (currentId > 0xffffffff - 1000000) {
            currentId = ModifyPresentationHelper.MIN_SLIDE_MASTER_ID;
          }
        }

        slide.setAttribute('id', String(currentId));
        currentId++;

        const masterPath = PptPaths.slideMaster(masterId);
        const firstId = currentId;
        const known = layoutsInOrder(archive, masterPath, firstId);
        if (known !== undefined) {
          currentId += known;
          return;
        }
        const part = masterPart(archive, masterPath);
        const slideMasterXml = await XmlHelper.getXmlFromArchive(
          archive,
          masterPath,
        );

        const slideLayouts =
          slideMasterXml.getElementsByTagName('p:sldLayoutId');
        let changed = false;
        XmlHelper.modifyCollection(slideLayouts, (slideLayout: XmlElement) => {
          changed ||= slideLayout.getAttribute('id') !== String(currentId);
          slideLayout.setAttribute('id', String(currentId));
          currentId++;
        });
        if (!changed) {
          await rememberInOrder(
            archive,
            masterPath,
            part,
            firstId,
            currentId - firstId,
            slideMasterXml,
          );
        }
      },
    );
  };

  /**
   * The content tracker's files include all files that have been
   * copied to the root template by automizer. We remove all other files.
   */
  static async removeUnusedFiles(
    xml: XmlDocument,
    i: number,
    archive: IArchive,
  ): Promise<void> {
    const tracker = archive.contentTracker;
    if (!tracker) {
      return;
    }
    // Need to skip some dirs until masters and layouts are handled properly.
    // ppt/drawings is tracked for image collection only (see
    // removedUnusedImages); it also holds vml drawings that may belong to
    // masters and layouts, so it is left alone here.
    const skipDirs = [
      'ppt/slideMasters',
      'ppt/slideMasters/_rels',
      'ppt/slideLayouts',
      'ppt/slideLayouts/_rels',
      'ppt/drawings',
    ];
    // Masters and layouts stay, so the charts and embeddings they use stay too.
    const ofMasters = await partsOfMastersAndLayouts(archive);
    for (const dir in tracker.files) {
      if (skipDirs.includes(dir)) {
        continue;
      }
      const requiredFiles = [...tracker.files[dir], ...(ofMasters[dir] || [])];
      await FileHelper.removeFromDirectory(archive, dir, (file) => {
        return !requiredFiles.includes(file.relativePath);
      });
    }
  }

  /**
   * PPT won't complain about unused items in [Content_Types].xml,
   * but we remove them anyway in case the file mentioned in PartName-
   * attribute does not exist.
   */
  static async removeUnusedContentTypes(
    xml: XmlDocument,
    i: number,
    archive: IArchive,
  ): Promise<void> {
    const contentTypes = await XmlHelper.getXmlFromArchive(
      archive,
      PptPaths.contentTypes,
    );
    const missing = new Set<string>();
    for (const override of Array.from(
      contentTypes.getElementsByTagName('Override'),
    )) {
      const part = override.getAttribute('PartName').substring(1);
      if (
        !FileHelper.fileExistsInArchive(archive, part) &&
        !(await ModifyPresentationHelper.existsInOtherCase(archive, part))
      ) {
        missing.add(part);
      }
    }
    await XmlHelper.removeIf({
      archive,
      file: PptPaths.contentTypes,
      tag: 'Override',
      clause: (xml: XmlDocument, element: XmlElement) =>
        missing.has(element.getAttribute('PartName').substring(1)),
    });
  }

  /** OPC ignores the case of part names, the archive does not. */
  private static async existsInOtherCase(
    archive: IArchive,
    part: string,
  ): Promise<boolean> {
    const slash = part.lastIndexOf('/');
    const dir = part.slice(0, slash);
    const name = part.slice(slash + 1).toLowerCase();
    // a folder can only be listed by its real name
    const known = Object.values(PptPaths).find(
      (path) =>
        typeof path === 'string' && path.toLowerCase() === dir.toLowerCase(),
    ) as string | undefined;
    const files = await archive.folder(known ?? dir);
    return files.some((file) => file.relativePath.toLowerCase() === name);
  }

  static async removedUnusedImages(
    xml: XmlDocument,
    i: number,
    archive: IArchive,
  ): Promise<void> {
    const extensions = ['jpg', 'jpeg', 'png', 'gif', 'svg', 'emf'];
    const { used, unreferenced } =
      await ModifyPresentationHelper.getUsedMedia(archive);
    const isUnused = (file: string) =>
      extensions.includes(
        FileHelper.getFileInfo(file).extension.toLowerCase(),
      ) && !used.has(file.toLowerCase());

    await FileHelper.removeFromDirectory(archive, 'ppt/media', (file) =>
      isUnused(file.name),
    );
    // the relationships nothing refers to go with their picture
    for (const [rels, media] of unreferenced) {
      const ids = media.filter(({ file }) => isUnused(file)).map((m) => m.id);
      if (!ids.length) continue;
      await XmlHelper.removeIf({
        archive,
        file: rels,
        tag: 'Relationship',
        clause: (_xml, element) => ids.includes(element.getAttribute('Id')),
      });
    }
  }

  /**
   * The media files an element of any part in the package refers to, no
   * matter whether the part was copied or belongs to the root template; in
   * lower case, as OPC ignores the case of part names. `unreferenced`: by
   * rels part, the relationships to media files no element refers to.
   */
  private static async getUsedMedia(archive: IArchive): Promise<{
    used: Set<string>;
    unreferenced: Map<string, { id: string; file: string }[]>;
  }> {
    const contentTypes = await XmlHelper.getXmlFromArchive(
      archive,
      PptPaths.contentTypes,
    );
    const parts = new Set(
      XmlHelper.collectionToArray(
        contentTypes.getElementsByTagName('Override'),
      ).map((override) => override.getAttribute('PartName').substring(1)),
    );
    const used = new Set<string>();
    const unreferenced = new Map<string, { id: string; file: string }[]>();

    for (const part of parts) {
      const rels = PptPaths.relsOf(part);
      if (!archive.fileExists(part) || !archive.fileExists(rels)) {
        continue;
      }
      const media: { id: string; file: string }[] = [];
      await XmlRelationshipHelper.getRelationshipItems(
        archive,
        rels,
        (relationship) => {
          if (relationship.getAttribute('TargetMode') === 'External') return;
          const file = PptPaths.resolveTarget(
            part.slice(0, part.lastIndexOf('/') + 1),
            relationship.getAttribute('Target'),
          );
          const name = file.toLowerCase();
          if (name.startsWith(PptPaths.mediaDir + '/')) {
            media.push({ id: relationship.getAttribute('Id'), file: name });
          } else {
            // a part without an Override, such as a .vml drawing
            parts.add(file);
          }
        },
      );
      if (!media.length) {
        continue;
      }
      // a vml drawing refers to its pictures by other attributes
      const referencedIds = part.endsWith('.xml')
        ? await XmlRelationshipHelper.getReferencedIds(archive, part)
        : undefined;
      const isReferenced = ({ id }: { id: string }) =>
        !referencedIds || referencedIds.has(id);
      media.filter(isReferenced).forEach(({ file }) => used.add(file));
      unreferenced.set(
        rels,
        media.filter((item) => !isReferenced(item)),
      );
    }

    return { used, unreferenced };
  }
}
