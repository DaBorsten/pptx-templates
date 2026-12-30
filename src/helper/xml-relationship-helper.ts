import { elementsOf } from '../extensions/element-lists';
import {
  HelperElement,
  RelationshipAttribute,
  XmlDocument,
  XmlElement,
  XmlElementCollection,
  XmlNodeCollection,
} from '../types/xml-types';
import { GetRelationshipsCallback, Target } from '../types/types';
import IArchive from '../interfaces/iarchive';
import { XmlHelper } from './xml-helper';
import { last } from './general-helper';
import { ElementSubtype } from '../enums/element-type';
import { FileHelper } from './file-helper';
import { PptPaths } from './ppt-paths';
import { log } from './logger';
import { TargetByRelIdMap } from '../constants/constants';
import { ElementNotFoundError } from '../errors';

/**
 * Relationships to the parts an import writes itself. They are never
 * "missing related content": a slide an internal link points to may not be
 * written yet when its referrer is checked.
 */
const STRUCTURAL_RELATIONSHIPS = [
  'slide',
  'slideLayout',
  'slideMaster',
  'notesSlide',
  'notesMaster',
  'theme',
  'comments',
];

/**
 * Relationships an element refers to by id. The shape classes add a new
 * relationship when they copy such a part and may leave the one of the
 * source behind: if no element refers to its id, it is a leftover and not
 * missing content.
 */
const ELEMENT_RELATIONSHIPS = [
  'chart',
  'chartEx',
  'image',
  'hyperlink',
  'oleObject',
  'package',
  'diagramData',
  'diagramLayout',
  'diagramQuickStyle',
  'diagramColors',
  'diagramDrawing',
  'audio',
  'video',
  'media',
  'hdphoto',
];

/**
 * Of these, the ones whose copy always gets a relationship of its own: the
 * one of the source points at a missing part, or at another slide's.
 */
const COPIED_AS_NEW = /^(chart|chartEx|diagram\w+)$/;

const RELATIONSHIPS_NAMESPACE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/**
 * Relationship subtypes that are spelled differently in the target prefix
 * and in the relationship type: a `../diagrams/data` prefix refers to a
 * `.../relationships/diagramData` relationship.
 */
const PREFIX_SUBTYPE_MAP: Record<string, string> = {
  data: 'diagramData',
};

/**
 * Relationship handling for `_rels` parts (ROADMAP: #55).
 *
 * Instance methods work on one parsed rels document (`initialize` /
 * `setXml`, then `getTargetsByPrefix`, `getTargetsByType`, …). The static
 * methods are the archive-level helpers that used to live on `XmlHelper`;
 * the `XmlHelper` names remain as deprecated delegates.
 */

export class XmlRelationshipHelper {
  archive: IArchive;
  file: string;
  path: string;
  tag: string;
  xml: XmlDocument;
  xmlTargets: XmlElement[] = [];
  targets: Target[] = [];

  constructor(xml?: XmlDocument, tag?: string) {
    this.tag = tag || 'Relationship';
    if (xml) {
      this.setXml(xml);
    }
    return this;
  }

  async initialize(
    archive: IArchive,
    file: string,
    path: string,
    prefix?: string,
  ) {
    this.archive = archive;
    this.file = file;
    this.path = path + '/';
    this.xml = await XmlHelper.getXmlFromArchive(
      this.archive,
      this.path + this.file,
    );

    await this.readTargets();

    if (prefix) {
      return this.getTargetsByPrefix(prefix);
    }

    return this;
  }

  setXml(xml: XmlDocument) {
    this.xml = xml;
    this.xmlTargets = [];
    return this.readTargets();
  }

  getTargetsByPrefix(prefix: string | string[]): Target[] {
    const prefixes = typeof prefix === 'string' ? [prefix] : prefix;

    const targets: Target[] = [];
    this.xmlTargets.forEach((xmlTarget) => {
      prefixes.forEach((prefix) => {
        const target = XmlRelationshipHelper.parseRelationTarget(
          xmlTarget,
          prefix,
          true,
        );
        if (target?.prefix) {
          targets.push(target);
        }
      });
    });

    return targets;
  }

  getTargetsByType(type: string): Target[] {
    const targets: Target[] = [];
    this.xmlTargets.forEach((xmlTarget) => {
      const target = XmlRelationshipHelper.parseRelationTarget(xmlTarget);
      if (target?.type === type) {
        targets.push(target);
      }
    });
    return targets;
  }

  getTargetByRelId(findRid: string): Target | null {
    const matchedTarget = this.xmlTargets.find(
      (xmlTarget) => xmlTarget.getAttribute('Id') === findRid,
    );

    if (matchedTarget) {
      return XmlRelationshipHelper.parseRelationTarget(matchedTarget);
    }
  }

  readTargets(): this {
    if (this.xmlTargets.length) {
      return this;
    }

    const relationshipItems = this.xml.getElementsByTagName(this.tag);

    for (const i in relationshipItems) {
      if (
        relationshipItems[i] &&
        relationshipItems[i].getAttribute !== undefined
      ) {
        this.xmlTargets.push(relationshipItems[i]);
      }
    }

    return this;
  }

  /**
   * Looks for relationships of this part whose target was left behind in
   * the source archive, reports them (`check`) and copies them (`assert`).
   *
   * A relationship to a part that is not in the output makes PowerPoint
   * offer to repair the file. Every such part should be copied by a shape
   * class; this is the safety net for the ones no shape class knows.
   *
   * Left alone are:
   * - external targets and the structural parts written by the import
   *   itself (slides, layouts, masters, notes, themes),
   * - targets that are not in the source archive either, and files loaded
   *   by `loadMedia()` (`pendingFiles`): an internal link to a slide and a
   *   loaded image are written later in the run,
   * - leftovers of a copied chart, image, … (`ELEMENT_RELATIONSHIPS`): the
   *   part is in the output under its new name,
   * - parts with relationships of their own (an ActiveX control): copying
   *   the part alone would leave it broken. They are reported only.
   */
  async assertRelatedContent(
    sourceArchive: IArchive,
    check?: boolean,
    assert?: boolean,
    pendingFiles: string[] = [],
    sourceRels?: string,
  ): Promise<void> {
    const sourceTargets = sourceRels
      ? await XmlRelationshipHelper.getTargetsById(sourceArchive, sourceRels)
      : new Map<string, string>();
    const partDir = this.path.replace(/_rels\/$/, '');
    const part = partDir + this.file.replace(/\.rels$/, '');
    let referencedIds: Set<string>;

    for (const xmlTarget of this.xmlTargets) {
      const targetFile = xmlTarget.getAttribute('Target');
      const type = last(xmlTarget.getAttribute('Type').split('/'));

      if (
        xmlTarget.getAttribute('TargetMode') === 'External' ||
        STRUCTURAL_RELATIONSHIPS.includes(type)
      ) {
        continue;
      }

      const targetPath = PptPaths.resolveTarget(partDir, targetFile);
      const id = xmlTarget.getAttribute('Id');
      const isElementRelationship = ELEMENT_RELATIONSHIPS.includes(type);
      // With the target of the source, a part of this name in the output is
      // another one, of the root template or of another source.
      // A copied ink part can have the name it has in the source, too.
      const isInk =
        type === 'customXml' && targetPath.startsWith(PptPaths.inkDir + '/');
      const isUnchanged =
        !isElementRelationship &&
        !isInk &&
        sourceTargets.get(id) === targetFile;

      if (
        (!isUnchanged && this.archive.fileExists(targetPath)) ||
        pendingFiles.includes(targetPath) ||
        !sourceArchive.fileExists(targetPath)
      ) {
        continue;
      }

      if (isElementRelationship) {
        referencedIds =
          referencedIds ??
          (await XmlRelationshipHelper.getReferencedIds(this.archive, part));
        if (!referencedIds.has(id)) {
          continue;
        }
      }

      const missing = `${part}: the target of ${id} (${type}), ${targetPath}, was not copied from the source`;

      const directory = targetPath.slice(0, targetPath.lastIndexOf('/') + 1);
      const filename = targetPath.slice(directory.length);
      const hasRelatedParts = sourceArchive.fileExists(
        `${directory}_rels/${filename}.rels`,
      );

      if (!assert || hasRelatedParts) {
        if (check || assert) {
          log.warn(
            missing +
              (hasRelatedParts
                ? '; it has related parts of its own and cannot be copied by assertRelatedContents.'
                : '; set assertRelatedContents: true to copy it.'),
          );
        }
        continue;
      }

      const dot = filename.lastIndexOf('.');
      const suffix =
        '-' +
        Array.from(globalThis.crypto.getRandomValues(new Uint8Array(5)), (b) =>
          b.toString(16).padStart(2, '0'),
        ).join('');
      const copiedFilename =
        dot > 0
          ? filename.slice(0, dot) + suffix + filename.slice(dot)
          : filename + suffix;

      await FileHelper.zipCopy(
        sourceArchive,
        targetPath,
        this.archive,
        directory + copiedFilename,
      );
      xmlTarget.setAttribute(
        'Target',
        XmlHelper.sanitizeAttr(
          targetFile.slice(0, targetFile.lastIndexOf('/') + 1) + copiedFilename,
        ),
      );
      await XmlRelationshipHelper.copyContentType(
        sourceArchive,
        targetPath,
        this.archive,
        directory + copiedFilename,
      );

      if (check) {
        log.warn(`${missing}; copied as ${directory + copiedFilename}.`);
      }
    }
  }

  /** Target of every relationship of a rels part, by relationship id. */
  private static async getTargetsById(
    archive: IArchive,
    relsPath: string,
  ): Promise<Map<string, string>> {
    const xml = await XmlHelper.getXmlFromArchive(archive, relsPath);
    return new Map(
      Array.from(xml.getElementsByTagName('Relationship')).map((rel) => [
        rel.getAttribute('Id'),
        rel.getAttribute('Target'),
      ]),
    );
  }

  /**
   * Removes the relationships of a copied part that are still those of the
   * source and that no element refers to: their target was not copied (tags,
   * custom XML), or is another part of the same name.
   */
  static async removeUncopied(
    sourceArchive: IArchive,
    sourceRels: string,
    targetArchive: IArchive,
    targetPart: string,
  ): Promise<void> {
    const targetRels = PptPaths.relsOf(targetPart);
    const xml = await XmlHelper.getXmlFromArchive(targetArchive, targetRels);
    const sourceTargets = await XmlRelationshipHelper.getTargetsById(
      sourceArchive,
      sourceRels,
    );
    const candidates = Array.from(
      xml.getElementsByTagName('Relationship'),
    ).filter((rel) => {
      const type = last(rel.getAttribute('Type').split('/'));
      return (
        rel.getAttribute('TargetMode') !== 'External' &&
        (COPIED_AS_NEW.test(type) ||
          ![...STRUCTURAL_RELATIONSHIPS, ...ELEMENT_RELATIONSHIPS].includes(
            type,
          )) &&
        sourceTargets.get(rel.getAttribute('Id')) === rel.getAttribute('Target')
      );
    });
    if (!candidates.length) {
      return;
    }

    const referencedIds = await XmlRelationshipHelper.getReferencedIds(
      targetArchive,
      targetPart,
    );
    candidates
      .filter((rel) => !referencedIds.has(rel.getAttribute('Id')))
      .forEach((rel) => XmlHelper.remove(rel));
    XmlHelper.writeXmlToArchive(targetArchive, targetRels, xml);
  }

  /**
   * Copies the `_rels` of a part that was copied to `target`, and its
   * pictures under a new name (`<file>-<suffix>.<extension>`). The target
   * copy is edited: the source DOM is cached and shared by later copies.
   */
  static async copyPartRels(
    sourceArchive: IArchive,
    source: string,
    targetArchive: IArchive,
    target: string,
    suffix: string,
  ): Promise<void> {
    const sourceRels = PptPaths.relsOf(source);
    if (!sourceArchive.fileExists(sourceRels)) return;
    const targetRels = PptPaths.relsOf(target);
    await FileHelper.zipCopy(
      sourceArchive,
      sourceRels,
      targetArchive,
      targetRels,
    );
    const relsXml = await XmlHelper.getXmlFromArchive(
      targetArchive,
      targetRels,
    );
    for (const rel of Array.from(
      relsXml.getElementsByTagName('Relationship'),
    )) {
      const type = rel.getAttribute('Type');
      const relTarget = rel.getAttribute('Target');
      if (rel.getAttribute('TargetMode') !== 'External') {
        if (type?.endsWith('/image') && relTarget.startsWith('../media/')) {
          const file = relTarget.slice('../media/'.length);
          const extension = FileHelper.getFileExtension(file);
          const name = `${file}-${suffix}.${extension}`;
          await XmlHelper.appendImageExtensionToContentType(
            targetArchive,
            extension,
          );
          await FileHelper.zipCopy(
            sourceArchive,
            PptPaths.media(file),
            targetArchive,
            PptPaths.media(name),
          );
          rel.setAttribute('Target', `../media/${name}`);
        } else if (
          !STRUCTURAL_RELATIONSHIPS.includes(last((type ?? '').split('/')))
        ) {
          log.warn(
            `${source} relates to ${relTarget} (${type}); ` +
              'copied unchanged, it may not resolve in the output.',
          );
        }
      }
      targetArchive.contentTracker?.trackRelation(targetRels, {
        Id: rel.getAttribute('Id'),
        Target: rel.getAttribute('Target'),
        Type: type,
      });
    }
    XmlHelper.writeXmlToArchive(targetArchive, targetRels, relsXml);
  }

  /**
   * The relationship ids the elements of a part refer to (`r:id`,
   * `r:embed`, `r:link`, …).
   */
  static async getReferencedIds(
    archive: IArchive,
    part: string,
  ): Promise<Set<string>> {
    const ids = new Set<string>();
    const xml = await XmlHelper.getXmlFromArchive(archive, part);
    const elements = xml.getElementsByTagName('*');

    for (let i = 0; i < elements.length; i++) {
      const attributes = elements[i].attributes;
      for (let j = 0; j < attributes.length; j++) {
        const attribute = attributes.item(j);
        if (
          attribute.namespaceURI === RELATIONSHIPS_NAMESPACE ||
          attribute.name.startsWith('r:')
        ) {
          ids.add(attribute.value);
        }
      }
    }

    return ids;
  }

  /**
   * Registers `targetPath` in the content types of `targetArchive`, with the
   * content type `sourcePath` has in the source archive.
   */
  static async copyContentType(
    sourceArchive: IArchive,
    sourcePath: string,
    targetArchive: IArchive,
    targetPath: string,
  ): Promise<void> {
    const extension = last(sourcePath.split('.')).toLowerCase();
    const sourceTypes = await XmlHelper.getXmlFromArchive(
      sourceArchive,
      PptPaths.contentTypes,
    );
    const find = (
      xml: XmlDocument,
      tag: string,
      attribute: string,
      value: string,
    ) =>
      Array.from(xml.getElementsByTagName(tag)).find(
        (element) => element.getAttribute(attribute).toLowerCase() === value,
      );

    const override = find(
      sourceTypes,
      'Override',
      'PartName',
      PptPaths.partName(sourcePath).toLowerCase(),
    );
    const sourceDefault = find(sourceTypes, 'Default', 'Extension', extension);
    if (!override && !sourceDefault) {
      return;
    }

    const targetTypes = await XmlHelper.getXmlFromArchive(
      targetArchive,
      PptPaths.contentTypes,
    );
    const targetDefault = find(targetTypes, 'Default', 'Extension', extension);
    const contentType = (override || sourceDefault).getAttribute('ContentType');

    if (targetDefault?.getAttribute('ContentType') === contentType) {
      return;
    }

    // An Override is required where the extension is already taken by
    // another content type (.xml, .bin); otherwise a Default will do.
    const entry = targetTypes.createElement(
      targetDefault ? 'Override' : 'Default',
    );
    if (targetDefault) {
      entry.setAttribute('PartName', PptPaths.partName(targetPath));
    } else {
      entry.setAttribute('Extension', extension);
    }
    entry.setAttribute('ContentType', contentType);
    targetTypes.documentElement.appendChild(entry);

    XmlHelper.writeXmlToArchive(
      targetArchive,
      PptPaths.contentTypes,
      targetTypes,
    );
  }

  /**
   * Parses one `<Relationship>` element into a `Target`.
   *
   * With a `prefix` (e.g. `../charts/chart`), the target is matched against
   * it: the relationship type must end in the prefix's last path segment
   * (`chart`; `data` is mapped to `diagramData`) and the `Target` attribute
   * must start with the prefix. Absolute `/ppt/...` targets, as written by
   * pptxgenjs, are matched as if they were relative. A matching target gets
   * `prefix`, `subtype` and `updateTargetIndex()`; a non-matching one is
   * returned without `prefix` — or as `undefined` if `matchByPrefix` is set.
   *
   * `number` is the trailing number of the target file name (`chart12.xml`
   * → 12, `0` if there is none), `filenameBase` the part before it.
   */
  static parseRelationTarget(
    element: XmlElement,
    prefix?: string,
    matchByPrefix?: boolean,
  ): Target | undefined {
    if (!element || element.getAttribute === undefined) {
      return;
    }

    const type = element.getAttribute('Type');
    const file = element.getAttribute('Target');
    const rId = element.getAttribute('Id');

    const filename = last(file.split('/'));
    const relType = last(type.split('/'));
    const filenameExt = last(filename.split('.'));
    // what /^(.+?)(\d*)$/ matched, without its quadratic backtracking on a
    // long digit run (an external target with 80,000 digits took seconds)
    const stem = filename.replace('.' + filenameExt, '');
    let cut = stem.length;
    while (cut > 1 && /\d/.test(stem[cut - 1])) cut--;
    const filenameMatch = stem
      ? [stem, stem.slice(0, cut), stem.slice(cut)]
      : null;

    const number =
      filenameMatch && filenameMatch[2] ? Number(filenameMatch[2]) : 0;
    const filenameBase =
      filenameMatch && filenameMatch[1] ? filenameMatch[1] : filename;

    const target = <Target>{
      rId,
      type,
      file,
      filename,
      relType,
      element,
      filenameExt,
      filenameMatch,
      number,
      filenameBase,
      getTargetValue: () => target.element.getAttribute('Target'),
      updateTargetValue: (newTarget: string) => {
        target.element.setAttribute(
          'Target',
          XmlHelper.sanitizeAttr(newTarget),
        );
      },
      updateId: (newId: string) => {
        target.element.setAttribute('Id', newId);
      },
    };

    if (prefix) {
      const prefixSubtype = last(prefix.split('/'));
      const subtype = (PREFIX_SUBTYPE_MAP[prefixSubtype] ||
        prefixSubtype) as ElementSubtype;

      if (
        XmlRelationshipHelper.targetMatchesRelationship(
          relType,
          subtype,
          file,
          prefix,
        )
      ) {
        return XmlRelationshipHelper.extendTarget(prefix, subtype, target);
      }

      if (matchByPrefix) {
        return;
      }

      return { ...target, subtype };
    }

    return target;
  }

  static extendTarget(
    prefix: string,
    subtype: ElementSubtype,
    target: Target,
  ): Target {
    return {
      ...target,
      prefix,
      subtype,
      updateTargetIndex: (newIndex: number) => {
        target.element.setAttribute(
          'Target',
          XmlHelper.sanitizeAttr(`${prefix}${newIndex}.xml`),
        );
      },
    };
  }

  /**
   * `true` if a relationship of `relType` pointing at `file` is the kind of
   * part addressed by `prefix` (see `parseRelationTarget`). Embedded
   * packages (`relType === 'package'`, e.g. a chart's workbook) match any
   * `../embeddings/` prefix, but nothing else: an Excel object embedded
   * on a slide is related the same way and is neither a chart, a diagram
   * nor a slide layout.
   */
  static targetMatchesRelationship(
    relType: string,
    subtype: string,
    file: string,
    prefix: string,
  ): boolean {
    if (relType === 'package') return prefix.indexOf('../embeddings/') === 0;

    // pptxgenjs uses absolute paths in "Target" attributes
    if (file.indexOf('/ppt/') === 0) {
      file = file.replace('/ppt/', '../');
    }

    // A chart's workbook is a "package" relationship: matched by its path
    // only. An embedded object on a slide (Excel, Word) is a "package" as
    // well and must not match '../charts/chart' & co.
    if (relType === 'package') return file.indexOf(prefix) === 0;

    return relType === subtype && file.indexOf(prefix) === 0;
  }

  /**
   * Iterates the `<Relationship>` elements of a rels part in `archive` and
   * lets `cb` push `Target`s into the returned list.
   */
  static async getRelationshipItems(
    archive: IArchive,
    path: string,
    cb: GetRelationshipsCallback,
    tag?: string,
  ): Promise<Target[]> {
    tag = tag || 'Relationship';

    const xml = await XmlHelper.getXmlFromArchive(archive, path);
    const relationshipItems = elementsOf(xml, tag);

    const rels: Target[] = [];

    for (const item of relationshipItems) {
      cb(item, rels);
    }

    return rels;
  }

  /**
   * All targets of a rels part in `archive` matching one of the given
   * prefixes (see `parseRelationTarget`).
   */
  static async getRelationshipTargetsByPrefix(
    archive: IArchive,
    path: string,
    prefix: string | string[],
  ): Promise<Target[]> {
    const prefixes = typeof prefix === 'string' ? [prefix] : prefix;
    return XmlRelationshipHelper.getRelationshipItems(
      archive,
      path,
      (element: XmlElement, targets: Target[]) => {
        prefixes.forEach((prefix) => {
          const target = XmlRelationshipHelper.parseRelationTarget(
            element,
            prefix,
            true,
          );
          if (target) {
            targets.push(target);
          }
        });
      },
    );
  }

  /**
   * All targets of a rels part in `archive` with the given relationship
   * `Type` URI.
   */
  static async getTargetsByRelationshipType(
    archive: IArchive,
    path: string,
    type: string,
  ): Promise<Target[]> {
    return XmlRelationshipHelper.getRelationshipItems(
      archive,
      path,
      (element: XmlElement, rels: Target[]) => {
        // a linked file (TargetMode="External") is no part to copy; the rel
        // itself is copied with the rels file
        if (
          element.getAttribute('Type') === type &&
          element.getAttribute('TargetMode') !== 'External'
        ) {
          rels.push(XmlRelationshipHelper.parseRelationTarget(element));
        }
      },
    );
  }

  /**
   * Resolves the relationship target a shape element refers to: reads the
   * element's `r:id`-style attribute for the given `TargetByRelIdMap` key
   * (`chart`, `image`, `hyperlink`, …) and looks it up in `relsPath`
   * among the relationships of its `relType` or, if it has none, among
   * those matching its `prefix`.
   */
  static async resolveElementTarget(
    archive: IArchive,
    relsPath: string,
    element: XmlElement,
    type: string,
  ): Promise<Target> {
    const params = TargetByRelIdMap[type];

    // For elements that need to search all instances (like hyperlinks)
    if (params.findAll) {
      // Find all hyperlink elements
      const hyperlinks = element.getElementsByTagName(params.relRootTag);
      if (hyperlinks.length > 0) {
        // Use the first hyperlink found
        const sourceRid = hyperlinks[0].getAttribute(params.relAttribute);

        // Get all relationships
        const allRels = await XmlRelationshipHelper.getRelationshipItems(
          archive,
          relsPath,
          (element: XmlElement, rels: Target[]) => {
            rels.push({
              rId: element.getAttribute('Id'),
              type: element.getAttribute('Type'),
              file: element.getAttribute('Target'),
              filename: element.getAttribute('Target'),
              element: element,
              isExternal: element.getAttribute('TargetMode') === 'External',
            } as Target);
          },
        );

        // Find the matching relationship
        return allRels.find((rel) => rel.rId === sourceRid);
      }
    } else {
      // Standard behavior for other element types
      const sourceRid = element
        .getElementsByTagName(params.relRootTag)
        .item(0)
        ?.getAttribute(params.relAttribute);

      if (!sourceRid) {
        throw new ElementNotFoundError(
          'No sourceRid for ' + params.relRootTag,
          {
            selector: params.relRootTag,
          },
        );
      }

      const shapeRels = params.relType
        ? await XmlRelationshipHelper.getTargetsByRelationshipType(
            archive,
            relsPath,
            params.relType,
          )
        : await XmlRelationshipHelper.getRelationshipTargetsByPrefix(
            archive,
            relsPath,
            params.prefix,
          );

      return shapeRels.find((rel) => rel.rId === sourceRid);
    }
  }

  /**
   * Next free relationship id of a rels part, suffixed with `-created`
   * (`rId<max+1>-created`). The suffix marks relationships created by
   * automizer; cleanup relies on it — do not change the format.
   */
  static async getNextRelId(
    rootArchive: IArchive,
    file: string,
  ): Promise<string> {
    const presentationRelsXml = await XmlHelper.getXmlFromArchive(
      rootArchive,
      file,
    );
    const increment = (max: number) => 'rId' + max;
    const relationNodes = presentationRelsXml.documentElement.childNodes;
    const rid = XmlRelationshipHelper.getMaxId(relationNodes, 'Id', true);

    return increment(rid) + '-created';
  }

  /**
   * Highest numeric `rId` among `rels` (ignoring the `-created` suffix),
   * optionally incremented by one and raised to `minId`.
   */
  static getMaxId(
    rels: XmlNodeCollection | XmlElementCollection,
    attribute: string,
    increment?: boolean,
    minId?: number,
  ): number {
    let max = 0;
    for (const i in rels) {
      const rel = rels[i] as XmlElement;

      if (rel.getAttribute !== undefined && rel.getAttribute(attribute)) {
        const id = Number(
          rel
            .getAttribute(attribute)
            .replace('rId', '')
            .replace('-created', ''),
        );
        max = id > max ? id : max;
      }
    }

    switch (typeof increment) {
      case 'boolean':
        ++max;
        break;
    }

    if (max < minId) {
      return minId;
    }

    return max;
  }

  /**
   * `HelperElement` for `XmlHelper.append` that adds a `<Relationship>` to
   * `targetRelFile`; the relation is recorded with the archive's content
   * tracker.
   */
  static createRelationshipChild(
    archive: IArchive,
    targetRelFile: string,
    attributes: RelationshipAttribute,
  ): HelperElement {
    archive.contentTracker?.trackRelation(targetRelFile, attributes);

    return {
      archive,
      file: targetRelFile,
      // `Relationships` is the document element of a .rels part.
      parent: (xml: XmlDocument) => xml.documentElement as XmlElement,
      tag: 'Relationship',
      attributes,
    };
  }

  static async getSlideLayoutNumber(sourceArchive: IArchive, slideId: number) {
    const slideToLayouts = (await new XmlRelationshipHelper().initialize(
      sourceArchive,
      `slide${slideId}.xml.rels`,
      `ppt/slides/_rels`,
      '../slideLayouts/slideLayout',
    )) as Target[];
    return slideToLayouts[0].number;
  }

  static async getSlideMasterNumber(
    sourceArchive: IArchive,
    slideLayoutId: number,
  ) {
    const layoutToMaster = (await new XmlRelationshipHelper().initialize(
      sourceArchive,
      `slideLayout${slideLayoutId}.xml.rels`,
      `ppt/slideLayouts/_rels`,
      '../slideMasters/slideMaster',
    )) as Target[];

    return layoutToMaster[0].number;
  }
}
