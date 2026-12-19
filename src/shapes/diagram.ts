import { posix } from 'path';
import { FileHelper } from '../helper/file-helper';
import { log } from '../helper/logger';
import { PptPaths } from '../helper/ppt-paths';
import { XmlHelper } from '../helper/xml-helper';
import { XmlRelationshipHelper } from '../helper/xml-relationship-helper';
import { Shape } from '../classes/shape';

import { RelationshipAttribute, XmlElement } from '../types/xml-types';
import {
  ImportedElement,
  ShapeModificationCallback,
  ShapeTargetType,
  Target,
} from '../types/types';
import { IShapeAction } from '../interfaces/ishape-action';
import { RootPresTemplate } from '../interfaces/root-pres-template';
import IArchive from '../interfaces/iarchive';
import { TargetByRelIdMap } from '../constants/constants';
import { ContentTypeExtension } from '../enums/content-type-map';

const PARTS = ['data', 'colors', 'drawing', 'layout', 'quickStyle'] as const;
type DiagramPart = (typeof PARTS)[number];

export class Diagram extends Shape implements IShapeAction {
  sourceElement: XmlElement;
  relTypeColors: string;
  relTypeData: string;
  relTypeLayout: string;
  relTypeQuickStyle: string;
  relTypeDrawing: string;
  /**
   * The drawing part is a cached rendering of the diagram (PowerPoint 2010
   * and later). Diagrams written by older versions or other tools lack it.
   */
  hasDrawing: boolean;
  callbacks: ShapeModificationCallback[];
  createdRids: Record<string, string> = {};

  constructor(shape: ImportedElement, targetType: ShapeTargetType) {
    super(shape, targetType);

    this.relRootTag = TargetByRelIdMap.diagram.relRootTag;
    this.relAttribute = TargetByRelIdMap.diagram.relAttribute;
    this.relParent = (element: XmlElement) =>
      element.parentNode.parentNode.parentNode as XmlElement;

    this.relTypeData =
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData';
    this.relTypeColors =
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramColors';
    this.relTypeLayout =
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramLayout';
    this.relTypeQuickStyle =
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramQuickStyle';
    this.relTypeDrawing =
      'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing';
  }

  async modify(
    targetTemplate: RootPresTemplate,
    targetSlideNumber: number,
  ): Promise<Diagram> {
    await this.prepare(targetTemplate, targetSlideNumber);
    await this.clone();

    await this.replaceIntoSlideTree();
    await this.updateRelIds();

    return this;
  }

  async append(
    targetTemplate: RootPresTemplate,
    targetSlideNumber: number,
  ): Promise<Diagram> {
    await this.prepare(targetTemplate, targetSlideNumber);
    await this.clone();

    await this.appendToSlideTree();
    await this.updateRelIds();

    return this;
  }

  async remove(
    targetTemplate: RootPresTemplate,
    targetSlideNumber: number,
  ): Promise<Diagram> {
    await this.prepare(targetTemplate, targetSlideNumber);
    await this.removeFromSlideTree();

    return this;
  }

  async modifyOnAddedSlide(
    targetTemplate: RootPresTemplate,
    targetSlideNumber: number,
  ): Promise<Diagram> {
    await this.prepare(targetTemplate, targetSlideNumber);
    await this.updateRelIds();

    return this;
  }

  async prepare(
    targetTemplate: RootPresTemplate,
    targetSlideNumber: number,
  ): Promise<void> {
    await this.setTarget(targetTemplate, targetSlideNumber);
    this.targetNumber = this.targetTemplate.incrementCounter('diagrams');

    await this.copyFiles();
    await this.appendTypes();

    await this.appendToSlideRels(
      this.relTypeData,
      `../diagrams/data${this.targetNumber}.xml`,
    );
    await this.appendToSlideRels(
      this.relTypeColors,
      `../diagrams/colors${this.targetNumber}.xml`,
    );
    await this.appendToSlideRels(
      this.relTypeLayout,
      `../diagrams/layout${this.targetNumber}.xml`,
    );
    await this.appendToSlideRels(
      this.relTypeQuickStyle,
      `../diagrams/quickStyle${this.targetNumber}.xml`,
    );

    // drawing xml will be copied, but it has no explicit relation attribute in slide.xml
    if (this.hasDrawing) {
      await this.appendToSlideRels(
        this.relTypeDrawing,
        `../diagrams/drawing${this.targetNumber}.xml`,
      );
      await this.updateDrawingRelId();
    }
  }

  /** The data part names its drawing by a slide rel id: the new one. */
  private async updateDrawingRelId(): Promise<void> {
    const dataFile = `ppt/diagrams/data${this.targetNumber}.xml`;
    const data = await XmlHelper.getXmlFromArchive(
      this.targetArchive,
      dataFile,
    );
    const ext = data.getElementsByTagName('dsp:dataModelExt').item(0);
    if (!ext) return;
    ext.setAttribute('relId', this.createdRids[this.relTypeDrawing]);
    XmlHelper.writeXmlToArchive(this.targetArchive, dataFile, data);
  }

  async clone(): Promise<void> {
    await this.setTargetElement();
    await this.applyCallbacks(this.callbacks, this.targetElement);
  }

  async updateRelIds() {
    await this.updateElementsRelId((targetElement: XmlElement) => {
      targetElement.setAttribute('r:dm', this.createdRids[this.relTypeData]);
      targetElement.setAttribute('r:lo', this.createdRids[this.relTypeLayout]);
      targetElement.setAttribute(
        'r:qs',
        this.createdRids[this.relTypeQuickStyle],
      );
      targetElement.setAttribute('r:cs', this.createdRids[this.relTypeColors]);
    });
  }

  /**
   * Source paths of the parts, from the rel ids of the shape on the source
   * slide: the parts of one diagram need not share a number (data1.xml with
   * layout3.xml). Falls back to `<part><sourceNumber>.xml`.
   */
  private async sourceParts(): Promise<Record<DiagramPart, string>> {
    const parts = Object.fromEntries(
      PARTS.map((part) => [
        part,
        `ppt/diagrams/${part}${this.sourceNumber}.xml`,
      ]),
    ) as Record<DiagramPart, string>;
    const relsFile = PptPaths.relsOf(this.sourceSlideFile);
    if (
      !this.sourceRid ||
      !this.sourceArchive.fileExists(this.sourceSlideFile) ||
      !this.sourceArchive.fileExists(relsFile)
    ) {
      return parts;
    }
    const rels = await XmlHelper.getXmlFromArchive(
      this.sourceArchive,
      relsFile,
    );
    const targetOf = (id: string | null): string | undefined => {
      const rel = Array.from(rels.getElementsByTagName('Relationship')).find(
        (r) => r.getAttribute('Id') === id,
      );
      const target = rel?.getAttribute('Target');
      if (!target || rel.getAttribute('TargetMode') === 'External') return;
      const file = posix.join(posix.dirname(this.sourceSlideFile), target);
      return this.sourceArchive.fileExists(file) ? file : undefined;
    };
    const slide = await XmlHelper.getXmlFromArchive(
      this.sourceArchive,
      this.sourceSlideFile,
    );
    const relIds = Array.from(slide.getElementsByTagName('dgm:relIds')).find(
      (e) => e.getAttribute('r:dm') === this.sourceRid,
    );
    if (!relIds) return parts;
    const found: Partial<Record<DiagramPart, string>> = {
      data: targetOf(relIds.getAttribute('r:dm')),
      layout: targetOf(relIds.getAttribute('r:lo')),
      quickStyle: targetOf(relIds.getAttribute('r:qs')),
      colors: targetOf(relIds.getAttribute('r:cs')),
    };
    if (found.data) {
      const data = await XmlHelper.getXmlFromArchive(
        this.sourceArchive,
        found.data,
      );
      found.drawing = targetOf(
        data
          .getElementsByTagName('dsp:dataModelExt')
          .item(0)
          ?.getAttribute('relId'),
      );
    }
    for (const part of PARTS) parts[part] = found[part] ?? parts[part];
    return parts;
  }

  async copyFiles(): Promise<void> {
    const sources = await this.sourceParts();
    this.hasDrawing = this.sourceArchive.fileExists(sources.drawing);
    for (const part of PARTS) {
      if (part === 'drawing' && !this.hasDrawing) continue;
      const target = `ppt/diagrams/${part}${this.targetNumber}.xml`;
      await FileHelper.zipCopy(
        this.sourceArchive,
        sources[part],
        this.targetArchive,
        target,
      );
      await this.copyPartRels(sources[part], target);
    }
  }

  /**
   * Copies the `_rels` of a part (pictures in a picture SmartArt), and the
   * pictures under a new name, as for chart user shapes. The target copy is
   * edited: the source DOM is cached and shared by later clones.
   */
  private async copyPartRels(source: string, target: string): Promise<void> {
    const sourceRels = PptPaths.relsOf(source);
    if (!this.sourceArchive.fileExists(sourceRels)) return;
    const targetRels = PptPaths.relsOf(target);
    await FileHelper.zipCopy(
      this.sourceArchive,
      sourceRels,
      this.targetArchive,
      targetRels,
    );
    const relsXml = await XmlHelper.getXmlFromArchive(
      this.targetArchive,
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
          const extension = posix
            .extname(file)
            .slice(1) as ContentTypeExtension;
          const name = `${file}-diagram-${this.targetNumber}.${extension}`;
          await this.appendImageExtensionToContentType(extension);
          await FileHelper.zipCopy(
            this.sourceArchive,
            PptPaths.media(file),
            this.targetArchive,
            PptPaths.media(name),
          );
          rel.setAttribute('Target', `../media/${name}`);
        } else {
          log.warn(
            `Diagram part ${source} relates to ${relTarget} (${type}); ` +
              'copied unchanged, it may not resolve in the output.',
          );
        }
      }
      this.targetArchive.contentTracker?.trackRelation(targetRels, {
        Id: rel.getAttribute('Id'),
        Target: rel.getAttribute('Target'),
        Type: type,
      });
    }
    XmlHelper.writeXmlToArchive(this.targetArchive, targetRels, relsXml);
  }

  async appendTypes(): Promise<void> {
    await this.appendDataContentType();
    await this.appendColorsToContentType();
    await this.appendLyoutToContentType();
    await this.appendQuickStyleToContentType();
    if (this.hasDrawing) {
      await this.appendDrawingToContentType();
    }
  }

  async appendToSlideRels(type: string, target: string): Promise<XmlElement> {
    this.createdRid = await XmlRelationshipHelper.getNextRelId(
      this.targetArchive,
      this.targetSlideRelFile,
    );

    this.createdRids[type] = this.createdRid;

    const attributes = {
      Id: this.createdRid,
      Type: type,
      Target: target,
    } as RelationshipAttribute;

    return XmlHelper.append(
      XmlRelationshipHelper.createRelationshipChild(
        this.targetArchive,
        this.targetSlideRelFile,
        attributes,
      ),
    );
  }

  appendDataContentType(): Promise<XmlElement> {
    return XmlHelper.append(
      XmlHelper.createContentTypeChild(this.targetArchive, {
        PartName: `/ppt/diagrams/data${this.targetNumber}.xml`,
        ContentType:
          'application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml',
      }),
    );
  }

  appendColorsToContentType(): Promise<XmlElement> {
    return XmlHelper.append(
      XmlHelper.createContentTypeChild(this.targetArchive, {
        PartName: `/ppt/diagrams/colors${this.targetNumber}.xml`,
        ContentType: `application/vnd.openxmlformats-officedocument.drawingml.diagramColors+xml`,
      }),
    );
  }

  appendLyoutToContentType(): Promise<XmlElement> {
    return XmlHelper.append(
      XmlHelper.createContentTypeChild(this.targetArchive, {
        PartName: `/ppt/diagrams/layout${this.targetNumber}.xml`,
        ContentType: `application/vnd.openxmlformats-officedocument.drawingml.diagramLayout+xml`,
      }),
    );
  }

  appendQuickStyleToContentType(): Promise<XmlElement> {
    return XmlHelper.append(
      XmlHelper.createContentTypeChild(this.targetArchive, {
        PartName: `/ppt/diagrams/quickStyle${this.targetNumber}.xml`,
        ContentType: `application/vnd.openxmlformats-officedocument.drawingml.diagramQuickStyle+xml`,
      }),
    );
  }

  appendDrawingToContentType(): Promise<XmlElement> {
    return XmlHelper.append(
      XmlHelper.createContentTypeChild(this.targetArchive, {
        PartName: `/ppt/diagrams/drawing${this.targetNumber}.xml`,
        ContentType: `application/vnd.openxmlformats-officedocument.drawingml.diagramDrawing+xml`,
      }),
    );
  }

  static async getAllOnSlide(
    archive: IArchive,
    relsPath: string,
  ): Promise<Target[]> {
    return await XmlRelationshipHelper.getRelationshipTargetsByPrefix(
      archive,
      relsPath,
      ['../diagrams/data'],
    );
  }
}
