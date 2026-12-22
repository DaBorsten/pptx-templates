import { ElementNotFoundError } from '../errors';
import { log } from '../helper/logger';
import { GeneralHelper } from '../helper/general-helper';
import { PptPaths } from '../helper/ppt-paths';
import { analyzeElement } from '../helper/shape-type-detector';
import { XmlHelper } from '../helper/xml-helper';
import { HyperlinkProcessor } from '../helper/hyperlink-processor';
import { XmlSlideHelper } from '../helper/xml-slide-helper';
import IArchive from '../interfaces/iarchive';
import { IShapeAction, ShapeActionMode } from '../interfaces/ishape-action';
import { ElementType } from '../enums/element-type';
import { Chart } from '../shapes/chart';
import { Diagram } from '../shapes/diagram';
import { GenericShape } from '../shapes/generic';
import { Hyperlink } from '../shapes/hyperlink';
import { Image } from '../shapes/image';
import { OLEObject } from '../shapes/ole';
import {
  ElementOnSlide,
  FindElementSelector,
  FindElementStrategy,
  ImportedElement,
  ImportElement,
  ShapeModificationCallback,
  Target,
} from '../types/types';
import { XmlElement } from '../types/xml-types';
import type HasShapes from './has-shapes';
import { copyInkOfElement, hasInk } from './ink-copier';
import { Shape } from './shape';

/**
 * Owns the queue of elements to import/modify/remove on a slide, resolves
 * each entry to a source element (`getElementInfo`/`findElementOnSlide`)
 * and dispatches it to the matching shape class on write.
 *
 * Extracted from HasShapes (ROADMAP Phase 2).
 */
export class ElementImporter {
  /**
   * Queued element imports/modifications/removals of the owning slide.
   */
  queue: ImportElement[] = [];

  constructor(private host: HasShapes) {}

  /**
   * Queue an element action; executed on `automizer.write()`.
   */
  add(
    presName: string,
    slideNumber: number,
    selector: FindElementSelector,
    mode: ShapeActionMode,
    callback?: ShapeModificationCallback | ShapeModificationCallback[],
  ): void {
    this.queue.push({
      presName,
      slideNumber,
      selector,
      mode,
      callback,
    });
  }

  /**
   * Import all queued elements, merging multiple modifications
   * of the same source element.
   */
  async importSelected(): Promise<void> {
    const importElements = await this.getUniqueImportedElements();

    for (const element of importElements) {
      const info = element.info;
      if (info) {
        await this.copyNestedContent(info);
      }
      const shape = info ? this.createShape(info) : undefined;
      if (!shape) {
        continue;
      }
      await this.runAction(shape, info.mode);
    }
  }

  /**
   * Processes and updates the list of imported elements by ensuring their
   * uniqueness based on a generated hash. If duplicate elements are found,
   * their callbacks are merged.
   */
  async getUniqueImportedElements(): Promise<ImportElement[]> {
    for (const element of this.queue) {
      const info = await this.getElementInfo(element);

      // getElementInfo only returns undefined with params.continueOnError;
      // skip the unresolvable element in that case.
      if (!info) {
        continue;
      }

      if (element.mode === 'append') {
        element.info = info;
        continue;
      }

      const selector = XmlSlideHelper.getSelector(info.sourceElement);
      const eleHash = JSON.stringify(selector);
      const alreadyImported = this.queue.find(
        (ele) => ele.info?.hash === eleHash,
      );
      if (alreadyImported) {
        // queued order: earlier callbacks first; a removeElement wins
        alreadyImported.info.callback = [
          ...GeneralHelper.arrayify(alreadyImported.info.callback),
          ...GeneralHelper.arrayify(element.callback),
        ];
        if (element.mode === 'remove') alreadyImported.info.mode = 'remove';
      } else {
        info.hash = eleHash;
        element.info = info;
      }
    }

    return this.queue.filter((ele) => {
      return ele.info;
    });
  }

  /**
   * Instantiates the shape class matching the analyzed element type.
   * Returns undefined for elements that cannot be dispatched
   * (e.g. a hyperlink without a resolved target).
   */
  private createShape(info: ImportedElement): IShapeAction | undefined {
    const targetType = this.host.targetType;
    // An element added from another template is read from that template,
    // not from the one the slide comes from.
    const sourceArchive = info.sourceArchive ?? this.host.sourceArchive;

    switch (info.type) {
      case ElementType.Chart:
        return new Chart(info, targetType);
      case ElementType.Image:
        return new Image(info, targetType);
      case ElementType.Shape:
        return new GenericShape(info, targetType);
      case ElementType.Diagram:
        return new Diagram(info, targetType);
      case ElementType.OLEObject:
        return new OLEObject(info, targetType, sourceArchive);
      case ElementType.Hyperlink:
        if (!info.target) {
          return undefined;
        }
        return new Hyperlink(
          info,
          targetType,
          sourceArchive,
          info.target.isExternal ? 'external' : 'internal',
          info.target.file,
        );
      default:
        return undefined;
    }
  }

  /**
   * A shape class handles the related part of one element. A group can hold
   * more of them, a chart or diagram can hold pictures and links: these are
   * copied here, and the ids are replaced in a clone of the source element.
   *
   * On modify, the slide has been copied with all its relationships; only
   * charts and diagrams were given a new id there.
   */
  private async copyNestedContent(info: ImportedElement): Promise<void> {
    const { targetTemplate, targetNumber, targetType } = this.host;
    if (
      info.mode === 'append' &&
      info.sourceArchive !== targetTemplate.archive &&
      hasInk(info.sourceElement)
    ) {
      // in a group of any type: ink need not have a fallback picture
      info.sourceElement = info.sourceElement.cloneNode(true) as XmlElement;
      await copyInkOfElement(
        info.sourceElement,
        info.sourceArchive,
        info.sourcePath,
        targetTemplate,
        PptPaths.partRels(targetType, targetNumber),
      );
    }
    if (
      info.mode === 'remove' ||
      info.sourceArchive === targetTemplate.archive ||
      ![ElementType.Chart, ElementType.Diagram, ElementType.Image].includes(
        info.type,
      )
    ) {
      return;
    }

    if (
      info.mode === 'append' &&
      info.sourceElement.getElementsByTagName('p:oleObj').length
    ) {
      // append() of this class says that it is not supported
      info.type = ElementType.OLEObject;
      return;
    }

    const shape = new Shape(info, targetType);
    await shape.setTargetElement();
    const root = shape.targetElement;
    const relsPath = PptPaths.relsOf(shape.sourceSlideFile);
    const nested = (tag: string, isOwn: boolean) =>
      Array.from(root.getElementsByTagName(tag)).slice(isOwn ? 1 : 0);
    const partOf = (targets: Target[], rId: string): ImportedElement => ({
      mode: 'append',
      target: targets.find((target) => target.rId === rId),
      sourceArchive: info.sourceArchive,
      sourceSlideNumber: info.sourceSlideNumber,
      sourcePath: info.sourcePath,
    });

    const charts = [
      ...nested('c:chart', info.target?.subtype === 'chart'),
      ...nested('cx:chart', info.target?.subtype === 'chartEx'),
    ];
    if (charts.length) {
      const targets = await Chart.getAllOnSlide(info.sourceArchive, relsPath);
      for (const element of charts) {
        const part = partOf(targets, element.getAttribute('r:id'));
        if (!part.target) continue;
        const chart = new Chart(part, targetType);
        await chart.prepare(targetTemplate, targetNumber);
        element.setAttribute('r:id', chart.createdRid);
      }
    }

    const diagrams = nested('dgm:relIds', info.type === ElementType.Diagram);
    if (diagrams.length) {
      const targets = await Diagram.getAllOnSlide(info.sourceArchive, relsPath);
      for (const element of diagrams) {
        const part = partOf(targets, element.getAttribute('r:dm'));
        if (!part.target) continue;
        const diagram = new Diagram(part, targetType);
        await diagram.prepare(targetTemplate, targetNumber);
        diagram.setRelIds(element);
      }
    }

    if (info.mode === 'append') {
      const isImage = info.type === ElementType.Image;
      await Image.copyRelationshipsOf(
        shape,
        targetTemplate,
        targetNumber,
        isImage,
      );
      if (!isImage) {
        await HyperlinkProcessor.copyMultipleHyperlinks(
          root,
          info.sourceArchive,
          relsPath,
          targetTemplate.archive,
          PptPaths.partRels(targetType, targetNumber),
        );
      }
    }

    info.sourceElement = root;
  }

  private async runAction(
    shape: IShapeAction,
    mode: ShapeActionMode,
  ): Promise<void> {
    const targetTemplate = this.host.targetTemplate;
    const targetNumber = this.host.targetNumber;

    switch (mode) {
      case 'append':
        await shape.append(targetTemplate, targetNumber);
        break;
      case 'modify':
        await shape.modify(targetTemplate, targetNumber);
        break;
      case 'remove':
        await shape.remove(targetTemplate, targetNumber);
        break;
    }
  }

  /**
   * Resolves a queued import to its source element and analyzed type.
   */
  async getElementInfo(importElement: ImportElement): Promise<ImportedElement> {
    const host = this.host;
    // The host's own source template is not necessarily registered with
    // Automizer.templates: a master or layout modified in place has the
    // root template as its source.
    const template =
      importElement.presName === host.sourceTemplate.name
        ? host.sourceTemplate
        : host.root.getTemplate(importElement.presName);

    const slideNumber =
      importElement.mode === 'append'
        ? host.getSlideNumber(template, importElement.slideNumber)
        : importElement.slideNumber;

    // Shapes are appended from loaded slides to a slide, master or layout;
    // a modified or removed shape lives on the host's own part type
    // (slide, slideMaster or slideLayout).
    const onOwnPart =
      importElement.mode !== 'append' && host.targetType !== 'slide';

    const sourcePath = onOwnPart
      ? PptPaths.part(host.targetType, slideNumber)
      : PptPaths.slide(slideNumber);

    const sourceRelPath = onOwnPart
      ? PptPaths.partRels(host.targetType, slideNumber)
      : PptPaths.slideRels(slideNumber);

    const sourceArchive = template.archive;
    const useCreationIds =
      template.useCreationIds === true && template.creationIds !== undefined;

    const { sourceElement, selector, mode } = await this.findElementOnSlide(
      importElement.selector,
      sourceArchive,
      sourcePath,
      useCreationIds,
    );

    if (!sourceElement) {
      const message = `Can't find element on slide ${slideNumber} in ${importElement.presName} (selector: ${JSON.stringify(
        importElement.selector,
      )})`;
      if (host.presentation.params.continueOnError === true) {
        log.warn(message);
        return;
      }
      throw new ElementNotFoundError(message, {
        selector:
          typeof importElement.selector === 'string'
            ? importElement.selector
            : JSON.stringify(importElement.selector),
        file: sourcePath,
      });
    }

    const appendElementParams = await analyzeElement(
      sourceElement,
      sourceArchive,
      sourceRelPath,
    );

    return {
      mode: importElement.mode,
      name: selector,
      selector: XmlSlideHelper.getSelector(sourceElement),
      hasCreationId: mode === 'findByElementCreationId',
      sourceArchive,
      sourceSlideNumber: slideNumber,
      sourcePath,
      sourceElement,
      callback: importElement.callback,
      target: appendElementParams.target,
      type: appendElementParams.type,
      continueOnError: host.presentation.params.continueOnError === true,
    };
  }

  /**
   * Finds an element on a source slide by creationId and/or name.
   */
  async findElementOnSlide(
    selector: FindElementSelector,
    sourceArchive: IArchive,
    sourcePath: string,
    useCreationIds: boolean,
  ): Promise<ElementOnSlide> {
    const strategies: FindElementStrategy[] = [];
    if (typeof selector === 'string') {
      if (useCreationIds) {
        strategies.push({
          mode: 'findByElementCreationId',
          selector: selector,
        });
      }
      strategies.push({
        mode: 'findByElementName',
        selector: selector,
      });
    } else {
      if (selector.creationId) {
        strategies.push({
          mode: 'findByElementCreationId',
          selector: selector.creationId,
        });
      }

      strategies.push({
        mode: 'findByElementName',
        selector: selector.name,
        nameIdx: selector.nameIdx,
      });
    }

    for (const findElement of strategies) {
      const mode = findElement.mode;

      const sourceElement = await XmlHelper[mode](
        sourceArchive,
        sourcePath,
        findElement.selector,
        findElement.nameIdx,
      );

      if (sourceElement) {
        return { sourceElement, selector: findElement.selector, mode };
      }
    }

    return { sourceElement: undefined, selector: JSON.stringify(selector) };
  }
}
