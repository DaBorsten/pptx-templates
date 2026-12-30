import { ElementNotFoundError } from '../errors';
import { Modification, ModificationTags } from '../types/modify-types';
import StringIdGenerator from './cell-id-helper';
import { GeneralHelper } from './general-helper';
import { XmlHelper } from './xml-helper';
import XmlElements, {
  C_DLBLS_CHILD_ORDER,
  C_SER_CHILD_ORDER,
} from './xml-elements';
import { XmlDocument, XmlElement } from '../types/xml-types';
import { log } from './logger';

export default class ModifyXmlHelper {
  root: XmlDocument | XmlElement;
  templates: { [key: string]: XmlElement };
  /** Elements by parent and tag name, only while `cached()` runs. */
  private lists?: Map<XmlDocument | XmlElement, Map<string, XmlElement[]>>;

  constructor(root: XmlDocument | XmlElement) {
    this.root = root;
    this.templates = {};
  }

  /**
   * Keep the elements found by tag name while `callback` runs. xmldom walks
   * the whole subtree for each lookup, which makes a loop over many rows or
   * points quadratic.
   *
   * Elements that `modify()` creates are taken into account. A `modify`
   * callback must not add or remove elements that a later modification looks
   * up again through the same parent.
   */
  cached(callback: () => void): void {
    this.lists = new Map();
    try {
      callback();
    } finally {
      this.lists = undefined;
    }
  }

  private find(parent: XmlDocument | XmlElement, tag: string): XmlElement[] {
    const known = this.lists?.get(parent)?.get(tag);
    if (known) {
      return known;
    }
    let found = XmlHelper.collectionToArray(parent.getElementsByTagName(tag));
    if (parent.nodeName === 'c:dLbls' && tag !== 'c:dLbl') {
      // the labels of single points come first, but are not the series' own
      found = found.filter((e) => !XmlHelper.getClosestParent('c:dLbl', e));
    }
    if (this.lists) {
      if (!this.lists.has(parent)) {
        this.lists.set(parent, new Map());
      }
      this.lists.get(parent).set(tag, found);
    }
    return found;
  }

  /**
   * Forget the lists that `added`, a new element or the parent of new
   * elements, made incomplete: those of its ancestors, for the tags in it.
   */
  private forget(added: XmlDocument | XmlElement): void {
    if (!this.lists) {
      return;
    }
    const tags = new Set([(added as XmlElement).tagName]);
    XmlHelper.collectionToArray(added.getElementsByTagName('*')).forEach(
      (element) => tags.add(element.tagName),
    );
    let node = added;
    while (node) {
      const lists = this.lists.get(node);
      if (lists) {
        tags.forEach((tag) => lists.delete(tag));
      }
      node = node.parentNode as XmlElement;
    }
  }

  modify(tags: ModificationTags, root?: XmlDocument | XmlElement): void {
    root = root || this.root;

    for (const tag in tags) {
      const modifier = tags[tag] as Modification;

      if (modifier.all) {
        this.modifyAll(tag, modifier, root);
      }

      if (modifier.collection) {
        const modifies = GeneralHelper.arrayify(modifier.collection);
        const collection = root.getElementsByTagName(tag);
        Object.values(modifies).forEach((modifyXml) => modifyXml(collection));
        return;
      }

      const index = modifier.index || 0;
      const isRequired =
        modifier.isRequired !== undefined ? modifier.isRequired : true;

      const element =
        modifier.matchIdx !== undefined
          ? this.assertElementByIdx(tag, root, modifier)
          : this.assertElement(
              this.find(root, tag),
              index,
              tag,
              root,
              modifier,
            );

      if (element === false) {
        const target =
          modifier.matchIdx !== undefined
            ? tag + '@c:idx:' + modifier.matchIdx
            : tag + '@index:' + index;
        if (isRequired === true) {
          log.warn('Could not assert required tag: ' + target);
        } else {
          log.debug('Skipped modification of absent optional tag: ' + target);
        }
      } else {
        if (modifier.modify) {
          const modifies = GeneralHelper.arrayify(modifier.modify);
          Object.values(modifies).forEach((modifyXml) =>
            modifyXml(element as XmlElement),
          );
        }

        if (modifier.children) {
          this.modify(modifier.children, element as XmlElement);
        }
      }
    }
  }

  modifyAll(
    tag: string,
    modifier: Modification,
    root: XmlDocument | XmlElement,
  ): void {
    const elements = Array.from(root.getElementsByTagName(tag));
    elements.forEach((element) => {
      this.modify(modifier.children, element as XmlElement);
    });
  }

  assertElement(
    collection: XmlElement[],
    index: number,
    tag: string,
    parent: XmlDocument | XmlElement,
    modifier: Modification,
  ): XmlDocument | XmlElement | boolean {
    if (!collection[index]) {
      if (modifier.isRequired === false) {
        // "Modify if present, never create": absence is a regular no-op.
        return false;
      }

      if (collection[collection.length - 1] === undefined) {
        this.createElement(parent, tag);
        this.forget(parent);
      } else {
        const lastSibling = collection[collection.length - 1];

        let sourceSibling = lastSibling;
        const template = this.getFromIndexTemplate(
          collection,
          tag,
          parent,
          modifier,
        );
        if (template) {
          sourceSibling = template;
        } else if (modifier.fromPrevious && collection[index - 1]) {
          sourceSibling = collection[index - 1];
        }

        if ((!sourceSibling || modifier.forceCreate) && this.templates[tag]) {
          sourceSibling = this.templates[tag];
        }

        const newChild = sourceSibling.cloneNode(true) as XmlElement;

        XmlHelper.insertAfter(newChild, lastSibling);
        this.forget(newChild);
        if (this.lists && !newChild.getElementsByTagName(tag).length) {
          // the new last element of the tag: no need to search again
          collection.push(newChild);
          this.lists.get(parent).set(tag, collection);
        }
      }
    }

    const element = this.find(parent, tag)[index];

    if (element) {
      this.templates[tag] =
        this.templates[tag] || (element.cloneNode(true) as XmlElement);
      return element;
    }

    return false;
  }

  /**
   * Resolve the target among a tag's elements by the value of their
   * `<c:idx val="…"/>` child instead of by sibling position — the correct
   * addressing for sparse chart collections (`c:dPt`, `c:dLbl`), where one
   * element exists per *explicitly styled* point and `c:idx` names the
   * category. See `Modification.matchIdx`.
   *
   * A missing element is created — cloned from the clean `fromIndex`
   * template when given, built as a minimal shell otherwise — stamped with
   * the requested idx and inserted so ascending `c:idx` order is kept.
   */
  assertElementByIdx(
    tag: string,
    parent: XmlDocument | XmlElement,
    modifier: Modification,
  ): XmlElement | false {
    const matchIdx = modifier.matchIdx;
    const collection = this.find(parent, tag);

    const idxValues = collection.map((element) => {
      const [idx] = this.find(element, 'c:idx');
      return idx ? Number(idx.getAttribute('val')) : NaN;
    });
    const position = idxValues.indexOf(matchIdx);
    if (position !== -1) {
      return collection[position];
    }

    if (modifier.isRequired === false) {
      return false;
    }

    const template = this.getFromIndexTemplate(
      collection,
      tag,
      parent,
      modifier,
    );
    const newElement = template
      ? (template.cloneNode(true) as XmlElement)
      : this.buildElement(parent, tag);

    if (!newElement) {
      return false;
    }

    const idx = newElement.getElementsByTagName('c:idx').item(0);
    if (!idx) {
      return false;
    }
    idx.setAttribute('val', String(matchIdx));

    const next = idxValues.findIndex((value) => value > matchIdx);
    const successor = collection[next];

    if (successor) {
      successor.parentNode.insertBefore(newElement, successor);
    } else if (collection.length > 0) {
      XmlHelper.insertAfter(newElement, collection[collection.length - 1]);
    } else {
      const order = tag === 'c:dLbl' ? C_DLBLS_CHILD_ORDER : C_SER_CHILD_ORDER;
      XmlHelper.insertInSchemaOrder(parent as XmlElement, newElement, order);
    }
    this.forget(newElement);
    collection.splice(successor ? next : collection.length, 0, newElement);
    this.lists?.get(parent).set(tag, collection);

    return newElement;
  }

  /**
   * A clean clone of `collection[fromIndex]`, taken before that element got
   * modified, so subsequent clones start from the original state. Cached per
   * parent context: each c:dLbls within a different c:ser gets its own
   * template.
   */
  getFromIndexTemplate(
    collection: XmlElement[],
    tag: string,
    parent: XmlDocument | XmlElement,
    modifier: Modification,
  ): XmlElement | null {
    if (
      modifier.fromIndex === undefined ||
      modifier.fromIndex === null ||
      !collection[modifier.fromIndex]
    ) {
      return null;
    }
    const parentId = (parent as XmlElement).tagName || 'root';
    const parentIndex = this.getParentIndex(parent as XmlElement);
    const fromIndexKey =
      parentId +
      '[' +
      parentIndex +
      ']:' +
      tag +
      ':fromIndex:' +
      modifier.fromIndex;
    if (!this.templates[fromIndexKey]) {
      this.templates[fromIndexKey] = collection[modifier.fromIndex].cloneNode(
        true,
      ) as XmlElement;
    }
    return this.templates[fromIndexKey];
  }

  /**
   * Index of `element` among all elements of its tag name in the whole
   * document — a stable identifier for the template cache key, so equally
   * named parents in different subtrees (e.g. the c:dLbls of each c:ser)
   * do not collide.
   */
  getParentIndex(element: XmlElement): number {
    const scope = element.ownerDocument || element.parentNode;
    if (!scope) return 0;
    const siblings = this.find(scope as XmlElement, element.tagName);
    return Math.max(siblings.indexOf(element), 0);
  }

  /**
   * Build a detached minimal element for `tag`, or null when the tag is not
   * supported. Unlike `createElement`, insertion is left to the caller.
   */
  buildElement(
    parent: XmlDocument | XmlElement,
    tag: string,
  ): XmlElement | null {
    switch (tag) {
      case 'c:dPt':
        return new XmlElements(parent).buildDataPoint();
      case 'c:dLbl':
        return new XmlElements(parent).buildDataPointLabel();
    }
    return null;
  }

  createElement(parent: XmlDocument | XmlElement, tag: string): boolean {
    switch (tag) {
      case 'a:t':
        new XmlElements(parent).text();
        return true;
      case 'c:dPt':
        new XmlElements(parent).dataPoint();
        return true;
      case 'c:spPr':
        new XmlElements(parent).shapeProperties();
        return true;
      case 'a:ln':
        new XmlElements(parent).plainLine();
        return true;
      case 'c:dLbls':
        new XmlElements(parent).dataPointLabels();
        return true;
      case 'c:dLbl':
        new XmlElements(parent).dataPointLabel();
        return true;
      case 'c:pt':
        return new XmlElements(parent).point();
      case 'cx:pt':
        return new XmlElements(parent).extPoint();
      case 'a:txBody':
        new XmlElements(parent).tableCellTextBody();
        return true;
      case 'a:tcPr':
        new XmlElements(parent).tableCellProperties();
        return true;
      case 'a:lnL':
      case 'a:lnR':
      case 'a:lnT':
      case 'a:lnB':
        new XmlElements(parent).tableCellBorder(tag);
        return true;
    }
    return false;
  }

  static getText = (element: XmlElement): string => {
    return element.firstChild.textContent;
  };

  static value =
    (value: number | string, index?: number) =>
    (element: XmlElement): void => {
      const valueElement = element.getElementsByTagName('c:v');
      if (!valueElement.length) {
        XmlHelper.dump(element);
        throw new ElementNotFoundError('Unable to set value @index: ' + index, {
          selector: 'c:v',
        });
      }

      const text = XmlHelper.sanitizeText(value);
      if (valueElement[0].firstChild) {
        valueElement[0].firstChild.textContent = text;
      } else {
        // <c:v/>, e.g. a null value written by an earlier run
        valueElement[0].appendChild(element.ownerDocument.createTextNode(text));
      }
      if (index !== undefined) {
        element.setAttribute('idx', String(index));
      }
    };

  static textContent =
    (value: number | string) =>
    (element: XmlElement): void => {
      element.textContent = XmlHelper.sanitizeText(value);
    };
  static attribute =
    (attribute: string, value: string | number) =>
    (element: XmlElement): void => {
      if (value != undefined)
        element.setAttribute(attribute, XmlHelper.sanitizeAttr(value));
    };

  static removeAttribute =
    (attribute: string) =>
    (element: XmlElement): void => {
      element.removeAttribute(attribute);
    };

  static booleanAttribute =
    (attribute: string, state: boolean | undefined) =>
    (element: XmlElement): void => {
      if (state === undefined) return;
      element.setAttribute(attribute, state === true ? '1' : '0');
    };

  static range =
    (series: number, length?: number) =>
    (element: XmlElement): void => {
      const range = element.firstChild.textContent;
      element.firstChild.textContent = XmlHelper.sanitizeText(
        StringIdGenerator.setRange(range, series, length),
      );
    };
}
