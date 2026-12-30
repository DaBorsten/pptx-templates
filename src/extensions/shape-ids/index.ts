import { elementsByTagName, shapeProperties } from '../../helper/xml-find';
import type { XmlDocument, XmlElement } from '../../types/xml-types';

/** Ends of a connector, naming the shapes they are glued to by id. */
const CONNECTIONS = ['a:stCxn', 'a:endCxn'];

/** New ids stay below: the next one after a huge id would be out of range. */
const MAX_ID = 0x7fffffff;

/**
 * Gives the shapes of `element` whose id is taken on `slide` a free one:
 * the ids of a slide are unique. Connectors inside the element follow.
 */
export const useFreeShapeIds = (
  slide: XmlDocument,
  element: XmlElement,
): void => {
  const idOf = (el: XmlElement) => Number(el.getAttribute('id'));
  const taken = new Set(shapeProperties(slide).map(idOf));
  const own = shapeProperties(element);
  if (!own.some((el) => taken.has(idOf(el)))) return;

  const used = new Set([...taken, ...own.map(idOf)]);
  let next = 1;
  for (const id of used) if (id < MAX_ID) next = Math.max(next, id);
  // by old id: both forms of an mc:AlternateContent share one
  const renamed = new Map<number, string>();
  for (const el of own) {
    const id = idOf(el);
    if (!taken.has(id)) continue;
    if (!renamed.has(id)) {
      do next = next < MAX_ID ? next + 1 : 1;
      while (used.has(next));
      renamed.set(id, String(next));
    }
    el.setAttribute('id', renamed.get(id));
  }
  for (const el of CONNECTIONS.flatMap((tag) =>
    elementsByTagName(element, tag),
  )) {
    if (renamed.has(idOf(el))) el.setAttribute('id', renamed.get(idOf(el)));
  }
};
