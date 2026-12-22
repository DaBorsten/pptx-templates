import { FileHelper } from '../helper/file-helper';
import { PptPaths } from '../helper/ppt-paths';
import { XmlHelper } from '../helper/xml-helper';
import { XmlRelationshipHelper } from '../helper/xml-relationship-helper';
import IArchive from '../interfaces/iarchive';
import { XmlDocument, XmlElement } from '../types/xml-types';
import type HasShapes from './has-shapes';

const REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const REL_TYPE_MODERN_COMMENTS =
  'http://schemas.microsoft.com/office/2018/10/relationships/comments';
const CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.presentationml.';

/** By local name: the prefix of a namespace is up to the program. */
const elementsOf = (xml: XmlDocument, name: string): XmlElement[] =>
  Array.from(xml.getElementsByTagNameNS('*', name));

/**
 * Copies the comments of a slide and their authors.
 *
 * A comment names its author by an id of `ppt/commentAuthors.xml` and is
 * numbered per author, both are local to a presentation. Modern (threaded)
 * comments are left out: they are anchored to the ids their slide and shapes
 * have in the source presentation.
 */
export class SlideCommentsCopier {
  constructor(private host: HasShapes) {}

  async copySlideComments(): Promise<void> {
    const { sourceArchive, targetArchive, targetRelsPath, targetTemplate } =
      this.host;

    await XmlHelper.removeIf({
      archive: targetArchive,
      file: targetRelsPath,
      tag: 'Relationship',
      clause: (_xml, rel) =>
        rel.getAttribute('Type') === REL_TYPE_MODERN_COMMENTS,
    });

    const [relationship] =
      await XmlRelationshipHelper.getTargetsByRelationshipType(
        targetArchive,
        targetRelsPath,
        REL_TYPE + 'comments',
      );
    if (!relationship) {
      return;
    }

    const targetPath = PptPaths.comments(
      targetTemplate.incrementCounter('comments'),
    );

    await FileHelper.zipCopy(
      sourceArchive,
      PptPaths.resolveTarget('ppt/slides/', relationship.file),
      targetArchive,
      targetPath,
    );
    relationship.updateTargetValue(
      PptPaths.relativeTarget('ppt/slides/', targetPath),
    );
    await this.appendContentType(targetPath, 'comments+xml');

    const comments = await XmlHelper.getXmlFromArchive(
      targetArchive,
      targetPath,
    );
    await this.updateAuthors(comments);
    XmlHelper.writeXmlToArchive(targetArchive, targetPath, comments);
  }

  /** Gives every comment its author's id and a new index in the output. */
  private async updateAuthors(comments: XmlDocument): Promise<void> {
    const { sourceArchive, targetArchive } = this.host;
    const sourcePath = await this.getAuthorsPath(sourceArchive);
    const sourceAuthors = sourcePath
      ? await XmlHelper.getXmlFromArchive(sourceArchive, sourcePath)
      : undefined;
    const targetPath =
      (await this.getAuthorsPath(targetArchive)) ??
      (await this.createAuthors());
    const targetAuthors = await XmlHelper.getXmlFromArchive(
      targetArchive,
      targetPath,
    );

    const authorById = new Map<string, XmlElement>();
    const getAuthor = (id: string): XmlElement => {
      if (!authorById.has(id)) {
        const source = this.getAuthorElements(sourceAuthors).find(
          (author) => author.getAttribute('id') === id,
        );
        authorById.set(id, this.findOrAppendAuthor(targetAuthors, source));
      }
      return authorById.get(id);
    };

    const newIndexes = new Map<string, string>();
    const key = (element: XmlElement) =>
      `${element.getAttribute('authorId')}:${element.getAttribute('idx')}`;
    const update = (element: XmlElement, idx: string) => {
      const author = getAuthor(element.getAttribute('authorId'));
      element.setAttribute('authorId', author.getAttribute('id'));
      element.setAttribute('idx', idx);
    };

    // the parents of replies first: they are found by the ids of the source
    const parents = elementsOf(comments, 'parentCm').map((element) => ({
      element,
      key: key(element),
    }));

    for (const comment of elementsOf(comments, 'cm')) {
      const author = getAuthor(comment.getAttribute('authorId'));
      const idx = String((Number(author.getAttribute('lastIdx')) || 0) + 1);
      author.setAttribute('lastIdx', idx);
      newIndexes.set(key(comment), idx);
      update(comment, idx);
    }
    parents.forEach((parent) =>
      update(
        parent.element,
        newIndexes.get(parent.key) ?? parent.element.getAttribute('idx'),
      ),
    );

    XmlHelper.writeXmlToArchive(targetArchive, targetPath, targetAuthors);
  }

  private getAuthorElements(authors?: XmlDocument): XmlElement[] {
    return authors ? elementsOf(authors, 'cmAuthor') : [];
  }

  private findOrAppendAuthor(
    authors: XmlDocument,
    source?: XmlElement,
  ): XmlElement {
    const elements = this.getAuthorElements(authors);
    const name = source?.getAttribute('name') ?? '';
    const initials = source?.getAttribute('initials') ?? '';
    const existing = elements.find(
      (author) =>
        author.getAttribute('name') === name &&
        author.getAttribute('initials') === initials,
    );
    if (existing) {
      return existing;
    }

    const nextId =
      Math.max(-1, ...elements.map((a) => Number(a.getAttribute('id')) || 0)) +
      1;
    const list = authors.documentElement;
    const author = authors.createElementNS(
      list.namespaceURI,
      list.prefix ? `${list.prefix}:cmAuthor` : 'cmAuthor',
    );
    author.setAttribute('id', String(nextId));
    author.setAttribute('name', name);
    author.setAttribute('initials', initials);
    author.setAttribute('lastIdx', '0');
    author.setAttribute('clrIdx', String(nextId));
    return list.appendChild(author) as XmlElement;
  }

  private async getAuthorsPath(archive: IArchive): Promise<string | undefined> {
    const [target] = await XmlRelationshipHelper.getTargetsByRelationshipType(
      archive,
      PptPaths.presentationRels,
      REL_TYPE + 'commentAuthors',
    );
    return target && PptPaths.resolveTarget('ppt/', target.file);
  }

  private async createAuthors(): Promise<string> {
    const { targetArchive, contentTypes } = this.host;
    await targetArchive.write(
      PptPaths.commentAuthors,
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<p:cmAuthorLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>',
    );
    await XmlHelper.append(
      XmlRelationshipHelper.createRelationshipChild(
        targetArchive,
        PptPaths.presentationRels,
        {
          Id: await contentTypes.getNextPresentationRelId(targetArchive),
          Type: REL_TYPE + 'commentAuthors',
          Target: PptPaths.relativeTarget('ppt/', PptPaths.commentAuthors),
        },
      ),
    );
    await this.appendContentType(PptPaths.commentAuthors, 'commentAuthors+xml');
    return PptPaths.commentAuthors;
  }

  private async appendContentType(path: string, type: string): Promise<void> {
    await XmlHelper.append(
      XmlHelper.createContentTypeChild(this.host.targetArchive, {
        PartName: PptPaths.partName(path),
        ContentType: CONTENT_TYPE + type,
      }),
    );
  }
}
