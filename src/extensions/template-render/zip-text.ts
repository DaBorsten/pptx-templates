import JSZip from 'jszip';
import { readFastAsync } from '../../helper/archive/jszip-fast-read';
import { encodingOf, isXmlPart, notXml } from '../limits/xml-part';

/**
 * The text of an XML part of `zip`, or undefined if there is none: what
 * `zip.file(name)?.async('string')` returns. A part loaded from the file
 * and unchanged since is inflated with Node's zlib right away (readFast);
 * JSZip inflates in JavaScript and waits a macrotask per part, which adds
 * up for the many small parts renderDeck reads. Throws for a loaded part
 * that is not XML.
 */
export const readText = async (
  zip: JSZip,
  name: string,
): Promise<string | undefined> => {
  const file = zip.file(name);
  if (!file) return undefined;
  const data = (file as unknown as { _data: unknown })._data;
  if (typeof data === 'string') {
    // set as text (zip.file(name, string)); JSZip returns it as it is
    if (!(file as unknown as { _dataBinary?: boolean })._dataBinary) {
      return data;
    }
  }
  if (!(await isXmlPart(file))) throw notXml(name);
  return (
    ((await readFastAsync(file, 'string')) as string | undefined) ??
    file.async('string')
  );
};

/**
 * readText for a part that may be in UTF-16, which has a byte order mark:
 * read as UTF-8, its bytes become replacement characters. '' if there is no
 * such part.
 */
export const readDecoded = async (
  zip: JSZip,
  name: string,
): Promise<string> => {
  const text = await readText(zip, name);
  if (!text?.startsWith('\ufffd')) return text ?? '';
  const bytes = await zip.file(name).async('uint8array');
  return new TextDecoder(encodingOf(bytes)).decode(bytes);
};
