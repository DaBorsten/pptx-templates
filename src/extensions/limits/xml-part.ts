import type JSZip from 'jszip';
import { readPrefix } from '../../helper/archive/jszip-fast-read';

const XML_NAME = /\.(xml|rels|vml)$/i;

/** Whether a part is XML by its name. */
export const hasXmlName = (name: string): boolean => XML_NAME.test(name);

// Bytes as characters (latin1): UTF-8, UTF-16LE, UTF-16BE, each with or
// without byte order mark. A start of nothing but white space counts too.
const XML_START = [
  /^(?:\xef\xbb\xbf)?[ \t\r\n]*(?:<(?:[?!A-Za-z_:\xc3-\xf4]|$)|$)/,
  /^(?:\xff\xfe)?(?:[ \t\r\n]\0)*(?:<(?:\0|$)|$)/,
  /^(?:\xfe\xff)?(?:\0[ \t\r\n])*(?:\0<|$)/,
  // Nothing but a start that ends within a byte order mark or a UTF-16
  // character: a crafted deflate stream hands out as little as one byte.
  /^(?:\xef\xbb?|\xff|\xfe|(?:\xff\xfe)?(?:[ \t\r\n]\0)*[ \t\r\n]|(?:\xfe\xff)?(?:\0[ \t\r\n])*\0)$/,
];

// What each of them starts with: most pictures are ruled out at once
const FIRST_BYTES = [0x3c, 0x20, 0x09, 0x0d, 0x0a, 0x00, 0xef, 0xff, 0xfe];

const known = new WeakMap<JSZip.JSZipObject, Promise<boolean>>();

const startsAsXml = async (file: JSZip.JSZipObject): Promise<boolean> => {
  let bytes: Uint8Array | undefined;
  try {
    bytes = await readPrefix(file);
  } catch {
    return false; // corrupt: nothing can read it
  }
  if (!bytes) return true; // empty, or written by this library
  if (bytes.length && !FIRST_BYTES.includes(bytes[0])) return false;
  const start = String.fromCharCode(...bytes.subarray(0, 1024));
  return XML_START.some((pattern) => pattern.test(start));
};

/**
 * Whether a part of a loaded zip can be parsed as XML: by its name, or
 * because it starts as XML. The name proves nothing: a relationship can make
 * PowerPoint and this library parse `layout2.dat` or `layout2.png`.
 */
export const isXmlPart = async (file: JSZip.JSZipObject): Promise<boolean> => {
  if (hasXmlName(file.name)) return true;
  let result = known.get(file);
  if (!result) {
    result = startsAsXml(file);
    known.set(file, result);
  }
  return result;
};

/**
 * The error for a part read as XML that isXmlPart does not count as XML.
 * xmldom skips text before the root element, so parsing it would evade the
 * limits and the checks of untrustedTemplate.
 */
export const notXml = (name: string): Error =>
  new Error(`${name}: not XML, but used as an XML part`);

const XML_TEXT = /^\ufeff?[ \t\r\n]*(?:<[?!A-Za-z_:\u00c0-\ufffc]|$)/;

/** isXmlPart for the text of a part that was extracted to disk. */
export const isXmlText = (name: string, text: string): boolean =>
  hasXmlName(name) || XML_TEXT.test(text);

/** The encoding of an XML part by its byte order mark. */
export const encodingOf = (
  bytes: Uint8Array,
): 'utf-8' | 'utf-16le' | 'utf-16be' => {
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return 'utf-16le';
  return bytes[0] === 0xfe && bytes[1] === 0xff ? 'utf-16be' : 'utf-8';
};

/**
 * The text of an XML part, by its byte order mark. The declaration of a
 * UTF-16 part becomes UTF-8, which is what the text is written back as.
 */
export const decodeXml = (bytes: Uint8Array): string => {
  const encoding = encodingOf(bytes);
  const text = new TextDecoder(encoding).decode(bytes);
  return encoding === 'utf-8'
    ? text
    : text.replace(
        /^(<\?xml\s[^<>]*?\sencoding\s*=\s*)(["'])[^"'<>]*\2/,
        '$1"UTF-8"',
      );
};
