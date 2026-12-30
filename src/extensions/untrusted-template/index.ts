import type { Buffer } from 'buffer';
import JSZip from 'jszip';
import { posix } from 'path';
import { SaxesParser } from 'saxes';
import { readFastAsync } from '../../helper/archive/jszip-fast-read';
import { encodingOf, hasXmlName, isXmlPart } from '../limits/xml-part';
import { assertLinkScheme, startWithLinkSchemes } from '../link-scheme';

/**
 * renderDeck checks what the data adds (link schemes, escaping), but keeps
 * everything the template brings: the template is the root of the output.
 * For a template from an untrusted source (an upload), `untrustedTemplate`
 * rejects it when it holds anything that acts when the deck is opened or
 * clicked. Each kind can be allowed on its own (`allow`).
 *
 * Rejecting instead of removing: a removed relationship leaves references
 * in the XML, and PowerPoint offers a repair.
 */

/** What `untrustedTemplate` checks for; each can be allowed. */
export type TemplateFeature =
  /** VBA projects, a macro-enabled content type, key map customizations. */
  | 'macros'
  /** ActiveX controls. */
  | 'activeX'
  /** OLE objects and other embedded documents on slides (charts keep theirs). */
  | 'oleObjects'
  /** A template the deck is attached to (usually a path on a share). */
  | 'attachedTemplate'
  /**
   * Files the deck loads from elsewhere when opened: linked pictures, linked
   * OLE objects, chart workbooks. A UNC path among them sends the Windows
   * credentials of whoever opens the deck.
   */
  | 'linkedFiles'
  /** Hyperlinks of the template whose scheme `allowedLinkSchemes` lacks. */
  | 'links'
  /**
   * Click actions that start programs, run macros or open files
   * (`ppaction://program`, `macro`, `ole`, `hlinkfile`, `hlinkpres`).
   */
  | 'actions'
  /**
   * Office add-ins (web extensions): a task pane can open with the deck and
   * run code from a catalog the template names, also on a share.
   */
  | 'webExtensions'
  /** A DTD, which OOXML does not allow. */
  | 'dtd';

export type UntrustedTemplateOptions = {
  /** Kinds of content to keep instead of rejecting. Default: none. */
  allow?: TemplateFeature[];
};

/** One thing `untrustedTemplate` found. */
export type TemplateFinding = {
  feature: TemplateFeature;
  /** The part it is in, e.g. `ppt/slides/_rels/slide2.xml.rels`. */
  part: string;
  detail: string;
};

const FEATURES: TemplateFeature[] = [
  'macros',
  'activeX',
  'oleObjects',
  'attachedTemplate',
  'linkedFiles',
  'links',
  'actions',
  'webExtensions',
  'dtd',
];

const MACRO_TYPES = /\/(vbaProject|vbaData|wordVbaData|keyMapCustomizations)$/i;
const ACTIVEX_TYPES = /\/(control|activeXControl|activeXControlBinary)$/i;
const OLE_TYPE = /\/oleObject$/i;
// embedded documents: charts keep their workbook so, slides an OLE object
const PACKAGE_TYPE = /\/package$/i;
const ATTACHED_TEMPLATE_TYPE = /\/attachedTemplate$/i;
const WEB_EXTENSION_TYPES = /\/(webextension|webextensiontaskpanes)$/i;
const HYPERLINK_TYPE = /\/hyperlink$/i;
const MACRO_PARTS = /(^|\/)(vbaProject|vbaData)(\.|$)/i;
const ACTIVEX_PARTS = /(^|\/)activeX[^/]*(\.|\/|$)/i;
// jumps inside the deck, playing embedded media; everything else starts or
// opens something
const SAFE_ACTIONS =
  /^ppaction:\/\/(noaction|media|hlinksldjump|hlinkshowjump(\?.*)?|customshow(\?.*)?)$/i;

/** The part a `.rels` part belongs to: `a/_rels/b.xml.rels` → `a/b.xml`. */
const sourceOf = (rels: string): string =>
  posix.join(
    posix.dirname(posix.dirname(rels)),
    posix.basename(rels).replace(/\.rels$/, ''),
  );

/** What kind of content a relationship brings, or undefined if harmless. */
const featureOfRelationship = (
  attributes: Record<string, string>,
  ofChart: boolean,
  allowedLinkSchemes: string[],
): { feature: TemplateFeature; detail: string } | undefined => {
  const { Type: type = '', Target: target = '', TargetMode } = attributes;
  const external = TargetMode === 'External';
  if (MACRO_TYPES.test(type)) return { feature: 'macros', detail: target };
  if (ACTIVEX_TYPES.test(type)) return { feature: 'activeX', detail: target };
  if (ATTACHED_TEMPLATE_TYPE.test(type)) {
    return { feature: 'attachedTemplate', detail: target };
  }
  if (WEB_EXTENSION_TYPES.test(type)) {
    return { feature: 'webExtensions', detail: `Office add-in ${target}` };
  }
  if (!external) {
    if (OLE_TYPE.test(type)) return { feature: 'oleObjects', detail: target };
    if (PACKAGE_TYPE.test(type) && !ofChart) {
      return { feature: 'oleObjects', detail: `embedded document ${target}` };
    }
    return undefined;
  }
  if (!HYPERLINK_TYPE.test(type)) {
    return { feature: 'linkedFiles', detail: `linked file ${target}` };
  }
  try {
    // not what another render running in the browser allows
    startWithLinkSchemes([], () =>
      assertLinkScheme(target, allowedLinkSchemes),
    );
    return undefined;
  } catch (error) {
    return { feature: 'links', detail: (error as Error).message };
  }
};

const DECLARED_ENCODING =
  /^<\?xml(?=\s)[^<>]*?\sencoding\s*=\s*["']([^"'<>]*)["']/;
// Encodings in which every ASCII byte is that character.
const PICTURE_ENCODING = /^(us-ascii|iso-8859-\d+|windows-125\d)$/i;

/** Stops the parser at the root element. */
const ROOT = Symbol('root');

/** The name of the root element; '' if there is none. */
const rootOf = (xml: string): string => {
  let root = '';
  const parser = new SaxesParser({ xmlns: false });
  parser.on('opentagstart', ({ name }) => {
    root = name;
    throw ROOT;
  });
  try {
    parser.write(xml).close();
  } catch (error) {
    if (error !== ROOT) return '';
  }
  return root;
};

/** Whether `xml` is a picture: SVG files often have a DTD, which is harmless. */
const isSvg = (xml: string): boolean => /^(\w+:)?svg$/.test(rootOf(xml));

/** The text of an XML part; undefined for a picture or what is no XML. */
const readXml = async (
  file: JSZip.JSZipObject,
): Promise<string | undefined> => {
  // the original bytes: read as UTF-8 text, UTF-16 would be lost
  const bytes =
    ((await readFastAsync(file, 'nodebuffer', false)) as Buffer | undefined) ??
    (await file.async('uint8array'));
  const encoding = encodingOf(bytes);
  const named = hasXmlName(file.name);
  const start = new TextDecoder(
    encoding === 'utf-8' ? 'latin1' : encoding,
  ).decode(bytes.subarray(0, bytes.indexOf(0x3e) + 1)); // to the first '>'
  const declared = DECLARED_ENCODING.exec(
    start.replace(/^\xef\xbb\xbf/, ''),
  )?.[1];
  // A parser that follows the declaration would read other markup than the
  // checks below: UTF-7 can hide a relationship in a comment.
  if (
    declared !== undefined &&
    !(encoding === 'utf-8' ? /^utf-8$/i : /^utf-16(le|be)?$/i).test(declared)
  ) {
    if (!named && PICTURE_ENCODING.test(declared)) {
      if (isSvg(new TextDecoder('latin1').decode(bytes))) return undefined;
    }
    throw new Error(
      `${file.name}: the declared encoding ${declared} is not that of ` +
        `the part (${encoding})`,
    );
  }
  let xml: string;
  try {
    xml = new TextDecoder(encoding, { fatal: true }).decode(bytes);
  } catch (error) {
    // binary data that happens to start like XML
    if (!named && declared === undefined) return undefined;
    throw error;
  }
  if (named) return xml;
  return isSvg(xml) ? undefined : xml;
};

/**
 * Whether `part` is a chart. By its content: a layout may be called
 * `ppt/charts/chart1.xml`. Part names are compared without regard to case,
 * so every part of that name must be one.
 */
const isChart = async (
  parts: Map<string, JSZip.JSZipObject[]>,
  part: string,
): Promise<boolean> => {
  const files = parts.get(part.toLowerCase()) ?? [];
  for (const file of files) {
    const root = rootOf((await readXml(file)) ?? '');
    if (!/^([^:]+:)?chartSpace$/.test(root)) return false;
  }
  return files.length > 0;
};

/** Everything in the template that `allow` does not list. */
export const findTemplateRisks = async (
  zip: JSZip,
  options: UntrustedTemplateOptions = {},
  allowedLinkSchemes: string[] = [],
): Promise<TemplateFinding[]> => {
  const allowed = new Set(options.allow ?? []);
  const unknown = [...allowed].filter((f) => !FEATURES.includes(f));
  if (unknown.length) {
    throw new Error(
      `untrustedTemplate.allow: unknown ${unknown.join(', ')} (known: ${FEATURES.join(', ')})`,
    );
  }
  const findings: TemplateFinding[] = [];
  const found = (feature: TemplateFeature, part: string, detail: string) => {
    if (!allowed.has(feature)) findings.push({ feature, part, detail });
  };
  const names = Object.keys(zip.files).filter((name) => !zip.files[name].dir);
  const parts = new Map<string, JSZip.JSZipObject[]>();
  for (const name of names) {
    const same = parts.get(name.toLowerCase());
    if (same) same.push(zip.files[name]);
    else parts.set(name.toLowerCase(), [zip.files[name]]);
  }
  for (const name of names) {
    if (MACRO_PARTS.test(name)) found('macros', name, 'VBA project');
    if (ACTIVEX_PARTS.test(name)) found('activeX', name, 'ActiveX control');
    if (!(await isXmlPart(zip.files[name]))) continue;
    const xml = await readXml(zip.files[name]);
    if (xml === undefined) continue;
    if (/<!DOCTYPE/i.test(xml)) {
      found('dtd', name, 'DTD');
      if (!allowed.has('dtd')) continue;
    }
    const relationships = /\.rels$/i.test(name);
    const types = name === '[Content_Types].xml';
    // Attribute names cannot contain character references. Skip parsing
    // ordinary slides with no action attributes. Not by a pattern for the
    // attribute: xmldom, which reads the part later, accepts it without
    // white space before it.
    if (xml.includes('\0')) throw new Error(name + ': invalid XML encoding');
    if (!relationships && !types && !xml.includes('action')) continue;
    // read only for what may be an embedded document; a type written with
    // character references does not count as a chart's
    const ofChart =
      relationships &&
      /\/package["']/i.test(xml) &&
      (await isChart(parts, sourceOf(name)));
    // A DOM for an unused part with many small tags can exceed the heap.
    // SAX retains only the open elements and resolves XML references for us.
    const parser = new SaxesParser({ fileName: name, xmlns: false });
    if (/\.vml$/i.test(name)) {
      // Legacy VML can embed HTML with unclosed void elements such as <br>.
      parser.on('error', (error) => {
        if (
          !/unexpected close tag|unclosed tag:|unmatched closing tag:/.test(
            error.message,
          )
        )
          throw error;
      });
    }
    parser.on('opentag', ({ name: qname, attributes }) => {
      const local = qname.slice(qname.lastIndexOf(':') + 1);
      if (types && (local === 'Default' || local === 'Override')) {
        const type = attributes.ContentType ?? '';
        if (/macroEnabled|vbaProject/i.test(type)) found('macros', name, type);
        if (/activeX/i.test(type)) found('activeX', name, type);
        if (/oleObject/i.test(type)) found('oleObjects', name, type);
      } else if (relationships && local === 'Relationship') {
        const risk = featureOfRelationship(
          attributes,
          ofChart,
          allowedLinkSchemes,
        );
        if (risk) found(risk.feature, name, risk.detail);
      } else {
        const value = attributes.action;
        if (value && !SAFE_ACTIONS.test(value)) {
          found('actions', name, 'action ' + value);
        }
      }
    });
    parser.write(xml).close();
  }
  return findings;
};

/** Throws, listing everything found, unless findTemplateRisks finds nothing. */
export const assertSafeTemplate = async (
  zip: JSZip,
  options: UntrustedTemplateOptions = {},
  allowedLinkSchemes: string[] = [],
): Promise<void> => {
  const findings = await findTemplateRisks(zip, options, allowedLinkSchemes);
  if (!findings.length) return;
  throw new Error(
    'untrusted template: ' +
      findings.map((f) => `${f.part}: ${f.detail} (${f.feature})`).join('; ') +
      '. Allow a kind with untrustedTemplate: { allow: [...] } if you trust it.',
  );
};
