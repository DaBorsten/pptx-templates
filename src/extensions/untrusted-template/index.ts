import type { Buffer } from 'buffer';
import JSZip from 'jszip';
import { posix } from 'path';
import { SaxesParser } from 'saxes';
import { readFastAsync } from '../../helper/archive/jszip-fast-read';
import { assertLinkScheme } from '../link-scheme';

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
  'dtd',
];

const MACRO_TYPES = /\/(vbaProject|vbaData|wordVbaData|keyMapCustomizations)$/i;
const ACTIVEX_TYPES = /\/(control|activeXControl|activeXControlBinary)$/i;
const OLE_TYPE = /\/oleObject$/i;
// embedded documents: charts keep their workbook so, slides an OLE object
const PACKAGE_TYPE = /\/package$/i;
const ATTACHED_TEMPLATE_TYPE = /\/attachedTemplate$/i;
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
  source: string,
  allowedLinkSchemes: string[],
): { feature: TemplateFeature; detail: string } | undefined => {
  const { Type: type = '', Target: target = '', TargetMode } = attributes;
  const external = TargetMode === 'External';
  if (MACRO_TYPES.test(type)) return { feature: 'macros', detail: target };
  if (ACTIVEX_TYPES.test(type)) return { feature: 'activeX', detail: target };
  if (ATTACHED_TEMPLATE_TYPE.test(type)) {
    return { feature: 'attachedTemplate', detail: target };
  }
  if (!external) {
    if (OLE_TYPE.test(type)) return { feature: 'oleObjects', detail: target };
    if (PACKAGE_TYPE.test(type) && !/^ppt\/charts\//.test(source)) {
      return { feature: 'oleObjects', detail: `embedded document ${target}` };
    }
    return undefined;
  }
  if (!HYPERLINK_TYPE.test(type)) {
    return { feature: 'linkedFiles', detail: `linked file ${target}` };
  }
  try {
    assertLinkScheme(target, allowedLinkSchemes);
    return undefined;
  } catch (error) {
    return { feature: 'links', detail: (error as Error).message };
  }
};

// Decode the original bytes before any lossy UTF-8 conversion of UTF-16 parts.
const readXml = async (file: JSZip.JSZipObject): Promise<string> => {
  const bytes =
    ((await readFastAsync(file, 'nodebuffer', false)) as Buffer | undefined) ??
    (await file.async('uint8array'));
  const encoding =
    bytes[0] === 0xff && bytes[1] === 0xfe
      ? 'utf-16le'
      : bytes[0] === 0xfe && bytes[1] === 0xff
        ? 'utf-16be'
        : 'utf-8';
  return new TextDecoder(encoding, { fatal: true }).decode(bytes);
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
  for (const name of names) {
    if (MACRO_PARTS.test(name)) found('macros', name, 'VBA project');
    if (ACTIVEX_PARTS.test(name)) found('activeX', name, 'ActiveX control');
    if (!/\.(xml|rels|vml)$/i.test(name)) continue;
    const xml = await readXml(zip.files[name]);
    if (/<!DOCTYPE/i.test(xml)) {
      found('dtd', name, 'DTD');
      if (!allowed.has('dtd')) continue;
    }
    const relationships = /\.rels$/i.test(name);
    const types = name === '[Content_Types].xml';
    // Attribute names cannot contain character references. Skip parsing
    // ordinary slides with no action attributes.
    if (xml.includes('\0')) throw new Error(name + ': invalid XML encoding');
    if (!relationships && !types && !/\saction\s*=/.test(xml)) continue;
    const source = relationships ? sourceOf(name) : '';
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
          source,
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
