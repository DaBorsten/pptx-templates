import JSZip from 'jszip';
import { posix } from 'path';
import { assertLinkScheme } from '../link-scheme';
import { readText } from '../template-render/zip-text';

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

const attribute = (tag: string, name: string): string | undefined => {
  const match = new RegExp(`\\s${name}\\s*=\\s*("([^"]*)"|'([^']*)')`).exec(
    tag,
  );
  if (!match) return undefined;
  return (match[2] ?? match[3])
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&');
};

/** The part a `.rels` part belongs to: `a/_rels/b.xml.rels` → `a/b.xml`. */
const sourceOf = (rels: string): string =>
  posix.join(
    posix.dirname(posix.dirname(rels)),
    posix.basename(rels).replace(/\.rels$/, ''),
  );

/** What kind of content a relationship brings, or undefined if harmless. */
const featureOfRelationship = (
  tag: string,
  source: string,
  allowedLinkSchemes: string[],
): { feature: TemplateFeature; detail: string } | undefined => {
  const type = attribute(tag, 'Type') ?? '';
  const target = attribute(tag, 'Target') ?? '';
  const external = attribute(tag, 'TargetMode') === 'External';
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
    const xml = (await readText(zip, name)) ?? '';
    if (/<!DOCTYPE/i.test(xml)) found('dtd', name, 'DTD');
    if (name === '[Content_Types].xml') {
      for (const [tag] of xml.matchAll(
        /<(?:\w+:)?(?:Default|Override)\b[^>]*>/g,
      )) {
        const type = attribute(tag, 'ContentType') ?? '';
        if (/macroEnabled|vbaProject/i.test(type)) found('macros', name, type);
        if (/activeX/i.test(type)) found('activeX', name, type);
        if (/oleObject/i.test(type)) found('oleObjects', name, type);
      }
      continue;
    }
    if (name.endsWith('.rels')) {
      const source = sourceOf(name);
      for (const [tag] of xml.matchAll(/<(?:\w+:)?Relationship\b[^>]*>/g)) {
        const risk = featureOfRelationship(tag, source, allowedLinkSchemes);
        if (risk) found(risk.feature, name, risk.detail);
      }
      continue;
    }
    for (const [, , double, single] of xml.matchAll(
      /\saction\s*=\s*("([^"]*)"|'([^']*)')/g,
    )) {
      const value = (double ?? single).replace(/&amp;/g, '&');
      if (value && !SAFE_ACTIONS.test(value)) {
        found('actions', name, `action ${value}`);
      }
    }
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
