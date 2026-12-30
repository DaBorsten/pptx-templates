import fs from 'fs';
import path from 'path';

/*
 * State at module level outlives a render and is shared by concurrent
 * Automizer instances (AGENTS.md, "No module-level state"). Every `let`,
 * `var` and every Map, Set, WeakMap, WeakSet or WeakRef made at module
 * level must be listed here with the reason it is safe. ALL_CAPS names are
 * constants by convention and not listed.
 *
 * Before adding an entry, check: is it keyed by an object that never
 * changes, or by a document together with its change counter? Can one
 * render see what another put there? Is it bounded? A cache needs a test
 * that renders twice, and a weak one a test with forced garbage
 * collection (helpers/gc.ts).
 */
const ALLOWED: Record<string, string> = {
  'classes/content-type-registry.ts:nextRelIdByRelsDoc':
    'weak, by the output rels document',
  'classes/content-type-registry.ts:listElementsByPresentationDoc':
    'weak, by the output presentation document',
  'extensions/element-lists/index.ts:lists':
    'weak, by document, checked against its change counter',
  'extensions/limits/xml-part.ts:known': 'weak, by loaded JSZip object',
  'extensions/master-ids/index.ts:inOrder': 'weak, by loaded JSZip object',
  'extensions/media-checksum/index.ts:checksums':
    'weak, by loaded JSZip object',
  'extensions/template-logic/budget.ts:budgets': 'weak, by archive',
  'extensions/template-logic/expression.ts:templateFunctions':
    'weak, by function object',
  'extensions/template-logic/expression.ts:templateObjects':
    'weak, by the object made',
  'extensions/template-logic/expression.ts:budget':
    'set only during a synchronous evaluate() and restored after it',
  'extensions/template-logic/renderer.ts:expressions':
    'weak, by document node',
  'extensions/template-logic/renderer.ts:elementCounts':
    'weak, by document node',
  'extensions/template-render/prune.ts:loadedRelations':
    'weak, by loaded JSZip object',
  'extensions/template-render/prune.ts:withoutSlideLinks':
    'weak, by loaded JSZip object',
  'extensions/template-render/template-cache.ts:templates':
    'the template cache, compared byte by byte on every render',
  'extensions/template-render/template-cache.ts:files':
    'the template cache, compared byte by byte on every render',
  'extensions/template-render/template-cache.ts:byContent':
    'the template cache, compared byte by byte on every render',
  'extensions/template-render/template-cache.ts:recent':
    'the template cache, bounded by MAX_TEMPLATES and MAX_KEPT_XML',
  'extensions/template-render/zip-pack.ts:crcChecked':
    'weak, by the data of a loaded JSZip object',
  'extensions/template-render/zip-pack.ts:tables': 'CRC tables, made once',
  'extensions/text-flow/flow.ts:continuedFrom': 'weak, by document node',
  'extensions/text-flow/fonts.ts:infoCache':
    'contents of font files, which do not change while a process runs',
  'extensions/text-flow/fonts.ts:faceCache':
    'contents of font files, which do not change while a process runs',
  'extensions/text-flow/fonts.ts:systemFontFiles':
    'system font folders, listed once per process',
  'extensions/text-flow/fonts.ts:byteFontCache': 'weak, by font bytes',
  'helper/archive/jszip-fast-read.browser.ts:parts':
    'weak, by JSZip object',
  'helper/archive/jszip-fast-read.browser.ts:keptReads':
    'weak, by JSZip object',
  'helper/archive/jszip-fast-read.browser.ts:texts': 'weak, by JSZip object',
  'helper/archive/jszip-fast-read.ts:writtenData': 'weak, by JSZip object',
  'helper/archive/jszip-fast-read.ts:loadedText': 'weak, by JSZip object',
  'helper/archive/jszip-fast-read.ts:loadedBytes': 'weak, by JSZip object',
  'helper/archive/jszip-fast-read.ts:keptReads': 'weak, by JSZip object',
  'helper/layout-index.ts:indexByRoot': 'weak, by root template',
  'helper/xml-helper.ts:relativeRels': 'weak, by document',
  'helper/xml-nodes.ts:noChildren': 'an empty list, made once',
  'helper/xml-nodes.ts:byName': 'a fact about the installed xmldom',
  'helper/xml-serializer.ts:fallbackSerializer': 'stateless, made once',
  'helper/xmldom-sax-patch.ts:applied': 'the patch is applied once',
};

const src = path.join(__dirname, '../src');
const STATE =
  /^(?:export\s+)?(?:(?:let|var)\s+(\w+)|const\s+(\w+)\b[^=]*=\s*new\s+(?:Weak)?(?:Map|Set|Ref)\b)/;

const sources = (dir: string): string[] =>
  fs.readdirSync(dir, { withFileTypes: true }).flatMap((entry) => {
    const file = path.join(dir, entry.name);
    if (entry.isDirectory()) return entry.name === 'vendor' ? [] : sources(file);
    return /\.ts$/.test(entry.name) && !/^dev/.test(entry.name) ? [file] : [];
  });

test('module-level state is listed with its reason', () => {
  const found = sources(src).flatMap((file) =>
    fs
      .readFileSync(file, 'utf8')
      .split('\n')
      .map((line) => STATE.exec(line))
      .filter((match) => match && !/^[A-Z0-9_]+$/.test(match[1] ?? match[2]))
      .map(
        (match) =>
          `${path.relative(src, file).split(path.sep).join('/')}:${match[1] ?? match[2]}`,
      ),
  );
  expect(found.filter((key) => !ALLOWED[key])).toEqual([]);
  // entries whose state is gone
  expect(Object.keys(ALLOWED).filter((key) => !found.includes(key))).toEqual(
    [],
  );
});
