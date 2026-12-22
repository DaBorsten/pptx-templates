# Adding a new `modify.*` helper

A helper that isn't exported, tested and documented is invisible.

1. **Implement** it in `src/extensions/<feature>/`, curried:
   `(params) => (element: XmlElement): void => {}`. Import upstream internals;
   create nodes through `helper/xml-elements.ts` where a factory fits.
2. **Reuse the vocabulary** in `types/modify-types.ts` and `shape-types.ts`
   (`Color`, `Border`, `TextStyle`, `ShapeCoordinates`, …).
3. **Wire** it in `src/extensions/index.ts`: add it to `extensionModifiers` and
   export new public types. Don't edit `src/index.ts`.
4. **Test** it in `__tests__/<feature>.test.ts`, asserting on the output XML
   (see [testing.md](./testing.md)).
5. **Document** it in `docs/<feature>.md`; register a new page in
   `website/sidebars.ts` and `tools/ai-instructor/template.md`; run
   `bun run docs:ai`. Add a `CHANGELOG.md` entry under `## [Unreleased]`.

Pitfalls:

- The element usually isn't there (inherited from theme/master/style). Handle
  both modifying and creating it.
- Scope lookups: `getElementsByTagName('a:ln')` on `p:sp` also finds lines in
  `a:rPr`. Get `p:spPr` first, then its direct children.
- Units differ: EMU for geometry and line width (1 pt = 12700, 1 cm = 360000),
  1/60000° rotation, 1/100 pt font size, 1/1000 % percentages. Document the unit
  of each parameter.
