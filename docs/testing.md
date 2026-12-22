---
title: Testing and Validation Tools
description: The test suite, the Docker-based OOXML schema validator (validate:pptx), and visual regression via pptx-thumbnailer.
---

The repository ships with a layered test system that goes beyond unit tests: every archive written by a test is invariant-checked, all templates and outputs can be validated against the OOXML schema, and curated decks are rendered and pixel-diffed against committed baselines. These tools live in the [repository](https://github.com/DaBorsten/pptx-templates) (`tools/`), not in the npm package — clone the repo to use them (see [Getting started](./getting-started.md#as-a-cloned-repository)).

## Unit and integration tests

```
bun run test
bun run test-coverage
```

Tests are integration-style: they build a real presentation from `__tests__/pptx-templates/`, write it to `__tests__/pptx-output/`, and assert on the result — including XML-level assertions via the `expectXml` helper (`__tests__/helpers/expect-xml.ts`).

Two gates run automatically inside `bun run test`:

- **Archive invariants**: every archive any test writes is validated on the fly — referenced relationships resolve, all parts are covered by `[Content_Types].xml`, the slide list is intact, all XML is well-formed. If this fails your test, the change produced a broken deck.
- **Documented examples compile**: every fenced TypeScript block in this documentation, the README and AI-INSTRUCTOR.md is typechecked (`__tests__/docs-examples.test.ts`), so the docs cannot drift from the actual API.

## OOXML schema validation (`validate:pptx`)

```
bun run validate:pptx
```

Validates **all template and output .pptx files** with the [Open XML SDK](https://github.com/dotnet/Open-XML-SDK), packaged in a Docker image (`tools/validate-pptx/`) so you need Docker only — no .NET on your machine. CI runs it as the `validate-pptx` job; new schema errors fail the gate.

`tools/validate-pptx/allowlist.json` holds baseline template noise plus documented library bugs. Never add an allowlist entry to silence an error your own change introduced — removing an entry belongs to the fix for it.

This validator is also a great debugging tool when PowerPoint offers to *repair* an output file: it usually names the exact part and element that violates the schema. See [Troubleshooting](./troubleshooting.md).

## Visual regression (`test:visual`)

```
bun run test:visual
```

Renders curated golden decks (`__tests__/visual/*.deck.ts`) to PNGs through a pinned [pptx-thumbnailer](https://www.npmjs.com/package/pptx-thumbnailer) container (`tools/render-pptx/`, Docker only) and perceptually diffs each slide against the committed baselines in `__tests__/visual-baselines/`. CI runs it as the `visual-regression` job and uploads actual+diff PNGs on failure.

Good to know:

- It is a **change detector, not a correctness oracle** — the renderer is LibreOffice-based, and LibreOffice fidelity is not PowerPoint fidelity. Never conclude PowerPoint-correctness from green pixels alone.
- On an *intended* visual change, regenerate the baselines in the same PR so the reviewer sees the before/after images:

  ```
  UPDATE_BASELINES=1 bun run test:visual
  ```

- The suite is deliberately small: a handful of curated decks of 1–5 slides, using fonts shipped in the renderer image. Changing anything in `tools/render-pptx/Dockerfile` (base digest, thumbnailer version, fonts) invalidates all baselines — regenerate them in the same PR.

## Looking at a deck (`render`)

```
bun run render __tests__/pptx-output/<file>.pptx [more.pptx …] [--width 1280]
```

Renders every slide of any deck to `__tests__/render-output/<file>/slide-<n>.png` with the same container as the visual regression, so you (or your AI agent) can inspect a generated deck without PowerPoint. Same caveat: LibreOffice is not PowerPoint.

## Contributing

New features need a test with a template .pptx — prefer reusing the existing templates in `__tests__/pptx-templates/` over adding new binaries. If you are contributing with the help of an AI agent, point it at [AGENTS.md](https://github.com/DaBorsten/pptx-templates/blob/main/AGENTS.md) in the repo root; the full rule set for the test tiers is in [contributing/testing.md](https://github.com/DaBorsten/pptx-templates/blob/main/contributing/testing.md).
