# REVIEW.md — Reviewing a change to pptx-templates

For human and AI reviewers. AGENTS.md has the rules a change must follow;
this file says how to check that it does. A review reports findings, it
changes nothing in the checkout.

## Procedure

1. **Read the claims first.** List what the change says about itself: the
   `CHANGELOG.md` entry, its FORK.md rows ("same output", "same content"),
   the PR text, comments that say why. Every claim is a finding to confirm
   or refute.
2. **Confirm claims by running code, not by reading it.** A claim of equal
   output gets a script that renders both ways and compares. A claim of
   speed gets a measurement (see "Performance"). A fast path or cache gets a
   counter or breakpoint that shows it is taken.
3. **Read the code the diff touches, not only the diff.** Callers, the
   other platform twin (`.browser.ts`), the tests that should have changed.
4. **Try to break each new test.** Revert the fix or disable the fast path
   locally (and restore it): the test must fail. A test that stays green
   tests nothing.
5. **Report** each finding with `file:line`, the problem, a concrete
   failure scenario (input, then wrong result) and a fix. Mark what you
   reproduced and what you only suspect. Say what you did not check.

Use two reviewers of different models when the change is large: they find
different things.

## What to look for

### Inputs as PowerPoint writes them

Test decks made by Automizer or JSZip are already normalized. A fast path
that compares text or bytes must be checked against the original templates
in `__tests__/pptx-templates/`:

- CRLF after the XML declaration (PowerPoint) versus LF (the serializer).
- UTF-16 parts, a byte order mark, upper-case extensions (`.PNG`), part
  names that differ only in case, absolute targets (`/ppt/media/…`).
- Stored and deflated entries, data descriptors, zip comments.

### Template bytes are untrusted

Everything read from a template can be wrong or hostile: sizes, CRCs,
offsets, counts, names, relationship targets. Code that copies a value from
the template into the output (a CRC, a compressed stream) must check it
first, or the output inherits the fault. Code that writes a binary format
must check every value against the width of its field (`setUint16` cuts
silently; `Buffer.writeUInt16LE` throws).

### Caches and kept state

For every cache, map or memo the change adds:

- **Key:** what makes two entries the same? Can a stale entry match (an
  object that changes, a document edited since, a buffer edited in place)?
- **Lifetime:** who keeps the entry alive, and who drops it? Does one call
  with a temporary object (a copy of a buffer) evict an entry still in use?
  Weak caches need a test with forced garbage collection
  (`__tests__/helpers/gc.ts`), holding the cached object only weakly.
- **Bound:** what limits its size in a server that renders for weeks?
- **Sharing:** can one render or Automizer instance see what another put
  there? Module-level state must be listed in
  `__tests__/module-state.test.ts`; check that its reason is true.

### Cost

- Work per element inside a loop over elements: spreading or copying an
  array or map per step, `indexOf`/`includes` on a growing list, a regex over
  the whole text per match. Thousands of parts, slides or rows are normal.
- Input a template controls (nesting, repetition, long names) must not make
  the time or memory grow faster than the input.

### Merged code

After an upstream merge or a resolved conflict, check that both sides
survived: an upstream fix (a new check, an `await`, a renamed helper) is
easily lost in the hand-merged side.

## Security

Scope and threat model are in SECURITY.md. Three inputs come from outside:
the **template** (a crafted ZIP or XML, hostile with `untrustedTemplate`),
the **data** passed to `renderDeck` (often user input), and **fonts and
pictures** from data or options. For every change that reads one of them,
ask what an attacker controls and what the worst result is: code run,
files read or written, a deck that carries an attack on to its reader,
or a process blocked or out of memory.

### Template input

- **Zip:** sizes, counts and CRCs from the zip are claims, not facts. A part
  is checked against `limits` (`xmlPartSize`, `xmlTotalSize`, `totalSize`,
  `entries`) before it is inflated or parsed, also when its name does not
  end in `.xml`. Inflation stops at the declared size.
- **Paths:** a part name or relationship target with `../`, a leading `/`,
  a drive letter or a backslash must not leave the package, nor the folder
  in `fs` mode (extraction to disk).
- **XML:** no DTDs, external entities or processing instructions that do
  something; an encoding declaration must match the bytes (UTF-7 hid a
  link). Deep nesting must not overflow the stack.
- **Active content:** a new way to carry macros, OLE objects, linked files,
  external relationships, ActiveX or add-ins must be found by
  `checkTemplate` and refused by `untrustedTemplate`. A check that is passed
  by renaming a part, changing case or adding a BOM is no check.
- **Copied content:** what is copied from a template into the output
  (relationships, hyperlinks, embedded parts) is checked the way the
  template's own parts are.

### Template logic

Tags and expressions in a template are code written by whoever wrote the
template.

- No way to `constructor`, `__proto__`, `prototype`, globals, `Function` or
  `eval`, through any syntax (computed members, optional chains, methods of
  built-ins, getters on data).
- Every loop, call and output is charged to `limits.evaluationSteps` and
  `limits.evaluationOutput`, also functions a template defines and that
  run later (callbacks, `toString`, `then`), and built-ins whose cost grows
  with their input (`includes`, `split`, `repeat`, `join`, spreading).
- Self-referencing data (`a = [a, a]`) and huge numbers do not run away.
- `flow()` respects `limits.flowPages`.

### Data into the deck

- **Text:** data is written as text, never as markup. Check escaping of
  `<`, `&` and quotes, and that control characters XML 1.0 forbids are
  removed: one of them makes the deck unreadable.
- **HTML** (`{{HTML}}`, `htmlToMultiText`): only the supported tags become
  formatting; `style`, `script` and unknown tags never reach the XML.
- **Links:** every scheme goes through `link-scheme`
  (`DEFAULT_LINK_SCHEMES`); no `javascript:`, `file:`, `vbscript:` or UNC
  path by default, also not after percent-decoding, with whitespace or in
  mixed case.
- **Pictures and fonts:** dimensions and sizes are bounded before
  decoding; a broken file is an error, not a hang.

### Process

- Errors do not leak paths, template content or data of another render.
- Nothing is cached across renders that a later render with other data
  can see (see "Caches and kept state").
- A new runtime dependency: reachable vulnerabilities, install scripts,
  maintenance. It belongs in `package.json` only if the gain is large.

## OOXML correctness

PowerPoint is stricter than LibreOffice and much stricter than JSZip. A
deck it repairs or refuses is a bug, even when every test passes. The
rules are in AGENTS.md ("Conventions and gotchas") and
contributing/testing.md; check in particular:

- **Child order:** new or moved children of `a:pPr`, `a:rPr`, `p:spPr`,
  `c:dLbls` and other containers in schema order
  (`XmlHelper.insertInSchemaOrder`, `sortChildrenBySchema`).
- **Relationships:** a copied slide, layout, master or element keeps no
  relationship to a part that was not copied, and brings every part it
  refers to (pictures, charts and their workbooks, diagrams, notes,
  comments, ink, media, hyperlinks) from the template it came from. Test
  with default options; `assertRelatedContents` hides gaps.
- **Numbers and ids:** part numbers from `incrementCounter()`, new
  relationship ids `rId<n>-created`, slide ids unique and from 256 to
  2147483647, master and layout ids unique and from 2147483648 on. Test
  with a re-loaded output as the next root.
- **Content types:** every part has one (Default by extension or
  Override), extensions in any case, no Override for a removed part.
- **Names:** part names compare without case; a target can be absolute or
  percent-encoded.
- **Presentation:** `p:sldIdLst`, `p:sldMasterIdLst` and notes masters
  match the parts that exist; hidden and removed slides leave no dangling
  links (`p:sldId`, hyperlinks to slides, custom shows).
- **Charts:** the chart XML and its embedded workbook agree (series,
  categories, cell references, `calcChain.xml` removed when cells change).
- **Text:** each `a:p` keeps its structure (`a:pPr`, runs, `a:endParaRPr`
  last); an empty text body has one `a:p`.

Package invariants (`helpers/setup-pptx-invariants.ts`) catch many of these
in every test. For changes to the output structure, run
`bun run validate:pptx` and `bun run test:visual` (Docker), and if in doubt
`bun run check:powerpoint`; name the output file a human should open.

## Performance changes

A change that claims speed is measured against `main`, on a deck saved as
PowerPoint saves it:

1. Build `main` in a separate worktree (link `node_modules`), then
   `node tools/fork/bench-browser.mjs --baseline` there and copy
   `__tests__/browser-output/baseline.js` into this checkout.
2. Here: `bun run build`, `node tools/fork/bench-browser.mjs`, then
   `node tools/fork/run-bench-chrome.mjs` (headless Chrome; set `CHROME` if
   it is not found). For Node: `tools/fork/bench-node.mjs`.
3. Every case must be faster or the slowdown explained. The numbers in
   `CHANGELOG.md` come from this run. Run twice: a single run is noisy.
4. Check that the fast path is taken in the benchmark deck, not only in a
   test deck.
