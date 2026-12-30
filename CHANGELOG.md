# Changelog

All notable changes to this project are documented here. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/); versions follow
semver, with the pre-1.0 convention that **breaking changes bump the minor**.

## [Unreleased]

## [0.8.0] - 2026-12-30

### Changed

- `Object.assign`, `freeze`, `seal` and `preventExtensions` in a template
  (possible only if you pass `Object` or the function in) take only an object
  or list written in the template. Write `Object.assign({}, user, extra)`
  instead of `Object.assign(user, extra)`.
- Browser: while an `Automizer` with `allowedLinkSchemes` runs, another one
  without them no longer gets its schemes, and neither sees its own until the
  other is done, as documented for overlapping renders. In Node nothing
  changes.
- `fs` mode creates missing parent folders of `baseDir`; it failed with
  `ENOENT`.
- `renderDeck` rejects a template with a part that cannot be unpacked, and
  names the part. It copied the damaged part before. Checking the parts costs
  time with large deflated media: 170 instead of 130 ms for 60 MB. A small
  template takes 0.2 to 0.4 ms longer, only the first time it is rendered.
- Slide links of a template follow their slide: `addSlide()` and `addElement()`
  point them at the first copy of the slide they were made for. If that slide
  was not added, the link keeps its number, and is removed if the output has no
  slide of that number.
- `ModifyCleanupHelper.removeBorder` and `removeBackground` write an explicit
  "no line" and "no fill". Setting only a line weight afterwards does not bring
  the line back; set a color, too.
- `summary.charts` does not count removed charts any more.
- `getParagraphs()` returns every line break as `\n`, also repeated and leading
  ones.
- `modify.htmlToMultiText`, `modify.setMultiText` and `{{HTML}}` keep a theme
  color of the existing text, with its variant (lighter, darker), as
  documented. Such text fell back to the color of the layout.
- A new table border without a `color` is drawn in the theme's text color. It
  was light green.
- `isUnderlined: false` removes an underline; it did nothing.
- The documentation imports the class by its name:
  `import { Automizer } from 'pptx-templates'`. The default import is not the
  class in a native ES module of Node.js; elsewhere it works as before.
- `pptx-templates init --out file.json` without a deck, in a folder with a
  `pptx-templates.json`, exits with 2. It ignored `--out` and completed the
  data files of the config.
- `pptx-templates init` with a config refuses a data file that a link leads out
  of the config's folder.

### Security

- A template that is given `Object` can no longer change it, or your data,
  with `Object.assign`. The change stayed after the render and could break
  later ones.
- `LINK` checks the link it writes. An object that turned into another text
  after the check could write a `file:` link past `untrustedTemplate`.
- `includes`, `indexOf` and `lastIndexOf` on a list count every text they
  compare against the evaluation limits, and `join` is refused before a long
  separator fills the memory. Texts of up to 64 characters, such as ids, and
  texts that differ in their first 64 characters cost no more than before.
- `renderDeck` no longer ships template slides, unrendered and also when
  `slides` left them out, that a layout, a master, SmartArt or the outline view
  links to. Such a link goes to the rendered copy of the slide, or is removed.
- `checkTemplate` and `untrustedTemplate` find click actions written without
  ordinary white space before the attribute (the part is refused as malformed
  XML), and embedded documents of a layout stored in `ppt/charts/`.
- Browser: `renderDeck`, `checkTemplate` and `Automizer` no longer accept link
  schemes that only another `Automizer` running at the same time allows.
- A part with thousands of namespace declarations no longer takes quadratic
  time to write (a 279 KB template blocked for 46 s).
- The data of a chart, SmartArt or embedded object that is removed with
  `removeElement()` leaves the file. The original workbook stayed in the output,
  also with `cleanup: true`, and also when `setChartData` had filled the chart
  with other numbers.
- A font whose thousands of names share the same text is refused at once. A
  file under 1 MB could block the process for seconds or run it out of memory.
- `pptx-templates init` does not write outside the config's folder through a
  link in it.

### Fixed

- A tag split between its two braces is rendered in slides with indented XML;
  it stayed in the text.
- `IMAGE` in a resized group keeps its aspect ratio and has the `width`,
  `height` and `cornerRadius` given in cm.
- Removing a `HIDE-SLIDE` tag that is split across runs no longer moves the
  other text of the notes into one run; line breaks and formatting stay.
- `HIDE-SLIDE` in speaker notes is found when the text is written as CDATA.
- `flow()` works in a loop started by an alias (`{{*batch}}`), also when the
  alias is defined in another text box.
- A paragraph with more than 100,000 runs, or a value with as many lines, no
  longer fails with "Maximum call stack size exceeded", and very long
  paragraphs render in linear time.
- Slides and other parts in UTF-16 are read, as documented; rendering them
  failed with `missing root element`.
- A template whose package parts (`.rels`, `[Content_Types].xml`) use a
  namespace prefix gave a deck without slides, or with most parts missing.
- U+2028, U+2029 and U+0085 in template text became line feeds.
- `renderDeck`, `checkTemplate`, `countFlowPages` and `{{IMAGE}}` accept an
  `ArrayBuffer` of another realm, such as an iframe.
- `renderDeck` writes the right checksum for a part whose checksum in the
  template is wrong.
- `fs` mode: an edited template with the same size and modification time gave
  the old deck. Extracted templates are now told apart by their content.
- `fs` mode: several processes starting with a new `baseDir` failed with
  `EEXIST`, and parallel first runs left temporary copies of the template.
- PowerPoint refused decks made from a template with a custom show or with
  slides listed in its outline view, after `renderDeck`, `removeExistingSlides`
  or `removeSlides()`. `renderDeck` moves custom shows and sections to the
  rendered slides; entries of slides that are gone are removed.
- Sections keep their slides when slides are renumbered or sorted.
- `addElement()` of a shape with one link ignored its callbacks and refused
  link targets that templates may have. Links on mouse-over are copied; their
  relationship was missing, and PowerPoint refused the deck.
- Action buttons ("next slide") can be added, modified and removed.
- `{ name, nameIdx }` changed or removed the first shape of that name instead
  of the n-th.
- Creation ids work as selectors as `getInfo()` and `getAllTextElementIds()`
  return them, without braces. `slide.getElement()` accepts selector objects.
- Asynchronous callbacks on charts are awaited. A rejected one makes `write()`
  fail like any other, or is logged with `continueOnError`; it ended the
  process.
- `addSlide()` copies the pictures of notes pages and, if the root has none,
  the notes master.
- Charts without a relationship part (LibreOffice) no longer make `write()`
  fail.
- `removeElement()` of an OLE object of PowerPoint 2007 failed if source and
  output slide had different numbers.
- Added shapes get a free shape id; connectors in the same element follow.
- No relationships to missing parts stay behind after copying charts and
  SmartArt, or after `cleanup` removed a picture.
- `removeBorder`, `removeBackground` and `removeEffects` work on shapes with a
  theme style, and `removeEffects` keeps a shape's own fill color.
  `clearTextUnderlineToBold` and `clearTextItalicsToBold` leave text alone that
  is not underlined or italic (`u="none"`, `i="0"`).
- `mergeIntoSlideLayout()` lost the position of placeholders with their own
  fill or outline.
- `slide.generate()` works with a PptxGenJS instance that has slides, and on
  slides after an auto-paged table.
- A deck whose slides were all removed is loaded as empty. `write()` returns
  its counts also if nothing was added. Ids of masters and layouts stay in the
  valid range.
- `getParagraphs()` read `u="none"` as underlined and missed `b="true"`.
- `XmlRelationshipHelper` finds the targets of the document it was given;
  `getNamedElements(['p:sp'])` works as documented.
- Slides with hundreds of elements are faster: 800 generated shapes on one
  slide take 0.6 s instead of 2.6 s, `getInfo()` 0.08 s instead of 0.5 s.
- Setting a color replaces the fill of the element. Table borders that were
  switched off, chart series with a gradient and backgrounds with a picture
  got a second fill, which PowerPoint can refuse, and text with an outline had
  its outline colored.
- `setTable`: values, backgrounds and borders of cells without a text body or
  without cell properties are no longer lost. New borders are in schema order.
  The columns fit the table if the first row is shorter than the others.
- `setExtendedChartData` with several series gave all of them the values of
  the last one, and PowerPoint refused the file.
- `setChartData`: the ranges match the workbook if the template's data does
  not start in A1 or its references are relative. A series without a name gets
  its label instead of losing its first category.
- `setChartScatter` and `setChartBubbles` accept `null` as a point, and
  `setExtendedChartData` fills points that are empty in the template.
- `setDataLabelAttributes` and the label style of a series change the labels
  of the series, not that of its first separately formatted point.
- `setChartTitle` replaces the whole title, and no longer renames an axis if
  the chart has no title.
- `setWaterFallColumnTotalToLast(0)` marks the first column, not the last.
- `read.readWorkbookData` returns `null` for cells Excel left out, instead of
  moving the rest of the row to the left, and reads texts of formulas, inline
  texts and errors such as `#N/A` instead of `NaN` or `null`. Large sheets are
  read in linear time. A sheet that leaves out more than 1,000,000 cells is
  refused.
- `replaceText` does not replace tags in the values it inserted, accepts a
  `style` for text without formatting, and takes linear time.
- `setText` removes line breaks and fields of the old text.
- `setBulletList`, `addHyperlink` on an empty text box and `setMultiText` on a
  shape or cell without a text body write valid XML.
- `setPosition` and `updatePosition` skip `undefined` and `NaN`, which broke
  the file, and place the position before the fill.
- `isSuperscript: true` with `isSubscript: false` is superscript.
- `htmlToMultiText` drops spaces after a `<br>` and across tags like a
  browser, and keeps spaces and line breaks in `<pre>`.
- `setAttribute`, `setBulletType` and `bulletChar` remove characters that XML
  does not allow; PowerPoint refused the file.
- `setRelationTargetCover` crops pictures that were never cropped in the
  template, instead of stretching them.
- Modifiers no longer change the color and border objects passed in; frozen
  ones failed.
- `flow()` lost or repeated entries, without a warning, when text around the
  loop takes a line on some slides only (`{{IF flowPage == 1}}` with an intro,
  `{{IF flowPage > 1}}` with "continued"). Each slide is now measured with its
  own text, and with its own number of entries per box.
- `flow()` measures lines that depend on the place of an entry, such as a
  separator inside `{{IF $idx > 0}}`. They ran over the edge of the box, or the
  render failed with a message about paragraphs.
- Two `flow()` lists on a slide that differ only by a space inside quotes
  (`"on hold"`, `"onhold"`) no longer share their entries.
- Text in quotes such as `kpi["Cash flow (EUR)"]` is no `flow()` call.
- `lint` checks `flow()` behind an `{{ALIAS …}}`.
- `lint` and `init` know the entries of `flowContinue(list)` and
  `list.slice(…)`; `init` wrote a text instead of a list.
- `lint --schema` follows all branches of `allOf`, `anyOf` and `oneOf`, and
  `lint` and `usage` the keywords beside a `$ref`. Both reported fields the
  schema allows.
- `usage` with a schema whose branches lead to the same definition no longer
  takes exponential time.
- `lint` finds tags in layouts, masters, charts and SmartArt that PowerPoint
  split into several runs.
- `--watch` with a config file lints again once a data file that was broken or
  missing at the start is fixed, or the first deck appears.
- `render --out` refuses to overwrite the `--data` and `--helpers` files.
- `init -o` and `render -o` on a symbolic link write the file it points to
  instead of replacing the link.
- `--opening-tag` and `--closing-tag` accept a value that starts with a dash,
  such as `-->`.

## [0.7.0] - 2026-12-22

### Changed

- Modifiers that write to a chart's workbook (`setChartData`, …) throw on a
  chart without a readable one (linked data, `.xlsb`, `.bin`), or are logged
  with `continueOnError`; they did nothing without a word. Other callbacks
  now run on such charts, with `undefined` as workbook.
- `addSlide()` leaves out modern (threaded) comments, tags and custom XML
  data, whose parts were never copied.
- **Breaking for TypeScript with `strictNullChecks`:** a cell of the exported
  type `WorkbookData` is `string | number | null`. `read.readWorkbookData`
  returns `null` for an empty cell; check for it before using a value.
- A template tag or expression has at most 10,000 characters.
- SVG pictures count towards `limits.xmlPartSize` and `limits.xmlTotalSize`.

### Security

- The XML limits and `untrustedTemplate` also cover XML parts with another
  name. A layout or notes part called `layout2.dat` or `.png` skipped the size
  limits and the checks for actions and DTDs; 128 KB of template could exhaust
  the memory. Crafted compression that splits the byte order mark does not hide
  such a part.
- A zip's directory is checked before the zip is loaded: number of entries,
  length of all names (16 MB), entries that share a header. 3 MB of zip could
  exhaust the memory, whatever the `limits`.
- `checkTemplate` and `untrustedTemplate` report Office add-ins (web
  extensions, task panes) as the new kind `webExtensions`; keep them with
  `allow: ['webExtensions']`.
- `checkTemplate` and `untrustedTemplate` refuse an XML part that declares
  another encoding than its bytes have. A UTF-7 declaration could hide a
  linked file.
- `renderDeck`: relationship parts with unclosed tags, many unused pictures,
  many removed slide links or unclosed links in a comment no longer take
  quadratic time (1 MB took over a minute).
- Functions written in a template keep the evaluation budget when they are
  called later (`toString`, callbacks kept by the data), and an object with
  its own `then` function is refused. Both could block the process forever.
- Lists that contain each other many times (`a = [a, a]`) are refused before
  they are flattened or turned into text, and `includes`, `indexOf`, `split`,
  `replace` and similar calls count by the size of what they search. A tag of
  a few hundred characters could block the process or take gigabytes. So do
  all built-in functions and operators that read a long list, text, buffer,
  `Map` or `Set`
  (`list.findIndex(''.endsWith, 'x')`, `text.trim()`, `+text`); they read it
  for free.
- `limits.evaluationOutput` counts what is written to the slides: stored
  values inserted repeatedly, and the text and elements a loop repeats.
- List methods in expressions work on lists only.
- Thousands of nested `flow(flow(…` calls in 30 KB of template blocked the
  process for seconds or ran it out of memory, also with `untrustedTemplate`.

### Fixed

- `ModifyPresentationHelper.removeSlides()` removed the wrong slides when
  given several numbers; it and `sortSlides()` no longer change the array
  passed in.
- `cleanup: true` deleted pictures still used by root slides, SmartArt and
  themes, and pictures whose relationship writes their name in another case.
- `addSlide()` copies audio, video, their media parts, HD photos and classic
  comments with their authors. These relationships dangled or pointed at a
  root part of the same name. `assertRelatedContents` no longer mistakes such
  a part for the copy.
- `addSlide()` and `addElement()` of a group copy ink drawings; their
  relationship dangled.
- Imported layouts leave out relationships to custom XML that is not copied.
- `addElement()` of a group brings all its pictures, videos, charts, diagrams
  and links; `modifyElement()` of a group keeps all its charts.
- `addElement()` of an OLE object with a preview picture throws the documented
  error instead of writing a broken file; `modifyElement()` on such an object
  no longer breaks its relationship.
- Picture extensions in upper case (`.PNG`) no longer create a duplicate
  content type, which broke the file.
- Pictures in the theme of an imported master are copied.
- Templates with absolute relationship targets (`/ppt/media/…`) are read
  correctly.
- `modifyMaster()`/`modifyLayout()` resolve SVG pictures and links through the
  master or layout, not the slide with its number.
- Charts keep a `.xlsm`, `.xlsb` or `.bin` workbook.
- `p:sldIdLst` is inserted in schema order in a root without slides.
- `renderDeck` keeps parts whose relationship writes their name in another
  case, and pictures of parts in UTF-16.
- A deck with more than 65,535 parts or 4 GB fails with a clear error instead
  of producing a broken file.
- `EXEC` in a table row with nothing but control tags runs instead of being
  dropped with the row, and an `EXEC` before a `FOR` in the same row runs
  before it. Rows that hold only `EXEC` or `ALIAS` are removed, as documented.
- `errorHandler` and `failFast: false` also cover errors while converting
  `{{HTML}}`, placing an `{{IMAGE}}` and turning a value into text. The
  handler's return value is used for a failed `{{LINK}}`.
- `{{IMAGE}}` in a table row that opens or closes a loop reports that it is
  not supported there, instead of vanishing.
- `user?.name.toUpperCase()` is `undefined` when `user` is missing, instead of
  an error, and `ok?.5:1` is a condition.
- `{{HTML …}}` at the start of a paragraph with text behind it no longer
  leaves an empty paragraph.
- `flow()`: entries that render nothing (an `{{IF}}` in the loop) take no
  room; they made blank slides. A blank line around the loop counts once, not
  per entry.
- `flow()`: an entry too large for every box is left out alone. All entries
  after it were lost as well. The warning names the entries, and `flowRest()`
  lists them.
- `flow()` measures boxes in a resized group at the size they are shown at.
- `flow()` rejects vertical text, text columns and text that does not wrap
  also when the layout sets them.
- `{{HIDE-SLIDE}}` works in Strict OOXML decks; the slide stayed in the
  output.
- The linter reports `flow()` in tables, within a paragraph, over several
  lists in one box and with an invalid number of entries, which `renderDeck`
  rejects.
- `lint`, `usage` and `init` expand patterns such as `decks/*.pptx`
  themselves, for cmd and PowerShell. `lint` counts only the files it could
  read.
- `init` keeps the numbers of an existing data file digit by digit; long ids
  were rounded.
- `render`, `lint`, `usage` and `init` read JSON files that start with a byte
  order mark.
- `setChartData` and the other chart modifiers without categories empty the
  chart; the numbers of the template stayed visible. Label texts taken from
  cells are cut to the number of categories.
- `setDataLabelAttributes` and `style.label` of a series keep the attributes
  that are not given; labels disappeared when only their position or color
  was set.
- A chart value that was `null` in an earlier run can be filled again, and
  `readWorkbookData` returns `null` for empty cells instead of 0 or an error.
- A written chart workbook no longer keeps `calcChain.xml`, which could name
  cells without a formula and made Excel offer a repair.
- Chart workbooks: cells without a value or with a formula take the new
  value, sheet names may contain `!`, and series with the same label get
  unique column names (`Total`, `Total2`).
- Data label suffixes are written in schema order, also with a number format,
  and without control characters, which broke the chart part.
- `setTable` fills cells with an empty `<a:p/>` and expands tables without
  `a16` ids; both failed with a TypeError.
- A cell `background` replaces the fill of the cell; it recolored a border if
  the cell had no fill.
- `htmlToMultiText` and `setMultiText` without text leave one empty paragraph
  instead of an invalid text body. The content of `<style>`, `<script>`,
  `<head>` and `<title>` is skipped.

### Performance

- `usage` and `templateDataUsage` handle schemas that refer to themselves
  several times; these took seconds or ran out of memory.
- `flow()` over a list computed in the tag (`flow(items.map(…))`) is measured
  once per deck, not once per copy of the slide. 800 entries exceeded the
  evaluation budget.
- `setTable` and the chart modifiers take time proportional to the data: a
  table of 800 rows takes 1 instead of 50 seconds, a chart with 800
  categories 0.4 instead of 14.
- `renderDeck` in the browser, median in headless Chrome for a deck with
  31 slides, 7 masters, charts and pictures, saved as PowerPoint saves it:
  19.3 ms instead of 51.3 ms when the template is fetched or read again for
  each render, 17.8 ms instead of 29.2 ms when the same buffer is passed
  again, 47.7 ms instead of 50.5 ms for a template never rendered before.
  In Node, rendering a template again is up to about 30 % faster; the first
  render of a template takes up to about 20 % (a few milliseconds) longer.
- A new buffer with the same bytes finds the template opened before, while
  the buffer it was last rendered from is still in memory.
- A part with the bytes of a compressed part of the template (a copied
  chart, a slide without tags, a master written back unchanged) takes the
  template's compressed bytes instead of a compression stream of its own.
  The deck has the same parts with the same content; its size can differ by
  a fraction of a percent.
- Copies of template parts read before share their compressed bytes;
  pictures of a kept template are hashed once; masters whose layout IDs are
  in order are no longer parsed and written back on every render; the
  relationships of template parts are read once.
- Packing: unchanged parts are recognized by their text, CRC-32 takes
  eight bytes at a time, byte comparisons avoid the copies of the `buffer`
  package, and text set through JSZip no longer waits a macrotask per part.

## [0.6.1] - 2026-12-19

### Security

- `checkTemplate` and `untrustedTemplate` use the event-based XML parser
  `saxes` to check attributes in UTF-8 and BOM-marked UTF-16 parts without
  building a DOM. Character references could hide external files and other
  disallowed content from the checks.
- File-system template caches now distinguish ZIP limits. A previous render
  with looser limits could let a template through.
- XML nested more than 256 levels deep is rejected: with a namespace declared
  on every level, 1.4 MB of it blocked the process for 15 seconds.
- The expression that exhausts a deck's evaluation budget now fails immediately.
  Speaker notes, flow measurement and output share the budget.

### Fixed

- After file-system cleanup, subsequent `write()` calls reuse the first
  completed file. Keep it in place and unchanged until the last write.
- `renderDeck` respects the presentation order after slides are rearranged,
  including slides with Strict OOXML relationships.
  Numeric LINK and HTML targets resolve to output positions even when a
  slide part happens to have the requested number.
- `flow()` counts all pages when the function name contains XML character
  references. IMAGE rejects truncated signatures and zero dimensions while
  allowing padding between JPEG segments.

### Performance

- Browser renders use native raw deflate for reading templates where
  available. Reusing the same template buffer across previews saves ZIP
  loading, XML parsing and compression of unchanged parts.
- `renderDeck` in Node also keeps opened templates, by path or by the `Buffer`
  given: rendering a template again takes about half the time. The 16 used last are
  kept, with up to 4 MiB of XML together.
- OOXML parts are parsed and copied without xmldom's per-node checks, with the
  same result; a template rendered for the first time takes about a quarter
  less time. Other XML still goes through xmldom's parser.
- Expressions are parsed once per deck instead of once per slide.
- At most eight parts per deck are compressed concurrently. Template
  links, HTML links and pictures share one relationship ID counter per render.

## [0.6.0] - 2026-12-11

### Changed

- Breaking: templates above the new default `limits` are refused (raise
  them or set them to `Infinity` for trusted templates); slide numbers in
  `{{LINK}}` and HTML links go to the output slide and fail when it does
  not exist; `IMAGE` refuses sizes and rotations that are not numbers and
  data that is no picture. Details under Security.

### Security

- `renderDeck` option `untrustedTemplate`: rejects a template with macros,
  ActiveX, OLE objects on slides, an attached template, linked files
  (pictures, OLE objects, chart workbooks on UNC paths leak Windows
  credentials when the deck is opened), links with a scheme not allowed,
  actions that start programs or a DTD, naming all it found. `true` checks
  for all; `{ allow: ['oleObjects', …] }` keeps the kinds listed. Without
  it, all of this passed into the output unchanged. `checkTemplate(pptx,
  options)` lists the findings without rendering. See docs/browser.md,
  "Untrusted input".
- Option `limits` (`renderDeck`, `renderTemplate`, `countFlowPages`,
  `isSlideHidden`, `lintTemplate`, `listTemplateCommands`, `Automizer`):
  how large a template may be and how much its expressions may compute.
  Defaults (`DEFAULT_LIMITS`): 16 MB per XML part, 64 MB of XML, 4 GB in
  all, 100,000 zip entries, 50 million evaluation steps and 100 million
  characters per deck, 1000 `flow()` copies of a slide. Each can be
  raised, `Infinity` turns it off. A template above them is refused by
  its zip headers before anything is inflated (30 MB of XML deflated to
  74 KB took 5.5 GB once parsed); a loop of 200,000 iterations producing
  1 MB each, within the old limits of one expression, ran for hours.
- In the browser, a part that inflates past the size its zip header gives
  is stopped while inflating, not after; `lintTemplate` and
  `listTemplateCommands` read parts the same bounded way in Node too.
- A number in `{{LINK}}` or in an HTML `href` links to that slide of the
  output, as documented; a number the output has no slide for fails the
  render. Jump links of the template go to the first copy of their slide,
  or are removed with it. Both linked the template's slide part: that
  slide came into the file unrendered, also when `slides` left it out.
- Quadratic regular expressions on slide and notes text (`flow()` and
  `HIDE-SLIDE` detection) are linear: 30 KB of template took 4 seconds.
- Font files: a collection whose faces share or overlap their tables is
  refused once it has read more than a few times its size (a 140 KB font
  blocked for 26 seconds). Valid fonts of any size read as before.
- In the browser, renders running at the same time no longer pass their
  `allowedLinkSchemes` to each other, and none stay set after they end.
- `IMAGE` takes `width`, `height` and `rotation` as numbers or numeric
  text and refuses other values, which wrote `NaN` into the slide. The
  picture's type comes from its bytes when the data URL or `extension`
  names another; bytes that are no PNG, JPEG or GIF are refused. HTML font
  sizes stay within 1 to 4000 pt. A DTD in a template part is dropped when
  it is written.

## [0.5.2] - 2026-12-11

### Fixed

- Merged 17 bug fixes from upstream pptx-automizer: new slides, masters,
  layouts, themes, charts, images, diagrams and OLE objects are numbered
  above the highest number in use, so a reloaded output deck keeps its
  parts; XML parts starting with a byte order mark load; SmartArt without a
  drawing part copies; pictures are resolved by relationship type; linked
  pictures and OLE objects are skipped when copying a slide; picture bullets
  survive on imported slides, layouts and masters; `assertRelatedContents`
  copies only what is missing and reports what it cannot copy.

## [0.5.1] - 2026-12-10

### Added

- `renderDeck` runs in the browser: bundled by esbuild, Vite, webpack or the
  Angular application builder (`platform: 'browser'`), it takes the template
  as bytes and returns the .pptx as bytes. The `browser` field of
  package.json swaps the Node parts (`fs`, `zlib`, `crypto`, `path`,
  `async_hooks`) for browser versions; no polyfill settings needed. File
  paths (template, `imageRoot`, `fonts`) fail there with "file paths are
  not supported in the browser, pass the bytes"; `slide.generate()`
  (PptxGenJS) is left out. See docs/browser.md.
- `fonts` takes fonts as bytes: `{ name: 'Carlito.ttf', data }` with a
  `Uint8Array` or `ArrayBuffer`, alone or mixed with paths.
- `systemFonts: false` measures `flow()` with the `fonts` only, without the
  system font folders. Default: true in Node, false in the browser. With the
  same font bytes on both sides, a browser preview breaks its lists where the
  server's deck does.

### Changed

- `renderDeck` in the browser packs the .pptx with the native
  `CompressionStream` instead of JSZip's JavaScript deflate: 2 to 4 times
  faster for decks with media or several masters. Browsers without
  `deflate-raw` support keep JSZip's packing.
- The XML parse cache keys its texts with a fast 64-bit hash instead of
  SHA-1: about 15 % faster renders in Node, more in the browser.
- New dependencies `buffer` and `path-browserify` (for browser bundles; Node
  uses its own modules).

### Security

- `pptx-templates init` creates its temporary file exclusively, so a file or
  symlink planted at that name in a shared folder is never written through
  (CodeQL `js/insecure-temporary-file`). The data file keeps its mode; a new
  one gets 0644.

## [0.5.0] - 2026-12-05

### Security

- **Breaking:** new external hyperlinks only accept `http`, `https`,
  `mailto` and `tel`. `javascript:`, `file:`, UNC paths, relative paths and
  app protocols (`ms-msdt:`, `search-ms:`, …) make `write()` fail; a click on
  them could start a program or leak Windows credentials. Allow more with
  `allowedLinkSchemes: ['file']` on `Automizer` or in the render options.
  Covers `addHyperlink`, `setHyperlinkTarget`, MultiText/HTML links and
  `{{LINK}}`; links already in a template are copied unchecked.
- fs mode (`archiveType.mode: 'fs'`): a template whose relationships point
  outside the package (`Target="../media/../../../../secret"`) could read any
  file into the output deck or write a file outside the work dir. Such part
  paths are now refused with an `ArchiveError`.
- Template expressions: `match`, `search`, `matchAll`, `repeat`, `padStart`
  and `padEnd` passed as a callback (`list.map(''.match, text)`) skipped the
  RegExp and string size checks. They are checked now. One evaluation may
  take at most 1,000,000 steps and produce at most 20,000,000 characters or
  list items, and one renderer runs at most 200,000 `FOR` iterations, so a
  template cannot block the process or exhaust its memory.
- Template tags: an unclosed `{{` no longer makes tag matching quadratic
  (80 KB of text took several seconds). A tag can no longer contain the
  opening tag.
- `slide.generate()`: an unreachable image URL rejects `write()` instead of
  crashing the Node process, and downloads time out after 30 s. Non-200
  responses are an error instead of being embedded.
- Template expressions with `Object` or `Reflect` in the data (or in
  `additionalJsContext`, or from `--helpers`) could reach the `Function`
  constructor through property descriptors and run any code.
  `getPrototypeOf`, `setPrototypeOf`, `getOwnPropertyDescriptor(s)`,
  `defineProperty`/`defineProperties` and every `Reflect` method are refused
  now, and so is a forbidden built-in function (`Function`, `call`, an
  unchecked `repeat`, …) returned by a call or passed as an argument.
- Templates (jszip and fs mode): a part whose zip header gives more than
  1 GiB uncompressed is refused before it is inflated; fs mode also stops
  after 4 GiB in total. A zip bomb with an honest size header filled the
  memory or the disk before.
- A relationship target with a long run of digits no longer takes seconds
  per `addSlide` (quadratic regex).
- `pptx-templates init`: a `"data"` path in the config that leads out of the
  config's folder (`../escaped/evil.json`) is refused instead of written.
  Absolute `"data"` and `"schema"` paths are a config error.
- `{{IMAGE 'path'}}` resolves symlinks before checking that the file is
  inside `imageRoot`; a link in that folder can no longer point elsewhere.
- Text and hyperlink targets drop U+FFFE, U+FFFF and unpaired surrogates,
  and `{{LINK}}` targets, picture alt texts and hyperlink relationships drop
  control characters, so the written XML stays well-formed.
- The CLI replaces zero-width and bidi control characters in file names and
  messages, so a file name cannot reorder its line in the output.

### Fixed

- fs mode: templates with the same file name in different folders, or a
  template edited on disk, are no longer served from a stale cache. Parallel
  instances get their own work dir (`tmp-<uuid>`, removed after output
  unless `cleanupWorkDir: false`) instead of sharing and wiping `tmp`.
- A picture hyperlink from `slide.generate()` (`addImage({ hyperlink })`)
  keeps its relationship; before, the slide had an `r:id` without a target.
- `modify.setHyperlinkTarget(n, false)` targets `slide<n>.xml` instead of
  `../slides/<n>`.
- `ModifyCleanupHelper.removeBackground` no longer removes the outline color
  of a shape without fill.
- `pptx-templates lint --watch` with a config pattern whose folder does not
  exist yet waits for the folder instead of exiting with "Cannot watch".
- fs mode on Windows: parallel instances extracting the same template no
  longer fail with `EPERM` on rename.
- `modify.setText` on a shape whose first paragraph has no run sets the text
  instead of leaving the shape empty.
- `modify.replaceText`: `$&`, `$'` and `$$` in the replacement are inserted
  as text.
- Several `modifyElement` calls on one shape run their callbacks in the
  order they were queued (was reversed), and a `removeElement` on the same
  shape is no longer ignored.
- Chart and cell ranges from the 27th column on get letters (`AA`, `AB`, …);
  before, they were empty (`Sheet1!$$1:$$3`).
- `setTable` with a row `expand` no longer widens merged cells; rows that
  `setTable` adds no longer inherit the merges of the first row (a merged
  header hid their values).
- A slide with a linked picture (`TargetMode="External"`) no longer makes
  `write()` fail with "Could not find file ppt/media/https://…".
- A second `write()`, `stream()` or `getJSZip()` on one instance outputs the
  same presentation instead of appending the slides again.
- `flow()` with `defTabSz="0"` measures tabs with 72 pt instead of
  producing `NaN`.
- `{{LINK n}}` requires a whole slide number from 1; `2.5` gave
  `slide2.5.xml`.
- An empty opening or closing tag is refused.
- A lint config placeholder named like an `Object` member (`{constructor}`)
  no longer crashes `resolveConfig`.
- An image imported into a root template that already has `media<n>` (the
  output of an earlier run as root) gets a free name instead of replacing
  that picture on the other slides.
- `loadMedia()`/`loadMediaBuffer()` with the name of a picture already in
  the output makes `write()` fail instead of silently replacing it; pass a
  prefix.
- A copied SmartArt keeps its pictures: the `_rels` of its data and drawing
  parts and their images are copied. Its parts are found through the
  shape's relationships, so they need not share a number, and the data part
  points to the new drawing relationship.
- `modify.setTableStyle` inserts `a:tableStyleId` before `a:extLst`, and
  `modify.addHyperlink` puts `a:hlinkClick` in schema order in `a:rPr`;
  PowerPoint offered to repair such files.
- `modify.setCornerRadius` keeps the other adjust values of a rounded preset
  (`adj2` of `round2DiagRect`).
- `flow()` on Windows measures "Arial" with Arial, not Arial Narrow (whose
  typographic family is also "Arial"); about a fifth too much text fit
  into a box. Among faces of one family, the legacy name, normal width and
  the closest weight win.
- `flow()`: a broken font file no longer allocates gigabytes or throws a
  bare `RangeError`; the error names the file. Cached faces no longer keep
  the whole font file in memory.
- fs mode: writing the output opens one part at a time instead of all at
  once (`EMFILE` on large decks).
- `pptx-templates lint`/`usage`: an unreadable deck is reported and the
  other decks are still checked (also with `--json`); the exit code stays 2.
- `pptx-templates render -o` with the template itself as output is refused;
  the output is written to a temporary file and renamed.
- CLI options that take a value no longer take the next option as it
  (`--data --watch`), and `--` ends the options.
- `htmlToMultiText` reports HTML nested too deeply with a clear error
  instead of a `RangeError`.
- New hyperlink relationships get `rId<n>-created` ids, like every other
  relationship the library creates.
- The source maps in the package contain the sources (`inlineSources`);
  they pointed to a `src/` folder the package does not ship.

- Adding a table column inside a horizontally merged cell (`setTable` with
  `expand` in column mode) now widens the merge when the column is added
  after its third or a later column.

## [0.4.0] - 2026-11-24

Generating is several times faster, with the same slides. Most of the
speed-ups are in code every `Automizer` run uses (reading, parsing and
writing parts, copying XML nodes, finding duplicate pictures), not only in
`renderDeck`. Compared with 0.3.9, the content of every part is the same;
the bytes of a `renderDeck` deck differ: parts it does not change are taken
over from the template as they are instead of parsed and written again,
pictures are stored instead of deflated (about 1 % larger), and parts no
relationship reaches are left out.

### Changed

- **Behavior change:** `countFlowPages` loads no `{{IMAGE}}` picture. The
  value is still evaluated, so an error in the expression is still
  reported, but a missing file, a path outside `imageRoot`, an unknown
  image format, `IMAGE` in a table cell or two `IMAGE` tags in one alt
  text are reported only when the slide is rendered, not by
  `countFlowPages`. `renderDeck` renders every slide it counts, so it
  reports the same errors as before; an `errorHandler` gets them once
  instead of twice on a `flow()` slide.
- `renderDeck` is more than twice as fast, with the same slides: a deck
  of 8 template slides, three of them with `flow()` lists that make 2 to 4
  slides each, takes about 0.1 instead of 0.23 seconds.
  - `renderDeck` and `countFlowPages` count the slides a `flow()` slide
    needs by rendering that slide by itself, instead of building a whole
    deck for each such slide. The count is the same.
  - The system font folders are listed once per process, not on every
    render with `flow()` (on Windows a `stat` for each of hundreds of
    fonts). Fonts installed while the process runs are found after a
    restart. The `fonts` folders passed in the options are still listed on
    every render, so font files added to them are found right away.
  - `renderDeck` drops the parts no relationship reaches any more (the
    template's own slides with their notes, charts, embeddings and
    pictures) from the `.rels` parts, instead of parsing every slide once
    more for Automizer's `cleanup`. A picture whose relationship the slide
    does not use is still dropped.
  - `renderDeck` packs the .pptx with Node's zlib instead of JSZip's
    JavaScript deflate. Stored pictures stay stored, as PowerPoint saves
    them, and so do the pictures `{{IMAGE}}` adds (JSZip deflated them for
    about 1 % less).
  - `renderDeck` loads the template once instead of three times (JSZip
    reads the whole file byte by byte on every load).
  - Identical pictures are found by comparing only pictures of the same
    size: each run read and hashed every picture of the template before.
    With 3 MB of pictures in the template, a deck takes 0.1 instead of
    0.5 seconds.
  - `flow()` tokenizes a box once for all the entries it measures, and
    neither its trial renders nor counting the slides load `{{IMAGE}}`
    pictures.
- `renderDeck` is about 40 % faster again, with the same output byte for
  byte. A deck of 25 template slides (360 text boxes with tags, 30
  pictures of 0.5 MB, 10 `flow()` slides that make 35 slides) takes 0.28
  instead of 0.5 seconds; the same deck with pptx-automizer 0.9.4 (tags
  replaced with `replaceText`, pictures swapped, lists split by hand,
  nothing measured) takes 1.3 to 1.9 seconds.
  - The build targets ES2022 instead of ES6, so `async`/`await` runs
    natively instead of through generators (Node 20 is required already).
  - Parts are read without JSZip's pipeline where the result is the same:
    parts of the template inflated with Node's zlib, parts written during
    the run taken as they were given. JSZip inflated in JavaScript and
    passed every 16 KB through a chain of workers. Parts above 1 MB are
    inflated on Node's thread pool, so they do not block the event loop.
    A part that inflates to more than its zip header says (a corrupt file
    or a zip bomb) is rejected before it fills the memory; JSZip rejected
    it only after inflating all of it.
  - A part parsed before is copied instead of parsed again (a slide added
    several times, the many identical `.rels` parts). A part parsed once
    keeps only a checksum; the copies kept are limited to 4 million
    characters of XML per archive (about 150 MB at most).
  - XML is written by a serializer of its own, with the output of
    xmldom's, about a third faster.
  - Copying XML nodes is about three times as fast (properties copied by
    name instead of by `Object.keys`), and so is finding elements by tag
    name; the unsupported tags of a slide are found in one pass.
  - xmldom checks each element and attribute name against a long Unicode
    pattern; the result is now kept per name.
  - The .pptx is deflated on Node's thread pool, several parts at a time.
  - `flow()` looks up the list styles of a paragraph level once per box
    instead of once per paragraph, and the font of a run once per box.
  - The system fonts are read only when the `fonts` folders have no exact
    match (same family, bold and italic) for a font the slide uses. Before,
    the first render with `flow()` in a process read every system font.
  - A picture `{{IMAGE}}` adds is hashed once instead of twice.
- `@xmldom/xmldom` is pinned to exactly 0.9.12 instead of `^0.9.12`. The
  library's own XML serializer and node copy produce xmldom 0.9.12's
  output; a newer xmldom comes with a release of this library once that
  output is checked against it.

### Fixed

- `renderDeck`: a `{{HIDE-SLIDE …}}` tag that spell check had split inside
  the keyword (`{{HI` and `DE-SLIDE …}}` in two runs) stayed in the speaker
  notes of a slide that is shown. The slide itself was hidden or shown
  correctly.

### Removed

- The dependency `regexp.escape`, which installed 91 packages. Tag
  delimiters are escaped by a small function in the library instead, with
  the same matches.

## [0.3.9] - 2026-11-22

### Added

- `{{IMAGE …}}` in the **alt text** of a picture placeholder (or any
  picture or shape) fills it with the picture, cropped to cover it
  without distortion, also in a circle. The placeholder keeps its
  position, shape and link to the layout, so the picture can still be
  replaced by hand in PowerPoint. A picture already in the placeholder is
  the backup: it stays when the value is empty. The alt text can choose the
  picture with `IF`/`ELSE`, `FOR`, `EXEC` or the ternary operator. In a
  `flow()` card, `flow(list)` there gives the entry of the card, so every
  card shows its own picture. `listTemplateCommands` and `lintTemplate` see
  these tags too.
- Only an alt text that holds nothing but tags, with an `IMAGE` among
  them, is rendered, with the configured delimiters. Every other alt text
  stays as it is, as before (`Preis {{ in Euro`, `Foto: {{IMAGE foto}}`);
  `lintTemplate` warns when one of them contains a tag. An `alt` from the
  data is never rendered.

## [0.3.8] - 2026-11-19

### Changed

- `flow()` measures two to four times faster, with the same result:
  `renderDeck` with 24 entries in three columns takes about 0.07 instead
  of 0.15 seconds, with 1,000 entries about 0.8 instead of 3.5 seconds.
  Nodes of the template are cloned without xmldom's slow `cloneNode`,
  boxes that are the same apart from position and name share one
  measurement (not with `HTML` tags or an `errorHandler`), and
  `countFlowPages` no longer packs a .pptx it throws away, nor does
  `renderDeck` unzip the deck again for each slide.
  Functions in the data are called fewer times while measuring; one that
  counts in a variable outside the template sees a different number.
  Counters in `EXEC` are not affected.

### Fixed

- `cleanup` (with `removeExistingSlides`, as in `renderDeck`) keeps the
  embeddings and charts of slide masters and layouts. It deleted every
  file in `ppt/embeddings` and `ppt/charts` that was not copied with a
  slide, so OLE objects on a master or layout (e.g. think-cell, an
  embedded logo) and charts there, with their workbooks, pointed at
  missing parts and PowerPoint offered to repair the file. The 0.3.7 fix
  only covered embeddings of slides.

## [0.3.7] - 2026-11-18

### Fixed

- A slide with an embedded Office document (Excel worksheet, Word document:
  a `package` relationship, as PowerPoint inserts them) can be copied. Its
  relationship matched every prefix, so the slide was taken for a chart and
  `addSlide`/`renderDeck` failed with `Could not find file
  ppt/charts/chart0.xml`.
- Embedded documents are copied with their slide. Before, only `oleObject`
  relationships were copied; an embedded worksheet kept pointing at the
  template's file, which `renderDeck` (cleanup) then deleted.
- Copied OLE objects no longer overwrite each other. The copy was named
  after the slide's relationship id (`oleObjectrId9-created.bin`), which
  repeats from slide to slide: two slides with different objects ended up
  with the same file. Copies are now named after the source with the next
  free number (`oleObject2.bin`, `Microsoft_Excel_Worksheet1.xlsx`), keep
  their extension (`.xlsm`, `.docx`, … were renamed to `.bin`) and the
  content type of the template. Linked objects (`TargetMode="External"`)
  are left as they are instead of failing.
- A copied `chartEx` chart (waterfall, sunburst, …) no longer overwrites a
  chart of the deck: the chart counter skipped `chartEx` parts, so the copy
  reused `chartEx1.xml`/`style1.xml`/`colors1.xml` and `[Content_Types].xml`
  listed them twice.
- A deck written by pptx-templates can be loaded again as root and get new
  slides (e.g. the output of `renderDeck`, processed further with
  `addSlide`/`modifyElement`). Its slide parts start at `slide4.xml` or
  higher; new slides were numbered after the slide count, overwrote its
  slides and registered them twice in `[Content_Types].xml`, and PowerPoint
  offered to repair the file.
- With `removeExistingSlides` and `cleanup` (as in `renderDeck`), the
  speaker notes and rels of the removed template slides are deleted too.
  The notes of a slide left out with `{{HIDE-SLIDE …}}` were still in the
  output file.

## [0.3.6] - 2026-11-17

### Added

- `{{HIDE-SLIDE condition}}` in the speaker notes of a slide: `renderDeck`
  (and `pptx-templates render`) leaves the slide out when the condition is
  true. Without a condition the slide is always left out; with several tags,
  one true condition is enough. For the copies of a `flow()` slide the
  condition is evaluated per copy, with `flowPage` and `flowPages`. The tag
  is removed from the notes of the output. On the slide itself the tag is
  removed with a warning and does nothing.
- `isSlideHidden(pptx, slide, data, options)` tells `addSlide` users
  whether to skip a slide.
- `flowContinue(list)`: the entries of `list` that `flow()` does not show on
  the slides before it in `renderDeck`, hidden copies not counted. A slide
  with `flow(flowContinue(projects), 1)` goes on where an earlier slide's
  `flow(projects)` stopped.
- The linter checks `{{HIDE-SLIDE …}}` in the speaker notes like any
  expression (syntax, unknown names) and reports it as
  `unsupported-location` anywhere else. `listTemplateCommands` lists it
  with the type `HIDE-SLIDE`.

## [0.3.5] - 2026-11-16

### Added

- `flow(list)` in templates: the entries of a list flow through several
  text boxes, column by column. Every box holds the same
  `{{FOR item IN flow(items)}} … {{END-FOR}}`; the boxes are filled in
  reading order, and an entry is never split between two boxes. How much
  fits is measured, not estimated: each entry is rendered into a copy of
  each box and broken into lines with the advance widths from the font
  files, with the box's size and margins and the paragraphs' fonts, sizes,
  spacing, indents and bullets, also where they are inherited from the
  layout, master and theme. Fonts come from the system font folders and
  the new `fonts` option; metric-compatible fonts stand in for missing
  ones (Liberation Sans for Arial, Carlito for Calibri, …).
  A list longer than the boxes continues on copies of the slide:
  `renderDeck` and `pptx-templates render` add them by themselves; with
  `addSlide`, `countFlowPages(pptx, slide, data)` tells how many there
  are and the `flowPage` option picks the part each copy shows.
  `flow(items, 1)` puts at most one entry (or any number) into each box.
  `flowPage` and `flowPages` in the template number the copies,
  `flowRest(list)` returns the entries after the current slide. Without
  `flowPage`, entries that need another slide are logged as a warning, or
  rejected with `flowOverflow: 'error'`.
- `flow()` cards: the flow boxes of a list inside one PowerPoint group show
  the same entries, so an entry can fill several text boxes (a column of a
  CV page with customer, content and period). An entry goes into a card
  only if it fits into every box of it. Cards left empty on the last slide
  are removed with their group. `flow(list, n, { measure: false })`
  distributes by count only, without measuring the text.
- `flowCache` option with `new FlowCache()`: the copies of a slide share
  one measurement of a `flow()` list instead of measuring it once per copy
  (40 slides of cards: 4 s instead of 110 s). `renderDeck` uses it by
  itself; with `addSlide`, pass one cache to `countFlowPages` and to every
  `flowPage` render of the slide.
- The linter and `templateDataSkeleton` know `flow()` and `flowRest()`:
  no "unknown variable" for them, and the entries of `flow(items)` are
  traced to `items[]`.

## [0.3.4] - 2026-11-15

### Added

- `renderDeck` and `pptx-templates render`: fill the tags of every slide of
  a template with one set of data and get the new .pptx, without writing the
  `addSlide` loop. `slides` (`--slides 3,1`) keeps only some slides, in that
  order; `--helpers` loads a module whose exports the tags can call. A
  failing tag names its slide (`slide 2: {{euro(p.preis)}}: …`); the command
  exits with `1` then.
- `{{IMAGE logo}}`: the value can be the picture itself (a Buffer, a data
  URL or a file path) instead of `{ data, extension }`. A path such as
  `"images/logo.png"` is read from the new `imageRoot` option and cannot
  leave that folder; `pptx-templates render` uses the folder of the data
  file, `--image-root` another one. `extension` is optional everywhere: the
  type comes from the first bytes of the data.
- `templateDataSkeleton` lists the paths `{{IMAGE}}` places in `images`
  (also `({ data: x })` and both sides of `a ? b : c`) and gives them
  `null` instead of their path as text.

## [0.3.3] - 2026-11-14

### Added

- `templateDataSkeleton` and `pptx-templates init`: example data built from
  the tags of one or more templates, every read path with a placeholder
  (the path as text, `true` for tested values, `1` for numbers, a
  one-entry list for loops). Several decks give one combined file. An
  existing data file is completed, not replaced: its values stay, missing
  fields are added. Without file arguments, `init` writes every data file
  of `pptx-templates.json` from the decks mapped to it. Called names
  (`{{money(x)}}`) are reported as helpers instead of data.

### Changed

- Docs site: new design. One neutral grey scale with an orange accent used
  sparingly, Geist and Geist Mono (self-hosted), framed code panels with a
  quiet syntax theme, restyled sidebar, table of contents, tables and
  footer, and a matching dark mode. The sidebar is grouped into sections
  (Get started, Modify content, Templates, Build decks, Help, Reference);
  the navbar shows the version and npm/GitHub as icons. URLs, llms.txt and
  the Markdown twins are unchanged.
- npm package page links the docs site (`homepage` in `package.json`)
  instead of the GitHub README.
- README rewritten around templating in the .pptx file: tags, tables,
  linter, then the code API. New npm `description` and `keywords`.
- Removed the `npm audit` / `image-size` note from README and Getting
  started: since 0.2.1 the package no longer installs `image-size`.
- Docs: installing the package shows npm and Bun, working on a clone of
  the repository (install, dev, tests, validation) uses Bun instead of
  Yarn.

## [0.3.2] - 2026-11-13

### Added

- `templateDataUsage` and `pptx-templates usage`: which fields of the data
  the tags of a template read, which fields no tag reads, and which read
  paths are not in the data. Loop variables and EXEC names are traced back
  to the data (`produkte[].preis`); with several files, the command also
  lists the fields none of them reads. Supports `--json` and `--watch`.
- Config file `pptx-templates.json` for `lint` and `usage`: file patterns,
  each with its own data or schema. `{name}` placeholders carry parts of
  the deck path into the data path (`{customer}/cover_{lang}.pptx` →
  `data/cover_{lang}.json`). Without file arguments, the commands read
  `pptx-templates.json` from the current folder; `--watch` picks up new
  decks and folders that match.

## [0.3.1] - 2026-11-13

### Added

- `pptx-templates lint --watch` (`-w`): lints again whenever a deck or the
  `--data`/`--schema` file is saved. The deck can stay open in PowerPoint;
  saves via a temporary file and half-written files are handled.

### Security

- `pptx-templates lint`: error messages for an unreadable deck or
  `--data`/`--schema` file no longer pass control characters to the
  terminal (`JSON.parse` quotes the file content in its message).

## [0.3.0] - 2026-11-09

### Security

- `renderTemplate`: a template tag could run arbitrary code. Names inherited
  from `Object.prototype` (`{{constructor}}`, `{{__proto__}}`) were read as
  values, so a tag could reach `Object` and from there the `Function`
  constructor. Names now resolve only against the data. In addition, calling
  the `Function` constructor, `call`, `apply` and `bind` is rejected.
- `renderTemplate`: `match`, `matchAll` and `search` reject a string pattern
  (it was compiled to a regular expression; a crafted one blocked the process
  for minutes), and `repeat`, `padStart`, `padEnd` reject results over
  1,000,000 characters. **Behavior change:** `{{name.match('a')}}` now fails;
  pass a `RegExp` in the data, use `includes`, or set the new
  `allowStringPatterns` option for templates you trust. `compile` on a
  `RegExp` from the data is rejected for the same reason (it also changed the
  caller's `RegExp`).
- `renderTemplate`: `call`, `apply` and `bind` are rejected when read, so they
  cannot be passed on as a callback either (`list.map(fn.call, fn)`).
- `pptx-templates lint`: control characters in tags and shape names of the
  linted file are no longer printed to the terminal.

### Fixed

- `renderTemplate`: a paragraph holding only `{{IF …}}`, `{{END-IF}}` or
  `{{HTML …}}` left an empty paragraph in table cells.
- `renderTemplate`: `{{END-FOR}}` and a new `{{FOR …}}` in the same table row
  closed the new loop instead of the earlier one.
- `renderTemplate`: data fields named `link`, `image` or `html` were read as
  commands in `{{link + 1}}` or `{{image ? 'a' : 'b'}}`.
- `renderTemplate`: empty tags and unknown aliases now go to `errorHandler`
  and `failFast: false` like other errors, and reject with a
  `TemplateRenderError`.
- `renderTemplate`: only `__proto__` and the legacy `__define*__`/`__lookup*__`
  accessors are blocked, no longer every key starting with `__`
  (`{{user.__typename}}` works).
- `renderTemplate`: `\n`, `\t`, `\r` in string literals; numbers like `1e3`
  and `.5`.
- `listTemplateCommands`: an alias used before its definition no longer
  throws.
- `lintTemplate`: blocked keys are also reported on values that are not a
  name (`{{'x'.constructor}}`, `{{list.map(x => x.constructor)}}`).
- `lintTemplate`: no crash on a relationship without `Target` or a schema
  `$ref` with a malformed `%` escape. The CLI rejects `--data`/`--schema`
  files that are not a JSON object.

## [0.2.1] - 2026-11-07

### Security

- Bundle PptxGenJS 4.0.1 (`src/vendor/pptxgenjs/`, unmodified, MIT) instead of
  depending on the `pptxgenjs` package. Its manifest declares `image-size
  ^1.2.1`, which is affected by CVE-2025-71329 and CVE-2025-71330 (infinite
  loops in the JXL/HEIF and ICNS parsers). The PptxGenJS bundle never loads
  `image-size`, but the declared dependency could not be overridden by
  consumers of this package. `pptx-templates` no longer installs it.

### Changed

- `pptxgenjs` is no longer a dependency; `slide.generate()` works as before.
  To update the bundled copy, replace `index.js` and `index.d.ts` in
  `src/vendor/pptxgenjs/`.

## [0.2.0] - 2026-11-07

### Added

- `lintTemplate(pptx, options?)` checks the `{{…}}` tags of a template before
  rendering: syntax errors (with hints for quotes and characters replaced by
  PowerPoint's AutoCorrect and for misspelled commands like `{{END IF}}`),
  blocked keys (`constructor`, `__proto__`), unclosed or unmatched `IF`/`FOR`/`ELSE`, tags
  split by a line break, tags where `renderTemplate` cannot render them
  (layouts, masters, notes, charts, SmartArt, `IMAGE` in tables or in
  placeholders without their own position) and, given example `data` or a
  JSON `schema`, names and property paths that are not in the data
  (`src/extensions/template-lint/`). Each issue carries the `range` of the
  wrong characters in the tag; the CLI underlines it with `~~~`.
- CLI: `npx pptx-templates lint deck.pptx [--data data.json] [--schema schema.json]`
  (`src/extensions/cli/`).
- `renderTemplate` and `listTemplateCommands` leave `{{each:…}}` markers of
  `modify.setTable`'s `expand` (nested tables) as text instead of failing on
  them; `lintTemplate` skips them too.

### Documentation

- Getting started explains the `image-size` advisories `npm audit` reports via
  `pptxgenjs` (not reachable) and the `overrides` entry that silences them.

### Changed

- **Breaking:** strings in template expressions need straight quotes
  (`'Ada'`, `"Ada"`). Typographic quotes from PowerPoint's AutoCorrect
  (`“Ada”`, `‘Ada’`, `„Ada“`) were accepted before and are now a syntax
  error, as in docx-templates. Switch off AutoCorrect's "smart quotes" and
  retype them, or render with the new `fixSmartQuotes: true` option
  (docx-templates compatible). `lintTemplate` finds the affected tags.

## [0.1.3] - 2026-11-05

### Security

- Fixed CodeQL findings: a relationship filename like `a000…0` no longer
  triggers exponential regex backtracking, and the corner-radius parser no
  longer runs in polynomial time on long whitespace input. Relative targets
  (`../media/…`) are resolved with an anchored pattern.

## [0.1.2] - 2026-11-05

### Added

- `modify.setGeometry(shape, adjustments?)` crops a picture or shape to any
  DrawingML preset geometry (*Crop to Shape*), e.g. `'ellipse'`, `'heart'`.
- `modify.setCornerRadius(radius, shape?)` rounds corners; the radius is a
  number in cm or a string in `%`, `px`, `pt`, `cm` or `mm`.
- `{{IMAGE}}` takes `shape`, `cornerRadius`, `shapeAdjustments` and `border`,
  as in docx-templates (`src/extensions/shape-geometry/`).

## [0.1.1] - 2026-11-04

### Fixed

- `modify.replaceText` now finds `{{tags}}` that PowerPoint split over several
  runs (spell check `err="1"`, edit history). Before the search, a split tag
  is moved into the run it starts in; text before and after the tag keeps its
  own run and formatting (`src/extensions/run-merge/`).

## [0.1.0]

First release as `pptx-templates`, a fork of
[pptx-automizer](https://github.com/singerla/pptx-automizer). It contains
everything in pptx-automizer up to upstream commit `2ef0cf7` (2026-10-14,
after 0.9.4). See the
[upstream changelog](https://github.com/singerla/pptx-automizer/blob/main/CHANGELOG.md)
for that history.

### Breaking

- pptxgenjs 3.12 → 4.0.1. pptxgenjs 4 loads `node:fs` and `node:https` with
  a dynamic `import()` on every export. Projects that test `slide.generate()`
  with **Jest** must run Jest with `node --experimental-vm-modules`;
  otherwise the write fails and Jest reports an unhandled rejection. Plain
  Node is not affected.

### Added

- `modify.renderTemplate(data, options?)` renders docx-templates-style logic
  written into slide text: `{{expr}}`/`{{= …}}`/`{{INS …}}`,
  `IF`/`ELSE-IF`/`ELSE`/`END-IF`, `FOR … IN …`/`END-FOR` (also across table
  rows), `EXEC`/`!`, `ALIAS`/`*alias`, `HTML`, `LINK` and `IMAGE`. `IMAGE`
  places pictures at the shape that holds the tag (via `slide.modify`) and
  stores identical media only once. Expressions are evaluated by a built-in
  interpreter (no `eval`). They support arrow functions, object and array
  literals, optional chaining and async data. Options: `cmdDelimiter`,
  `openingTag`/`closingTag`, `additionalJsContext`, `strict`,
  `rejectNullish`, `errorHandler`, `failFast`, `processLineBreaks`.
- `listTemplateCommands(pptx, options?)` lists the template commands of a
  .pptx per slide and shape, like `listCommands` in docx-templates.

### Fixed

- pptxgenjs 4 writes the SVG bytes into the PNG fallback of an SVG image
  added via `slide.generate()`, and the media deduplication then merged both
  into one `.png` part. The fallback now gets the same placeholder PNG that
  pptxgenjs 3.12 wrote.

[Unreleased]: https://github.com/DaBorsten/pptx-templates/compare/v0.8.0...HEAD
[0.8.0]: https://github.com/DaBorsten/pptx-templates/compare/v0.7.0...v0.8.0
[0.7.0]: https://github.com/DaBorsten/pptx-templates/compare/v0.6.1...v0.7.0
[0.6.1]: https://github.com/DaBorsten/pptx-templates/compare/v0.6.0...v0.6.1
[0.6.0]: https://github.com/DaBorsten/pptx-templates/compare/v0.5.2...v0.6.0
[0.5.2]: https://github.com/DaBorsten/pptx-templates/compare/v0.5.1...v0.5.2
[0.5.1]: https://github.com/DaBorsten/pptx-templates/compare/v0.5.0...v0.5.1
[0.5.0]: https://github.com/DaBorsten/pptx-templates/compare/v0.4.0...v0.5.0
[0.4.0]: https://github.com/DaBorsten/pptx-templates/compare/v0.3.9...v0.4.0
[0.3.9]: https://github.com/DaBorsten/pptx-templates/compare/v0.3.8...v0.3.9
[0.3.8]: https://github.com/DaBorsten/pptx-templates/compare/v0.3.7...v0.3.8
[0.3.7]: https://github.com/DaBorsten/pptx-templates/compare/v0.3.6...v0.3.7
[0.3.6]: https://github.com/DaBorsten/pptx-templates/compare/v0.3.5...v0.3.6
[0.3.5]: https://github.com/DaBorsten/pptx-templates/compare/v0.3.4...v0.3.5
[0.3.4]: https://github.com/DaBorsten/pptx-templates/compare/v0.3.3...v0.3.4
[0.3.3]: https://github.com/DaBorsten/pptx-templates/compare/v0.3.2...v0.3.3
[0.3.2]: https://github.com/DaBorsten/pptx-templates/compare/v0.3.1...v0.3.2
[0.3.1]: https://github.com/DaBorsten/pptx-templates/compare/v0.3.0...v0.3.1
[0.3.0]: https://github.com/DaBorsten/pptx-templates/compare/v0.2.1...v0.3.0
[0.2.1]: https://github.com/DaBorsten/pptx-templates/compare/v0.2.0...v0.2.1
[0.2.0]: https://github.com/DaBorsten/pptx-templates/compare/v0.1.3...v0.2.0
[0.1.3]: https://github.com/DaBorsten/pptx-templates/compare/v0.1.2...v0.1.3
[0.1.2]: https://github.com/DaBorsten/pptx-templates/compare/v0.1.1...v0.1.2
[0.1.1]: https://github.com/DaBorsten/pptx-templates/compare/v0.1.0...v0.1.1
[0.1.0]: https://github.com/DaBorsten/pptx-templates/releases/tag/v0.1.0
