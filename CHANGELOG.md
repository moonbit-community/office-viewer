# Changelog

## 0.3.8

- Upgrade `moonbitlang/pagelayout` to `0.9.5` for more accurate equation
  spacing, strikethrough, justification and font substitution in PowerPoint
  previews, including the [Typst slide from #22](https://github.com/moonbit-community/office-viewer/issues/22).
- Render supported PowerPoint tables, charts and inherited slide artwork.
  Previews report approximations and omitted objects per slide.

## 0.3.7

- Upgrade `moonbitlang/pagelayout` to `0.9.4` so PowerPoint previews show text
  highlights, radial fills and gradient strokes with the original stop opacity
  in the [Typst slide from #22](https://github.com/moonbit-community/office-viewer/issues/22).

## 0.3.6

- Upgrade `moonbitlang/pagelayout` to `0.9.3` so PowerPoint previews preserve
  Office Math integral signs, limits and nested superscripts in slides such as
  the [Typst example in #22](https://github.com/moonbit-community/office-viewer/issues/22).
- Upgrade `moonbitlang/mbtexcel` to `0.4.1`.

## 0.3.5

- Use two-phase GPU-composited `transform` preview during Word, PowerPoint, and
  PDF pinch / Ctrl+wheel zoom gestures, committing CSS `zoom` / PDF.js scale
  once on settle (`touchend` or debounce) while preserving cursor-anchored
  scroll alignment.
- Temporarily cull off-screen Word/PowerPoint pages with
  `content-visibility: hidden` (keeping card dimensions locked) during active
  pinch previews so Blink's SVG text layout stays bounded to visible pages.
- Eliminate layout thrashing in `adjust_presentation_strokes` by caching parsed
  hairline descriptors and separating read-only `getScreenCTM()` measurements
  from write-only style updates, and coalesce resize listeners with
  `requestAnimationFrame`.
- Route PDF `apply()` zoom updates through `PDFViewer.updateScale` with
  `drawingDelay: 120` and ignore host rescaling while an interactive pinch
  preview is active.

## 0.3.4

- Upgrade `moonbitlang/pagelayout` to `0.9.2` and `moonbitlang/docx2html` to
  `0.8.2`: PowerPoint previews now render `bentConnector4/5`,
  `curvedConnector4/5`, and `AutoShape` connectors, with ZIP/XML/SVG/font
  security and DoS hardening.
- Collapse layout limitation warnings into `<details>` and theme warning
  banners via `--office-warning-{bg,border,fg}` CSS variables.
- Harden Excel formula preview normalization (preserving cached Excel values
  for unsupported functions and detecting dynamic-array / defined-name spills),
  virtual Excel search/selection/fit-width, PPTX speaker notes and font caching,
  touch pinch/scroll gesture recovery, and page thumbnail cleanup.

## 0.3.3

- Upgrade `moonbitlang/pagelayout` to `0.9.1`: PowerPoint previews now render
  connectors (`<p:cxnSp>`), common preset shapes (`roundRect`, `ellipse`,
  `triangle`, `rtTriangle`, `diamond`, `line`), `<a:custGeom>` paths, and
  cross-font bundled symbol fallbacks, and approximate unmapped individual
  glyphs in preview mode instead of failing the deck.

## 0.3.2

- Render PowerPoint decks around shapes office.mbt cannot draw exactly
  (pagelayout 0.9.0 `skip_unsupported`): approximated and omitted shapes are
  listed per slide in the same limitations panel and `warning` summary as Word,
  instead of failing the whole deck. Missing fonts still fail the preview.
- Require `moonbitlang/docx2html` 0.8.1 and `moonbitlang/x` 0.5.10, the
  versions pagelayout 0.9.0 already resolves.

## 0.3.1

- Replace deprecated `moonbit-community/flate` with MoonBit's standard-library ZIP APIs.
- Update Office dependencies and fix the Pages build and helper scripts for MoonBit 1.0.

## 0.3.0

- Emit resolved PDF outline bookmarks (`status: "outline"`) from `pdf-runtime.js` and add `pdf_fit_page_command` (`page-fit`).
- Extract Word document headings (`Title` and `Heading 1-6`) via `extract_word_outline` and embed inert `.office-outline-metadata` JSON in Word surfaces.
- Expose full-workbook virtual Excel search and navigation via `search_virtual_excel_surface` and the `__officeSearchExcel` surface hook, painting `.office-search-current` across virtual redraws.
- Extract PowerPoint speaker notes (`ppt/notesSlides/notesSlideN.xml`, skipping slide-number/footer placeholders) via `extract_pptx_notes` and embed inert `.office-pptx-notes` JSON in PowerPoint surfaces.
- Update `#derive(...)` attributes for MoonBit 1.0 compatibility.

## 0.2.3 (unreleased)

- Add a reusable Word/PDF page-thumbnail list with lazy rendering, bounded
  caching, scrolling synchronization, click and keyboard navigation, and
  cancellation on document replacement or disposal. Hosts retain their own
  toolbar, labels, container layout and open/closed state.

## 0.2.2

- Preserve Word selections until pointer release and keep comments attached to
  proven body paragraphs when tables or running headers/footers prevent a
  complete semantic source mapping.
- Refit PDF scale presets as the embedding panel resizes, retain manual zoom,
  and retire resize callbacks when closing a document.
- Delay PDF selection previews until pointer release, including releases
  outside the document, and discard cancelled or retired drags.
- Include browser-ready names, checksums and modification notices for bundled
  fonts while preserving all glyph, character-map and metric tables.
- Run font, PDF lifecycle and Word drag regressions in the browser CI command.

## 0.2.1

- Expose independent fit-width observation and retain manual zoom choices.
- Add fit-width and pinch-zoom integration to the standalone document controls.

## 0.2.0 (unreleased)

- Preserve the last valid Excel drag range when releasing over unrelated or
  malformed cells, and avoid rescanning the grid while moving within one cell.
- Move DOCX/XLSX browser interaction state, UI construction, source mapping,
  and frozen-pane calculations into MoonBit. Browser tests now execute the
  compiled production runtime, with the existing embedding API preserved.
- Keep author fallback avatars beside their names inside comment cards, and
  place the Word comment gutter 12 pixels from the page with no stray avatars.
- Collapse narrow comment gutters, with source markers opening the relevant
  thread and source excerpts keeping expanded cards connected to the document.
- Freeze authored Excel rows and columns while scrolling, including after zoom
  and worksheet switches.
- Allow embedding hosts to configure the Excel preview window, with a per-sheet
  cell budget shared by tables, formula metadata and Notes preview flags.
- Show DOCX layout limitations inside the reusable surface with counted,
  machine-readable diagnostics.
- Escape every `<` in inert formula, object, annotation and diagnostics JSON.
- Resolve current published Office modules and pin the compatible compiler and
  Warren builder; build and test without sibling checkouts.
