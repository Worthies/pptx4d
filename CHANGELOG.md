# Changelog

## 0.1.0

Initial version.

- Pure-Dart OOXML container layer (`PptxContainer`): ZIP read/write with
  pass-through preservation of every part not explicitly touched.
- Relationship (`_rels/*.rels`) and `[Content_Types].xml` parsing/
  writing.
- Immutable data model: `PptxDocument`, `PptxSlide`, `PptxShape`
  (`PptxTextBox`/`PptxAutoShape`/`PptxPicture`), `PptxParagraph`,
  `PptxTextRun`, `PptxColor`, `EmuPoint`/`EmuSize`/`EmuTransform`.
- Parser: `ppt/presentation.xml` (slide size, slide order) and per-slide
  `<p:spTree>` shape parsing (text boxes, basic autoshapes with fill/
  line, pictures with resolved media bytes).
- Generator: patch-style slide regeneration -- only a `replaceSlide`-
  edited slide's own XML part (plus its `_rels` and any newly-added
  media) is rewritten; every other part passes through unchanged.
- Test suite: parser, generator, container, and round-trip fidelity
  tests (20 tests), all against hand-built minimal `.pptx` fixtures
  (see `test/fixtures/minimal_pptx.dart`) rather than checked-in binary
  files.
