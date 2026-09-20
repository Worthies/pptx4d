# pptx4d — design

## Why this exists

commander (leaf's Flutter client) needs an in-app PPTX editor: open a
`.pptx` a session's `agents` host has on disk, let the user edit slide
content, save it back — **preserving the original file's formatting**,
not regenerating a lookalike from scratch. No existing Dart/Flutter
package does this. The closest prior art is a JS stack (`pptxtojson` +
`pptxgenjs`) used in a sibling Tauri project (IW), but that pair only
ever *generates a new file from a template*; neither round-trips an
existing file's untouched parts byte-for-byte, and neither is usable
from Dart without embedding a JS runtime, which this project's
constraints rule out (avoid WebView/heavy runtime dependencies).

`pptx4d` is a from-scratch, pure-Dart package that fills that gap: parse
an existing `.pptx` into an immutable Dart model, let a caller replace
individual slides, and re-serialize **only what changed** — every ZIP
part the caller never touched (theme, slide masters/layouts, embedded
fonts, custom XML extensions, unrecognized parts of any kind) passes
through byte-for-byte untouched. This is a fundamentally different
contract from `pptxgenjs`-style "build a deck from an API": it's a
patch, not a from-scratch build.

## Scope: what this is (and is not)

This is **not** a general-purpose OOXML/PresentationML library and does
not aim to be one. It is scoped tightly to what commander's file
explorer needs for a "load an existing deck, edit slide content with a
constrained canvas editor, save it back" workflow:

In scope:
- Reading a `.pptx` (ZIP) into an in-memory part map, decoding only the
  parts this package understands (see Model below), and keeping every
  other part's raw bytes untouched and available for pass-through on
  save.
- A slide's shape tree: text boxes, pictures, and a small set of basic
  autoshapes (rectangle, oval, line) — position/size (EMU units, native
  to OOXML — never converted to points/pixels internally, callers
  convert at their own UI boundary), rotation, fill color, line
  color/width.
- Paragraph/run-level text formatting within a text box: bold, italic,
  underline, font family, font size, color, paragraph alignment. This is
  a **format-native** model (`PptxParagraph`/`PptxTextRun`), not tied to
  any particular Flutter rich-text widget's own data model (e.g. Quill
  Delta) — a caller's UI layer owns that translation, not this package.
- Patch-style save: given a `PptxDocument` where zero or more slides
  have been replaced via `replaceSlide`, re-serialize exactly those
  slides' own XML parts (plus their relationship files and any newly
  referenced media), and copy every other part's original bytes
  unchanged into the output ZIP.
- Enough of `[Content_Types].xml` and each part's `_rels/*.rels` to
  resolve slide → layout → master and shape → image relationships, and
  to keep those relationship files internally consistent after a save
  (e.g. a newly added picture gets a new relationship entry; an removed
  one's relationship entry is dropped).

Explicitly out of scope (v1 — may grow later, but each is a deliberate,
separately-scoped addition, not assumed):
- Tables, charts, SmartArt, video/audio media, embedded OLE objects.
- Slide master/layout **editing** (reading them well enough to resolve
  inherited placeholder formatting is in scope; writing changes to them
  is not).
- Animations and slide transitions (reading their raw XML is harmless
  passthrough; no data model, no editing).
- Theme-indirect color/font references (`<a:schemeClr>` etc.) — colors
  are resolved to concrete RGB at parse time for the data model, and a
  save always writes concrete colors, never re-introducing a theme
  reference. This mirrors the same limitation `pptxgenjs` has for the
  same reason (theme-relative round-tripping requires modeling the
  entire theme part, which is out of scope) — documented here as a
  known, permanent simplification rather than a bug.
- Adding/removing slides, reordering slides (slide *content* editing
  only in v1 — deck-structure editing is a separate, later scope).
- Any rendering. This package produces/consumes data, never pixels —
  drawing a slide is entirely the caller's UI layer's job.
- Any Flutter dependency of any kind. `pptx4d` must build and test with
  a plain Dart SDK; a UI package depends on `pptx4d`, never the reverse.

## Architecture

```
lib/
  pptx4d.dart              # Public API surface
  src/
    ooxml/                 # Container layer: ZIP + parts + relationships
      container.dart       # PptxContainer: part-name -> raw bytes map,
                            # tracks which parts a save must regenerate
      relationships.dart    # .rels parsing/writing, id allocation
      content_types.dart    # [Content_Types].xml parsing/writing
    model/                 # Pure data classes -- no XML, no ZIP, no UI
      document.dart         # PptxDocument
      slide.dart            # PptxSlide
      shape.dart            # PptxShape and subclasses
      text.dart             # PptxParagraph, PptxTextRun, PptxAlignment
      geometry.dart         # EmuPoint, EmuSize, EmuTransform (rotation)
      color.dart            # PptxColor (resolved concrete RGB)
    parser/                 # OOXML XML -> model
      presentation_parser.dart  # presentation.xml -> slide list/size
      slide_parser.dart          # slideN.xml -> PptxSlide
      shape_parser.dart          # <p:sp>/<p:pic> -> PptxShape
      text_parser.dart           # <a:p>/<a:r> -> PptxParagraph/Run
    generator/               # model -> OOXML XML (only for dirty parts)
      slide_generator.dart
      shape_generator.dart
      text_generator.dart
test/
  fixtures/                  # Hand-built minimal .pptx samples
  round_trip_test.dart        # parse -> generate -> parse: model equality
  parser_test.dart
  generator_test.dart
  container_test.dart
```

### The container layer's pass-through contract

`PptxContainer` holds every ZIP entry as raw bytes, indexed by its
in-archive path (e.g. `ppt/slides/slide1.xml`). Parsing a document reads
some of those entries into the typed model (see Model below) but never
removes or mutates the raw copy. `PptxDocument.replaceSlide(index,
slide)` marks that slide's own part name as "dirty" (to be regenerated
from the model on save) without touching the container's raw map for
anything else. `PptxDocument.save()`:

1. For each dirty slide, regenerate its XML from the current model,
   replacing that part's bytes in the container.
2. Regenerate that slide's own `_rels` file if its picture references
   changed (new picture added, one removed).
3. Copy every other part's bytes from the container completely
   unchanged into the output ZIP — including parts this package never
   parsed at all (custom XML, embedded fonts, VBA project parts in a
   `.pptm`, etc.).

This is why round-trip fidelity holds even though the model only
understands a subset of OOXML: an untouched part was never decoded, so
there is nothing for this package to have gotten wrong about it.

### Immutability

Every model class is immutable (`final` fields, `copyWith`-style
"withX" constructors for updates) — a caller's undo/redo stack is just
an array of `PptxSlide` snapshots, no defensive copying needed. This
mirrors the wider leaf project's own immutability convention (see
commander's own `CLAUDE.md`/`AGENTS.md`).

### Units

All geometry is stored in **EMU** (English Metric Units, OOXML's native
unit — 914400 EMU per inch), never converted internally to points or
pixels. A caller's UI layer converts at its own boundary (e.g. EMU →
logical pixels for Flutter rendering) — keeping raw EMU in the model
means a value read from a file and never touched round-trips exactly,
with no accumulated floating-point drift from repeated unit conversions.

## Consumers

commander (leaf's Flutter client) is the intended (and, initially, only)
consumer — see leaf's own `PLAN.md`, "PPTX editor" section, for the
UI-side design (canvas rendering, Flutter Quill-based text editing,
undo/redo, the file-explorer integration). commander depends on this
package the same way it depends on `dart_quic`: a git dependency pinned
to a specific commit hash, never a branch reference, so builds stay
reproducible.
