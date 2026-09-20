# pptx4d

Pure-Dart, patch-style `.pptx` (OOXML PresentationML) reader/writer. No
Flutter dependency, no WebView, no embedded JS runtime.

Parses an existing `.pptx` into an immutable Dart model, lets a caller
replace individual slides, and re-serializes **only what changed** —
every other ZIP part (theme, slide masters/layouts, embedded fonts,
unrecognized custom parts) passes through byte-for-byte untouched. This
is a deliberately different contract from "build a deck from an API"
libraries like `pptxgenjs`: it's a patch tool for an existing file, not
a from-scratch generator.

See [DESIGN.md](DESIGN.md) for the full architecture and explicit scope
boundaries (what this package does and does not attempt to support).

## Status

Early development. See DESIGN.md's "Explicitly out of scope (v1)"
section for the current feature boundary.

## Usage

```dart
import 'dart:io';
import 'package:pptx4d/pptx4d.dart';

final bytes = await File('deck.pptx').readAsBytes();
final doc = PptxDocument.open(bytes);

final slide = doc.slides.first;
// ... build an updated PptxSlide, e.g. via slide.copyWith(...) ...
final updated = doc.replaceSlide(0, editedSlide);

await File('deck-edited.pptx').writeAsBytes(updated.save());
```

## Consumers

Built for [leaf](https://github.com/LeafAI/Leaf)'s `commander` Flutter
client, the same way `dart_quic` (in the
[quic4d](https://github.com/Worthies/quic4d) repo) is: a git dependency
pinned to a specific commit hash.

## License

MIT — see [LICENSE](LICENSE).
