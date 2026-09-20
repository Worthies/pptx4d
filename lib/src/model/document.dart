import 'dart:typed_data';

import '../generator/slide_generator.dart';
import '../ooxml/container.dart';
import '../parser/presentation_parser.dart';
import '../parser/slide_parser.dart';
import 'slide.dart';

/// A parsed `.pptx` deck. Immutable: [replaceSlide] returns a new
/// [PptxDocument] rather than mutating this one, mirroring every other
/// model class in this package (see DESIGN.md's "Immutability"
/// section) -- a caller's undo/redo stack is just an array of
/// [PptxDocument] (or, more likely, per-slide [PptxSlide]) snapshots.
class PptxDocument {
  final PptxContainer _container;
  final List<PptxSlide> slides;

  /// Part names that have been replaced since [_container] was last
  /// read from bytes -- exactly the set [save] must regenerate XML
  /// for; every other part in [_container] is copied through
  /// unchanged. See DESIGN.md's "container layer" section.
  final Set<String> _dirtyPartNames;

  PptxDocument._(this._container, this.slides, this._dirtyPartNames);

  /// Parses [bytes] (a `.pptx` file's raw content) into a
  /// [PptxDocument]. Throws [FormatException] if [bytes] isn't a valid
  /// ZIP, or is a ZIP missing the OOXML parts a `.pptx` must have
  /// (`ppt/presentation.xml`, at least one slide).
  static PptxDocument open(Uint8List bytes) {
    final container = PptxContainer.fromBytes(bytes);
    final presentation = parsePresentation(container);
    if (presentation.slidePartNames.isEmpty) {
      throw const FormatException('Not a valid .pptx: no slides found');
    }
    final slides = presentation.slidePartNames
        .map((partName) =>
            parseSlide(container, partName, presentation.slideSize))
        .toList();
    return PptxDocument._(container, slides, const {});
  }

  /// Returns a new [PptxDocument] with the slide at [index] replaced by
  /// [slide]. [slide.partName] must equal the current slide's own
  /// `partName` (this replaces a slide's *content*, not its identity/
  /// position in the deck -- reordering/adding/removing slides is out
  /// of scope for v1, see DESIGN.md) -- throws [ArgumentError]
  /// otherwise.
  PptxDocument replaceSlide(int index, PptxSlide slide) {
    final current = slides[index];
    if (slide.partName != current.partName) {
      throw ArgumentError(
          'replaceSlide must preserve partName (was "${current.partName}", '
          'got "${slide.partName}") -- adding/removing/reordering slides '
          'is not supported in this version');
    }
    final newSlides = List<PptxSlide>.of(slides);
    newSlides[index] = slide;
    return PptxDocument._(
      _container,
      newSlides,
      {..._dirtyPartNames, slide.partName},
    );
  }

  /// Serializes this document back to `.pptx` bytes. Every slide named
  /// in [_dirtyPartNames] is regenerated from the current model; every
  /// other part in the original container (including slides never
  /// replaced, the theme, masters/layouts, embedded fonts, and any
  /// part this package's parser never even looked at) is copied
  /// through byte-for-byte unchanged. See DESIGN.md's "container
  /// layer" section for why this is the source of this package's
  /// fidelity guarantee.
  Uint8List save() {
    if (_dirtyPartNames.isEmpty) {
      // Nothing edited -- still round-trips through the container
      // (re-zips every original part), rather than special-casing
      // "return the original bytes verbatim", so behavior stays
      // consistent regardless of whether anything changed.
      return _container.toBytes();
    }

    for (final slide in slides) {
      if (!_dirtyPartNames.contains(slide.partName)) continue;
      generateSlide(_container, slide);
    }

    return _container.toBytes();
  }
}
