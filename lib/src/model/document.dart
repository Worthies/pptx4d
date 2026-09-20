import 'dart:typed_data';

import '../generator/presentation_generator.dart';
import '../generator/slide_generator.dart';
import '../generator/slide_structure_generator.dart';
import '../ooxml/container.dart';
import '../ooxml/relationships.dart';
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
  /// position in the deck -- use [addBlankSlide]/[duplicateSlide]/
  /// [removeSlide]/[reorderSlides] for structural edits) -- throws
  /// [ArgumentError] otherwise.
  PptxDocument replaceSlide(int index, PptxSlide slide) {
    final current = slides[index];
    if (slide.partName != current.partName) {
      throw ArgumentError(
          'replaceSlide must preserve partName (was "${current.partName}", '
          'got "${slide.partName}") -- use addBlankSlide/duplicateSlide/'
          'removeSlide/reorderSlides for structural edits');
    }
    final newSlides = List<PptxSlide>.of(slides);
    newSlides[index] = slide;
    return PptxDocument._(
      _container,
      newSlides,
      {..._dirtyPartNames, slide.partName},
    );
  }

  /// Inserts a new, empty slide immediately after [afterIndex] (pass
  /// -1 to insert at the very start), using the same slide layout as
  /// the slide currently at [afterIndex] (or, when [afterIndex] is -1
  /// or the deck has no slides yet, the first existing slide's own
  /// layout -- a deck always has at least one slide per [open]'s own
  /// contract, so this always has something to copy the layout
  /// relationship from). Registers the new slide's own ZIP part,
  /// `_rels` file, `[Content_Types].xml` entry, and
  /// `presentation.xml` `<p:sldId>` all in one step. Throws
  /// [RangeError] if [afterIndex] is out of range (anything from -1 to
  /// `slides.length - 1` inclusive is valid).
  PptxDocument addBlankSlide({required int afterIndex}) {
    if (afterIndex < -1 || afterIndex >= slides.length) {
      throw RangeError.range(afterIndex, -1, slides.length - 1, 'afterIndex');
    }

    final container = _container.copy();
    final newPartName = uniqueSlidePartName(container);

    // Copy the layout relationship from a neighboring slide (or the
    // deck's first slide) so the new slide resolves to a real layout
    // rather than being layout-less (which real PowerPoint tolerates
    // but treats as a warning-worthy oddity) -- see this method's own
    // doc comment.
    final layoutSourceIndex = afterIndex == -1 ? 0 : afterIndex;
    final layoutRel = _slideLayoutRelationship(slides[layoutSourceIndex]);

    container.replacePart(newPartName, buildBlankSlideXml());
    var rels = const PptxRelationships([]);
    if (layoutRel != null) {
      rels = rels.copyWithAdded(PptxRelationship(
        id: rels.nextRelationshipId(),
        type: layoutRel.type,
        target: layoutRel.target,
      ));
    }
    container.replacePart(
        PptxRelationships.relsPathFor(newPartName), rels.toBytes());

    final relationshipId = registerNewSlidePart(container, newPartName);

    final presentationBytes = container.partBytes('ppt/presentation.xml')!;
    container.replacePart(
      'ppt/presentation.xml',
      insertSlideId(
        presentationBytes,
        afterPosition: afterIndex,
        relationshipId: relationshipId,
      ),
    );

    final newSlide = PptxSlide(
      partName: newPartName,
      size: slides[layoutSourceIndex].size,
    );
    final newSlides = List<PptxSlide>.of(slides)
      ..insert(afterIndex + 1, newSlide);

    return PptxDocument._(container, newSlides, _dirtyPartNames);
  }

  /// Inserts a full copy of the slide at [index] immediately after it
  /// -- same shapes/background, a fresh ZIP part name, and the same
  /// layout relationship as the original. Throws [RangeError] if
  /// [index] is out of range.
  PptxDocument duplicateSlide(int index) {
    if (index < 0 || index >= slides.length) {
      throw RangeError.range(index, 0, slides.length - 1, 'index');
    }

    final container = _container.copy();
    final newPartName = uniqueSlidePartName(container);
    final originalSlide = slides[index];
    final duplicatedSlide = originalSlide.copyWith(partName: newPartName);

    // Copy the original slide's own layout relationship (and only
    // that -- any *other* relationship the original slide had, e.g. to
    // a picture, is regenerated fresh by generateSlide below from the
    // duplicated slide's own shape list, exactly like any other dirty
    // slide's save path).
    final layoutRel = _slideLayoutRelationship(originalSlide);
    var rels = const PptxRelationships([]);
    if (layoutRel != null) {
      rels = rels.copyWithAdded(PptxRelationship(
        id: rels.nextRelationshipId(),
        type: layoutRel.type,
        target: layoutRel.target,
      ));
    }
    container.replacePart(
        PptxRelationships.relsPathFor(newPartName), rels.toBytes());

    final relationshipId = registerNewSlidePart(container, newPartName);
    generateSlide(container, duplicatedSlide);

    final presentationBytes = container.partBytes('ppt/presentation.xml')!;
    container.replacePart(
      'ppt/presentation.xml',
      insertSlideId(
        presentationBytes,
        afterPosition: index,
        relationshipId: relationshipId,
      ),
    );

    final newSlides = List<PptxSlide>.of(slides)
      ..insert(index + 1, duplicatedSlide);

    return PptxDocument._(container, newSlides, _dirtyPartNames);
  }

  /// Removes the slide at [index] from the deck entirely -- its own
  /// ZIP part, `_rels` file, `[Content_Types].xml` override, and
  /// `presentation.xml` relationship/`<p:sldId>` entry are all
  /// dropped. Throws [RangeError] if [index] is out of range, or
  /// [StateError] if this is the deck's only remaining slide (a
  /// `.pptx` with zero slides isn't valid -- see [open]'s own
  /// contract).
  PptxDocument removeSlide(int index) {
    if (index < 0 || index >= slides.length) {
      throw RangeError.range(index, 0, slides.length - 1, 'index');
    }
    if (slides.length == 1) {
      throw StateError('cannot remove the only slide in a deck');
    }

    final container = _container.copy();
    final slide = slides[index];
    final relationshipId = _slidePresentationRelationshipId(container, slide);

    if (relationshipId != null) {
      final presentationBytes = container.partBytes('ppt/presentation.xml')!;
      container.replacePart(
        'ppt/presentation.xml',
        removeSlideId(presentationBytes, relationshipId),
      );
      unregisterSlidePart(container, slide.partName, relationshipId);
    }

    final newSlides = List<PptxSlide>.of(slides)..removeAt(index);
    final newDirty = Set<String>.of(_dirtyPartNames)..remove(slide.partName);

    return PptxDocument._(container, newSlides, newDirty);
  }

  /// Reorders slides per [newOrder] -- `newOrder[i]` is the *current*
  /// index of whichever slide should end up at position `i` (e.g.
  /// `[1, 0, 2]` swaps the first two slides of a 3-slide deck). Throws
  /// [ArgumentError] if [newOrder] isn't a permutation of
  /// `0..slides.length - 1`.
  PptxDocument reorderSlides(List<int> newOrder) {
    final container = _container.copy();
    final presentationBytes = container.partBytes('ppt/presentation.xml')!;
    container.replacePart(
      'ppt/presentation.xml',
      reorderSlideIds(presentationBytes, newOrder),
    );

    final newSlides = [for (final oldIndex in newOrder) slides[oldIndex]];
    return PptxDocument._(container, newSlides, _dirtyPartNames);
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

  /// The `<Relationship Type=".../slideLayout">` entry from [slide]'s
  /// own `_rels` file, if any -- resolved fresh from [_container]
  /// rather than cached on [PptxSlide] itself (this package's v1
  /// model doesn't carry a slide's own relationship set forward at
  /// all -- see `slide_generator.dart`'s own note on pictures for the
  /// same limitation applied there).
  PptxRelationship? _slideLayoutRelationship(PptxSlide slide) {
    final relsBytes =
        _container.partBytes(PptxRelationships.relsPathFor(slide.partName));
    if (relsBytes == null) return null;
    final rels = PptxRelationships.parse(relsBytes);
    for (final rel in rels.relationships) {
      if (rel.type.endsWith('/slideLayout')) return rel;
    }
    return null;
  }

  /// The `r:id` [slide] is referenced by by from
  /// `ppt/presentation.xml`'s own `<p:sldIdLst>` -- resolved via
  /// `ppt/presentation.xml`'s own `_rels` file (which maps relationship
  /// ids to slide part paths), the reverse of what
  /// `presentation_parser.dart` does when opening a deck.
  String? _slidePresentationRelationshipId(
      PptxContainer container, PptxSlide slide) {
    final relsBytes = container
        .partBytes(PptxRelationships.relsPathFor('ppt/presentation.xml'));
    if (relsBytes == null) return null;
    final rels = PptxRelationships.parse(relsBytes);
    final targetSuffix = slide.partName.startsWith('ppt/')
        ? slide.partName.substring('ppt/'.length)
        : slide.partName;
    for (final rel in rels.relationships) {
      if (rel.target == targetSuffix) return rel.id;
    }
    return null;
  }
}
