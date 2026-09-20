import 'color.dart';
import 'geometry.dart';
import 'shape.dart';

/// One slide (`ppt/slides/slideN.xml`). Immutable -- see [PptxShape]'s
/// own doc comment on why every shape subclass is too, and DESIGN.md's
/// "Immutability" section for the wider convention this follows.
class PptxSlide {
  /// The part name this slide was parsed from (e.g.
  /// `"ppt/slides/slide1.xml"`) -- carried through so
  /// [PptxDocument.replaceSlide] knows which container part to mark
  /// dirty and regenerate on save, without a caller needing to know
  /// OOXML's own part-naming scheme.
  final String partName;

  /// The slide's own size in EMU -- normally identical across every
  /// slide in a deck (inherited from `presentation.xml`'s `<p:sldSz>`),
  /// carried per-slide here purely for convenience so a caller
  /// rendering one slide doesn't need to separately hold the document.
  final EmuSize size;

  /// Background fill color, or null when the slide has no explicit
  /// background override (inherits its layout/master's background,
  /// which this package does not resolve -- see DESIGN.md's scope
  /// notes on layouts/masters).
  final PptxColor? background;

  final List<PptxShape> shapes;

  PptxSlide({
    required this.partName,
    required this.size,
    this.background,
    List<PptxShape> shapes = const [],
  }) : shapes = List.unmodifiable(shapes);

  PptxSlide copyWith({
    String? partName,
    EmuSize? size,
    PptxColor? background,
    List<PptxShape>? shapes,
  }) {
    return PptxSlide(
      partName: partName ?? this.partName,
      size: size ?? this.size,
      background: background ?? this.background,
      shapes: shapes ?? this.shapes,
    );
  }

  @override
  String toString() =>
      'PptxSlide(partName: $partName, size: $size, background: '
      '$background, shapes: ${shapes.length})';
}
