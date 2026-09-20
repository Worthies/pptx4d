/// EMU (English Metric Units) is OOXML's native length unit for
/// PresentationML geometry -- 914400 EMU per inch, 12700 EMU per point.
/// Every geometry value in this package's model stays in raw EMU rather
/// than being converted to points/pixels internally (see DESIGN.md's
/// "Units" section): a value read from a file and never touched by a
/// caller round-trips exactly, with no accumulated floating-point drift
/// from repeated unit conversions. A caller's UI layer converts EMU to
/// its own rendering units at its own boundary.
const int emuPerInch = 914400;
const int emuPerPoint = 12700;

/// A 2D position in EMU, relative to a slide's own top-left origin.
/// Immutable -- see this package's wider immutability convention
/// (DESIGN.md's "Immutability" section).
class EmuPoint {
  final int x;
  final int y;

  const EmuPoint(this.x, this.y);

  EmuPoint copyWith({int? x, int? y}) => EmuPoint(x ?? this.x, y ?? this.y);

  @override
  bool operator ==(Object other) =>
      other is EmuPoint && other.x == x && other.y == y;

  @override
  int get hashCode => Object.hash(x, y);

  @override
  String toString() => 'EmuPoint($x, $y)';
}

/// A 2D size in EMU. Immutable.
class EmuSize {
  final int width;
  final int height;

  const EmuSize(this.width, this.height);

  EmuSize copyWith({int? width, int? height}) =>
      EmuSize(width ?? this.width, height ?? this.height);

  @override
  bool operator ==(Object other) =>
      other is EmuSize && other.width == width && other.height == height;

  @override
  int get hashCode => Object.hash(width, height);

  @override
  String toString() => 'EmuSize($width, $height)';
}

/// A shape's placement on its slide: position + size (both EMU) plus an
/// optional rotation in degrees (OOXML itself stores rotation in
/// 60,000ths of a degree via the `rot` attribute -- converted to plain
/// degrees at parse time so callers never need to know that OOXML-ism;
/// [EmuTransform.rotOoxmlUnits] converts back for the generator).
/// Immutable.
class EmuTransform {
  final EmuPoint position;
  final EmuSize size;

  /// Clockwise rotation in degrees, 0 when unset. OOXML allows any
  /// value (including negative and values beyond 360); this is stored
  /// exactly as parsed/set, never normalized, so an unedited value
  /// round-trips exactly.
  final double rotationDegrees;

  /// Horizontal flip (`flipH` in OOXML).
  final bool flipHorizontal;

  /// Vertical flip (`flipV` in OOXML).
  final bool flipVertical;

  const EmuTransform({
    required this.position,
    required this.size,
    this.rotationDegrees = 0,
    this.flipHorizontal = false,
    this.flipVertical = false,
  });

  /// OOXML's `rot` attribute is 60,000ths of a degree.
  int get rotOoxmlUnits => (rotationDegrees * 60000).round();

  EmuTransform copyWith({
    EmuPoint? position,
    EmuSize? size,
    double? rotationDegrees,
    bool? flipHorizontal,
    bool? flipVertical,
  }) {
    return EmuTransform(
      position: position ?? this.position,
      size: size ?? this.size,
      rotationDegrees: rotationDegrees ?? this.rotationDegrees,
      flipHorizontal: flipHorizontal ?? this.flipHorizontal,
      flipVertical: flipVertical ?? this.flipVertical,
    );
  }

  @override
  bool operator ==(Object other) =>
      other is EmuTransform &&
      other.position == position &&
      other.size == size &&
      other.rotationDegrees == rotationDegrees &&
      other.flipHorizontal == flipHorizontal &&
      other.flipVertical == flipVertical;

  @override
  int get hashCode => Object.hash(
      position, size, rotationDegrees, flipHorizontal, flipVertical);

  @override
  String toString() =>
      'EmuTransform(position: $position, size: $size, rotationDegrees: '
      '$rotationDegrees, flipHorizontal: $flipHorizontal, flipVertical: '
      '$flipVertical)';
}
