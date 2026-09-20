/// A resolved, concrete RGB color -- see DESIGN.md's "Explicitly out of
/// scope" section on why this package never keeps a theme-indirect
/// color reference (`<a:schemeClr>` etc.) in the model: colors are
/// resolved to concrete RGB at parse time, and a save always writes a
/// concrete `<a:srgbClr>`, never re-introducing a theme reference. This
/// is a permanent, deliberate simplification (the same one `pptxgenjs`
/// has, for the same reason: round-tripping theme-relative color
/// requires modeling the entire theme part).
class PptxColor {
  /// 0-255.
  final int red;
  final int green;
  final int blue;

  /// 0-255, 255 = fully opaque. OOXML alpha (`<a:alpha>`) is stored as
  /// a percentage in 1000ths (100000 = 100%) -- converted to a plain
  /// 0-255 byte at parse time.
  final int alpha;

  const PptxColor({
    required this.red,
    required this.green,
    required this.blue,
    this.alpha = 255,
  });

  /// Parses a 6-digit hex string (`"RRGGBB"`, case-insensitive, no
  /// leading `#`) -- the format OOXML's `<a:srgbClr val="RRGGBB"/>`
  /// uses.
  factory PptxColor.fromHex(String hex, {int alpha = 255}) {
    final normalized = hex.startsWith('#') ? hex.substring(1) : hex;
    if (normalized.length != 6) {
      throw FormatException('Expected 6 hex digits, got "$hex"');
    }
    final value = int.parse(normalized, radix: 16);
    return PptxColor(
      red: (value >> 16) & 0xFF,
      green: (value >> 8) & 0xFF,
      blue: value & 0xFF,
      alpha: alpha,
    );
  }

  /// The 6-digit hex form OOXML's `<a:srgbClr val="..."/>` expects,
  /// uppercase, no leading `#`.
  String get hex => '${red.toRadixString(16).padLeft(2, '0')}'
          '${green.toRadixString(16).padLeft(2, '0')}'
          '${blue.toRadixString(16).padLeft(2, '0')}'
      .toUpperCase();

  PptxColor copyWith({int? red, int? green, int? blue, int? alpha}) {
    return PptxColor(
      red: red ?? this.red,
      green: green ?? this.green,
      blue: blue ?? this.blue,
      alpha: alpha ?? this.alpha,
    );
  }

  @override
  bool operator ==(Object other) =>
      other is PptxColor &&
      other.red == red &&
      other.green == green &&
      other.blue == blue &&
      other.alpha == alpha;

  @override
  int get hashCode => Object.hash(red, green, blue, alpha);

  @override
  String toString() => 'PptxColor(#$hex, alpha: $alpha)';
}
