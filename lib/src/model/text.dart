import 'color.dart';

/// Paragraph-level horizontal alignment (`<a:pPr algn="...">`).
enum PptxAlignment { left, center, right, justify }

/// A paragraph's own bullet/numbering state (`<a:pPr>`'s `<a:buNone>`/
/// `<a:buChar>`/`<a:buAutoNum>` child, mutually exclusive in OOXML).
/// [PptxBulletType.none] is also this model's default for a paragraph
/// with no bullet element at all -- this package doesn't resolve
/// placeholder/layout/master-inherited bullet formatting (see
/// [PptxParagraph]'s own doc comment on why run/paragraph properties
/// generally aren't inheritance-resolved), so "inherits a bullet from
/// its layout" and "explicitly has no bullet" are both represented the
/// same way here; a caller that cares about that distinction would
/// need to resolve the layout itself; commander's own PPTX editor
/// doesn't.
enum PptxBulletType { none, bullet, numbered }

/// One run of uniformly-formatted text within a paragraph -- OOXML's
/// `<a:r>` (a `<a:rPr>` properties element plus a `<a:t>` text node).
/// This is a **format-native** model: it mirrors OOXML's own run
/// properties directly, not any particular rich-text editor's internal
/// representation (e.g. Quill's Delta format) -- a caller's UI layer
/// owns translating to/from whatever widget it renders with (see
/// DESIGN.md's "Scope" section). Immutable.
class PptxTextRun {
  final String text;
  final bool bold;
  final bool italic;
  final bool underline;

  /// `<a:rPr strike="sngStrike">` (or any value other than absent/
  /// `"noStrike"`) -- like [underline], OOXML's own `strike` attribute
  /// has multiple strikethrough styles (`sngStrike`, `dblStrike`) this
  /// model collapses to a single on/off flag, the same simplification
  /// [underline] already makes for its own multi-valued `u` attribute.
  final bool strikethrough;

  /// Null when the run doesn't override its paragraph/placeholder's
  /// inherited font -- see PptxParagraph's own doc comment on
  /// inheritance. Never invented/defaulted by the parser.
  final String? fontFamily;

  /// In points. Null when not overridden -- see [fontFamily]'s own
  /// note on inheritance.
  final double? fontSizePt;

  /// Null when not overridden.
  final PptxColor? color;

  const PptxTextRun({
    required this.text,
    this.bold = false,
    this.italic = false,
    this.underline = false,
    this.strikethrough = false,
    this.fontFamily,
    this.fontSizePt,
    this.color,
  });

  PptxTextRun copyWith({
    String? text,
    bool? bold,
    bool? italic,
    bool? underline,
    bool? strikethrough,
    String? fontFamily,
    double? fontSizePt,
    PptxColor? color,
  }) {
    return PptxTextRun(
      text: text ?? this.text,
      bold: bold ?? this.bold,
      italic: italic ?? this.italic,
      underline: underline ?? this.underline,
      strikethrough: strikethrough ?? this.strikethrough,
      fontFamily: fontFamily ?? this.fontFamily,
      fontSizePt: fontSizePt ?? this.fontSizePt,
      color: color ?? this.color,
    );
  }

  @override
  bool operator ==(Object other) =>
      other is PptxTextRun &&
      other.text == text &&
      other.bold == bold &&
      other.italic == italic &&
      other.underline == underline &&
      other.strikethrough == strikethrough &&
      other.fontFamily == fontFamily &&
      other.fontSizePt == fontSizePt &&
      other.color == color;

  @override
  int get hashCode => Object.hash(text, bold, italic, underline, strikethrough,
      fontFamily, fontSizePt, color);

  @override
  String toString() => 'PptxTextRun("$text", bold: $bold, italic: $italic, '
      'underline: $underline, strikethrough: $strikethrough, fontFamily: '
      '$fontFamily, fontSizePt: $fontSizePt, color: $color)';
}

/// One paragraph within a text box -- OOXML's `<a:p>` (a `<a:pPr>`
/// paragraph-properties element plus a list of `<a:r>` runs). Immutable.
///
/// A run's own unset fields (see [PptxTextRun]'s null fields) are left
/// null rather than resolved against inherited placeholder/layout/master
/// formatting at parse time -- resolving that inheritance chain would
/// require modeling slide layouts/masters far beyond this package's
/// scope (see DESIGN.md). A caller rendering this model is responsible
/// for falling back to its own default text style for an unset field.
class PptxParagraph {
  final PptxAlignment alignment;
  final List<PptxTextRun> runs;

  /// See [PptxBulletType]'s own doc comment.
  final PptxBulletType bulletType;

  /// The bullet glyph (`<a:buChar char="...">`'s own `char` attribute,
  /// e.g. `"\u2022"` for a solid round bullet) -- only meaningful when
  /// [bulletType] is [PptxBulletType.bullet]; null otherwise. Never
  /// defaulted by the parser (a caller rendering a
  /// [PptxBulletType.bullet] paragraph with a null [bulletChar] should
  /// fall back to its own default glyph, e.g. "•").
  final String? bulletChar;

  /// Line spacing as a percentage of a single line (100.0 = single
  /// spacing, 150.0 = 1.5x, 200.0 = double) -- OOXML's own
  /// `<a:lnSpc><a:spcPct val="..."/></a:lnSpc>`, where `val` is stored
  /// in 1000ths of a percent (150000 = 150%). Null when unset (this
  /// package doesn't resolve the placeholder/layout/master-inherited
  /// default the way it doesn't resolve any other inherited
  /// formatting -- see this class's own doc comment); a caller should
  /// treat null the same as 100.0 (single spacing) for rendering.
  /// `<a:spcPts>` (an absolute point size rather than a percentage) is
  /// out of this package's scope -- only the percentage form is
  /// modeled, since it's what PowerPoint's own line-spacing dropdown
  /// actually writes.
  final double? lineSpacingPercent;

  PptxParagraph({
    this.alignment = PptxAlignment.left,
    List<PptxTextRun> runs = const [],
    this.bulletType = PptxBulletType.none,
    this.bulletChar,
    this.lineSpacingPercent,
  }) : runs = List.unmodifiable(runs);

  /// The paragraph's full plain text, runs concatenated in order --
  /// convenience for a caller that only needs the text content (e.g.
  /// an outline view), not per-run formatting.
  String get plainText => runs.map((r) => r.text).join();

  PptxParagraph copyWith({
    PptxAlignment? alignment,
    List<PptxTextRun>? runs,
    PptxBulletType? bulletType,
    String? bulletChar,
    double? lineSpacingPercent,
  }) {
    return PptxParagraph(
      alignment: alignment ?? this.alignment,
      runs: runs ?? this.runs,
      bulletType: bulletType ?? this.bulletType,
      bulletChar: bulletChar ?? this.bulletChar,
      lineSpacingPercent: lineSpacingPercent ?? this.lineSpacingPercent,
    );
  }

  @override
  bool operator ==(Object other) {
    if (other is! PptxParagraph) return false;
    if (other.alignment != alignment) return false;
    if (other.bulletType != bulletType) return false;
    if (other.bulletChar != bulletChar) return false;
    if (other.lineSpacingPercent != lineSpacingPercent) return false;
    if (other.runs.length != runs.length) return false;
    for (var i = 0; i < runs.length; i++) {
      if (other.runs[i] != runs[i]) return false;
    }
    return true;
  }

  @override
  int get hashCode => Object.hash(alignment, bulletType, bulletChar,
      lineSpacingPercent, Object.hashAll(runs));

  @override
  String toString() => 'PptxParagraph(alignment: $alignment, bulletType: '
      '$bulletType, bulletChar: $bulletChar, lineSpacingPercent: '
      '$lineSpacingPercent, runs: $runs)';
}
