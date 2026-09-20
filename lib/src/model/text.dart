import 'color.dart';

/// Paragraph-level horizontal alignment (`<a:pPr algn="...">`).
enum PptxAlignment { left, center, right, justify }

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
    this.fontFamily,
    this.fontSizePt,
    this.color,
  });

  PptxTextRun copyWith({
    String? text,
    bool? bold,
    bool? italic,
    bool? underline,
    String? fontFamily,
    double? fontSizePt,
    PptxColor? color,
  }) {
    return PptxTextRun(
      text: text ?? this.text,
      bold: bold ?? this.bold,
      italic: italic ?? this.italic,
      underline: underline ?? this.underline,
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
      other.fontFamily == fontFamily &&
      other.fontSizePt == fontSizePt &&
      other.color == color;

  @override
  int get hashCode =>
      Object.hash(text, bold, italic, underline, fontFamily, fontSizePt, color);

  @override
  String toString() => 'PptxTextRun("$text", bold: $bold, italic: $italic, '
      'underline: $underline, fontFamily: $fontFamily, fontSizePt: '
      '$fontSizePt, color: $color)';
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

  PptxParagraph({
    this.alignment = PptxAlignment.left,
    List<PptxTextRun> runs = const [],
  }) : runs = List.unmodifiable(runs);

  /// The paragraph's full plain text, runs concatenated in order --
  /// convenience for a caller that only needs the text content (e.g.
  /// an outline view), not per-run formatting.
  String get plainText => runs.map((r) => r.text).join();

  PptxParagraph copyWith({
    PptxAlignment? alignment,
    List<PptxTextRun>? runs,
  }) {
    return PptxParagraph(
      alignment: alignment ?? this.alignment,
      runs: runs ?? this.runs,
    );
  }

  @override
  bool operator ==(Object other) {
    if (other is! PptxParagraph) return false;
    if (other.alignment != alignment) return false;
    if (other.runs.length != runs.length) return false;
    for (var i = 0; i < runs.length; i++) {
      if (other.runs[i] != runs[i]) return false;
    }
    return true;
  }

  @override
  int get hashCode => Object.hash(alignment, Object.hashAll(runs));

  @override
  String toString() => 'PptxParagraph(alignment: $alignment, runs: $runs)';
}
