import 'package:xml/xml.dart';

import '../model/color.dart';
import '../model/text.dart';
import '../ooxml/namespaces.dart';

/// Parses a `<a:p>` element into a [PptxParagraph].
PptxParagraph parseParagraph(XmlElement p) {
  final pPr = p.findElements('pPr', namespace: OoxmlNs.drawingml).firstOrNull;
  final alignment = _parseAlignment(pPr?.getAttribute('algn'));

  final runs =
      p.findElements('r', namespace: OoxmlNs.drawingml).map(_parseRun).toList();

  return PptxParagraph(alignment: alignment, runs: runs);
}

PptxTextRun _parseRun(XmlElement r) {
  final rPr = r.findElements('rPr', namespace: OoxmlNs.drawingml).firstOrNull;
  final t = r.findElements('t', namespace: OoxmlNs.drawingml).firstOrNull;

  return PptxTextRun(
    text: t?.innerText ?? '',
    bold: rPr?.getAttribute('b') == '1',
    italic: rPr?.getAttribute('i') == '1',
    underline: _parseUnderline(rPr?.getAttribute('u')),
    fontFamily: _parseFontFamily(rPr),
    fontSizePt: _parseFontSize(rPr?.getAttribute('sz')),
    color: _parseRunColor(rPr),
  );
}

PptxAlignment _parseAlignment(String? algn) {
  switch (algn) {
    case 'ctr':
      return PptxAlignment.center;
    case 'r':
      return PptxAlignment.right;
    case 'just':
      return PptxAlignment.justify;
    default:
      return PptxAlignment.left;
  }
}

/// OOXML's `u` attribute has many underline-style values (`sng`, `dbl`,
/// `heavy`, ...) -- this package's model only distinguishes
/// underlined-or-not (see PptxTextRun.underline's doc comment: a
/// format-native but deliberately small model), so any value other
/// than the absent/`"none"` case counts as underlined.
bool _parseUnderline(String? u) => u != null && u != 'none';

String? _parseFontFamily(XmlElement? rPr) {
  if (rPr == null) return null;
  final latin =
      rPr.findElements('latin', namespace: OoxmlNs.drawingml).firstOrNull;
  return latin?.getAttribute('typeface');
}

/// OOXML's `sz` attribute is font size in 100ths of a point.
double? _parseFontSize(String? sz) {
  if (sz == null) return null;
  final value = int.tryParse(sz);
  return value == null ? null : value / 100.0;
}

PptxColor? _parseRunColor(XmlElement? rPr) {
  if (rPr == null) return null;
  final solidFill =
      rPr.findElements('solidFill', namespace: OoxmlNs.drawingml).firstOrNull;
  return parseSolidFillColor(solidFill);
}

/// Shared with shape/fill parsing -- resolves a `<a:solidFill>`
/// element's own concrete RGB color, or null if it isn't a
/// `<a:srgbClr>` (see DESIGN.md's scope note on theme-indirect colors:
/// a `<a:schemeClr>` reference is not resolved and is treated the same
/// as "no color set", which is a safe under-approximation -- a caller
/// falls back to its own default rather than crashing).
PptxColor? parseSolidFillColor(XmlElement? solidFill) {
  if (solidFill == null) return null;
  final srgbClr = solidFill
      .findElements('srgbClr', namespace: OoxmlNs.drawingml)
      .firstOrNull;
  final hex = srgbClr?.getAttribute('val');
  if (hex == null) return null;

  final alphaEl =
      srgbClr!.findElements('alpha', namespace: OoxmlNs.drawingml).firstOrNull;
  final alphaPct =
      alphaEl == null ? null : int.tryParse(alphaEl.getAttribute('val') ?? '');
  final alpha = alphaPct == null ? 255 : (alphaPct * 255 / 100000).round();

  return PptxColor.fromHex(hex, alpha: alpha);
}

extension _FirstOrNull<T> on Iterable<T> {
  T? get firstOrNull => isEmpty ? null : first;
}
