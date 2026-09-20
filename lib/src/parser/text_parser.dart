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

  final (bulletType, bulletChar) = _parseBullet(pPr);

  return PptxParagraph(
    alignment: alignment,
    runs: runs,
    bulletType: bulletType,
    bulletChar: bulletChar,
    lineSpacingPercent: _parseLineSpacingPercent(pPr),
  );
}

PptxTextRun _parseRun(XmlElement r) {
  final rPr = r.findElements('rPr', namespace: OoxmlNs.drawingml).firstOrNull;
  final t = r.findElements('t', namespace: OoxmlNs.drawingml).firstOrNull;

  return PptxTextRun(
    text: t?.innerText ?? '',
    bold: rPr?.getAttribute('b') == '1',
    italic: rPr?.getAttribute('i') == '1',
    underline: _parseUnderline(rPr?.getAttribute('u')),
    strikethrough: _parseStrikethrough(rPr?.getAttribute('strike')),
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

/// OOXML's `strike` attribute has multiple strikethrough styles
/// (`sngStrike`, `dblStrike`) -- like [_parseUnderline], this model
/// only distinguishes struck-through-or-not; any value other than the
/// absent/`"noStrike"` case counts as struck through.
bool _parseStrikethrough(String? strike) =>
    strike != null && strike != 'noStrike';

/// Parses a `<a:pPr>`'s mutually-exclusive `<a:buNone>`/`<a:buChar>`/
/// `<a:buAutoNum>` child into (bulletType, bulletChar) -- see
/// [PptxBulletType]'s own doc comment on why the absence of any of
/// these three elements is also treated as [PptxBulletType.none].
(PptxBulletType, String?) _parseBullet(XmlElement? pPr) {
  if (pPr == null) return (PptxBulletType.none, null);
  final buChar =
      pPr.findElements('buChar', namespace: OoxmlNs.drawingml).firstOrNull;
  if (buChar != null) {
    return (PptxBulletType.bullet, buChar.getAttribute('char'));
  }
  final buAutoNum =
      pPr.findElements('buAutoNum', namespace: OoxmlNs.drawingml).firstOrNull;
  if (buAutoNum != null) {
    return (PptxBulletType.numbered, null);
  }
  return (PptxBulletType.none, null);
}

/// Parses a `<a:pPr>`'s `<a:lnSpc><a:spcPct val="..."/></a:lnSpc>` into
/// a plain percentage (`val` is stored in 1000ths of a percent) -- see
/// [PptxParagraph.lineSpacingPercent]'s own doc comment on why
/// `<a:spcPts>` (an absolute point size) isn't modeled.
double? _parseLineSpacingPercent(XmlElement? pPr) {
  final lnSpc =
      pPr?.findElements('lnSpc', namespace: OoxmlNs.drawingml).firstOrNull;
  final spcPct =
      lnSpc?.findElements('spcPct', namespace: OoxmlNs.drawingml).firstOrNull;
  final val = spcPct?.getAttribute('val');
  if (val == null) return null;
  final thousandths = int.tryParse(val);
  return thousandths == null ? null : thousandths / 1000.0;
}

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
