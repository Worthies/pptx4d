import 'package:xml/xml.dart';

import '../model/geometry.dart';
import '../model/shape.dart';
import '../model/text.dart';
import '../ooxml/namespaces.dart';
import 'text_parser.dart';

/// Resolves a media part's raw bytes + MIME type given a slide's own
/// relationship id (`r:embed="rIdN"` on a `<a:blip>`) -- supplied by
/// the caller (slide_parser.dart) since resolving `rIdN` -> media part
/// path requires that slide's own `_rels` file, and then reading that
/// part's bytes/content-type requires the container -- neither of
/// which this file needs to know about directly.
typedef MediaResolver = ResolvedMedia? Function(String relationshipId);

class ResolvedMedia {
  final List<int> bytes;
  final String mimeType;

  const ResolvedMedia(this.bytes, this.mimeType);
}

/// Parses one `<p:sp>`, `<p:pic>`, or other direct child of
/// `<p:spTree>` into a [PptxShape]. Returns null for an element this
/// package's model doesn't represent at all (e.g. `<p:graphicFrame>`
/// for a table/chart -- see DESIGN.md's scope) -- the caller drops such
/// shapes from the parsed model's [PptxSlide.shapes] list; they are
/// still preserved perfectly on save since the *raw slide XML* for an
/// unedited slide is never touched at all (see DESIGN.md's "container
/// layer" section) -- losing them from the *model* only matters if a
/// caller then edits and saves that exact slide, in which case those
/// shapes are lost. This is a deliberate, documented v1 limitation, not
/// a bug: editing a slide containing an unsupported shape type is out
/// of scope until that shape type is added to the model.
PptxShape? parseShape(XmlElement el, MediaResolver resolveMedia) {
  final localName = el.name.local;
  switch (localName) {
    case 'sp':
      return _parseAutoShapeOrTextBox(el);
    case 'pic':
      return _parsePicture(el, resolveMedia);
    default:
      return null;
  }
}

int _parseId(XmlElement? cNvPr) {
  final id = cNvPr?.getAttribute('id');
  return id == null ? 0 : int.tryParse(id) ?? 0;
}

String _parseName(XmlElement? cNvPr) => cNvPr?.getAttribute('name') ?? '';

XmlElement? _findCNvPr(XmlElement nvPr) =>
    nvPr.findElements('cNvPr', namespace: OoxmlNs.presentationml).firstOrNull;

EmuTransform _parseTransform(XmlElement? spPr) {
  final xfrm =
      spPr?.findElements('xfrm', namespace: OoxmlNs.drawingml).firstOrNull;
  if (xfrm == null) {
    return const EmuTransform(position: EmuPoint(0, 0), size: EmuSize(0, 0));
  }
  final off =
      xfrm.findElements('off', namespace: OoxmlNs.drawingml).firstOrNull;
  final ext =
      xfrm.findElements('ext', namespace: OoxmlNs.drawingml).firstOrNull;
  final x = int.tryParse(off?.getAttribute('x') ?? '') ?? 0;
  final y = int.tryParse(off?.getAttribute('y') ?? '') ?? 0;
  final cx = int.tryParse(ext?.getAttribute('cx') ?? '') ?? 0;
  final cy = int.tryParse(ext?.getAttribute('cy') ?? '') ?? 0;
  final rot = int.tryParse(xfrm.getAttribute('rot') ?? '') ?? 0;

  return EmuTransform(
    position: EmuPoint(x, y),
    size: EmuSize(cx, cy),
    rotationDegrees: rot / 60000.0,
    flipHorizontal: xfrm.getAttribute('flipH') == '1',
    flipVertical: xfrm.getAttribute('flipV') == '1',
  );
}

List<PptxParagraph>? _parseTextBody(XmlElement sp) {
  final txBody =
      sp.findElements('txBody', namespace: OoxmlNs.presentationml).firstOrNull;
  if (txBody == null) return null;
  final paragraphs = txBody
      .findElements('p', namespace: OoxmlNs.drawingml)
      .map(parseParagraph)
      .toList();
  return paragraphs;
}

PptxShape _parseAutoShapeOrTextBox(XmlElement sp) {
  final nvSpPr =
      sp.findElements('nvSpPr', namespace: OoxmlNs.presentationml).firstOrNull;
  final cNvPr = nvSpPr == null ? null : _findCNvPr(nvSpPr);
  final spPr =
      sp.findElements('spPr', namespace: OoxmlNs.presentationml).firstOrNull;

  final id = _parseId(cNvPr);
  final name = _parseName(cNvPr);
  final transform = _parseTransform(spPr);
  final paragraphs = _parseTextBody(sp);

  final prstGeom =
      spPr?.findElements('prstGeom', namespace: OoxmlNs.drawingml).firstOrNull;
  final prst = prstGeom?.getAttribute('prst');

  // A plain text box (no visible fill/line/prstGeom -- authored via
  // PowerPoint's own "Insert Text Box") still gets a <p:sp> with a
  // <a:prstGeom prst="rect"> and no visible geometry -- distinguishing
  // "this is really a text box" from "this is a filled/outlined
  // rectangle that happens to also contain text" by prst alone is not
  // reliable. This package represents both as PptxAutoShape when a
  // fill/line is present, and as the simpler PptxTextBox only when
  // there is genuinely no fill, no line, and the shape's own prst is
  // unset or "rect" (PowerPoint's default for an inserted text box).
  final fill = _parseFill(spPr);
  final line = _parseLine(spPr);
  final looksLikePlainTextBox =
      fill == null && line == null && (prst == null || prst == 'rect');

  if (looksLikePlainTextBox && paragraphs != null) {
    return PptxTextBox(
      id: id,
      name: name,
      transform: transform,
      paragraphs: paragraphs,
    );
  }

  return PptxAutoShape(
    id: id,
    name: name,
    transform: transform,
    shapeType: _parseShapeType(prst),
    fill: fill,
    lineColor: line?.$1,
    lineWidthEmu: line?.$2,
    paragraphs: paragraphs,
  );
}

PptxShapeType _parseShapeType(String? prst) {
  switch (prst) {
    case 'rect':
      return PptxShapeType.rectangle;
    case 'ellipse':
      return PptxShapeType.oval;
    case 'line':
      return PptxShapeType.line;
    default:
      return PptxShapeType.other;
  }
}

dynamic _parseFill(XmlElement? spPr) {
  final solidFill =
      spPr?.findElements('solidFill', namespace: OoxmlNs.drawingml).firstOrNull;
  return parseSolidFillColor(solidFill);
}

/// Returns (lineColor, lineWidthEmu), or null if the shape has no
/// visible outline (`<a:ln>` with `<a:noFill>`, or no `<a:ln>` at all).
(dynamic, int?)? _parseLine(XmlElement? spPr) {
  final ln = spPr?.findElements('ln', namespace: OoxmlNs.drawingml).firstOrNull;
  if (ln == null) return null;
  final noFill =
      ln.findElements('noFill', namespace: OoxmlNs.drawingml).firstOrNull;
  if (noFill != null) return null;
  final solidFill =
      ln.findElements('solidFill', namespace: OoxmlNs.drawingml).firstOrNull;
  final color = parseSolidFillColor(solidFill);
  final width = int.tryParse(ln.getAttribute('w') ?? '');
  if (color == null) return null;
  return (color, width);
}

PptxShape _parsePicture(XmlElement pic, MediaResolver resolveMedia) {
  final nvPicPr = pic
      .findElements('nvPicPr', namespace: OoxmlNs.presentationml)
      .firstOrNull;
  final cNvPr = nvPicPr == null ? null : _findCNvPr(nvPicPr);
  final spPr =
      pic.findElements('spPr', namespace: OoxmlNs.presentationml).firstOrNull;

  final blipFill = pic
      .findElements('blipFill', namespace: OoxmlNs.presentationml)
      .firstOrNull;
  final blip =
      blipFill?.findElements('blip', namespace: OoxmlNs.drawingml).firstOrNull;
  final embedId =
      blip?.getAttribute('embed', namespace: OoxmlNs.officeRelationships);

  final media = embedId == null ? null : resolveMedia(embedId);

  return PptxPicture(
    id: _parseId(cNvPr),
    name: _parseName(cNvPr),
    transform: _parseTransform(spPr),
    imageBytes: media?.bytes ?? const [],
    mimeType: media?.mimeType ?? 'application/octet-stream',
  );
}

extension _FirstOrNull<T> on Iterable<T> {
  T? get firstOrNull => isEmpty ? null : first;
}
