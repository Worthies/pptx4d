import 'dart:convert';
import 'dart:typed_data';

import 'package:xml/xml.dart';

import '../model/color.dart';
import '../model/shape.dart';
import '../model/slide.dart';
import '../ooxml/container.dart';
import '../ooxml/content_types.dart';
import '../ooxml/namespaces.dart';
import '../ooxml/relationships.dart';
import 'shape_generator.dart';
import 'text_generator.dart';

/// Regenerates [slide]'s own XML part (and, if it references any
/// picture, that slide's `_rels` file and any newly-added media parts)
/// in [container] -- called by [PptxDocument.save] once per dirty
/// slide. Every part this function doesn't touch (every other slide,
/// the theme, masters/layouts, [Content_Types].xml's own unrelated
/// entries, etc.) is left completely alone in [container].
void generateSlide(PptxContainer container, PptxSlide slide) {
  final relsPath = PptxRelationships.relsPathFor(slide.partName);
  final existingRelsBytes = container.partBytes(relsPath);
  var rels = existingRelsBytes == null
      ? const PptxRelationships([])
      : PptxRelationships.parse(existingRelsBytes);

  final slideDir = slide.partName.contains('/')
      ? slide.partName.substring(0, slide.partName.lastIndexOf('/'))
      : '';

  // Assign (or reuse) a relationship id for every picture shape. A
  // picture whose bytes came unmodified from the original file already
  // has a resolvable relationship (parsed at open() time and preserved
  // in the in-memory PptxPicture only implicitly, via its bytes) --
  // this package's v1 model doesn't carry the *original* relationship
  // id forward on PptxPicture itself (see DESIGN.md's scope: no
  // add/remove-shape support yet, so every picture on save is treated
  // uniformly as "ensure a relationship + media part exist for these
  // exact bytes" rather than distinguishing "unchanged" from "new").
  // This means every save that touches a slide containing a picture
  // adds a fresh media part + relationship rather than reusing the
  // original one byte-for-byte -- documented here as a known v1
  // simplification, not an oversight: still fully round-trip-correct
  // (the picture's actual bytes are preserved exactly), just not
  // maximally minimal in which relationship ids/media file names it
  // reuses.
  final pictureRelIds = <PptxPicture, String>{};
  for (final shape in _flattenPictures(slide.shapes)) {
    final relId = rels.nextRelationshipId();
    final extension = _extensionForMimeType(shape.mimeType);
    final mediaPartName = _uniqueMediaPartName(container, extension);
    container.replacePart(mediaPartName, Uint8List.fromList(shape.imageBytes));
    rels = rels.copyWithAdded(PptxRelationship(
      id: relId,
      type:
          'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
      target: _relativeTarget(slideDir, mediaPartName),
    ));
    pictureRelIds[shape] = relId;
    _ensureContentType(container, mediaPartName, shape.mimeType);
  }

  final xmlBytes = _buildSlideXml(slide, pictureRelIds);
  container.replacePart(slide.partName, xmlBytes);
  container.replacePart(relsPath, rels.toBytes());
}

/// Recursively collects every [PptxPicture] in [shapes], including
/// ones nested inside a [PptxGroupShape] at any depth -- a naive
/// `shapes.whereType<PptxPicture>()` only sees top-level shapes and
/// would silently drop a grouped picture's own relationship/media part
/// on save.
Iterable<PptxPicture> _flattenPictures(List<PptxShape> shapes) sync* {
  for (final shape in shapes) {
    switch (shape) {
      case PptxPicture():
        yield shape;
      case PptxGroupShape():
        yield* _flattenPictures(shape.children);
      case PptxTextBox():
      case PptxAutoShape():
        break;
    }
  }
}

Uint8List _buildSlideXml(
  PptxSlide slide,
  Map<PptxPicture, String> pictureRelIds,
) {
  final b = XmlBuilder();
  b.processing('xml', 'version="1.0" encoding="UTF-8" standalone="yes"');
  b.element('p:sld', namespaces: {
    OoxmlNs.presentationml: 'p',
    OoxmlNs.drawingml: 'a',
    OoxmlNs.officeRelationships: 'r',
  }, nest: () {
    if (slide.background != null) {
      _buildBackground(b, slide.background!);
    }
    b.element('p:cSld', nest: () {
      b.element('p:spTree', nest: () {
        b.element('p:nvGrpSpPr', nest: () {
          b.element('p:cNvPr', attributes: {'id': '1', 'name': ''});
          b.element('p:cNvGrpSpPr');
          b.element('p:nvPr');
        });
        b.element('p:grpSpPr');
        for (final shape in slide.shapes) {
          buildShape(
            b,
            shape,
            pictureRelId: (pic) => pictureRelIds[pic] ?? '',
          );
        }
      });
    });
  });
  return Uint8List.fromList(utf8.encode(b.buildDocument().toXmlString()));
}

void _buildBackground(XmlBuilder b, PptxColor color) {
  b.element('p:bg', nest: () {
    b.element('p:bgPr', nest: () {
      buildSolidFill(b, color);
      b.element('a:effectLst');
    });
  });
}

String _extensionForMimeType(String mimeType) {
  switch (mimeType) {
    case 'image/png':
      return 'png';
    case 'image/jpeg':
      return 'jpeg';
    case 'image/gif':
      return 'gif';
    case 'image/bmp':
      return 'bmp';
    default:
      return 'bin';
  }
}

String _uniqueMediaPartName(PptxContainer container, String extension) {
  var n = 1;
  while (true) {
    final candidate = 'ppt/media/image$n.$extension';
    if (!container.hasPart(candidate)) return candidate;
    n++;
  }
}

/// Relative-target form OOXML relationship files conventionally use
/// (e.g. `"../media/image1.png"` from `ppt/slides/`), computed as the
/// reverse of slide_parser.dart's `_resolveRelativeTarget`.
String _relativeTarget(String fromDir, String toPartName) {
  final fromSegments = fromDir.isEmpty ? <String>[] : fromDir.split('/');
  final toSegments = toPartName.split('/');
  var common = 0;
  while (common < fromSegments.length &&
      common < toSegments.length - 1 &&
      fromSegments[common] == toSegments[common]) {
    common++;
  }
  final ups = List.filled(fromSegments.length - common, '..');
  final downs = toSegments.sublist(common);
  return [...ups, ...downs].join('/');
}

void _ensureContentType(
    PptxContainer container, String mediaPartName, String mimeType) {
  final bytes = container.partBytes('[Content_Types].xml');
  if (bytes == null) return;
  var contentTypes = PptxContentTypes.parse(bytes);
  final extension = mediaPartName.substring(mediaPartName.lastIndexOf('.') + 1);
  if (contentTypes.defaults.containsKey(extension)) return;
  contentTypes = contentTypes.copyWithOverride('/$mediaPartName', mimeType);
  container.replacePart('[Content_Types].xml', contentTypes.toBytes());
}
