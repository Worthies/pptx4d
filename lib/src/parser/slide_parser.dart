import 'dart:convert';

import 'package:xml/xml.dart';

import '../model/color.dart';
import '../model/geometry.dart';
import '../model/shape.dart';
import '../model/slide.dart';
import '../ooxml/container.dart';
import '../ooxml/content_types.dart';
import '../ooxml/namespaces.dart';
import '../ooxml/relationships.dart';
import 'shape_parser.dart';
import 'text_parser.dart';

/// Parses [partName] (e.g. `"ppt/slides/slide1.xml"`) out of
/// [container] into a [PptxSlide], resolving picture shapes' media
/// references through that slide's own `_rels` file. [defaultSize] is
/// the deck-wide slide size from `presentation.xml`'s `<p:sldSz>`,
/// used when the slide XML itself has no size override (slides never
/// actually carry their own size in real OOXML -- deck size is
/// document-wide -- but the parameter is threaded through explicitly
/// rather than assumed, since [PptxSlide.size] exists for the caller's
/// convenience regardless of where the value came from).
PptxSlide parseSlide(
  PptxContainer container,
  String partName,
  EmuSize defaultSize,
) {
  final bytes = container.partBytes(partName);
  if (bytes == null) {
    throw ArgumentError('No such part: $partName');
  }
  final doc = XmlDocument.parse(utf8.decode(bytes));
  final sld = doc.rootElement;

  final relsBytes =
      container.partBytes(PptxRelationships.relsPathFor(partName));
  final rels = relsBytes == null
      ? const PptxRelationships([])
      : PptxRelationships.parse(relsBytes);

  final contentTypesBytes = container.partBytes('[Content_Types].xml');
  final contentTypes = contentTypesBytes == null
      ? const PptxContentTypes()
      : PptxContentTypes.parse(contentTypesBytes);

  final slideDir = partName.contains('/')
      ? partName.substring(0, partName.lastIndexOf('/'))
      : '';

  ResolvedMedia? resolveMedia(String relationshipId) {
    final rel = rels.byId(relationshipId);
    if (rel == null || rel.isExternal) return null;
    // Target is relative to the slide's own directory, per OOXML's
    // relationship-target resolution rule.
    final targetPath = _resolveRelativeTarget(slideDir, rel.target);
    final mediaBytes = container.partBytes(targetPath);
    if (mediaBytes == null) return null;
    final mimeType = contentTypes.contentTypeFor('/$targetPath') ??
        'application/octet-stream';
    return ResolvedMedia(mediaBytes, mimeType);
  }

  final spTree =
      sld.findAllElements('spTree', namespace: OoxmlNs.presentationml).first;

  final shapes = <PptxShape>[];
  for (final child in spTree.childElements) {
    final shape = parseShape(child, resolveMedia);
    if (shape != null) shapes.add(shape);
  }

  final background = _parseBackground(sld);

  return PptxSlide(
    partName: partName,
    size: defaultSize,
    background: background,
    shapes: shapes,
  );
}

PptxColor? _parseBackground(XmlElement sld) {
  final bg =
      sld.findElements('bg', namespace: OoxmlNs.presentationml).firstOrNull;
  final bgPr =
      bg?.findElements('bgPr', namespace: OoxmlNs.presentationml).firstOrNull;
  final solidFill =
      bgPr?.findElements('solidFill', namespace: OoxmlNs.drawingml).firstOrNull;
  return parseSolidFillColor(solidFill);
}

/// Resolves a relationship `Target` (relative to [fromDir], the
/// referencing part's own directory) into a container-relative part
/// path, handling `../` segments the way OOXML's relative-reference
/// resolution requires (e.g. a slide at `ppt/slides/slide1.xml`
/// referencing `../media/image1.png` resolves to `ppt/media/image1.png`).
String _resolveRelativeTarget(String fromDir, String target) {
  if (target.startsWith('/')) return target.substring(1);
  final segments = [...fromDir.split('/'), ...target.split('/')];
  final resolved = <String>[];
  for (final segment in segments) {
    if (segment.isEmpty || segment == '.') continue;
    if (segment == '..') {
      if (resolved.isNotEmpty) resolved.removeLast();
      continue;
    }
    resolved.add(segment);
  }
  return resolved.join('/');
}

extension _FirstOrNull<T> on Iterable<T> {
  T? get firstOrNull => isEmpty ? null : first;
}
