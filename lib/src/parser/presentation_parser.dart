import 'dart:convert';

import 'package:xml/xml.dart';

import '../model/geometry.dart';
import '../ooxml/container.dart';
import '../ooxml/namespaces.dart';
import '../ooxml/relationships.dart';

/// The result of parsing `ppt/presentation.xml`: the deck-wide slide
/// size plus the ordered list of slide part names (in presentation
/// order, per `<p:sldIdLst>` -- **not** alphabetical/numeric filename
/// order, which need not match display order at all).
class ParsedPresentation {
  final EmuSize slideSize;
  final List<String> slidePartNames;

  const ParsedPresentation({
    required this.slideSize,
    required this.slidePartNames,
  });
}

/// The canonical main-document part name every valid `.pptx` has a
/// relationship to from the package root.
const String presentationPartName = 'ppt/presentation.xml';

ParsedPresentation parsePresentation(PptxContainer container) {
  final bytes = container.partBytes(presentationPartName);
  if (bytes == null) {
    throw const FormatException(
        'Not a valid .pptx: missing $presentationPartName');
  }
  final doc = XmlDocument.parse(utf8.decode(bytes));
  final root = doc.rootElement;

  final sldSz =
      root.findElements('sldSz', namespace: OoxmlNs.presentationml).firstOrNull;
  final cx = int.tryParse(sldSz?.getAttribute('cx') ?? '') ?? 0;
  final cy = int.tryParse(sldSz?.getAttribute('cy') ?? '') ?? 0;

  final relsBytes =
      container.partBytes(PptxRelationships.relsPathFor(presentationPartName));
  final rels = relsBytes == null
      ? const PptxRelationships([])
      : PptxRelationships.parse(relsBytes);

  final sldIdLst = root
      .findElements('sldIdLst', namespace: OoxmlNs.presentationml)
      .firstOrNull;
  final slidePartNames = <String>[];
  if (sldIdLst != null) {
    for (final sldId
        in sldIdLst.findElements('sldId', namespace: OoxmlNs.presentationml)) {
      final relId =
          sldId.getAttribute('id', namespace: OoxmlNs.officeRelationships);
      if (relId == null) continue;
      final rel = rels.byId(relId);
      if (rel == null) continue;
      // presentation.xml lives at the package root ("ppt/"), so a
      // relationship target like "slides/slide1.xml" resolves to
      // "ppt/slides/slide1.xml".
      slidePartNames.add('ppt/${rel.target}');
    }
  }

  return ParsedPresentation(
    slideSize: EmuSize(cx, cy),
    slidePartNames: slidePartNames,
  );
}

extension _FirstOrNull<T> on Iterable<T> {
  T? get firstOrNull => isEmpty ? null : first;
}
