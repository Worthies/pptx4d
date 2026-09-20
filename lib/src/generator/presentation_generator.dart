import 'dart:convert';
import 'dart:typed_data';

import 'package:xml/xml.dart';

import '../ooxml/namespaces.dart';

/// Structural edits to `ppt/presentation.xml`'s own `<p:sldIdLst>` --
/// the only part of `presentation.xml` [PptxDocument.duplicateSlide]/
/// [PptxDocument.removeSlide]/[PptxDocument.addBlankSlide]/
/// [PptxDocument.reorderSlides] ever touch. Every other
/// `presentation.xml` element (`sldMasterIdLst`, `sldSz`,
/// `defaultTextStyle`, etc.) is preserved exactly as parsed, since
/// this reparses the *existing* bytes and mutates the tree in place
/// (via `package:xml`'s own mutable `XmlNodeList`) rather than
/// rebuilding the document from scratch the way `slide_generator.dart`
/// does for a slide's own content.
///
/// Returns the updated `presentation.xml` bytes.
Uint8List insertSlideId(
  Uint8List presentationBytes, {
  required int afterPosition,
  required String relationshipId,
}) {
  final doc = XmlDocument.parse(utf8.decode(presentationBytes));
  final sldIdLst = _findSldIdLst(doc);
  final sldIds = sldIdLst
      .findElements('sldId', namespace: OoxmlNs.presentationml)
      .toList();

  final newId = _nextSlideId(sldIds);
  final newElement = XmlElement(
    XmlName('p:sldId'),
    [
      XmlAttribute(XmlName('id'), newId.toString()),
      XmlAttribute(XmlName('r:id'), relationshipId),
    ],
  );

  final insertAt = (afterPosition + 1).clamp(0, sldIds.length);
  if (insertAt >= sldIds.length) {
    sldIdLst.children.add(newElement);
  } else {
    sldIdLst.children.insert(
      sldIdLst.children.indexOf(sldIds[insertAt]),
      newElement,
    );
  }

  return _toBytes(doc);
}

/// Removes the `<p:sldId>` entry whose `r:id` equals
/// [relationshipId]. A no-op (returns [presentationBytes] unchanged --
/// as bytes, not just semantically) if no such entry exists.
Uint8List removeSlideId(Uint8List presentationBytes, String relationshipId) {
  final doc = XmlDocument.parse(utf8.decode(presentationBytes));
  final sldIdLst = _findSldIdLst(doc);
  final target = sldIdLst
      .findElements('sldId', namespace: OoxmlNs.presentationml)
      .where((el) =>
          el.getAttribute('id', namespace: OoxmlNs.officeRelationships) ==
          relationshipId)
      .firstOrNull;
  if (target == null) return presentationBytes;
  sldIdLst.children.remove(target);
  return _toBytes(doc);
}

/// Reorders `<p:sldId>` entries per [newOrder] -- `newOrder[i]` is the
/// *current* position of whichever slide should end up at position
/// `i`. Throws [ArgumentError] if [newOrder] isn't a permutation of
/// `0..sldIds.length-1` (a caller passing a mismatched length/duplicate
/// entries has a bug worth surfacing immediately rather than silently
/// corrupting slide order).
Uint8List reorderSlideIds(Uint8List presentationBytes, List<int> newOrder) {
  final doc = XmlDocument.parse(utf8.decode(presentationBytes));
  final sldIdLst = _findSldIdLst(doc);
  final sldIds = sldIdLst
      .findElements('sldId', namespace: OoxmlNs.presentationml)
      .toList();

  if (newOrder.length != sldIds.length ||
      newOrder.toSet().length != sldIds.length ||
      newOrder.any((i) => i < 0 || i >= sldIds.length)) {
    throw ArgumentError(
        'newOrder must be a permutation of 0..${sldIds.length - 1}, '
        'got $newOrder');
  }

  for (final el in sldIds) {
    sldIdLst.children.remove(el);
  }
  for (final oldIndex in newOrder) {
    sldIdLst.children.add(sldIds[oldIndex]);
  }

  return _toBytes(doc);
}

XmlElement _findSldIdLst(XmlDocument doc) {
  final sldIdLst = doc.rootElement
      .findElements('sldIdLst', namespace: OoxmlNs.presentationml)
      .firstOrNull;
  if (sldIdLst == null) {
    throw const FormatException(
        'Not a valid .pptx: presentation.xml has no <p:sldIdLst>');
  }
  return sldIdLst;
}

/// OOXML `<p:sldId id="...">` values are conventionally >= 256 (every
/// real-world producer, including PowerPoint itself, starts there) and
/// must be unique within the deck -- one past the current highest in
/// use, defaulting to 256 for an empty list.
int _nextSlideId(List<XmlElement> sldIds) {
  var maxId = 255;
  for (final el in sldIds) {
    final id = int.tryParse(el.getAttribute('id') ?? '');
    if (id != null && id > maxId) maxId = id;
  }
  return maxId + 1;
}

Uint8List _toBytes(XmlDocument doc) =>
    Uint8List.fromList(utf8.encode(doc.toXmlString()));

extension _FirstOrNull<T> on Iterable<T> {
  T? get firstOrNull => isEmpty ? null : first;
}
