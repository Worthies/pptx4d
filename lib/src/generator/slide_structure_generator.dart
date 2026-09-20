import 'dart:convert';
import 'dart:typed_data';

import 'package:xml/xml.dart';

import '../ooxml/container.dart';
import '../ooxml/content_types.dart';
import '../ooxml/namespaces.dart';
import '../ooxml/relationships.dart';

/// OOXML's own relationship type URI for a slide part, referenced both
/// from `ppt/presentation.xml`'s own `_rels` file and (implicitly, via
/// this same constant) nowhere else -- a slide's *own* `_rels` file
/// references its layout with a different type entirely.
const String _slideRelationshipType =
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide';

const String _slideContentType =
    'application/vnd.openxmlformats-officedocument.presentationml.slide+xml';

/// A minimal, spec-valid empty `<p:sld>` -- an empty `<p:spTree>` with
/// just the mandatory group-shape-properties boilerplate every real
/// slide (even a blank one) carries. Matches
/// `slide_generator.dart`'s own `_buildSlideXml` structure for a
/// shapeless slide, kept here as a standalone constant since
/// `addBlankSlide` needs it before any [PptxSlide] model object even
/// exists to hand to that generator.
Uint8List buildBlankSlideXml() {
  final b = XmlBuilder();
  b.processing('xml', 'version="1.0" encoding="UTF-8" standalone="yes"');
  b.element('p:sld', namespaces: {
    OoxmlNs.presentationml: 'p',
    OoxmlNs.drawingml: 'a',
    OoxmlNs.officeRelationships: 'r',
  }, nest: () {
    b.element('p:cSld', nest: () {
      b.element('p:spTree', nest: () {
        b.element('p:nvGrpSpPr', nest: () {
          b.element('p:cNvPr', attributes: {'id': '1', 'name': ''});
          b.element('p:cNvGrpSpPr');
          b.element('p:nvPr');
        });
        b.element('p:grpSpPr');
      });
    });
  });
  return Uint8List.fromList(utf8.encode(b.buildDocument().toXmlString()));
}

/// Finds an unused `ppt/slides/slideN.xml` part name in [container] --
/// mirrors `slide_generator.dart`'s own `_uniqueMediaPartName` for the
/// same reason (never collide with an existing part, regardless of
/// whether that part came from the original file or an earlier edit
/// in this same session).
String uniqueSlidePartName(PptxContainer container) {
  var n = 1;
  while (true) {
    final candidate = 'ppt/slides/slide$n.xml';
    if (!container.hasPart(candidate)) return candidate;
    n++;
  }
}

/// Registers [slidePartName] as a new slide in [container]: writes its
/// `[Content_Types].xml` override and adds a relationship for it in
/// `ppt/presentation.xml`'s own `_rels` file, returning the new
/// relationship id (for the caller to place in a `<p:sldId r:id="...">`
/// via `presentation_generator.dart`'s own `insertSlideId`).
///
/// Does **not** write [slidePartName]'s own XML content or `_rels`
/// file -- the caller (either `PptxDocument.addBlankSlide` or
/// `.duplicateSlide`) does that separately, since a fresh blank slide
/// and a duplicated one need very different content there.
String registerNewSlidePart(PptxContainer container, String slidePartName) {
  const presentationPartName = 'ppt/presentation.xml';
  final relsPath = PptxRelationships.relsPathFor(presentationPartName);
  final existingRelsBytes = container.partBytes(relsPath);
  var rels = existingRelsBytes == null
      ? const PptxRelationships([])
      : PptxRelationships.parse(existingRelsBytes);

  final relId = rels.nextRelationshipId();
  // presentation.xml lives at the package root ("ppt/"), so its own
  // relationship targets are relative to "ppt/" -- e.g.
  // "ppt/slides/slide2.xml" -> "slides/slide2.xml".
  final target = slidePartName.startsWith('ppt/')
      ? slidePartName.substring('ppt/'.length)
      : slidePartName;
  rels = rels.copyWithAdded(PptxRelationship(
    id: relId,
    type: _slideRelationshipType,
    target: target,
  ));
  container.replacePart(relsPath, rels.toBytes());

  final contentTypesBytes = container.partBytes('[Content_Types].xml');
  var contentTypes = contentTypesBytes == null
      ? const PptxContentTypes()
      : PptxContentTypes.parse(contentTypesBytes);
  contentTypes =
      contentTypes.copyWithOverride('/$slidePartName', _slideContentType);
  container.replacePart('[Content_Types].xml', contentTypes.toBytes());

  return relId;
}

/// The mirror image of [registerNewSlidePart] -- removes
/// [slidePartName]'s own XML part, its `_rels` file, its
/// `[Content_Types].xml` override, and its relationship entry in
/// `ppt/presentation.xml`'s own `_rels` file. Does **not** touch the
/// slide's own `<p:sldId>` entry in `presentation.xml` itself (the
/// caller does that separately via `presentation_generator.dart`'s own
/// `removeSlideId`, which needs the relationship id *before* it's
/// removed here -- see `PptxDocument.removeSlide`'s own call order).
/// Does **not** remove any media part the slide referenced (see this
/// package's own module-level note on why: a media part could in
/// principle be shared with another slide, and this package doesn't
/// track reference counts -- leaving an now-orphaned media part behind
/// is harmless bloat, not a correctness problem, whereas removing a
/// still-referenced one would corrupt the file).
void unregisterSlidePart(
    PptxContainer container, String slidePartName, String relationshipId) {
  const presentationPartName = 'ppt/presentation.xml';
  final relsPath = PptxRelationships.relsPathFor(presentationPartName);
  final existingRelsBytes = container.partBytes(relsPath);
  if (existingRelsBytes != null) {
    final rels = PptxRelationships.parse(existingRelsBytes)
        .copyWithRemoved(relationshipId);
    container.replacePart(relsPath, rels.toBytes());
  }

  container.removePart(slidePartName);
  container.removePart(PptxRelationships.relsPathFor(slidePartName));

  final contentTypesBytes = container.partBytes('[Content_Types].xml');
  if (contentTypesBytes != null) {
    final contentTypes = PptxContentTypes.parse(contentTypesBytes)
        .copyWithRemovedOverride('/$slidePartName');
    container.replacePart('[Content_Types].xml', contentTypes.toBytes());
  }
}
