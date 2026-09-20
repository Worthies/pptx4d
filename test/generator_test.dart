import 'dart:typed_data';

import 'package:pptx4d/pptx4d.dart';
// ignore: implementation_imports
import 'package:pptx4d/src/ooxml/container.dart' show PptxContainer;
import 'package:test/test.dart';
import 'package:xml/xml.dart';

import 'fixtures/minimal_pptx.dart';

void main() {
  group('slide generation', () {
    test('a regenerated slide XML declares the required namespaces', () {
      final original = buildMinimalPptx(slideSpTreeInnerXml: ['']);
      final doc = PptxDocument.open(original);

      final edited = doc.replaceSlide(
        0,
        doc.slides.single.copyWith(shapes: [
          PptxTextBox(
            id: 2,
            name: 'Box',
            transform: const EmuTransform(
                position: EmuPoint(0, 0), size: EmuSize(1, 1)),
            paragraphs: [
              PptxParagraph(runs: [const PptxTextRun(text: 'x')])
            ],
          ),
        ]),
      );

      final saved = edited.save();
      final reparsed = PptxDocument.open(saved);
      // Re-opening via the container to inspect the raw XML directly
      // (not just the model) confirms this isn't just a "the parser
      // happens to tolerate it" situation.
      final container = _reopenContainer(saved);
      final slideXmlBytes = container.partBytes('ppt/slides/slide1.xml')!;
      final xmlDoc = XmlDocument.parse(String.fromCharCodes(slideXmlBytes));
      final root = xmlDoc.rootElement;

      expect(root.name.local, 'sld');
      final namespaceAttrs =
          root.attributes.where((a) => a.name.qualified.startsWith('xmlns'));
      final uris = namespaceAttrs.map((a) => a.value).toSet();
      expect(
          uris,
          containsAll([
            'http://schemas.openxmlformats.org/presentationml/2006/main',
            'http://schemas.openxmlformats.org/drawingml/2006/main',
            'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
          ]));

      expect(reparsed.slides.single.shapes, hasLength(1));
    });

    test('adding a picture registers a new relationship and media part', () {
      final original = buildMinimalPptx(slideSpTreeInnerXml: ['']);
      final doc = PptxDocument.open(original);

      final edited = doc.replaceSlide(
        0,
        doc.slides.single.copyWith(shapes: [
          PptxPicture(
            id: 2,
            name: 'Pic',
            transform: const EmuTransform(
                position: EmuPoint(0, 0), size: EmuSize(1, 1)),
            imageBytes: const [1, 2, 3],
            mimeType: 'image/png',
          ),
        ]),
      );

      final saved = edited.save();
      final container = _reopenContainer(saved);
      final relsBytes =
          container.partBytes('ppt/slides/_rels/slide1.xml.rels')!;
      final relsXml = XmlDocument.parse(String.fromCharCodes(relsBytes));
      final imageRels = relsXml
          .findAllElements('Relationship')
          .where((el) => (el.getAttribute('Type') ?? '').endsWith('/image'));
      expect(imageRels, hasLength(1));

      final target = imageRels.single.getAttribute('Target')!;
      expect(target, startsWith('../media/'));
    });
  });
}

PptxContainer _reopenContainer(List<int> bytes) =>
    PptxContainer.fromBytes(Uint8List.fromList(bytes));
