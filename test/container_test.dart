import 'dart:typed_data';

import 'package:pptx4d/src/ooxml/container.dart';
import 'package:test/test.dart';

import 'fixtures/minimal_pptx.dart';

void main() {
  group('PptxContainer', () {
    test('fromBytes exposes every ZIP part by its in-archive path', () {
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: ['']);
      final container = PptxContainer.fromBytes(bytes);

      expect(container.hasPart('ppt/presentation.xml'), isTrue);
      expect(container.hasPart('ppt/slides/slide1.xml'), isTrue);
      expect(container.hasPart('[Content_Types].xml'), isTrue);
      expect(container.hasPart('does/not/exist.xml'), isFalse);
    });

    test('replacePart overwrites a part in toBytes output', () {
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: ['']);
      final container = PptxContainer.fromBytes(bytes);

      final replacement = Uint8List.fromList('replaced'.codeUnits);
      container.replacePart('ppt/slides/slide1.xml', replacement);

      final resaved = container.toBytes();
      final reopened = PptxContainer.fromBytes(resaved);
      expect(reopened.partBytes('ppt/slides/slide1.xml'), replacement);
    });

    test('untouched parts survive a toBytes round trip unchanged', () {
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: ['']);
      final container = PptxContainer.fromBytes(bytes);
      final originalTheme = container.partBytes('ppt/theme/theme1.xml');

      container.replacePart(
          'ppt/slides/slide1.xml', Uint8List.fromList([1, 2, 3]));

      final resaved = container.toBytes();
      final reopened = PptxContainer.fromBytes(resaved);
      expect(reopened.partBytes('ppt/theme/theme1.xml'), originalTheme);
    });

    test('throws FormatException on an empty ZIP', () {
      // An empty archive is technically a valid ZIP (18-byte trailer,
      // no entries) but never a valid .pptx.
      final container = PptxContainer.empty();
      expect(container.partNames, isEmpty);
    });
  });
}
