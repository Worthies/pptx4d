import 'package:pptx4d/pptx4d.dart';
import 'package:test/test.dart';

import 'fixtures/minimal_pptx.dart';

void main() {
  group('PptxDocument.addBlankSlide', () {
    test('inserts an empty slide at the requested position', () {
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: ['', '']);
      final doc = PptxDocument.open(bytes);

      final edited = doc.addBlankSlide(afterIndex: 0);

      expect(edited.slides, hasLength(3));
      expect(edited.slides[1].shapes, isEmpty);
      // Original slides (0 and what's now 2) are untouched.
      expect(edited.slides[0].partName, doc.slides[0].partName);
      expect(edited.slides[2].partName, doc.slides[1].partName);
    });

    test('afterIndex: -1 inserts at the very start', () {
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: ['']);
      final doc = PptxDocument.open(bytes);

      final edited = doc.addBlankSlide(afterIndex: -1);

      expect(edited.slides, hasLength(2));
      expect(edited.slides[1].partName, doc.slides[0].partName);
    });

    test(
        'the new slide survives a save + reparse cycle with the same '
        'slide size as its neighbor', () {
      final bytes = buildMinimalPptx(
        slideSpTreeInnerXml: [''],
        slideWidthEmu: 9144000,
        slideHeightEmu: 6858000,
      );
      final doc = PptxDocument.open(bytes);

      final edited = doc.addBlankSlide(afterIndex: 0);
      final reparsed = PptxDocument.open(edited.save());

      expect(reparsed.slides, hasLength(2));
      expect(reparsed.slides[1].shapes, isEmpty);
      expect(reparsed.slides[1].size, const EmuSize(9144000, 6858000));
    });

    test('throws RangeError for an out-of-range afterIndex', () {
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: ['']);
      final doc = PptxDocument.open(bytes);

      expect(() => doc.addBlankSlide(afterIndex: 5), throwsRangeError);
      expect(() => doc.addBlankSlide(afterIndex: -2), throwsRangeError);
    });
  });

  group('PptxDocument.duplicateSlide', () {
    test('inserts a copy of the slide\'s shapes immediately after it', () {
      const shapeXml = '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="2" name="TextBox 1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm></p:spPr>'
          '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Hi</a:t></a:r></a:p></p:txBody>'
          '</p:sp>';
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: [shapeXml, '']);
      final doc = PptxDocument.open(bytes);

      final edited = doc.duplicateSlide(0);

      expect(edited.slides, hasLength(3));
      final duplicated = edited.slides[1].shapes.single as PptxTextBox;
      expect(duplicated.paragraphs.single.plainText, 'Hi');
      // Original slide 0 is untouched, and the previously-second slide
      // is now at index 2.
      expect(edited.slides[0].shapes.single, isA<PptxTextBox>());
      expect(edited.slides[2].partName, doc.slides[1].partName);
    });

    test(
        'the duplicate has its own part name, distinct from the '
        'original', () {
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: ['']);
      final doc = PptxDocument.open(bytes);

      final edited = doc.duplicateSlide(0);

      expect(edited.slides[1].partName, isNot(edited.slides[0].partName));
    });

    test(
        'survives a save + reparse cycle with the duplicated content '
        'intact', () {
      const shapeXml = '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="2" name="TextBox 1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr><a:xfrm><a:off x="10" y="20"/><a:ext cx="30" cy="40"/></a:xfrm></p:spPr>'
          '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Original</a:t></a:r></a:p></p:txBody>'
          '</p:sp>';
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: [shapeXml]);
      final doc = PptxDocument.open(bytes);

      final edited = doc.duplicateSlide(0);
      final reparsed = PptxDocument.open(edited.save());

      expect(reparsed.slides, hasLength(2));
      final original = reparsed.slides[0].shapes.single as PptxTextBox;
      final duplicate = reparsed.slides[1].shapes.single as PptxTextBox;
      expect(original.paragraphs.single.plainText, 'Original');
      expect(duplicate.paragraphs.single.plainText, 'Original');
      expect(duplicate.transform.position, original.transform.position);
    });

    test('throws RangeError for an out-of-range index', () {
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: ['']);
      final doc = PptxDocument.open(bytes);

      expect(() => doc.duplicateSlide(5), throwsRangeError);
      expect(() => doc.duplicateSlide(-1), throwsRangeError);
    });
  });

  group('PptxDocument.removeSlide', () {
    test('removes the slide at the given index, shifting the rest', () {
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: ['', '', '']);
      final doc = PptxDocument.open(bytes);

      final edited = doc.removeSlide(1);

      expect(edited.slides, hasLength(2));
      expect(edited.slides[0].partName, doc.slides[0].partName);
      expect(edited.slides[1].partName, doc.slides[2].partName);
    });

    test(
        'survives a save + reparse cycle with the remaining slide '
        'count correct', () {
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: ['', '', '']);
      final doc = PptxDocument.open(bytes);

      final edited = doc.removeSlide(1);
      final reparsed = PptxDocument.open(edited.save());

      expect(reparsed.slides, hasLength(2));
    });

    test('throws StateError when removing the deck\'s only slide', () {
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: ['']);
      final doc = PptxDocument.open(bytes);

      expect(() => doc.removeSlide(0), throwsStateError);
    });

    test('throws RangeError for an out-of-range index', () {
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: ['', '']);
      final doc = PptxDocument.open(bytes);

      expect(() => doc.removeSlide(5), throwsRangeError);
      expect(() => doc.removeSlide(-1), throwsRangeError);
    });
  });

  group('PptxDocument.reorderSlides', () {
    test('reorders slides per the given permutation', () {
      const shape0 = '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="2" name="A"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm></p:spPr>'
          '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Zero</a:t></a:r></a:p></p:txBody>'
          '</p:sp>';
      const shape1 = '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="2" name="B"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm></p:spPr>'
          '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>One</a:t></a:r></a:p></p:txBody>'
          '</p:sp>';
      const shape2 = '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="2" name="C"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm></p:spPr>'
          '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Two</a:t></a:r></a:p></p:txBody>'
          '</p:sp>';
      final bytes =
          buildMinimalPptx(slideSpTreeInnerXml: [shape0, shape1, shape2]);
      final doc = PptxDocument.open(bytes);

      final edited = doc.reorderSlides([2, 0, 1]);

      String textOf(int i) => (edited.slides[i].shapes.single as PptxTextBox)
          .paragraphs
          .single
          .plainText;
      expect(textOf(0), 'Two');
      expect(textOf(1), 'Zero');
      expect(textOf(2), 'One');
    });

    test('survives a save + reparse cycle with the new order intact', () {
      const shape0 = '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="2" name="A"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm></p:spPr>'
          '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Zero</a:t></a:r></a:p></p:txBody>'
          '</p:sp>';
      const shape1 = '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="2" name="B"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm></p:spPr>'
          '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>One</a:t></a:r></a:p></p:txBody>'
          '</p:sp>';
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: [shape0, shape1]);
      final doc = PptxDocument.open(bytes);

      final edited = doc.reorderSlides([1, 0]);
      final reparsed = PptxDocument.open(edited.save());

      final first = (reparsed.slides[0].shapes.single as PptxTextBox)
          .paragraphs
          .single
          .plainText;
      final second = (reparsed.slides[1].shapes.single as PptxTextBox)
          .paragraphs
          .single
          .plainText;
      expect(first, 'One');
      expect(second, 'Zero');
    });

    test('throws ArgumentError for a non-permutation', () {
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: ['', '']);
      final doc = PptxDocument.open(bytes);

      expect(() => doc.reorderSlides([0]), throwsArgumentError);
      expect(() => doc.reorderSlides([0, 0]), throwsArgumentError);
      expect(() => doc.reorderSlides([0, 5]), throwsArgumentError);
    });
  });
}
