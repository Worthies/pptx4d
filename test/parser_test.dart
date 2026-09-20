import 'dart:typed_data';

import 'package:pptx4d/pptx4d.dart';
import 'package:test/test.dart';

import 'fixtures/minimal_pptx.dart';

void main() {
  group('PptxDocument.open', () {
    test('parses slide size from presentation.xml', () {
      final bytes = buildMinimalPptx(
        slideSpTreeInnerXml: [''],
        slideWidthEmu: 9144000,
        slideHeightEmu: 6858000,
      );
      final doc = PptxDocument.open(bytes);

      expect(doc.slides, hasLength(1));
      expect(doc.slides.single.size, const EmuSize(9144000, 6858000));
    });

    test('parses multiple slides in presentation order', () {
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: ['', '', '']);
      final doc = PptxDocument.open(bytes);

      expect(doc.slides, hasLength(3));
      expect(doc.slides[0].partName, 'ppt/slides/slide1.xml');
      expect(doc.slides[1].partName, 'ppt/slides/slide2.xml');
      expect(doc.slides[2].partName, 'ppt/slides/slide3.xml');
    });

    test('throws FormatException for a non-ZIP byte string', () {
      expect(
        () => PptxDocument.open(Uint8List.fromList([1, 2, 3, 4])),
        throwsFormatException,
      );
    });

    test('parses a plain text box', () {
      const shapeXml = '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="2" name="TextBox 1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr>'
          '<a:xfrm><a:off x="100" y="200"/><a:ext cx="300" cy="400"/></a:xfrm>'
          '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
          '</p:spPr>'
          '<p:txBody><a:bodyPr/><a:lstStyle/>'
          '<a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" b="1" sz="1800"/>'
          '<a:t>Hello world</a:t></a:r></a:p>'
          '</p:txBody>'
          '</p:sp>';
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: [shapeXml]);
      final doc = PptxDocument.open(bytes);

      final shapes = doc.slides.single.shapes;
      expect(shapes, hasLength(1));
      final shape = shapes.single;
      expect(shape, isA<PptxTextBox>());
      final textBox = shape as PptxTextBox;
      expect(textBox.id, 2);
      expect(textBox.name, 'TextBox 1');
      expect(textBox.transform.position, const EmuPoint(100, 200));
      expect(textBox.transform.size, const EmuSize(300, 400));
      expect(textBox.paragraphs, hasLength(1));
      expect(textBox.paragraphs.single.alignment, PptxAlignment.center);
      expect(textBox.paragraphs.single.plainText, 'Hello world');
      final run = textBox.paragraphs.single.runs.single;
      expect(run.bold, isTrue);
      expect(run.fontSizePt, 18.0);
    });

    test('parses an autoshape with fill and line', () {
      const shapeXml = '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="3" name="Rectangle 1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr>'
          '<a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm>'
          '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>'
          '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>'
          '<a:ln w="12700"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:ln>'
          '</p:spPr>'
          '</p:sp>';
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: [shapeXml]);
      final doc = PptxDocument.open(bytes);

      final shape = doc.slides.single.shapes.single as PptxAutoShape;
      expect(shape.shapeType, PptxShapeType.oval);
      expect(shape.fill, PptxColor.fromHex('FF0000'));
      expect(shape.lineColor, PptxColor.fromHex('00FF00'));
      expect(shape.lineWidthEmu, 12700);
    });

    test('parses a picture, resolving its media bytes via relationships', () {
      // This fixture doesn't add an actual media part/relationship
      // (see minimal_pptx.dart) -- resolving to empty bytes for an
      // unresolvable relationship id is the documented behavior
      // (ResolvedMedia returns null -> imageBytes defaults to const
      // []), exercised explicitly here rather than skipped.
      const shapeXml = '<p:pic>'
          '<p:nvPicPr><p:cNvPr id="4" name="Picture 1"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'
          '<p:blipFill><a:blip r:embed="rId99"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
          '<p:spPr><a:xfrm><a:off x="10" y="20"/><a:ext cx="30" cy="40"/></a:xfrm></p:spPr>'
          '</p:pic>';
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: [shapeXml]);
      final doc = PptxDocument.open(bytes);

      final shape = doc.slides.single.shapes.single as PptxPicture;
      expect(shape.id, 4);
      expect(shape.transform.position, const EmuPoint(10, 20));
      expect(shape.imageBytes, isEmpty);
    });

    test('drops an unsupported shape kind but keeps parsing the rest', () {
      const shapeXml = '<p:graphicFrame>'
          '<p:nvGraphicFramePr><p:cNvPr id="5" name="Table 1"/></p:nvGraphicFramePr>'
          '</p:graphicFrame>'
          '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="6" name="TextBox 2"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm></p:spPr>'
          '<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>'
          '</p:sp>';
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: [shapeXml]);
      final doc = PptxDocument.open(bytes);

      expect(doc.slides.single.shapes, hasLength(1));
      expect(doc.slides.single.shapes.single, isA<PptxTextBox>());
    });

    test('parses a run\'s strikethrough attribute', () {
      const shapeXml = '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="2" name="TextBox 1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm></p:spPr>'
          '<p:txBody><a:bodyPr/><a:lstStyle/>'
          '<a:p><a:r><a:rPr lang="en-US" strike="sngStrike"/><a:t>Struck</a:t></a:r></a:p>'
          '</p:txBody>'
          '</p:sp>';
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: [shapeXml]);
      final doc = PptxDocument.open(bytes);

      final textBox = doc.slides.single.shapes.single as PptxTextBox;
      expect(textBox.paragraphs.single.runs.single.strikethrough, isTrue);
    });

    test(
        'a run with no strike attribute (or "noStrike") is not '
        'strikethrough', () {
      const shapeXml = '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="2" name="TextBox 1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm></p:spPr>'
          '<p:txBody><a:bodyPr/><a:lstStyle/>'
          '<a:p><a:r><a:rPr lang="en-US"/><a:t>Plain</a:t></a:r></a:p>'
          '<a:p><a:r><a:rPr lang="en-US" strike="noStrike"/><a:t>Also plain</a:t></a:r></a:p>'
          '</p:txBody>'
          '</p:sp>';
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: [shapeXml]);
      final doc = PptxDocument.open(bytes);

      final textBox = doc.slides.single.shapes.single as PptxTextBox;
      expect(textBox.paragraphs[0].runs.single.strikethrough, isFalse);
      expect(textBox.paragraphs[1].runs.single.strikethrough, isFalse);
    });

    test('parses a bulleted paragraph\'s bullet char', () {
      const shapeXml = '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="2" name="TextBox 1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm></p:spPr>'
          '<p:txBody><a:bodyPr/><a:lstStyle/>'
          '<a:p><a:pPr><a:buChar char="\u2022"/></a:pPr>'
          '<a:r><a:rPr lang="en-US"/><a:t>Item</a:t></a:r></a:p>'
          '</p:txBody>'
          '</p:sp>';
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: [shapeXml]);
      final doc = PptxDocument.open(bytes);

      final textBox = doc.slides.single.shapes.single as PptxTextBox;
      expect(textBox.paragraphs.single.bulletType, PptxBulletType.bullet);
      expect(textBox.paragraphs.single.bulletChar, '\u2022');
    });

    test('parses a numbered paragraph', () {
      const shapeXml = '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="2" name="TextBox 1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm></p:spPr>'
          '<p:txBody><a:bodyPr/><a:lstStyle/>'
          '<a:p><a:pPr><a:buAutoNum type="arabicPeriod"/></a:pPr>'
          '<a:r><a:rPr lang="en-US"/><a:t>Item</a:t></a:r></a:p>'
          '</p:txBody>'
          '</p:sp>';
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: [shapeXml]);
      final doc = PptxDocument.open(bytes);

      final textBox = doc.slides.single.shapes.single as PptxTextBox;
      expect(textBox.paragraphs.single.bulletType, PptxBulletType.numbered);
    });

    test('a paragraph with no bullet element parses as PptxBulletType.none',
        () {
      const shapeXml = '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="2" name="TextBox 1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm></p:spPr>'
          '<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>'
          '</p:sp>';
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: [shapeXml]);
      final doc = PptxDocument.open(bytes);

      final textBox = doc.slides.single.shapes.single as PptxTextBox;
      expect(textBox.paragraphs.single.bulletType, PptxBulletType.none);
      expect(textBox.paragraphs.single.bulletChar, isNull);
    });

    test('parses a paragraph\'s line spacing percentage', () {
      const shapeXml = '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="2" name="TextBox 1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm></p:spPr>'
          '<p:txBody><a:bodyPr/><a:lstStyle/>'
          '<a:p><a:pPr><a:lnSpc><a:spcPct val="150000"/></a:lnSpc></a:pPr>'
          '<a:r><a:rPr lang="en-US"/><a:t>Text</a:t></a:r></a:p>'
          '</p:txBody>'
          '</p:sp>';
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: [shapeXml]);
      final doc = PptxDocument.open(bytes);

      final textBox = doc.slides.single.shapes.single as PptxTextBox;
      expect(textBox.paragraphs.single.lineSpacingPercent, 150.0);
    });

    test('a paragraph with no lnSpc element has a null lineSpacingPercent', () {
      const shapeXml = '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="2" name="TextBox 1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm></p:spPr>'
          '<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>'
          '</p:sp>';
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: [shapeXml]);
      final doc = PptxDocument.open(bytes);

      final textBox = doc.slides.single.shapes.single as PptxTextBox;
      expect(textBox.paragraphs.single.lineSpacingPercent, isNull);
    });

    test('parses a text box\'s vertical anchor', () {
      const middleXml = '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="2" name="A"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm></p:spPr>'
          '<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p/></p:txBody>'
          '</p:sp>';
      final bottomXml = '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="3" name="B"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm></p:spPr>'
          '<p:txBody><a:bodyPr anchor="b"/><a:lstStyle/><a:p/></p:txBody>'
          '</p:sp>';
      final noAnchorXml = '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="4" name="C"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm></p:spPr>'
          '<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>'
          '</p:sp>';
      final bytes = buildMinimalPptx(
          slideSpTreeInnerXml: [middleXml + bottomXml + noAnchorXml]);
      final doc = PptxDocument.open(bytes);

      final shapes = doc.slides.single.shapes;
      expect(
          (shapes[0] as PptxTextBox).verticalAnchor, PptxVerticalAnchor.middle);
      expect(
          (shapes[1] as PptxTextBox).verticalAnchor, PptxVerticalAnchor.bottom);
      expect((shapes[2] as PptxTextBox).verticalAnchor, PptxVerticalAnchor.top);
    });
  });
}
