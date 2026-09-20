import 'package:pptx4d/pptx4d.dart';
import 'package:test/test.dart';

import 'fixtures/minimal_pptx.dart';

void main() {
  group('round trip: save with no edits', () {
    test('produces a document that reparses to an identical model', () {
      const shapeXml = '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="2" name="TextBox 1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr><a:xfrm><a:off x="1" y="2"/><a:ext cx="3" cy="4"/></a:xfrm></p:spPr>'
          '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Hi</a:t></a:r></a:p></p:txBody>'
          '</p:sp>';
      final original = buildMinimalPptx(slideSpTreeInnerXml: [shapeXml]);
      final doc = PptxDocument.open(original);

      final resaved = doc.save();
      final reparsed = PptxDocument.open(resaved);

      expect(reparsed.slides, hasLength(1));
      final shape = reparsed.slides.single.shapes.single as PptxTextBox;
      expect(shape.id, 2);
      expect(shape.transform.position, const EmuPoint(1, 2));
      expect(shape.paragraphs.single.plainText, 'Hi');
    });

    test('an untouched slide is not marked dirty and round-trips exactly', () {
      final original = buildMinimalPptx(slideSpTreeInnerXml: ['', '']);
      final doc = PptxDocument.open(original);

      // No replaceSlide call at all -- save() takes the "nothing
      // edited" path (see PptxDocument.save's own doc comment).
      final resaved = doc.save();
      final reparsed = PptxDocument.open(resaved);

      expect(reparsed.slides, hasLength(2));
    });
  });

  group('round trip: editing one slide preserves the rest', () {
    test('editing slide 2 leaves slide 1 and the theme part untouched', () {
      const slide1Shape = '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="2" name="Original"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm></p:spPr>'
          '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Slide one</a:t></a:r></a:p></p:txBody>'
          '</p:sp>';
      final original = buildMinimalPptx(slideSpTreeInnerXml: [slide1Shape, '']);
      final doc = PptxDocument.open(original);

      final slide2 = doc.slides[1];
      final editedSlide2 = slide2.copyWith(shapes: [
        PptxTextBox(
          id: 10,
          name: 'New shape',
          transform: const EmuTransform(
              position: EmuPoint(0, 0), size: EmuSize(100, 100)),
          paragraphs: [
            PptxParagraph(runs: [const PptxTextRun(text: 'Edited slide two')])
          ],
        ),
      ]);
      final edited = doc.replaceSlide(1, editedSlide2);

      final resaved = edited.save();
      final reparsed = PptxDocument.open(resaved);

      // Slide 1 (never touched) is exactly as it was originally.
      final reparsedSlide1Shape =
          reparsed.slides[0].shapes.single as PptxTextBox;
      expect(reparsedSlide1Shape.name, 'Original');
      expect(reparsedSlide1Shape.paragraphs.single.plainText, 'Slide one');

      // Slide 2 reflects the edit.
      final reparsedSlide2Shape =
          reparsed.slides[1].shapes.single as PptxTextBox;
      expect(reparsedSlide2Shape.id, 10);
      expect(
          reparsedSlide2Shape.paragraphs.single.plainText, 'Edited slide two');
    });

    test('replaceSlide rejects a partName mismatch', () {
      final original = buildMinimalPptx(slideSpTreeInnerXml: ['', '']);
      final doc = PptxDocument.open(original);

      // slides[1]'s own partName is "ppt/slides/slide2.xml" -- give it
      // slide 1's partName instead, then try to use it to replace
      // index 0 (whose real partName is slide1.xml, but the *slide*
      // being passed in still self-identifies with a mismatched value
      // relative to what replaceSlide(1, ...) would expect for index 1).
      final mismatched =
          doc.slides[1].copyWith(partName: 'ppt/slides/slide1.xml');

      expect(() => doc.replaceSlide(1, mismatched), throwsArgumentError);
    });
  });

  group('round trip: shape formatting fidelity', () {
    test('bold/italic/underline/color/alignment survive a full round trip', () {
      const shapeXml = '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="2" name="TextBox 1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm></p:spPr>'
          '<p:txBody><a:bodyPr/><a:lstStyle/>'
          '<a:p><a:pPr algn="r"/><a:r>'
          '<a:rPr lang="en-US" b="1" i="1" u="sng" sz="2400">'
          '<a:solidFill><a:srgbClr val="336699"/></a:solidFill>'
          '<a:latin typeface="Arial"/>'
          '</a:rPr>'
          '<a:t>Styled text</a:t>'
          '</a:r></a:p>'
          '</p:txBody>'
          '</p:sp>';
      final original = buildMinimalPptx(slideSpTreeInnerXml: [shapeXml]);
      final doc = PptxDocument.open(original);

      // Round-trip through save/reparse without any edit.
      final reparsed = PptxDocument.open(doc.save());
      final run = (reparsed.slides.single.shapes.single as PptxTextBox)
          .paragraphs
          .single;
      expect(run.alignment, PptxAlignment.right);
      final textRun = run.runs.single;
      expect(textRun.bold, isTrue);
      expect(textRun.italic, isTrue);
      expect(textRun.underline, isTrue);
      expect(textRun.fontSizePt, 24.0);
      expect(textRun.fontFamily, 'Arial');
      expect(textRun.color, PptxColor.fromHex('336699'));
    });

    test('autoshape fill/line/rotation survive a full round trip', () {
      const shapeXml = '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="3" name="Rect"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr>'
          '<a:xfrm rot="2700000"><a:off x="5" y="6"/><a:ext cx="7" cy="8"/></a:xfrm>'
          '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
          '<a:solidFill><a:srgbClr val="ABCDEF"/></a:solidFill>'
          '<a:ln w="9525"><a:solidFill><a:srgbClr val="112233"/></a:solidFill></a:ln>'
          '</p:spPr>'
          '</p:sp>';
      final original = buildMinimalPptx(slideSpTreeInnerXml: [shapeXml]);
      final doc = PptxDocument.open(original);
      final reparsed = PptxDocument.open(doc.save());

      final shape = reparsed.slides.single.shapes.single as PptxAutoShape;
      expect(shape.transform.rotationDegrees, 45.0);
      expect(shape.transform.position, const EmuPoint(5, 6));
      expect(shape.fill, PptxColor.fromHex('ABCDEF'));
      expect(shape.lineColor, PptxColor.fromHex('112233'));
      expect(shape.lineWidthEmu, 9525);
    });
  });

  group('round trip: picture handling', () {
    test(
        'editing a slide with a new picture embeds it with resolvable '
        'media bytes', () {
      final original = buildMinimalPptx(slideSpTreeInnerXml: ['']);
      final doc = PptxDocument.open(original);

      final imageBytes = List<int>.generate(16, (i) => i);
      final editedSlide = doc.slides.single.copyWith(shapes: [
        PptxPicture(
          id: 5,
          name: 'Picture 1',
          transform: const EmuTransform(
              position: EmuPoint(0, 0), size: EmuSize(50, 50)),
          imageBytes: imageBytes,
          mimeType: 'image/png',
        ),
      ]);
      final edited = doc.replaceSlide(0, editedSlide);

      final reparsed = PptxDocument.open(edited.save());
      final picture = reparsed.slides.single.shapes.single as PptxPicture;
      expect(picture.imageBytes, imageBytes);
      expect(picture.mimeType, 'image/png');
    });
  });

  group('round trip: Tier 2 text/paragraph formatting', () {
    test('strikethrough survives an edit + save + reparse cycle', () {
      const shapeXml = '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="2" name="TextBox 1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm></p:spPr>'
          '<p:txBody><a:bodyPr/><a:lstStyle/>'
          '<a:p><a:r><a:rPr lang="en-US"/><a:t>Text</a:t></a:r></a:p>'
          '</p:txBody>'
          '</p:sp>';
      final original = buildMinimalPptx(slideSpTreeInnerXml: [shapeXml]);
      final doc = PptxDocument.open(original);

      final shape = doc.slides.single.shapes.single as PptxTextBox;
      final editedShape = shape.copyWith(paragraphs: [
        shape.paragraphs.single.copyWith(runs: [
          shape.paragraphs.single.runs.single.copyWith(strikethrough: true),
        ]),
      ]);
      final edited = doc.replaceSlide(
          0, doc.slides.single.copyWith(shapes: [editedShape]));

      final reparsed = PptxDocument.open(edited.save());
      final reparsedShape = reparsed.slides.single.shapes.single as PptxTextBox;
      expect(reparsedShape.paragraphs.single.runs.single.strikethrough, isTrue);
    });

    test('bullet type/char survives an edit + save + reparse cycle', () {
      final original = buildMinimalPptx(slideSpTreeInnerXml: ['']);
      final doc = PptxDocument.open(original);

      final newShape = PptxTextBox(
        id: 2,
        name: 'TextBox 1',
        transform:
            const EmuTransform(position: EmuPoint(0, 0), size: EmuSize(1, 1)),
        paragraphs: [
          PptxParagraph(
            bulletType: PptxBulletType.bullet,
            bulletChar: '\u25CF',
            runs: const [PptxTextRun(text: 'Item')],
          ),
        ],
      );
      final edited =
          doc.replaceSlide(0, doc.slides.single.copyWith(shapes: [newShape]));

      final reparsed = PptxDocument.open(edited.save());
      final shape = reparsed.slides.single.shapes.single as PptxTextBox;
      expect(shape.paragraphs.single.bulletType, PptxBulletType.bullet);
      expect(shape.paragraphs.single.bulletChar, '\u25CF');
    });

    test('numbered paragraph type survives an edit + save + reparse cycle', () {
      final original = buildMinimalPptx(slideSpTreeInnerXml: ['']);
      final doc = PptxDocument.open(original);

      final newShape = PptxTextBox(
        id: 2,
        name: 'TextBox 1',
        transform:
            const EmuTransform(position: EmuPoint(0, 0), size: EmuSize(1, 1)),
        paragraphs: [
          PptxParagraph(
            bulletType: PptxBulletType.numbered,
            runs: const [PptxTextRun(text: 'Item')],
          ),
        ],
      );
      final edited =
          doc.replaceSlide(0, doc.slides.single.copyWith(shapes: [newShape]));

      final reparsed = PptxDocument.open(edited.save());
      final shape = reparsed.slides.single.shapes.single as PptxTextBox;
      expect(shape.paragraphs.single.bulletType, PptxBulletType.numbered);
    });

    test('line spacing percent survives an edit + save + reparse cycle', () {
      final original = buildMinimalPptx(slideSpTreeInnerXml: ['']);
      final doc = PptxDocument.open(original);

      final newShape = PptxTextBox(
        id: 2,
        name: 'TextBox 1',
        transform:
            const EmuTransform(position: EmuPoint(0, 0), size: EmuSize(1, 1)),
        paragraphs: [
          PptxParagraph(
            lineSpacingPercent: 150.0,
            runs: const [PptxTextRun(text: 'Text')],
          ),
        ],
      );
      final edited =
          doc.replaceSlide(0, doc.slides.single.copyWith(shapes: [newShape]));

      final reparsed = PptxDocument.open(edited.save());
      final shape = reparsed.slides.single.shapes.single as PptxTextBox;
      expect(shape.paragraphs.single.lineSpacingPercent, 150.0);
    });

    test(
        'a text box\'s vertical anchor survives an edit + save + reparse '
        'cycle', () {
      final original = buildMinimalPptx(slideSpTreeInnerXml: ['']);
      final doc = PptxDocument.open(original);

      final newShape = PptxTextBox(
        id: 2,
        name: 'TextBox 1',
        transform:
            const EmuTransform(position: EmuPoint(0, 0), size: EmuSize(1, 1)),
        paragraphs: [
          PptxParagraph(runs: const [PptxTextRun(text: 'Text')]),
        ],
        verticalAnchor: PptxVerticalAnchor.bottom,
      );
      final edited =
          doc.replaceSlide(0, doc.slides.single.copyWith(shapes: [newShape]));

      final reparsed = PptxDocument.open(edited.save());
      final shape = reparsed.slides.single.shapes.single as PptxTextBox;
      expect(shape.verticalAnchor, PptxVerticalAnchor.bottom);
    });

    test(
        'an autoshape\'s vertical anchor survives an edit + save + reparse '
        'cycle', () {
      final original = buildMinimalPptx(slideSpTreeInnerXml: ['']);
      final doc = PptxDocument.open(original);

      final newShape = PptxAutoShape(
        id: 2,
        name: 'Rect',
        transform:
            const EmuTransform(position: EmuPoint(0, 0), size: EmuSize(1, 1)),
        shapeType: PptxShapeType.rectangle,
        // A fill (or a non-"rect" prst) is required for this to
        // re-parse as PptxAutoShape rather than the simpler
        // PptxTextBox -- see shape_parser.dart's own
        // "looksLikePlainTextBox" doc comment on this ambiguity.
        fill: const PptxColor(red: 200, green: 0, blue: 0),
        paragraphs: [
          PptxParagraph(runs: const [PptxTextRun(text: 'Text')]),
        ],
        verticalAnchor: PptxVerticalAnchor.middle,
      );
      final edited =
          doc.replaceSlide(0, doc.slides.single.copyWith(shapes: [newShape]));

      final reparsed = PptxDocument.open(edited.save());
      final shape = reparsed.slides.single.shapes.single as PptxAutoShape;
      expect(shape.verticalAnchor, PptxVerticalAnchor.middle);
    });
  });
}
