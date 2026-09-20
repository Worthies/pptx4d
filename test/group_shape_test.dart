import 'package:pptx4d/pptx4d.dart';
import 'package:test/test.dart';

import 'fixtures/minimal_pptx.dart';

void main() {
  group('PptxDocument.open: group parsing', () {
    test(
        'parses a group shape with its own children and coordinate '
        'system', () {
      const groupXml = '<p:grpSp>'
          '<p:nvGrpSpPr><p:cNvPr id="2" name="Group 1"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
          '<p:grpSpPr>'
          '<a:xfrm>'
          '<a:off x="100" y="200"/><a:ext cx="300" cy="400"/>'
          '<a:chOff x="0" y="0"/><a:chExt cx="600" cy="800"/>'
          '</a:xfrm>'
          '</p:grpSpPr>'
          '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="3" name="TextBox 1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm></p:spPr>'
          '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Child</a:t></a:r></a:p></p:txBody>'
          '</p:sp>'
          '</p:grpSp>';
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: [groupXml]);
      final doc = PptxDocument.open(bytes);

      final shape = doc.slides.single.shapes.single;
      expect(shape, isA<PptxGroupShape>());
      final group = shape as PptxGroupShape;
      expect(group.id, 2);
      expect(group.name, 'Group 1');
      expect(group.transform.position, const EmuPoint(100, 200));
      expect(group.transform.size, const EmuSize(300, 400));
      expect(group.childOffset, const EmuPoint(0, 0));
      expect(group.childExtent, const EmuSize(600, 800));
      expect(group.children, hasLength(1));
      final child = group.children.single as PptxTextBox;
      expect(child.id, 3);
      expect(child.paragraphs.single.plainText, 'Child');
    });

    test('parses a nested group (a group inside a group)', () {
      const innerGroupXml = '<p:grpSp>'
          '<p:nvGrpSpPr><p:cNvPr id="4" name="Inner"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
          '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/>'
          '<a:chOff x="0" y="0"/><a:chExt cx="1" cy="1"/></a:xfrm></p:grpSpPr>'
          '</p:grpSp>';
      final outerGroupXml = '<p:grpSp>'
          '<p:nvGrpSpPr><p:cNvPr id="2" name="Outer"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
          '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/>'
          '<a:chOff x="0" y="0"/><a:chExt cx="1" cy="1"/></a:xfrm></p:grpSpPr>'
          '$innerGroupXml'
          '</p:grpSp>';
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: [outerGroupXml]);
      final doc = PptxDocument.open(bytes);

      final outer = doc.slides.single.shapes.single as PptxGroupShape;
      expect(outer.name, 'Outer');
      final inner = outer.children.single as PptxGroupShape;
      expect(inner.name, 'Inner');
    });

    test(
        'drops an unsupported shape inside a group but keeps parsing '
        'the rest', () {
      const groupXml = '<p:grpSp>'
          '<p:nvGrpSpPr><p:cNvPr id="2" name="Group 1"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
          '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/>'
          '<a:chOff x="0" y="0"/><a:chExt cx="1" cy="1"/></a:xfrm></p:grpSpPr>'
          '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="9" name="Table"/></p:nvGraphicFramePr></p:graphicFrame>'
          '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="3" name="A"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm></p:spPr>'
          '</p:sp>'
          '</p:grpSp>';
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: [groupXml]);
      final doc = PptxDocument.open(bytes);

      final group = doc.slides.single.shapes.single as PptxGroupShape;
      expect(group.children, hasLength(1));
    });
  });

  group('round trip: group shapes', () {
    test(
        'a group with a text box child survives a save + reparse '
        'cycle unchanged (no edit)', () {
      const groupXml = '<p:grpSp>'
          '<p:nvGrpSpPr><p:cNvPr id="2" name="Group 1"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
          '<p:grpSpPr><a:xfrm><a:off x="10" y="20"/><a:ext cx="30" cy="40"/>'
          '<a:chOff x="0" y="0"/><a:chExt cx="60" cy="80"/></a:xfrm></p:grpSpPr>'
          '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="3" name="TextBox 1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm></p:spPr>'
          '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Hi</a:t></a:r></a:p></p:txBody>'
          '</p:sp>'
          '</p:grpSp>';
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: [groupXml]);
      final doc = PptxDocument.open(bytes);

      final reparsed = PptxDocument.open(doc.save());
      final group = reparsed.slides.single.shapes.single as PptxGroupShape;
      expect(group.transform.position, const EmuPoint(10, 20));
      expect(group.childExtent, const EmuSize(60, 80));
      final child = group.children.single as PptxTextBox;
      expect(child.paragraphs.single.plainText, 'Hi');
    });

    test(
        'editing a slide with a group preserves the group and its own '
        'children', () {
      const groupXml = '<p:grpSp>'
          '<p:nvGrpSpPr><p:cNvPr id="2" name="Group 1"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
          '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/>'
          '<a:chOff x="0" y="0"/><a:chExt cx="1" cy="1"/></a:xfrm></p:grpSpPr>'
          '<p:sp>'
          '<p:nvSpPr><p:cNvPr id="3" name="TextBox 1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm></p:spPr>'
          '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Original</a:t></a:r></a:p></p:txBody>'
          '</p:sp>'
          '</p:grpSp>';
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: [groupXml]);
      final doc = PptxDocument.open(bytes);

      // Move the whole group (not its children) via replaceSlide.
      final group = doc.slides.single.shapes.single as PptxGroupShape;
      final movedGroup = group.copyWith(
        transform: group.transform.copyWith(position: const EmuPoint(50, 60)),
      );
      final edited =
          doc.replaceSlide(0, doc.slides.single.copyWith(shapes: [movedGroup]));

      final reparsed = PptxDocument.open(edited.save());
      final reparsedGroup =
          reparsed.slides.single.shapes.single as PptxGroupShape;
      expect(reparsedGroup.transform.position, const EmuPoint(50, 60));
      final child = reparsedGroup.children.single as PptxTextBox;
      expect(child.paragraphs.single.plainText, 'Original');
    });

    test(
        'a group containing a picture preserves the picture\'s bytes '
        'on save', () {
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: ['']);
      final doc = PptxDocument.open(bytes);

      final imageBytes = List<int>.generate(8, (i) => i);
      final group = PptxGroupShape(
        id: 2,
        name: 'Group 1',
        transform: const EmuTransform(
            position: EmuPoint(0, 0), size: EmuSize(100, 100)),
        childOffset: const EmuPoint(0, 0),
        childExtent: const EmuSize(100, 100),
        children: [
          PptxPicture(
            id: 3,
            name: 'Picture 1',
            transform: const EmuTransform(
                position: EmuPoint(0, 0), size: EmuSize(50, 50)),
            imageBytes: imageBytes,
            mimeType: 'image/png',
          ),
        ],
      );
      final edited =
          doc.replaceSlide(0, doc.slides.single.copyWith(shapes: [group]));

      final reparsed = PptxDocument.open(edited.save());
      final reparsedGroup =
          reparsed.slides.single.shapes.single as PptxGroupShape;
      final picture = reparsedGroup.children.single as PptxPicture;
      expect(picture.imageBytes, imageBytes);
      expect(picture.mimeType, 'image/png');
    });

    test('a nested group survives a save + reparse cycle', () {
      final bytes = buildMinimalPptx(slideSpTreeInnerXml: ['']);
      final doc = PptxDocument.open(bytes);

      final innerGroup = PptxGroupShape(
        id: 4,
        name: 'Inner',
        transform:
            const EmuTransform(position: EmuPoint(0, 0), size: EmuSize(10, 10)),
        childOffset: const EmuPoint(0, 0),
        childExtent: const EmuSize(10, 10),
      );
      final outerGroup = PptxGroupShape(
        id: 2,
        name: 'Outer',
        transform: const EmuTransform(
            position: EmuPoint(0, 0), size: EmuSize(100, 100)),
        childOffset: const EmuPoint(0, 0),
        childExtent: const EmuSize(100, 100),
        children: [innerGroup],
      );
      final edited =
          doc.replaceSlide(0, doc.slides.single.copyWith(shapes: [outerGroup]));

      final reparsed = PptxDocument.open(edited.save());
      final reparsedOuter =
          reparsed.slides.single.shapes.single as PptxGroupShape;
      expect(reparsedOuter.name, 'Outer');
      final reparsedInner = reparsedOuter.children.single as PptxGroupShape;
      expect(reparsedInner.name, 'Inner');
    });
  });
}
