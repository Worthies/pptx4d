import 'package:xml/xml.dart';

import '../model/shape.dart';
import '../model/text.dart';
import 'text_generator.dart';

/// Builds one `<p:sp>`/`<p:pic>` element for [shape] as a direct child
/// of whatever element [b] is currently nested inside (the caller,
/// slide_generator.dart, nests this within `<p:spTree>`).
///
/// [newPictureRelIds] supplies the `r:embed` relationship id to use for
/// a [PptxPicture] -- resolved by the caller (slide_generator.dart),
/// which owns allocating/reusing relationship ids and writing the
/// slide's own `_rels` file; this function only needs the final id
/// string, not how it was chosen.
void buildShape(
  XmlBuilder b,
  PptxShape shape, {
  required String Function(PptxPicture) pictureRelId,
}) {
  switch (shape) {
    case PptxTextBox():
      _buildTextBoxSp(b, shape);
    case PptxAutoShape():
      _buildAutoShapeSp(b, shape);
    case PptxPicture():
      _buildPic(b, shape, pictureRelId(shape));
    case PptxGroupShape():
      _buildGroupSp(b, shape, pictureRelId: pictureRelId);
  }
}

void _buildGroupSp(
  XmlBuilder b,
  PptxGroupShape shape, {
  required String Function(PptxPicture) pictureRelId,
}) {
  b.element('p:grpSp', nest: () {
    b.element('p:nvGrpSpPr', nest: () {
      b.element('p:cNvPr',
          attributes: {'id': shape.id.toString(), 'name': shape.name});
      b.element('p:cNvGrpSpPr');
      b.element('p:nvPr');
    });
    b.element('p:grpSpPr', nest: () {
      b.element('a:xfrm', attributes: {
        if (shape.transform.rotationDegrees != 0)
          'rot': shape.transform.rotOoxmlUnits.toString(),
        if (shape.transform.flipHorizontal) 'flipH': '1',
        if (shape.transform.flipVertical) 'flipV': '1',
      }, nest: () {
        b.element('a:off', attributes: {
          'x': shape.transform.position.x.toString(),
          'y': shape.transform.position.y.toString(),
        });
        b.element('a:ext', attributes: {
          'cx': shape.transform.size.width.toString(),
          'cy': shape.transform.size.height.toString(),
        });
        b.element('a:chOff', attributes: {
          'x': shape.childOffset.x.toString(),
          'y': shape.childOffset.y.toString(),
        });
        b.element('a:chExt', attributes: {
          'cx': shape.childExtent.width.toString(),
          'cy': shape.childExtent.height.toString(),
        });
      });
    });
    for (final child in shape.children) {
      buildShape(b, child, pictureRelId: pictureRelId);
    }
  });
}

void _buildNvSpPr(XmlBuilder b, int id, String name, {String tag = 'p:sp'}) {
  final nvTag = tag == 'p:pic' ? 'p:nvPicPr' : 'p:nvSpPr';
  final cNvTag = tag == 'p:pic' ? 'p:cNvPicPr' : 'p:cNvSpPr';
  b.element(nvTag, nest: () {
    b.element('p:cNvPr', attributes: {'id': id.toString(), 'name': name});
    b.element(cNvTag);
    b.element('p:nvPr');
  });
}

void _buildXfrmAndGeom(XmlBuilder b, PptxShape shape, {String? prst}) {
  b.element('p:spPr', nest: () {
    b.element('a:xfrm', attributes: {
      if (shape.transform.rotationDegrees != 0)
        'rot': shape.transform.rotOoxmlUnits.toString(),
      if (shape.transform.flipHorizontal) 'flipH': '1',
      if (shape.transform.flipVertical) 'flipV': '1',
    }, nest: () {
      b.element('a:off', attributes: {
        'x': shape.transform.position.x.toString(),
        'y': shape.transform.position.y.toString(),
      });
      b.element('a:ext', attributes: {
        'cx': shape.transform.size.width.toString(),
        'cy': shape.transform.size.height.toString(),
      });
    });
    if (prst != null) {
      b.element('a:prstGeom', attributes: {'prst': prst}, nest: () {
        b.element('a:avLst');
      });
    }
    if (shape is PptxAutoShape) {
      if (shape.fill != null) {
        buildSolidFill(b, shape.fill!);
      }
      if (shape.lineColor != null) {
        b.element('a:ln', attributes: {
          if (shape.lineWidthEmu != null) 'w': shape.lineWidthEmu!.toString(),
        }, nest: () {
          buildSolidFill(b, shape.lineColor!);
        });
      }
    }
  });
}

void _buildTextBody(XmlBuilder b, List<PptxParagraph>? paragraphs,
    {PptxVerticalAnchor verticalAnchor = PptxVerticalAnchor.top}) {
  if (paragraphs == null) return;
  b.element('p:txBody', nest: () {
    b.element('a:bodyPr', attributes: {
      if (verticalAnchor != PptxVerticalAnchor.top)
        'anchor': _anchorAttr(verticalAnchor),
    });
    b.element('a:lstStyle');
    for (final p in paragraphs) {
      buildParagraph(b, p);
    }
  });
}

String _anchorAttr(PptxVerticalAnchor anchor) {
  switch (anchor) {
    case PptxVerticalAnchor.middle:
      return 'ctr';
    case PptxVerticalAnchor.bottom:
      return 'b';
    case PptxVerticalAnchor.top:
      return 't';
  }
}

void _buildTextBoxSp(XmlBuilder b, PptxTextBox shape) {
  b.element('p:sp', nest: () {
    _buildNvSpPr(b, shape.id, shape.name);
    _buildXfrmAndGeom(b, shape, prst: 'rect');
    _buildTextBody(b, shape.paragraphs, verticalAnchor: shape.verticalAnchor);
  });
}

String _prstFor(PptxShapeType type) {
  switch (type) {
    case PptxShapeType.rectangle:
      return 'rect';
    case PptxShapeType.oval:
      return 'ellipse';
    case PptxShapeType.line:
      return 'line';
    case PptxShapeType.other:
      return 'rect';
  }
}

void _buildAutoShapeSp(XmlBuilder b, PptxAutoShape shape) {
  b.element('p:sp', nest: () {
    _buildNvSpPr(b, shape.id, shape.name);
    _buildXfrmAndGeom(b, shape, prst: _prstFor(shape.shapeType));
    _buildTextBody(b, shape.paragraphs, verticalAnchor: shape.verticalAnchor);
  });
}

void _buildPic(XmlBuilder b, PptxPicture shape, String relId) {
  b.element('p:pic', nest: () {
    _buildNvSpPr(b, shape.id, shape.name, tag: 'p:pic');
    b.element('p:blipFill', nest: () {
      b.element('a:blip', attributes: {'r:embed': relId});
      b.element('a:stretch', nest: () {
        b.element('a:fillRect');
      });
    });
    _buildXfrmAndGeom(b, shape, prst: 'rect');
  });
}
