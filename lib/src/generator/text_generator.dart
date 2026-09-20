import 'package:xml/xml.dart';

import '../model/color.dart';
import '../model/text.dart';

void buildParagraph(XmlBuilder b, PptxParagraph paragraph) {
  b.element('a:p', nest: () {
    b.element('a:pPr', attributes: {
      'algn': _alignmentAttr(paragraph.alignment),
    });
    for (final run in paragraph.runs) {
      _buildRun(b, run);
    }
  });
}

String _alignmentAttr(PptxAlignment alignment) {
  switch (alignment) {
    case PptxAlignment.center:
      return 'ctr';
    case PptxAlignment.right:
      return 'r';
    case PptxAlignment.justify:
      return 'just';
    case PptxAlignment.left:
      return 'l';
  }
}

void _buildRun(XmlBuilder b, PptxTextRun run) {
  b.element('a:r', nest: () {
    b.element('a:rPr', attributes: {
      'lang': 'en-US',
      if (run.bold) 'b': '1',
      if (run.italic) 'i': '1',
      if (run.underline) 'u': 'sng',
      if (run.fontSizePt != null)
        'sz': (run.fontSizePt! * 100).round().toString(),
    }, nest: () {
      if (run.color != null) {
        buildSolidFill(b, run.color!);
      }
      if (run.fontFamily != null) {
        b.element('a:latin', attributes: {'typeface': run.fontFamily!});
      }
    });
    b.element('a:t', nest: run.text);
  });
}

/// Shared with shape fill/line generation.
void buildSolidFill(XmlBuilder b, PptxColor color) {
  b.element('a:solidFill', nest: () {
    b.element('a:srgbClr', attributes: {'val': color.hex}, nest: () {
      if (color.alpha != 255) {
        final pct = (color.alpha * 100000 / 255).round();
        b.element('a:alpha', attributes: {'val': pct.toString()});
      }
    });
  });
}
