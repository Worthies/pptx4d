import 'package:xml/xml.dart';

import '../model/color.dart';
import '../model/text.dart';

void buildParagraph(XmlBuilder b, PptxParagraph paragraph) {
  b.element('a:p', nest: () {
    b.element('a:pPr', attributes: {
      'algn': _alignmentAttr(paragraph.alignment),
    }, nest: () {
      // OOXML's CT_TextParagraphProperties schema requires this
      // element order: lnSpc/spcBef/spcAft, then the bullet-related
      // choice group (buChar/buAutoNum/buNone among others) -- a
      // generator that emits them out of order produces XML most
      // OOXML-conformant readers (including PowerPoint itself) will
      // refuse to open or silently ignore.
      if (paragraph.lineSpacingPercent != null) {
        b.element('a:lnSpc', nest: () {
          b.element('a:spcPct', attributes: {
            'val': (paragraph.lineSpacingPercent! * 1000).round().toString(),
          });
        });
      }
      _buildBullet(b, paragraph.bulletType, paragraph.bulletChar);
    });
    for (final run in paragraph.runs) {
      _buildRun(b, run);
    }
  });
}

void _buildBullet(XmlBuilder b, PptxBulletType bulletType, String? bulletChar) {
  switch (bulletType) {
    case PptxBulletType.none:
      b.element('a:buNone');
      break;
    case PptxBulletType.bullet:
      b.element('a:buChar', attributes: {'char': bulletChar ?? '\u2022'});
      break;
    case PptxBulletType.numbered:
      b.element('a:buAutoNum', attributes: {'type': 'arabicPeriod'});
      break;
  }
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
      if (run.strikethrough) 'strike': 'sngStrike',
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
