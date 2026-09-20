import 'dart:convert';
import 'dart:typed_data';

import 'package:archive/archive.dart';

/// Builds a minimal, spec-valid `.pptx` byte string with exactly the
/// parts a real PowerPoint-authored deck would have (trimmed to the
/// bare minimum: no theme colors beyond one placeholder, no real slide
/// master content beyond what's structurally required) -- used as this
/// package's test fixtures rather than checking in real binary
/// PowerPoint files, so every fixture's exact content is visible in
/// this source file.
///
/// [slideXmlBodies] supplies the `<p:spTree>` inner XML for each slide
/// (one string per slide) -- callers building parser/round-trip tests
/// only need to write the shape XML they care about, not every
/// boilerplate part.
Uint8List buildMinimalPptx({
  required List<String> slideSpTreeInnerXml,
  int slideWidthEmu = 9144000,
  int slideHeightEmu = 6858000,
}) {
  final archive = Archive();

  void addXml(String path, String xml) {
    final bytes = Uint8List.fromList(utf8.encode(xml));
    archive.addFile(ArchiveFile(path, bytes.length, bytes));
  }

  final slideCount = slideSpTreeInnerXml.length;

  addXml('[Content_Types].xml', _contentTypesXml(slideCount));
  addXml('_rels/.rels', _rootRelsXml);
  addXml('ppt/presentation.xml',
      _presentationXml(slideCount, slideWidthEmu, slideHeightEmu));
  addXml('ppt/_rels/presentation.xml.rels', _presentationRelsXml(slideCount));
  addXml('ppt/slideMasters/slideMaster1.xml', _slideMasterXml);
  addXml('ppt/slideMasters/_rels/slideMaster1.xml.rels', _slideMasterRelsXml);
  addXml('ppt/slideLayouts/slideLayout1.xml', _slideLayoutXml);
  addXml('ppt/slideLayouts/_rels/slideLayout1.xml.rels', _slideLayoutRelsXml);
  addXml('ppt/theme/theme1.xml', _themeXml);

  for (var i = 0; i < slideCount; i++) {
    addXml('ppt/slides/slide${i + 1}.xml', _slideXml(slideSpTreeInnerXml[i]));
    addXml('ppt/slides/_rels/slide${i + 1}.xml.rels', _slideRelsXml);
  }

  return ZipEncoder().encodeBytes(archive);
}

String _contentTypesXml(int slideCount) {
  final overrides = StringBuffer();
  overrides.write(
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>');
  overrides.write(
      '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>');
  overrides.write(
      '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>');
  overrides.write(
      '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>');
  for (var i = 1; i <= slideCount; i++) {
    overrides.write(
        '<Override PartName="/ppt/slides/slide$i.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>');
  }
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      '<Default Extension="xml" ContentType="application/xml"/>'
      '<Default Extension="png" ContentType="image/png"/>'
      '<Default Extension="jpeg" ContentType="image/jpeg"/>'
      '$overrides'
      '</Types>';
}

const String _rootRelsXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
    '</Relationships>';

String _presentationXml(int slideCount, int cx, int cy) {
  final sldIds = StringBuffer();
  for (var i = 1; i <= slideCount; i++) {
    sldIds.write('<p:sldId id="${255 + i}" r:id="rId${i + 1}"/>');
  }
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      '<p:presentation '
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
      '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
      '<p:sldIdLst>$sldIds</p:sldIdLst>'
      '<p:sldSz cx="$cx" cy="$cy"/>'
      '</p:presentation>';
}

String _presentationRelsXml(int slideCount) {
  final rels = StringBuffer();
  rels.write(
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>');
  for (var i = 1; i <= slideCount; i++) {
    rels.write(
        '<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide$i.xml"/>');
  }
  rels.write(
      '<Relationship Id="rId${slideCount + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>');
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      '$rels'
      '</Relationships>';
}

const String _slideMasterXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<p:sldMaster '
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
    '<p:cSld><p:spTree>'
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
    '<p:grpSpPr/>'
    '</p:spTree></p:cSld>'
    '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" '
    'accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" '
    'accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
    '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
    '</p:sldMaster>';

const String _slideMasterRelsXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
    '</Relationships>';

const String _slideLayoutXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<p:sldLayout '
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
    '<p:cSld><p:spTree>'
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
    '<p:grpSpPr/>'
    '</p:spTree></p:cSld>'
    '</p:sldLayout>';

const String _slideLayoutRelsXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
    '</Relationships>';

const String _themeXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Fixture Theme">'
    '<a:themeElements>'
    '<a:clrScheme name="Fixture">'
    '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
    '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
    '<a:dk2><a:srgbClr val="1F497D"/></a:dk2>'
    '<a:lt2><a:srgbClr val="EEECE1"/></a:lt2>'
    '<a:accent1><a:srgbClr val="4F81BD"/></a:accent1>'
    '<a:accent2><a:srgbClr val="C0504D"/></a:accent2>'
    '<a:accent3><a:srgbClr val="9BBB59"/></a:accent3>'
    '<a:accent4><a:srgbClr val="8064A2"/></a:accent4>'
    '<a:accent5><a:srgbClr val="4BACC6"/></a:accent5>'
    '<a:accent6><a:srgbClr val="F79646"/></a:accent6>'
    '<a:hlink><a:srgbClr val="0000FF"/></a:hlink>'
    '<a:folHlink><a:srgbClr val="800080"/></a:folHlink>'
    '</a:clrScheme>'
    '</a:themeElements>'
    '</a:theme>';

String _slideXml(String spTreeInnerXml) {
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      '<p:sld '
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
      '<p:cSld><p:spTree>'
      '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
      '<p:grpSpPr/>'
      '$spTreeInnerXml'
      '</p:spTree></p:cSld>'
      '</p:sld>';
}

const String _slideRelsXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
    '</Relationships>';
