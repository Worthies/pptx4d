import 'dart:convert';
import 'dart:typed_data';

import 'package:xml/xml.dart';

/// One `<Relationship>` entry from a `_rels/*.rels` file -- e.g. a
/// slide's relationship to its layout, or to an image it embeds.
class PptxRelationship {
  final String id;
  final String type;
  final String target;

  /// True when [target] is an external URL (`TargetMode="External"`)
  /// rather than a path to another part inside the ZIP -- e.g. a
  /// hyperlink. This package never needs to resolve an external
  /// target's content, only preserve the relationship entry itself on
  /// save.
  final bool isExternal;

  const PptxRelationship({
    required this.id,
    required this.type,
    required this.target,
    this.isExternal = false,
  });
}

/// Parses and re-serializes one part's `_rels/<partFileName>.rels`
/// file. OOXML gives every part's relationships their own `.rels` file
/// living in a `_rels` subdirectory alongside the part -- e.g.
/// `ppt/slides/slide1.xml`'s relationships live at
/// `ppt/slides/_rels/slide1.xml.rels`. [relsPathFor] computes that
/// convention so callers never need to hardcode it themselves.
class PptxRelationships {
  final List<PptxRelationship> relationships;

  const PptxRelationships(this.relationships);

  /// The `_rels/<fileName>.rels` path for [partName] -- e.g.
  /// `"ppt/slides/slide1.xml"` -> `"ppt/slides/_rels/slide1.xml.rels"`.
  static String relsPathFor(String partName) {
    final slash = partName.lastIndexOf('/');
    final dir = slash == -1 ? '' : partName.substring(0, slash);
    final fileName = slash == -1 ? partName : partName.substring(slash + 1);
    return dir.isEmpty ? '_rels/$fileName.rels' : '$dir/_rels/$fileName.rels';
  }

  factory PptxRelationships.parse(Uint8List bytes) {
    final doc = XmlDocument.parse(utf8.decode(bytes));
    final relationships = doc
        .findAllElements('Relationship')
        .map((el) => PptxRelationship(
              id: el.getAttribute('Id') ?? '',
              type: el.getAttribute('Type') ?? '',
              target: el.getAttribute('Target') ?? '',
              isExternal: el.getAttribute('TargetMode') == 'External',
            ))
        .toList();
    return PptxRelationships(relationships);
  }

  PptxRelationship? byId(String id) {
    for (final r in relationships) {
      if (r.id == id) return r;
    }
    return null;
  }

  /// The next unused relationship id in OOXML's conventional `rIdN`
  /// form -- used when a save adds a new relationship (e.g. a newly
  /// inserted picture) and needs an id guaranteed not to collide with
  /// an existing one.
  String nextRelationshipId() {
    var maxN = 0;
    for (final r in relationships) {
      final match = RegExp(r'^rId(\d+)$').firstMatch(r.id);
      if (match == null) continue;
      final n = int.tryParse(match.group(1)!);
      if (n != null && n > maxN) maxN = n;
    }
    return 'rId${maxN + 1}';
  }

  PptxRelationships copyWithAdded(PptxRelationship relationship) {
    return PptxRelationships([...relationships, relationship]);
  }

  PptxRelationships copyWithRemoved(String id) {
    return PptxRelationships(relationships.where((r) => r.id != id).toList());
  }

  Uint8List toBytes() {
    final builder = XmlBuilder();
    builder.processing(
        'xml', 'version="1.0" encoding="UTF-8" standalone="yes"');
    builder.element('Relationships', attributes: {
      'xmlns': 'http://schemas.openxmlformats.org/package/2006/relationships',
    }, nest: () {
      for (final r in relationships) {
        builder.element('Relationship', attributes: {
          'Id': r.id,
          'Type': r.type,
          'Target': r.target,
          if (r.isExternal) 'TargetMode': 'External',
        });
      }
    });
    return Uint8List.fromList(
        utf8.encode(builder.buildDocument().toXmlString()));
  }
}
