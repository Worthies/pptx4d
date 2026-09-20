import 'dart:convert';
import 'dart:typed_data';

import 'package:xml/xml.dart';

/// Parses/re-serializes `[Content_Types].xml` -- the ZIP-package-level
/// manifest of which MIME type each part is (via `<Default>` entries
/// keyed by file extension, and `<Override>` entries keyed by exact
/// part name for a part whose type isn't implied by its extension
/// alone, e.g. a slide part is always `.xml` but its content type
/// distinguishes it from a slide layout/master part with the same
/// extension).
class PptxContentTypes {
  /// Extension (without the leading dot, lowercase) -> content type.
  final Map<String, String> defaults;

  /// Exact part name (e.g. `"/ppt/slides/slide1.xml"`, leading slash
  /// per the OOXML spec's own convention for Override entries) ->
  /// content type.
  final Map<String, String> overrides;

  const PptxContentTypes({this.defaults = const {}, this.overrides = const {}});

  factory PptxContentTypes.parse(Uint8List bytes) {
    final doc = XmlDocument.parse(utf8.decode(bytes));
    final defaults = <String, String>{};
    for (final el in doc.findAllElements('Default')) {
      final ext = el.getAttribute('Extension');
      final type = el.getAttribute('ContentType');
      if (ext != null && type != null) defaults[ext.toLowerCase()] = type;
    }
    final overrides = <String, String>{};
    for (final el in doc.findAllElements('Override')) {
      final partName = el.getAttribute('PartName');
      final type = el.getAttribute('ContentType');
      if (partName != null && type != null) overrides[partName] = type;
    }
    return PptxContentTypes(defaults: defaults, overrides: overrides);
  }

  /// The content type for [partName] (leading-slash form, e.g.
  /// `"/ppt/slides/slide1.xml"`), checking [overrides] first, then
  /// falling back to [defaults] by extension. Null if neither has an
  /// entry.
  String? contentTypeFor(String partName) {
    final override = overrides[partName];
    if (override != null) return override;
    final dot = partName.lastIndexOf('.');
    if (dot == -1) return null;
    return defaults[partName.substring(dot + 1).toLowerCase()];
  }

  PptxContentTypes copyWithOverride(String partName, String contentType) {
    return PptxContentTypes(
      defaults: defaults,
      overrides: {...overrides, partName: contentType},
    );
  }

  /// Drops [partName]'s own `<Override>` entry (a no-op if it has
  /// none) -- used when a part is removed from the package entirely
  /// (e.g. [PptxDocument.removeSlide]) so `[Content_Types].xml` never
  /// references a part that no longer exists.
  PptxContentTypes copyWithRemovedOverride(String partName) {
    if (!overrides.containsKey(partName)) return this;
    final newOverrides = Map<String, String>.of(overrides)..remove(partName);
    return PptxContentTypes(defaults: defaults, overrides: newOverrides);
  }

  Uint8List toBytes() {
    final builder = XmlBuilder();
    builder.processing(
        'xml', 'version="1.0" encoding="UTF-8" standalone="yes"');
    builder.element('Types', attributes: {
      'xmlns': 'http://schemas.openxmlformats.org/package/2006/content-types',
    }, nest: () {
      for (final entry in defaults.entries) {
        builder.element('Default', attributes: {
          'Extension': entry.key,
          'ContentType': entry.value,
        });
      }
      for (final entry in overrides.entries) {
        builder.element('Override', attributes: {
          'PartName': entry.key,
          'ContentType': entry.value,
        });
      }
    });
    return Uint8List.fromList(
        utf8.encode(builder.buildDocument().toXmlString()));
  }
}
