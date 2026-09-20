import 'dart:typed_data';

import 'package:archive/archive.dart';

/// A ZIP part's raw bytes, indexed by its in-archive path (e.g.
/// `"ppt/slides/slide1.xml"`, `"[Content_Types].xml"`, no leading
/// slash -- matches how OOXML part names appear inside the ZIP itself).
///
/// This is the pass-through layer DESIGN.md's "Container layer" section
/// describes: every part a `.pptx` contains is held here as raw bytes,
/// whether or not this package's parser ever decodes it into the typed
/// model. [markDirty]/[replacePart] let the generator overwrite exactly
/// the parts it regenerated from an edited model; every other part's
/// bytes are copied into [toBytes]'s output completely unchanged.
class PptxContainer {
  final Map<String, Uint8List> _parts;

  PptxContainer._(this._parts);

  /// Decodes [bytes] as a ZIP archive. Throws [FormatException] if it
  /// isn't a valid ZIP at all (this package doesn't attempt to
  /// validate that the ZIP is actually a well-formed `.pptx` beyond
  /// that -- [PresentationParser] is what discovers whether the
  /// expected OOXML parts are actually present).
  factory PptxContainer.fromBytes(Uint8List bytes) {
    final archive = ZipDecoder().decodeBytes(bytes);
    final parts = <String, Uint8List>{};
    for (final file in archive.files) {
      if (!file.isFile) continue;
      parts[file.name] = file.content;
    }
    if (parts.isEmpty) {
      throw const FormatException('Empty or invalid ZIP archive');
    }
    return PptxContainer._(parts);
  }

  /// An empty container, for building a `.pptx` from scratch. Not used
  /// by the "open an existing file, edit, save" workflow this package
  /// targets (see DESIGN.md's scope) -- exists for completeness/tests
  /// only; there is no supported way yet to promote an empty container
  /// into a valid minimal `.pptx`'s required parts.
  PptxContainer.empty() : _parts = {};

  /// A shallow copy -- a new part map with the same [Uint8List]
  /// references (never mutated in place elsewhere in this package, so
  /// sharing them is safe), letting a caller (e.g. a structural
  /// document edit like adding/removing/reordering a slide) freely
  /// [replacePart]/[removePart] on the copy without touching the
  /// original container a still-referenced [PptxDocument] snapshot
  /// depends on -- the same "never mutate, always produce a new
  /// value" contract every other model class in this package follows
  /// (see DESIGN.md's "Immutability" section).
  PptxContainer copy() => PptxContainer._(Map.of(_parts));

  /// Raw bytes for [partName], or null if the archive has no such
  /// part.
  Uint8List? partBytes(String partName) => _parts[partName];

  /// Every part name currently in the container, including ones added
  /// via [replacePart] since the container was opened.
  Iterable<String> get partNames => _parts.keys;

  bool hasPart(String partName) => _parts.containsKey(partName);

  /// Overwrites (or adds) [partName]'s bytes. Used by the generator to
  /// write back a regenerated part (an edited slide's own XML, an
  /// updated `_rels` file, a newly added media file) -- never called
  /// for a part the caller's edits didn't actually touch, which is
  /// what keeps every untouched part passing through save unchanged.
  void replacePart(String partName, Uint8List bytes) {
    _parts[partName] = bytes;
  }

  /// Removes a part entirely -- used when a save drops a relationship
  /// (e.g. a picture removed from a slide) whose media part has no
  /// other referrer left. Not yet used by v1 (no delete-shape support
  /// -- see DESIGN.md's scope), included for forward compatibility with
  /// the container API future generator code will need.
  void removePart(String partName) {
    _parts.remove(partName);
  }

  /// Re-encodes every current part (touched and untouched alike) into
  /// a new ZIP archive's bytes.
  Uint8List toBytes() {
    final archive = Archive();
    for (final entry in _parts.entries) {
      archive.addFile(ArchiveFile(entry.key, entry.value.length, entry.value));
    }
    return ZipEncoder().encodeBytes(archive);
  }
}
