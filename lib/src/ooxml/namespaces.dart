/// OOXML namespace URIs this package's parser/generator matches
/// elements against -- always by namespace URI + local name (via
/// `findElements(name, namespace: uri)`), never by a hardcoded prefix
/// like `p:` or `a:`. A prefix is only a document-local alias for a
/// namespace URI; a spec-conformant file could bind a different prefix
/// to the same URI (unusual in practice since every real-world producer
/// uses the conventional `p:`/`a:`/`r:` prefixes, but matching by URI is
/// correct regardless and costs nothing extra).
class OoxmlNs {
  static const presentationml =
      'http://schemas.openxmlformats.org/presentationml/2006/main';
  static const drawingml =
      'http://schemas.openxmlformats.org/drawingml/2006/main';
  static const officeRelationships =
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  static const packageRelationships =
      'http://schemas.openxmlformats.org/package/2006/relationships';
  static const contentTypes =
      'http://schemas.openxmlformats.org/package/2006/content-types';

  const OoxmlNs._();
}
