/* mammoth style map shared by the page and the tests */
(function (root) {
  const STYLE_MAP = [
    "p[style-name='Title'] => h1.doc-title:fresh",
    "p[style-name='Subtitle'] => p.doc-subtitle:fresh",
    "p[style-name='Author'] => p.doc-author:fresh",
    "p[style-name='Quote'] => p.quote:fresh",
    "p[style-name='Intense Quote'] => p.quote:fresh",
    "p[style-name='Block Text'] => p.quote:fresh",
    "p[style-name='Block Quote'] => p.quote:fresh",
    "p[style-name='Heading 5'] => h4:fresh",
    "p[style-name='Heading 6'] => h4:fresh",
    "u => em"
  ];
  if (typeof module !== 'undefined' && module.exports) module.exports = { STYLE_MAP }; else root.STYLE_MAP = STYLE_MAP;
})(typeof window !== 'undefined' ? window : globalThis);
