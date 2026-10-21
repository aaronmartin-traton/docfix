# DOCX conversion corpus

Real documents, written by Word and LibreOffice, used by `test/convert.test.js`
to check that `neodoc import` handles features this project did not write. They
are test data, not input the project produces; none contains macros, scripts or
executables.

## Provenance

Apache POI test data, revision
`d66b912e36d01572f141f42f59b8adafcb73ba12` (Apache License 2.0):

| File | Source | Features exercised |
|---|---|---|
| `SampleDoc.docx` | `test-data/document/SampleDoc.docx` | basic runs, fonts, page breaks |
| `FieldCodes.docx` | `test-data/document/FieldCodes.docx` | complex fields (`AUTHOR`, `CREATEDATE`) |
| `FldSimple.docx` | `test-data/document/FldSimple.docx` | a simple field (`FILENAME`) |
| `Numbering.docx` | `test-data/document/Numbering.docx` | nine list levels, bullets, roman/letter labels, hierarchical labels |
| `ComplexNumberedLists.docx` | `test-data/document/ComplexNumberedLists.docx` | restarted and nested numbering |
| `TestTableColumns.docx` | `test-data/document/TestTableColumns.docx` | explicit table grid, empty cells |
| `TestTableCellAlign.docx` | `test-data/document/TestTableCellAlign.docx` | vertical cell alignment, row height |
| `IllustrativeCases.docx` | `test-data/document/IllustrativeCases.docx` | a real-world handout: 8 tables, centered cells, footnotes, a footer |
| `blk-inner-content.docx` | `test-data/document/blk-inner-content.docx` | block content inside a table cell |
| `Headers.docx` | `test-data/document/Headers.docx` | three section headers, no body |
| `FancyFoot.docx` | `test-data/document/FancyFoot.docx` | footer with a tab and a `PAGE` field |
| `EmbeddedDocument.docx` | `test-data/document/EmbeddedDocument.docx` | an OLE workbook embedded as data |
| `ExternalEntityInText.docx` | `test-data/document/ExternalEntityInText.docx` | a DTD with an external entity (must never be resolved) |
| `Styles.docx` | `test-data/document/Styles.docx` | named paragraph and character styles |

python-docx test files, revision
`e45454602b53e8e572b179ccf1c91093ec9f4ed7` (MIT License):

| File | Source | Features exercised |
|---|---|---|
| `python-docx-test.docx` | `tests/test_files/test.docx` | headings, a page break |
| `having-images.docx` | `tests/test_files/having-images.docx` | five image placements sharing three media parts |

The POI revision is
<https://github.com/apache/poi/tree/d66b912e36d01572f141f42f59b8adafcb73ba12/test-data/document>;
the python-docx revision is
<https://github.com/python-openxml/python-docx/tree/e45454602b53e8e572b179ccf1c91093ec9f4ed7/tests/test_files>.

`EmbeddedDocument.docx` embeds an Excel 97-2003 workbook. It is opened as bytes
only: the importer reports the object and never executes or extracts it. The
external entity in `ExternalEntityInText.docx` points at an Apache web page; the
importer scans XML itself and must show the literal entity name, never resolve
it (the test asserts both).
