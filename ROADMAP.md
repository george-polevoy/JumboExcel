# JumboExcel roadmap

## 1.2.0-alpha.1

This preview adds XLSX reading to the writer available in 1.1.12. It keeps
the existing writer API, .NET Standard 2.0 target and Open XML SDK 2.15.0 dependency.

### Read and copy workbooks

* [Read worksheets](README.md#reading-xlsx-files) as the same rows, groups
  and typed cells accepted by the writer. A workbook can flow directly from
  `OpenXmlParser.Read` into `OpenXmlBuilder.Write`.
* Resolve merged ranges in a first pass over each sheet, then enumerate rows
  and cells on demand. The input must be seekable. Consume each child sequence
  before moving to the next parent.
* Read inline and shared strings, booleans, dates and times. Exact integers
  in the Int64 range become integer cells. Other supported numbers use decimal.
* Copy supported styles, row outlines, column widths, frozen panes and merged
  cells. The reader keeps workbook metadata, styles, shared strings and merge
  ranges in memory.

### Writer fixes and interoperability

* Preserve [leading and trailing XML whitespace](README.md#text-and-color-fidelity)
  in both string representations. Interior spaces alone add no XML attributes.
* Write eight-digit ARGB colors and read legacy six-digit RGB. Resolve palette
  entries, theme colors and tints for fonts and solid fills to concrete colors.
* Fix column-only frozen panes and reuse of Boolean cell styles. Write integers
  independently of the current culture.
* [Test the packaged library](.github/RELEASING.md#local-verification) with
  LibreOffice Calc, Gnumeric and openpyxl using the same Docker Compose suite
  locally and in GitHub Actions. Check API compatibility against 1.1.12.

## Before 1.2.0 stable

* Verify installation of the published preview in a clean consumer project.
* Measure read and copy throughput, allocations and peak memory on a million
  cells with both repeated and distinct strings.
* Review preview feedback against the supported workbook features and add
  regression cases for confirmed failures.

## Scope

The reader targets the features JumboExcel can write. Formula evaluation,
rich text, drawings and Strict OOXML are outside this preview. A copy can
omit unsupported workbook features. Keep the original when testing a file
from another application.
