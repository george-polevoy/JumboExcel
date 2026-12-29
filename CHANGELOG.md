# JumboExcel changelog

## Unreleased

* Skip Gnumeric help translations that can race during the parallel build of
  the [compatibility image](tools/Compatibility/Dockerfile).
* Add [guides and examples](README.md#quick-start) and
  [reproducible performance measurements](docs/performance.md).

## [1.2.0-alpha.1](https://www.nuget.org/packages/JumboExcel/1.2.0-alpha.1)

### Added

* Read a seekable XLSX stream with `OpenXmlParser.Read`. Enumerate worksheets,
  nested row groups and typed cells, or pass them directly to `OpenXmlBuilder.Write`.
* Recover merge ranges, column widths, frozen panes and supported formatting.
  Resolve indexed and theme colors, including tints, for fonts and solid fills.
* Check the package API against 1.1.12 and run independent readers over saved
  workbooks in [Docker Compose and GitHub Actions](.github/RELEASING.md).

### Fixed

* Preserve leading and trailing XML whitespace in inline and shared strings.
* Write four-byte ARGB colors and continue to accept legacy RGB values.
* Fix column-only frozen panes, reuse of Boolean cell styles and
  culture-dependent integer output.

The preview retains the existing writer API, .NET Standard 2.0 target and
Open XML SDK 2.15.0 dependency. [Source changes](https://github.com/george-polevoy/JumboExcel/compare/v1.1.12...v1.2.0-alpha.1)

## [1.1.12](https://www.nuget.org/packages/JumboExcel/1.1.12)

Stable XLSX writer with formatting, row outlines, merges and progress reporting.
This version predates the reader. [Source at v1.1.12](https://github.com/george-polevoy/JumboExcel/tree/v1.1.12)
