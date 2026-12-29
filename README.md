# JumboExcel

[![NuGet stable](https://img.shields.io/nuget/v/JumboExcel.svg?label=stable)](https://www.nuget.org/packages/JumboExcel/)
[![NuGet preview](https://img.shields.io/nuget/vpre/JumboExcel.svg?label=preview)](https://www.nuget.org/packages/JumboExcel/1.2.0-alpha.1)
[![Build and tests](https://github.com/george-polevoy/JumboExcel/actions/workflows/ci.yml/badge.svg?branch=master)](https://github.com/george-polevoy/JumboExcel/actions/workflows/ci.yml)
[![License](https://img.shields.io/badge/license-Apache_2.0-blue.svg)](./LICENSE.md)

**Generate large XLSX reports in .NET from an `IEnumerable` of rows.**
Project records into cells with LINQ and write directly to a stream. You can
start exporting while your data source is still producing rows. No Excel
installation or Office automation required.

The stable package writes workbooks. The **1.2 preview** also reads them,
using the same worksheet, row and cell types in both directions.

## Quick start

In a .NET console project, install the [stable writer](https://www.nuget.org/packages/JumboExcel/1.1.12).

```sh
dotnet add package JumboExcel --version 1.1.12
```

Save this as `Program.cs` and run `dotnet run`. It writes 100,000 products to
`report.xlsx` without building a table of 300,000 cells in memory first.

```csharp
using System.IO;
using System.Linq;
using JumboExcel;
using JumboExcel.Structure;

var rows = Enumerable.Range(1, 100_000).Select(id => new Row(
    new IntegerCell(id),
    new InlineString($"Product {id}"),
    new DecimalCell(id * 1.25m)));

using var file = File.Create("report.xlsx");
OpenXmlBuilder.Write(file, new[] { new Worksheet("Products", null, rows) });
```

Replace `Enumerable.Range` with your own sequence of records. You can also
[generate cells lazily or report progress by batch](./docs/writing.md).

## Performance

On a 100,000 × 10 sheet of integers, JumboExcel wrote **one million cells
in 605 ms** and read them in **860 ms**. Writing a million distinct
12-character inline strings took **852 ms**.

![Write, read and copy times for one million integers, repeated strings and unique strings](./docs/images/throughput.png)

Medians of three runs on Linux ARM64, .NET 10, JumboExcel 1.2.0-alpha.1.
[Peak memory, NPOI comparison, worksheet heatmap and reproduction steps](./docs/performance.md)

## Read and copy a workbook

Install the [preview](https://www.nuget.org/packages/JumboExcel/1.2.0-alpha.1)
to read the report from the quick start.

```sh
dotnet add package JumboExcel --version 1.2.0-alpha.1
```

```csharp
using System.IO;
using JumboExcel;

using var input = File.OpenRead("report.xlsx");
using var output = File.Create("copy.xlsx");
OpenXmlBuilder.Write(output, OpenXmlParser.Read(input));
```

The reader needs a seekable stream. It scans each sheet twice to discover
merges, then deliver rows in order. You can [process cells as they arrive](./docs/reading.md)
or feed the sequence directly to the writer.

## Where it fits

| Task | Support |
| --- | --- |
| Server-side reports and bulk exports | Multiple sheets, lazy rows and cells, progress by batch |
| [Formatting and layout](./docs/formatting.md) | Number and date formats, fonts, fills, borders, alignment, outlines, merges and frozen panes |
| Import and transformation | Preview reader for typed tabular data and supported formatting |

For workbooks that need formula evaluation, charts, macros or lossless editing
of arbitrary Excel features, use a tool that supports those features. Copying
an unsupported workbook can lose content or fail.

## Compatibility

JumboExcel targets **.NET Standard 2.0** and uses the Open XML SDK. The
[preview release checks](https://github.com/george-polevoy/JumboExcel/actions/runs/52507476978)
tested 23 public workbooks and one generated control with LibreOffice Calc,
Gnumeric and openpyxl. See [what was checked and known limits](./docs/compatibility.md).

For round trips, see [Numeric precision](./docs/compatibility.md#numeric-precision),
[Text boundaries](./docs/compatibility.md#text-boundaries) and
[Cell colors](./docs/formatting.md#cell-colors).

[Design](./docs/design.md) · [Changelog](./CHANGELOG.md) · [Roadmap](./ROADMAP.md) · [Apache 2.0](./LICENSE.md)
