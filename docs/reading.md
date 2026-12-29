# Reading XLSX files

Reading is available in [1.2.0-alpha.1](https://www.nuget.org/packages/JumboExcel/1.2.0-alpha.1).
Use the preview package for these examples. The stable 1.1.12 package provides the writer.

## Copy a workbook

```csharp
using System.IO;
using JumboExcel;

using var input = File.OpenRead("report.xlsx");
using var output = File.Create("copy.xlsx");
OpenXmlBuilder.Write(output, OpenXmlParser.Read(input));
```

Use a different, empty output stream. Opening the source path with
`File.Create` would truncate the original. A copy retains the data and
formatting JumboExcel can represent. Read the [compatibility notes](compatibility.md)
before copying files from other applications.

## Read grouped and ungrouped rows

The reader yields worksheets in workbook order. Each worksheet contains rows
and row groups. This example visits every row in order and adds the numeric
values from the third column of the [quick start](../README.md#quick-start).

```csharp
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using JumboExcel;
using JumboExcel.Structure;

static IEnumerable<Row> Rows(IEnumerable<RowLevelElement> elements)
{
    foreach (var element in elements)
    {
        if (element is Row row)
            yield return row;
        else if (element is RowGroup group)
            foreach (var child in Rows(group.RowElements))
                yield return child;
    }
}

using var input = File.OpenRead("report.xlsx");
decimal total = 0;
foreach (var sheet in OpenXmlParser.Read(input))
foreach (var row in Rows(sheet.RowsLevelElements))
{
    total += row.Cells.ElementAtOrDefault(2) switch
    {
        DecimalCell amount => amount.Value ?? 0m,
        IntegerCell whole => whole.Value ?? 0L,
        _ => 0m
    };
}
Console.WriteLine(total);
```

For flat reports, `sheet.RowsLevelElements.OfType<Row>()` is sufficient.
It skips grouped rows. The example sums ordinary numeric cells only. A merged
range stores its displayed value at its upper-left anchor.

## Enumeration and lifetime

* Pass an open, readable, seekable stream. For a non-seekable download, spool
  to a seekable file first. The caller owns the stream.
* Consume a sheet, group or row before moving its parent forward. Each child
  sequence is a forward-only view. Advancing the parent skips unread children.
* Save the values you need while visiting the row. Collecting row objects
  for later use does not capture their cells.
* A `foreach` loop disposes its enumerator even on an early exit. Disposing
  the outer enumerator releases the package and leaves the input stream open.

The [two-pass design](design.md#why-the-reader-scans-a-sheet-twice) lets
the reader emit merge markers in document order without caching the rows.

## Type mapping

| XLSX value | Reader result |
| --- | --- |
| Number with a recognized date or time format | `DateTimeCell` |
| Exact integer in the Int64 range, including 42.00 or 1E3 | `IntegerCell` |
| Other number exactly representable as a decimal | `DecimalCell` |
| Empty numeric value without a date format | `DecimalCell(null)` |
| Plain text | `InlineString` or `SharedString` according to storage |
| Boolean | `BooleanCell` |
| Gap before a value or merge endpoint | `EmptyCell.Instance` |
| Bottom-right cell of a merged range | `AbsoluteCellMerger` wrapping the original cell |

XLSX stores numeric values and display formats. A whole-valued decimal can
therefore return as an integer. The [cell reader](../JumboExcel/Reading/CellReader.cs)
uses the workbook date system when decoding date serials.

## Failures

The stream checks run when you call `Read`. Workbook, style and cell errors
can occur later during enumeration. Keep error handling around the entire loop
or copy. Unsupported content such as a formula can raise `NotSupportedException`.
Invalid references and unrepresentable numbers can raise `InvalidDataException`.
A damaged package can also fail in the underlying Open XML SDK. Discard any
partial output and keep the source.
