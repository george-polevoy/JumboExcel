# Writing XLSX files

[Start here](../README.md#quick-start) for a complete first export. These examples
work with the stable 1.1.12 writer and the 1.2 preview.

## Stream a sequence of rows

A `Worksheet` accepts an `IEnumerable<RowLevelElement>`. Each `Row` accepts an
`IEnumerable<CellElement>`. You can generate both dimensions as the writer
requests them. This example creates 100,000 rows of ten integers without a
cell matrix or a per-row array.

```csharp
using System.Collections.Generic;
using System.IO;
using System.Linq;
using JumboExcel;
using JumboExcel.Structure;

static IEnumerable<CellElement> Cells(int row)
{
    for (int column = 0; column < 10; column++)
        yield return new IntegerCell(row * 10 + column);
}

var rows = Enumerable.Range(0, 100_000).Select(i => new Row(Cells(i)));
using var file = File.Create("numbers.xlsx");
OpenXmlBuilder.Write(file, new[] { new Worksheet("Numbers", null, rows) });
```

Keep the data source open until `Write` returns. With a database cursor, read
the current record into a row before advancing the cursor. Calling `ToList()`
on all rows would keep those rows in memory.

For several sheets, supply more worksheets in order. Give each sheet a unique,
Excel-compatible name of up to 31 characters. Split a large export before
reaching 1,048,576 rows per sheet, including headers, or 16,384 columns per row.

## Choose a cell type

| Data | Cell | Example use |
| --- | --- | --- |
| Whole number | `IntegerCell` | Quantity |
| Decimal number | `DecimalCell` | Price |
| Date or time | `DateTimeCell` | Invoice date |
| Boolean | `BooleanCell` | Paid flag |
| Repeated text | `SharedString` | Status shared by many rows |
| Mostly unique text | `InlineString` | Order reference |
| Gap | `EmptyCell.Instance` | Skip a column without shifting the rest |

Shared strings keep a workbook-wide dictionary of distinct values. Inline
strings avoid that dictionary. For long identifiers, leading zeroes or digits
that Excel must preserve exactly, use text. See [numeric precision](compatibility.md#numeric-precision).

## Report progress by batch

`WriteWithProgress` lets the producer decide what to report. Here it returns
the cumulative number of rows after each batch. Iterating drives the write.
Finish the enumeration before handing the file to a caller.

```csharp
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using JumboExcel;
using JumboExcel.Structure;

static IEnumerable<int> Batches(Action<IEnumerable<RowLevelElement>> write)
{
    for (int start = 0; start < 10_000; start += 1_000)
    {
        write(Enumerable.Range(start, 1_000).Select(i => new Row(new IntegerCell(i))));
        yield return start + 1_000;
    }
}

var sheet = new ProgressingWorksheet<int>("Data", new WorksheetParametersElement(), Batches);
using var file = File.Create("batches.xlsx");
foreach (int count in OpenXmlBuilder.WriteWithProgress(file, new[] { sheet }))
    Console.WriteLine($"{count} rows written");
```

Use a different output stream for each concurrent export. If a producer fails
or stops early, discard the partial output. For a report others can access,
write to a temporary file and move it into place after the stream closes.

See [formatting and layout](formatting.md) and [how streaming works](design.md).
