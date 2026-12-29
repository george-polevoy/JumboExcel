# JumboExcel - Streaming XLSX reader and writer for .NET #

See the [roadmap](ROADMAP.md) for the 1.2 preview features and limitations.

## Core features ##
Uses only managed NET components.

Optimized for heavy-load server environments.

Thread safe, single export operation per thread (progressive version requires external synchronization per document).

Lazy evaluation over an IEnumerable allows for exporting huge Excel tables (tens of millions of rows) in a server environment without accumulating memory overhead.

Minimalistic API - single line can be used to generate entire Excel table from IEnumerable.

Supports basic formatting and outlining.

## Reading XLSX files ##

Copy the supported contents of a workbook directly to a different, empty stream:

```csharp
OpenXmlBuilder.Write(output, OpenXmlParser.Read(input));
```

For flat data, consume the cells of each row before advancing to the next one:

```csharp
foreach (var sheet in OpenXmlParser.Read(input))
foreach (var row in sheet.RowsLevelElements.OfType<Row>())
foreach (var cell in row.Cells)
    if (cell is DecimalCell amount)
        Console.WriteLine(amount.Value);
```

For outlines, descend into each `RowGroup.RowElements` at its position in the
sequence. For merged ranges the bottom right cell is an `AbsoluteCellMerger`
containing the original cell in `InnerElement`. Missing cells up to a value or
merge endpoint are represented by `EmptyCell.Instance`.

Keep the readable, seekable input open throughout the outer loop. Each sheet,
group and row is a forward-only view. Consume its children inside that loop.
Advancing the parent skips unread children. To retain selected cells, save
those cells while visiting the row. Disposing the outer enumerator releases
the package and leaves the input open.

The first pass over each sheet reads its layout and merge ranges, which follow
the data in XLSX. The second pass produces rows and cells on demand. Memory
depends on workbook metadata, styles, shared strings, merge ranges and outline
depth. The writer has its own packaging and buffering requirements.

Numbers with date or time formats become `DateTimeCell`. Other numbers become
`IntegerCell` whenever their value is an exact Int64 (including 42.00 and 1E3),
otherwise `DecimalCell`. An empty numeric value without a date format becomes
`DecimalCell(null)`. XLSX cannot distinguish the original CLR types in these cases.

Copying preserves data and formatting representable by JumboExcel. Other workbook
features such as drawings are outside this contract. Unsupported cell contents
such as formulas and errors raise `NotSupportedException`. Invalid values and
references raise `InvalidDataException` during enumeration. Discard partial output
if an export fails.

### Text and color fidelity

* **Text boundaries** (XML 1.0, fifth edition, [sections 2.3 and 2.10](https://www.w3.org/TR/2008/REC-xml-20081126/#sec-white-space)).
  Inline and shared text use `xml:space="preserve"` only when the first or last
  character is a space, tab, carriage return or line feed. Interior spaces alone
  do not need the attribute.
* **Cell colors** (ECMA-376, fifth edition, Part 1, sections 18.8.3, 18.8.19,
  18.8.27 and 20.1.6.2). Font and solid foreground colors are resolved once
  per workbook style. Copies store the resulting ARGB value, including any
  tint, rather than a live reference to a theme or indexed palette. Legacy
  six-digit RGB is opaque. The workbook palette overrides the standard palette.
  System colors use their saved RGB fallback. Automatic foreground and background
  use black and white. A missing foreground leaves the fill unset.
  Invalid RGB values, indices and tints raise `InvalidDataException`.
  A referenced theme color without a usable RGB value raises `NotSupportedException`.

## Export performance results ##
Computed on a desktop Dell Inspiron Core i7 when exporting a 100k rows and 10 columns table.

~600k cells per second.

~1.67 seconds to export a million of cells.

More importantly, a server, constantly loaded with huge Excel exporting tasks (hundreds of thousands of rows) on 8 cores did not raise memory footprint over few tens of megabytes.

## Motivation ##
This framework appeared while working on a performance problem, where a client was unable to export a file with 15000 of rows in a desktop application. After a few minutes of running the export routine using Excel automation the problem manifested itself as a nasty out of memory exception.

Generating an excel file on server was out of question as nobody ever wanted such a problem to appear in server environment and nobody from the team wanted to deal with possible compatibility problems.

The framework solved the performance problem and allowed to remove the limitations on certain functions, such as exporting more then 100000 rows, or 200000 cells.
Such tasks are handled by the new framework just instantly so nobody even thinks of such performance limitations again.
