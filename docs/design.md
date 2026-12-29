# How JumboExcel streams a workbook

JumboExcel began with a desktop export that ran out of memory after only
15,000 rows using Excel automation. The same report needed to run on a
server. The key observation was that a report generator usually knows
the next record and rarely needs to revisit a cell it has already written.

## One model for both directions

A workbook is a sequence of worksheets. Each sheet supplies rows or nested
row groups. A row supplies cells from left to right. Any of these sequences
can come from an iterator. For example, a database query can produce the
rows while a second iterator produces just the cells for the current record.

The [writer](../JumboExcel/OpenXmlElementVisitor.cs) requests each element
in order and emits its XML. The [preview reader](../JumboExcel/OpenXmlParser.cs)
supplies the same kinds of elements. Passing its result to the writer copies
the supported contents without building an intermediate table. For an
aggregate, keep only the running totals you need. For random access, store
the values you want to revisit before advancing past them.

## Why the reader scans a sheet twice

In SpreadsheetML, a merge is a range declared after the worksheet data.
For example, A1:B2 can have a value in A1 and no explicit cell at B2.
The XML below omits namespaces for clarity.

```xml
<worksheet>
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>Title</t></is></c></row>
  </sheetData>
  <mergeCells><mergeCell ref="A1:B2"/></mergeCells>
</worksheet>
```

JumboExcel represents this range with an `AbsoluteCellMerger` at B2
pointing back to A1. The writer records the range as it visits B2 and
writes the merge list after the rows. It needs no advance row count.

The reader needs to know about B2 before it can finish delivering row 2.

1. [SheetLayout](../JumboExcel/Reading/SheetLayout.cs) scans the sheet,
   skips the cell data and sorts ranges by their bottom-right corner.
2. [SheetRows](../JumboExcel/Reading/SheetRows.cs) opens the sheet again
   and emits rows in order. It fills gaps up to each endpoint and wraps
   the cell there, even when the original XML omitted it.

This costs a second pass through the compressed worksheet and delays the
first row. The input must be seekable. Row and cell consumption remains
forward-only during the second pass.

## What stays in memory

* The workbook holds styles and shared strings. A hundred recurring labels
  make a small shared table. A million unique identifiers can make a large
  one. Use inline strings for mostly unique text.
* Each worksheet needs layout information, merge ranges and state for the
  active outline levels. Unmerged cells require no merge entries.
* The Open XML SDK, ZIP packaging and the destination stream can buffer
  data. A `MemoryStream` also retains the output file. A file stream avoids
  that extra in-memory copy.

Independent operations can use separate streams concurrently. Keep each
individual enumeration on one execution path. A copy has both a reader and
a writer active, each with its own state.

See [writing](writing.md), [reading and lifetime](reading.md#enumeration-and-lifetime)
and [measured memory use](performance.md).
