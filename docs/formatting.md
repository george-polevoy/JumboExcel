# Formatting and layout

## Reuse styles

Construct a style once and pass it to each matching cell. This example
formats prices, sets the width of the first two columns and freezes the header.

```csharp
using System.Drawing;
using System.IO;
using JumboExcel;
using JumboExcel.Formatting;
using JumboExcel.Structure;
using JumboExcel.Styling;

var price = new NumberStyle(NumberFormat.FromFormatString("#,##0.00"),
    border: Border.BOTTOM, fillColor: Color.FromArgb(224, 244, 237));
var layout = new WorksheetParametersElement(false, false,
    new[] { new ColumnConfiguration(0, 1, 18) }, new PaneFreezer(1, 0));

var sheet = new Worksheet("Prices", layout,
    new Row(new InlineString("Product"), new InlineString("Price")),
    new Row(new InlineString("Notebook"), new DecimalCell(4.50m, price)),
    new Row(new InlineString("Pen"), new DecimalCell(1.25m, price)));

using var file = File.Create("prices.xlsx");
OpenXmlBuilder.Write(file, new[] { sheet });
```

Column ranges are zero-based and inclusive. The pane arguments identify
the first scrollable row and column. In the 1.2 preview, freezing only columns
also works. Use a date style on date cells and a number style on numeric cells.
A format changes the display, leaving the stored number available for calculations.

## Merged cells and outlines

Place the displayed value at the upper-left anchor. At the bottom-right
corner, wrap the cell in an `AbsoluteCellMerger` with the anchor's zero-based
row and column. The wrapped cell supplies formatting at that corner.
Here the title spans A1:B1 and two detail rows start collapsed.

```csharp
using System.IO;
using JumboExcel;
using JumboExcel.Structure;

var title = new Row(new InlineString("Orders"),
    new AbsoluteCellMerger(EmptyCell.Instance, 0, 0));
var details = new RowGroup(new[]
{
    new Row(new InlineString("North"), new IntegerCell(18)),
    new Row(new InlineString("South"), new IntegerCell(12))
}, collapse: true);

using var file = File.Create("orders.xlsx");
var sheet = new Worksheet("Orders", new WorksheetParametersElement(false, false), title, details);
OpenXmlBuilder.Write(file, new[] { sheet });
```

Put the outline's summary row immediately before its group. For larger
examples see the [style demos](../JumboExcel.DemoTests/StyleTests.cs) and
[workbook copy test](../JumboExcel.DemoTests/WorkbookCopyTests.cs).

## Cell colors

The 1.2 writer stores font and solid fill colors as eight-digit ARGB. The
reader also accepts legacy six-digit RGB and treats it as opaque. It resolves
each style to a concrete color, so changing the theme later will not recolor
the copy.

* A workbook palette can override the standard indexed palette. Indices 64
  and 65 map to black and white. Automatic foreground uses black.
* Theme slots use sRGB values or the saved RGB fallback for system colors.
  Tints adjust HLS luminance while retaining alpha.
* A solid fill without a foreground remains unset. Invalid RGB, indices or
  tints raise `InvalidDataException`. A theme slot with no usable RGB value
  raises `NotSupportedException`.

See ECMA-376, fifth edition, Part 1, sections 18.8.3, 18.8.19, 18.8.27 and
20.1.6.2, the [color resolver](../JumboExcel/Reading/WorkbookColors.cs)
and [color tests](../JumboExcel.UnitTests/WorkbookColorTests.cs).
