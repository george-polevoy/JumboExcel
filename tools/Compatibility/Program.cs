using System.Text.Json;
using JumboExcel;
using JumboExcel.Structure;
using JumboExcel.Styling;

if (args.Length != 2)
    throw new ArgumentException("Specify the XLSX fixture directory and an empty output directory.");

var files = Directory.GetFiles(args[0], "*.xlsx").Order().ToList();
if (files.Count == 0) throw new InvalidDataException("No XLSX fixtures found.");
var output = Directory.CreateDirectory(args[1]).FullName;
if (Directory.EnumerateFileSystemEntries(output).Any())
    throw new InvalidOperationException("Use an empty output directory.");

WriteControl(Path.Combine(output, "control.xlsx"));
bool failed = false;
foreach (var path in files)
{
    string file = Path.GetFileName(path);
    string target = Path.Combine(output, file);
    string stage = "open";
    int sheets = 0, rows = 0, cells = 0;
    try
    {
        using var input = File.OpenRead(path);
        foreach (var sheet in OpenXmlParser.Read(input))
        {
            stage = "read";
            sheets++;
            foreach (var row in Flatten(sheet.RowsLevelElements))
            {
                if (++rows > 250000) throw new InvalidDataException("Row limit for small fixtures exceeded.");
                foreach (var cell in row.Cells)
                    if (++cells > 500000) throw new InvalidDataException("Cell limit for small fixtures exceeded.");
            }
        }
        if (sheets == 0) throw new InvalidDataException("Workbook has no worksheets.");
        stage = "copy";
        input.Position = 0;
        using (var stream = File.Open(target + ".partial", FileMode.CreateNew, FileAccess.ReadWrite))
            OpenXmlBuilder.Write(stream, OpenXmlParser.Read(input));
        stage = "reopen";
        using var copy = File.OpenRead(target + ".partial");
        int copiedSheets = 0, copiedRows = 0, copiedCells = 0;
        foreach (var sheet in OpenXmlParser.Read(copy))
        {
            copiedSheets++;
            foreach (var row in Flatten(sheet.RowsLevelElements))
            {
                copiedRows++;
                copiedCells += row.Cells.Count();
            }
        }
        if ((copiedSheets, copiedRows, copiedCells) != (sheets, rows, cells))
            throw new InvalidDataException("The copied workbook has a different shape.");
        copy.Close();
        File.Move(target + ".partial", target);
        Console.WriteLine(JsonSerializer.Serialize(new { file, stage = "ok", sheets, rows, cells }));
    }
    catch (Exception e)
    {
        failed = true;
        Console.WriteLine(JsonSerializer.Serialize(new { file, stage, sheets, rows, cells,
            error = e.GetType().Name, message = e.Message }));
    }
}
return failed ? 1 : 0;

/// <summary>Consumes grouped rows before their parent cursor advances.</summary>
static IEnumerable<Row> Flatten(IEnumerable<RowLevelElement> elements)
{
    foreach (var element in elements)
        if (element is Row row) yield return row;
        else foreach (var child in Flatten(((RowGroup)element).RowElements)) yield return child;
}

/// <summary>Provides a writer-only control with repeated strings, formatting and a merge.</summary>
static void WriteControl(string path)
{
    var layout = new WorksheetParametersElement(false, false,
        new[] { new ColumnConfiguration(0, 2, 18) }, new PaneFreezer(1, 1));
    using var stream = File.Open(path, FileMode.CreateNew, FileAccess.ReadWrite);
    OpenXmlBuilder.Write(stream, new[]
    {
        new Worksheet("Values", layout,
            new Row(new SharedString("JumboExcel"), new InlineString("Inline"), new BooleanCell(true)),
            new Row(new SharedString("JumboExcel"), new DecimalCell(123.5m, new NumberStyle(null, border: Border.ALL)),
                new IntegerCell(42))),
        new Worksheet("Merged", null,
            new Row(new InlineString("Merged text"), new AbsoluteCellMerger(EmptyCell.Instance, 0, 0)))
    });
}
