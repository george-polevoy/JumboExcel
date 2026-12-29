using System.Diagnostics;
using System.Globalization;
using JumboExcel;
using JumboExcel.Structure;
using NPOI.XSSF.UserModel;

CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;
string operation = args[0], kind = args[1];
int rows = int.Parse(args[2]), columns = int.Parse(args[3]);
string path = kind + ".xlsx";
if (operation == "prepare")
{
    Write(path, kind, rows, columns);
    return;
}

Write("warmup.xlsx", kind, 100, columns);
Run(operation, "warmup.xlsx", kind, 100, columns);
GC.Collect();
GC.WaitForPendingFinalizers();
GC.Collect();
long before = GC.GetTotalAllocatedBytes(true);
var timer = Stopwatch.StartNew();
Run(operation, path, kind, rows, columns);
timer.Stop();
long allocated = GC.GetTotalAllocatedBytes(true) - before;
long peak = Process.GetCurrentProcess().PeakWorkingSet64;
Console.WriteLine($"{args[4]},{operation},{kind},{rows},{columns},{timer.Elapsed.TotalMilliseconds:F3},{peak},{allocated}");

/// <summary>Measures a complete operation, including opening and closing its files.</summary>
/// <remarks>See docs/performance.md. Every read must visit all cells and return the expected checksum.</remarks>
static void Run(string operation, string path, string kind, int rows, int columns)
{
    if (operation == "write")
    {
        Write("output.xlsx", kind, rows, columns);
        return;
    }
    using var input = File.OpenRead(path);
    if (operation == "copy")
    {
        using var output = File.Create("output.xlsx");
        OpenXmlBuilder.Write(output, OpenXmlParser.Read(input));
        return;
    }
    var (count, sum) = operation switch
    {
        "read" => ReadJumbo(input),
        "npoi" => ReadNpoi(input, kind == "numbers"),
        _ => throw new ArgumentException(nameof(operation))
    };
    long total = (long)rows * columns;
    long expected = kind == "numbers" ? total * (total - 1) / 2 : total * 12;
    if (count != total || sum != expected)
        throw new InvalidDataException($"Unexpected count or sum for {path}: {count}, {sum}");
}

/// <summary>Writes a sheet without precomputing a matrix of rows or cell values.</summary>
static void Write(string path, string kind, int rows, int columns)
{
    using var output = File.Create(path);
    var data = Enumerable.Range(0, rows).Select(i => new Row(Cells(kind, i * columns, columns)));
    OpenXmlBuilder.Write(output, new[] { new Worksheet("Data", null, data) });
}

/// <summary>Generates consecutive integers, unique inline strings or repeated shared strings.</summary>
/// <remarks>The two text workloads use 12 ASCII characters per cell. Shared strings repeat after 100 keys.</remarks>
static IEnumerable<CellElement> Cells(string kind, int start, int columns)
{
    for (int i = start; i < start + columns; i++)
        yield return kind switch
        {
            "numbers" => new IntegerCell(i),
            "inline" => new InlineString($"item{i:D8}"),
            "shared" => new SharedString($"item{i % 100:D8}"),
            _ => throw new ArgumentException(nameof(kind))
        };
}

/// <summary>Counts flat rows' cells and sums numeric values or text lengths through the streaming API.</summary>
static (int, long) ReadJumbo(Stream input)
{
    int count = 0;
    long sum = 0;
    foreach (var sheet in OpenXmlParser.Read(input))
    foreach (Row row in sheet.RowsLevelElements)
    foreach (var cell in row.Cells)
    {
        count++;
        sum += cell switch
        {
            IntegerCell number => number.Value.GetValueOrDefault(),
            InlineString inline => inline.Value.Length,
            SharedString shared => shared.Value.Length,
            _ => throw new InvalidDataException("Unexpected cell in benchmark input.")
        };
    }
    return (count, sum);
}

/// <summary>Performs the same traversal with NPOI's XSSFWorkbook, including workbook construction.</summary>
static (int, long) ReadNpoi(Stream input, bool numbers)
{
    int count = 0;
    long sum = 0;
    using var book = new XSSFWorkbook(input);
    for (int i = 0; i < book.NumberOfSheets; i++)
    foreach (NPOI.SS.UserModel.IRow row in book.GetSheetAt(i))
    foreach (var cell in row.Cells)
    {
        count++;
        sum += numbers ? (long)cell.NumericCellValue : cell.StringCellValue.Length;
    }
    return (count, sum);
}
