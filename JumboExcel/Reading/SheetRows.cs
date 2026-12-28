using System;
using System.Collections.Generic;
using System.IO;
using System.Xml;
using JumboExcel.Structure;
using static JumboExcel.Reading.SpreadsheetXml;

namespace JumboExcel.Reading
{
    /// <summary>Second pass. All nested sequences share a single forward-only worksheet cursor.</summary>
    internal sealed class SheetRows
    {
        /// <summary>The parser owns this reader and closes it when the sheet goes out of scope.</summary>
        private readonly XmlReader xml;
        /// <summary>Workbook-level cell decoding tables.</summary>
        private readonly CellReader cells;
        /// <summary>Sorted merge endpoints, including those missing from the source rows.</summary>
        private readonly List<CellMergeInfo> merges;
        /// <summary>Sheet name for diagnostics.</summary>
        private readonly string name;
        /// <summary>Index of the first merge not yet emitted or skipped.</summary>
        private int merge;
        /// <summary>Zero-based logical row currently exposed to the caller.</summary>
        private int row;
        /// <summary>Next physical row, or MaxValue when sheetData has ended.</summary>
        private int physical = int.MaxValue;
        /// <summary>Depth of physical row tags, used when abandoning a partially read row.</summary>
        private int rowDepth;
        /// <summary>Outline level of the next physical row.</summary>
        private int outline;
        /// <summary>Starting row of each active level. Discarded groups cannot resume on a later group.</summary>
        private readonly List<int> levels = new List<int>();
        /// <summary>Last logical row whose cell sequence was opened.</summary>
        private int opened = -1;
        /// <summary>Prevents a second enumeration over a moving cursor.</summary>
        private bool started;

        /// <summary>Binds the sheet cursor to its first-pass layout and workbook tables.</summary>
        internal SheetRows(XmlReader xml, SheetLayout layout, CellReader cells, string name)
        {
            this.xml = xml;
            this.cells = cells;
            this.name = name;
            merges = layout.Merges;
        }

        /// <summary>Starts a single pass over the rows, including trailing merge endpoints.</summary>
        internal IEnumerable<RowLevelElement> Read()
        {
            EnsureCurrent(!started);
            started = true;
            if (!xml.ReadToFollowing("sheetData", Namespace)) throw new InvalidDataException("Missing sheetData.");
            rowDepth = xml.Depth + 1;
            if (!xml.IsEmptyElement)
            {
                xml.Read();
                FindRow();
            }
            foreach (var item in ReadLevel(0, 0)) yield return item;
        }

        /// <summary>Missing rows are outside outlines. Each physical row provides one level of lookahead.</summary>
        private int Level => row == physical ? outline : 0;

        /// <summary>Exposes nested runs of outline levels as groups without buffering their rows.</summary>
        private IEnumerable<RowLevelElement> ReadLevel(int level, int first)
        {
            EnsureCurrent(row == first && levels.Count == level);
            levels.Add(first);
            bool followsRow = false;
            while (physical != int.MaxValue || merge < merges.Count)
            {
                if (Level < level) yield break;
                if (Level > level)
                {
                    if (!followsRow || Level != level + 1 || Level > 255)
                        throw new NotSupportedException("Unsupported outline at " + name + " row " + (row + 1));
                    yield return new RowGroup(ReadLevel(level + 1, row), Flag(xml.GetAttribute("hidden")));
                    EnsureCurrent(levels.Count > level && levels[level] == first);
                    while (Level > level) Advance();
                    levels.RemoveRange(level + 1, levels.Count - level - 1);
                    followsRow = false;
                }
                else
                {
                    int current = row;
                    yield return new Row(ReadCells(current));
                    EnsureCurrent(row == current);
                    Advance();
                    followsRow = true;
                }
            }
        }

        /// <summary>Reads the next physical row header and checks that references move forward.</summary>
        private void FindRow()
        {
            if (xml.MoveToContent() == XmlNodeType.EndElement)
            {
                physical = int.MaxValue;
                return;
            }
            if (!xml.IsStartElement("row", Namespace)) throw new InvalidDataException("Expected a row in " + name);
            string reference = xml.GetAttribute("r");
            physical = reference == null ? row : RowIndex(reference);
            if (physical < row) throw new InvalidDataException("Rows out of order in " + name);
            string level = xml.GetAttribute("outlineLevel");
            outline = level == null ? 0 : Index(level);
        }

        /// <summary>Discards unread children and moves to the next logical row.</summary>
        private void Advance()
        {
            while (merge < merges.Count && merges[merge].LowerRight.Row == row) merge++;
            int previous = row++;
            if (previous != physical) return;
            while (xml.Depth > rowDepth) xml.Skip();
            xml.Skip();
            FindRow();
        }

        /// <summary>Emits cells in coordinate order, expanding gaps only as far as a value or merge requires.</summary>
        private IEnumerable<CellElement> ReadCells(int index)
        {
            EnsureCurrent(index == row && opened != row);
            opened = row;
            int column = 0;
            if (physical == row && !xml.IsEmptyElement)
            {
                xml.Read();
                while (xml.MoveToContent() == XmlNodeType.Element)
                {
                    if (!xml.IsStartElement("c", Namespace)) throw new InvalidDataException("Expected cell in " + name);
                    string reference = xml.GetAttribute("r");
                    if (reference != null)
                    {
                        int target = ColumnIndex(reference, out int sourceRow);
                        if (sourceRow != row || target < column)
                            throw new InvalidDataException("Cell out of order: " + name + "!" + reference);
                        while (column < target)
                        {
                            yield return WithMerge(column++, EmptyCell.Instance);
                            EnsureCurrent(index == row);
                        }
                    }
                    CellElement cell;
                    try { cell = cells.Read(xml); }
                    catch (Exception error) when (error is InvalidDataException || error is FormatException ||
                                                  error is OverflowException || error is ArgumentException ||
                                                  error is NotSupportedException)
                    {
                        string location = name + "!" + ExcelHelper.CellRef(row, column) + ": " + error.Message;
                        if (error is NotSupportedException) throw new NotSupportedException(location, error);
                        throw new InvalidDataException(location, error);
                    }
                    yield return WithMerge(column++, cell);
                    EnsureCurrent(index == row);
                }
            }
            while (merge < merges.Count && merges[merge].LowerRight.Row == row)
            {
                yield return WithMerge(column++, EmptyCell.Instance);
                EnsureCurrent(index == row);
            }
        }

        /// <summary>Wraps only the bottom right cell of a merged range, retaining its original style.</summary>
        private CellElement WithMerge(int column, CellElement cell)
        {
            if (merge == merges.Count) return cell;
            var next = merges[merge];
            if (next.LowerRight.Row != row || next.LowerRight.Column != column) return cell;
            merge++;
            return new AbsoluteCellMerger(cell, next.UpperLeft.Row, next.UpperLeft.Column);
        }

        /// <summary>Rejects child enumeration after the parent has advanced or closed its stream.</summary>
        private void EnsureCurrent(bool valid)
        {
            if (!valid || xml.ReadState == ReadState.Closed)
                throw new InvalidOperationException("Enumerate each child sequence once, before advancing its parent.");
        }
    }
}
