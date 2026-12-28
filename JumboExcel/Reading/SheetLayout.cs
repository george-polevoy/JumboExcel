using System;
using System.Collections.Generic;
using System.IO;
using System.Xml;
using DocumentFormat.OpenXml.Packaging;
using JumboExcel.Structure;
using static JumboExcel.Reading.SpreadsheetXml;

namespace JumboExcel.Reading
{
    /// <summary>Collects worksheet metadata on the first pass, including merges after sheetData.</summary>
    internal sealed class SheetLayout
    {
        /// <summary>Parameters preceding the rows, or null when no parameters were written.</summary>
        internal WorksheetParametersElement Parameters { get; private set; }

        /// <summary>Merge endpoints in the same order as cells on the second pass.</summary>
        internal readonly List<CellMergeInfo> Merges = new List<CellMergeInfo>();

        /// <summary>Scans the sheet once without visiting individual rows or allocating cell objects.</summary>
        internal static SheetLayout Read(WorksheetPart part)
        {
            var layout = new SheetLayout();
            bool below = true, right = true, hasOutline = false, hasData = false;
            PaneFreezer pane = null;
            var columns = new List<ColumnConfiguration>();
            using (var xml = Open(part))
            {
                while (!xml.EOF)
                {
                    if (xml.NodeType == XmlNodeType.Element && xml.NamespaceURI == Namespace)
                    {
                        switch (xml.LocalName)
                        {
                            case "sheetData":
                                hasData = true;
                                xml.Skip();
                                continue;
                            case "outlinePr":
                                hasOutline = true;
                                below = Flag(xml.GetAttribute("summaryBelow"), true);
                                right = Flag(xml.GetAttribute("summaryRight"), true);
                                break;
                            case "pane":
                                if (xml.GetAttribute("state") == "frozen")
                                    pane = new PaneFreezer(Index(xml.GetAttribute("ySplit") ?? "0"),
                                        Index(xml.GetAttribute("xSplit") ?? "0"));
                                break;
                            case "col":
                                if (xml.GetAttribute("width") is string width)
                                    columns.Add(new ColumnConfiguration(Index(xml.GetAttribute("min")) - 1,
                                        Index(xml.GetAttribute("max")) - 1, XmlConvert.ToDecimal(width),
                                        Index(xml.GetAttribute("outlineLevel") ?? "0")));
                                break;
                            case "mergeCell":
                                layout.Merges.Add(ParseMerge(xml.GetAttribute("ref")));
                                break;
                        }
                    }
                    xml.Read();
                }
            }
            if (!hasData) throw new InvalidDataException("Missing sheetData.");
            if (hasOutline || columns.Count > 0 || pane != null)
                layout.Parameters = new WorksheetParametersElement(below, right, columns, pane);
            layout.Merges.Sort(CompareEndpoints);
            for (int i = 1; i < layout.Merges.Count; i++)
                if (CompareEndpoints(layout.Merges[i - 1], layout.Merges[i]) == 0)
                    throw new InvalidDataException("Duplicate merge endpoint.");
            return layout;
        }

        /// <summary>Orders endpoints by row and then by column, independently of declaration order.</summary>
        private static int CompareEndpoints(CellMergeInfo a, CellMergeInfo b)
        {
            int order = a.LowerRight.Row.CompareTo(b.LowerRight.Row);
            return order != 0 ? order : a.LowerRight.Column.CompareTo(b.LowerRight.Column);
        }

        /// <summary>Converts an inclusive merged range into zero-based anchor and endpoint coordinates.</summary>
        private static CellMergeInfo ParseMerge(string range)
        {
            int separator = range?.IndexOf(':') ?? -1;
            if (separator < 1) throw new InvalidDataException("Invalid merge range: " + range);
            int left = ColumnIndex(range.Substring(0, separator), out int top);
            int right = ColumnIndex(range.Substring(separator + 1), out int bottom);
            if (left > right || top > bottom) throw new InvalidDataException("Reversed merge range: " + range);
            return new CellMergeInfo(new CellRef(top, left), new CellRef(bottom, right));
        }
    }
}
