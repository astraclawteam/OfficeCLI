// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeCli.Core;

namespace OfficeCli.Handlers;

public partial class ExcelHandler
{
    private string CopyCellRange(string source, string target)
    {
        var src = source.TrimStart('/').Split('/', 2);
        var dst = target.TrimStart('/').Split('/', 2);
        if (dst.Length != 2 || !Regex.IsMatch(dst[1], @"^[A-Za-z]+[1-9]\d*$"))
            throw new ArgumentException("Cell copy target must be /Sheet/A1.");
        var ends = src[1].ToUpperInvariant().Split(':');
        (int Col, int Row) Point(string s)
        {
            var (col, row) = ParseCellReference(s);
            return (ColumnNameToIndex(col), row);
        }
        var a = Point(ends[0]);
        var b = Point(ends[^1]);
        var at = Point(dst[1].ToUpperInvariant());
        int width = b.Col - a.Col + 1, height = b.Row - a.Row + 1;
        if (a.Col < 1 || a.Row < 1 || width < 1 || height < 1 || (long)width * height > 256 ||
            b.Col > 16384 || b.Row > 1048576 || at.Col < 1 || at.Row < 1 ||
            at.Col + width - 1 > 16384 || at.Row + height - 1 > 1048576)
            throw new ArgumentException("Cell copy range is outside worksheet bounds or exceeds 256 cells.");
        var srcPart = FindWorksheet(src[0]) ?? throw new ArgumentException("Source sheet not found.");
        var dstPart = FindWorksheet(dst[0]) ?? throw new ArgumentException("Target sheet not found.");
        var srcSheet = GetSheet(srcPart);
        var dstSheet = GetSheet(dstPart);
        // Merged/array regions need a separate structural operation; never flatten them silently.
        void CheckRegion(Worksheet sheet, (int Col, int Row) start)
        {
            bool Intersects(string range)
            {
                var parts = range.Replace("$", "").Split(':');
                var x = Point(parts[0]); var y = Point(parts[^1]);
                return x.Col < start.Col + width && y.Col >= start.Col && x.Row < start.Row + height && y.Row >= start.Row;
            }
            if (sheet.Descendants<MergeCell>().Any(m => m.Reference?.Value is string r && Intersects(r)) ||
                sheet.Descendants<CellFormula>().Any(f => f.FormulaType?.Value == CellFormulaValues.Array && f.Reference?.Value is string r && Intersects(r)))
                throw new ArgumentException("Copying merged or array-formula regions is not supported.");
        }
        CheckRegion(srcSheet, a); CheckRegion(dstSheet, at);
        var srcData = srcSheet.GetFirstChild<SheetData>()!;
        var dstData = dstSheet.GetFirstChild<SheetData>()!;
        var copies = new List<Cell>();
        for (int r = 0; r < height; r++)
            for (int c = 0; c < width; c++)
            {
                var original = FindCell(srcData, $"{IndexToColumnName(a.Col + c)}{a.Row + r}");
                var copy = original == null ? new Cell() : (Cell)original.CloneNode(true);
                copy.StyleIndex = original?.StyleIndex?.Value
                    ?? srcData.Elements<Row>().FirstOrDefault(row => row.RowIndex?.Value == (uint)(a.Row + r))?.StyleIndex?.Value
                    ?? srcSheet.GetFirstChild<Columns>()?.Elements<Column>().LastOrDefault(col => col.Min?.Value <= (uint)(a.Col + c) && col.Max?.Value >= (uint)(a.Col + c))?.Style?.Value
                    ?? 0u;
                if (original != null && SharedFormulaResolver.ResolveText(original) is string formula)
                {
                    if (formula.Contains('[') || Regex.IsMatch(formula, @"\$?[A-Za-z]+:\$?[A-Za-z]+|\$?\d+:\$?\d+"))
                        throw new ArgumentException("This formula reference cannot yet be copied safely. Use paste values instead.");
                    copy.CellFormula = new CellFormula(FormulaRefShifter.TranslateForPaste(formula, at.Col - a.Col, at.Row - a.Row));
                    copy.CellValue = null;
                }
                copy.CellReference = $"{IndexToColumnName(at.Col + c)}{at.Row + r}";
                copies.Add(copy);
            }
        // Snapshot the entire rectangle before replacing destinations, including overlapping copies.
        Modified = true;
        foreach (var copy in copies)
        {
            var address = copy.CellReference!.Value!;
            var point = Point(address);
            var row = FindOrCreateRow(dstData, (uint)point.Row);
            FindCell(dstData, address)?.Remove();
            var before = row.Elements<Cell>().FirstOrDefault(c => Point(c.CellReference!.Value!).Col > point.Col);
            if (before == null) row.Append(copy); else before.InsertBeforeSelf(copy);
        }
        SaveWorksheet(dstPart);
        return target;
    }
}
