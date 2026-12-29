// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeCli.Core;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using Xne = DocumentFormat.OpenXml.Office.Excel;

namespace OfficeCli.Handlers;

// Sparkline storage: which worksheet extension holds the groups, and how a
// location/dataRange pair maps onto the one-cell-each sparklines Excel accepts.
public partial class ExcelHandler
{
    // [MS-XLSX] extension id of x14:sparklineGroups. Excel ignores the whole
    // block under any other id. Files written before 1.0.168 carry the second
    // one; it is still read, and replaced as soon as the sparklines are edited.
    private const string SparklineExtUri = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}";
    private const string LegacySparklineExtUri = "{05C60535-1F16-4fd2-B633-E4A46CF9E463}";

    private static bool IsLegacySparklineExt(WorksheetExtension e) =>
        LegacySparklineExtUri.Equals(e.Uri?.Value, StringComparison.OrdinalIgnoreCase);

    private static List<WorksheetExtension> SparklineExtensions(Worksheet ws) =>
        ws.GetFirstChild<WorksheetExtensionList>()?.Elements<WorksheetExtension>()
            .Where(e => IsLegacySparklineExt(e)
                || SparklineExtUri.Equals(e.Uri?.Value, StringComparison.OrdinalIgnoreCase))
            .OrderBy(IsLegacySparklineExt).ToList() ?? [];

    private static List<X14.SparklineGroup> GetSparklineGroups(Worksheet ws) =>
        SparklineExtensions(ws).SelectMany(e => e.Descendants<X14.SparklineGroup>()).ToList();

    /// <summary>
    /// The sparkline container Excel reads, created on demand. Groups stored
    /// under the legacy id are moved in; one whose cells Excel would reject is
    /// left behind, because Excel then refuses to open the whole workbook.
    /// </summary>
    private static X14.SparklineGroups EnsureSparklineContainer(Worksheet ws)
    {
        var exts = SparklineExtensions(ws);
        var ext = exts.FirstOrDefault(e => !IsLegacySparklineExt(e));
        if (ext == null)
        {
            ext = new WorksheetExtension { Uri = SparklineExtUri };
            ext.AddNamespaceDeclaration("x14", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main");
            var extList = ws.GetFirstChild<WorksheetExtensionList>()
                ?? ws.AppendChild(new WorksheetExtensionList());
            extList.Append(ext);
        }
        var container = ext.GetFirstChild<X14.SparklineGroups>() ?? ext.AppendChild(new X14.SparklineGroups());

        foreach (var legacy in exts.Where(IsLegacySparklineExt))
        {
            foreach (var group in legacy.Descendants<X14.SparklineGroup>().ToList())
            {
                try
                {
                    SetSparklineCells(group, ReadSparklineCells(group)
                        .SelectMany(c => SplitSparkline(c.DataRange, c.Location)).ToList());
                }
                catch (ArgumentException) { continue; }
                group.Remove();
                container.AppendChild(group);
            }
            if (!legacy.Descendants<X14.SparklineGroup>().Any()) legacy.Remove();
        }
        return container;
    }

    private static List<(string DataRange, string Location)> ReadSparklineCells(X14.SparklineGroup group) =>
        group.Descendants<X14.Sparkline>()
            .Select(s => (s.Formula?.Text ?? "", s.ReferenceSequence?.Text ?? "")).ToList();

    private static void SetSparklineCells(X14.SparklineGroup group, List<(string DataRange, string Location)> cells)
    {
        var holder = group.GetFirstChild<X14.Sparklines>() ?? group.AppendChild(new X14.Sparklines());
        holder.RemoveAllChildren<X14.Sparkline>();
        foreach (var (dataRange, location) in cells)
            holder.AppendChild(new X14.Sparkline
            {
                Formula = new Xne.Formula(dataRange),
                ReferenceSequence = new Xne.ReferenceSequence(location),
            });
    }

    // A block of cells; 0 rows/cols bounds mean "whole column" / "whole row".
    private sealed record SparkArea(int C1, int R1, int C2, int R2)
    {
        public int Cols => C2 - C1 + 1;
        public int Rows => R2 - R1 + 1;
        public string Text => R1 == 0 ? $"{ColumnIndexToName(C1)}:{ColumnIndexToName(C2)}"
            : C1 == 0 ? $"{R1}:{R2}"
            : this is { Cols: 1, Rows: 1 } ? $"{ColumnIndexToName(C1)}{R1}"
            : $"{ColumnIndexToName(C1)}{R1}:{ColumnIndexToName(C2)}{R2}";
    }

    private static SparkArea? ParseSparkArea(string text)
    {
        var m = Regex.Match(text.Replace("$", "").Trim(), @"^([A-Za-z]{0,3})(\d*)(?::([A-Za-z]{0,3})(\d*))?$");
        if (!m.Success) return null;
        int Col(System.Text.RegularExpressions.Group g) => g.Length == 0 ? 0 : ColumnNameToIndex(g.Value.ToUpperInvariant());
        int Row(System.Text.RegularExpressions.Group g) => g.Length == 0 ? 0 : int.Parse(g.Value);
        var (c1, r1) = (Col(m.Groups[1]), Row(m.Groups[2]));
        var (c2, r2) = m.Groups[3].Success ? (Col(m.Groups[3]), Row(m.Groups[4])) : (c1, r1);
        if ((c1 == 0 && r1 == 0) || (c1 == 0) != (c2 == 0) || (r1 == 0) != (r2 == 0)) return null;
        return new SparkArea(Math.Min(c1, c2), Math.Min(r1, r2), Math.Max(c1, c2), Math.Max(r1, r2));
    }

    private static (string Prefix, string Range) SplitSheetPrefix(string reference)
    {
        var bang = reference.LastIndexOf('!');
        if (bang < 0) return ("", reference);
        var name = reference[..bang];
        if (name.Length > 1 && name[0] == '\'' && name[^1] == '\'') name = name[1..^1].Replace("''", "'");
        return (ModernFunctionQualifier.QuoteSheetNameForRef(name) + "!", reference[(bang + 1)..]);
    }

    /// <summary>
    /// One (dataRange, location) per cell, as Excel's own dialog does it: a
    /// location of N cells takes one row — or one column — of the data each.
    /// Excel refuses to open a file where a sparkline has several host cells or
    /// a two-dimensional source.
    /// </summary>
    internal static List<(string DataRange, string Location)> SplitSparkline(string dataRange, string location)
    {
        var (prefix, range) = SplitSheetPrefix(dataRange);
        var data = ParseSparkArea(range)
            ?? throw new ArgumentException($"Invalid sparkline range '{dataRange}'. Expected an A1 range like A1:E1.");
        var loc = ParseSparkArea(location);
        if (loc == null || loc.C1 == 0 || loc.R1 == 0 || (loc.Cols > 1 && loc.Rows > 1))
            throw new ArgumentException(
                $"Invalid sparkline location '{location}'. Expected one cell (F1), or a single row or column of cells (F1:F5).");

        var n = Math.Max(loc.Cols, loc.Rows);
        if (n == 1)
        {
            if (data.Cols > 1 && data.Rows > 1)
                throw new ArgumentException(
                    $"Sparkline dataRange '{dataRange}' spans several rows and columns, but one cell shows a single row or column. "
                    + $"Give one location cell per row, e.g. dataRange={data.Text} location={new SparkArea(loc.C1, loc.R1, loc.C1, loc.R1 + data.Rows - 1).Text}.");
            return [(prefix + range, location.Contains(':') ? loc.Text : location)];
        }

        // Whole-column data has no row count to split by, and vice versa.
        bool canRows = data.R1 != 0 && data.Rows == n, canCols = data.C1 != 0 && data.Cols == n;
        if (!canRows && !canCols)
            throw new ArgumentException(
                $"Sparkline location '{location}' has {n} cells, so dataRange must have {n} rows or {n} columns; '{dataRange}' does not.");
        bool byRow = canRows && (loc.Rows > 1 || !canCols);
        return Enumerable.Range(0, n).Select(i =>
        {
            var part = byRow
                ? data with { R1 = data.R1 + i, R2 = data.R1 + i }
                : data with { C1 = data.C1 + i, C2 = data.C1 + i };
            var cell = loc.Rows > 1
                ? loc with { R1 = loc.R1 + i, R2 = loc.R1 + i }
                : loc with { C1 = loc.C1 + i, C2 = loc.C1 + i };
            return (prefix + part.Text, cell.Text);
        }).ToList();
    }

    /// <summary>Inverse of <see cref="SplitSparkline"/>; null when the cells do not form such a block.</summary>
    private static (string DataRange, string Location)? CombineSparkline(List<(string DataRange, string Location)> cells)
    {
        if (cells.Count == 0) return null;
        if (cells.Count == 1) return cells[0];
        var prefix = SplitSheetPrefix(cells[0].DataRange).Prefix;
        var plain = new List<(string, string)>();
        SparkArea? data = null, loc = null;
        static SparkArea Union(SparkArea? a, SparkArea b) => a == null ? b
            : new(Math.Min(a.C1, b.C1), Math.Min(a.R1, b.R1), Math.Max(a.C2, b.C2), Math.Max(a.R2, b.R2));
        foreach (var cell in cells)
        {
            var (p, r) = SplitSheetPrefix(cell.DataRange);
            if (p != prefix || ParseSparkArea(r) is not { } d || ParseSparkArea(cell.Location) is not { } l) return null;
            (data, loc) = (Union(data, d), Union(loc, l));
            plain.Add((prefix + d.Text, l.Text));
        }
        try
        {
            return SplitSparkline(prefix + data!.Text, loc!.Text).SequenceEqual(plain)
                ? (prefix + data.Text, loc.Text) : null;
        }
        catch (ArgumentException) { return null; }
    }
}
