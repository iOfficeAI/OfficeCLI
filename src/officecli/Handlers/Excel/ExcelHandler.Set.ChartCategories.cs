// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

using System.Globalization;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeCli.Core;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeCli.Handlers;

public partial class ExcelHandler
{
    // A bare single cell such as Q1 is also a common label. Only a sheet
    // qualifier or two A1-style endpoints distinguish a reference from a label.
    // Do not treat punctuation in prose or an ordinary CSV as a reference.
    private const string ChartCategoryCellShape = @"\$?[A-Za-z]+\$?[0-9]+";
    private static readonly Regex ChartCategoryRangeIntent = new(
        $@"\A(?:(?<sheet>'(?:[^']|'')+'|[^\s'!,]+)!)?(?<first>{ChartCategoryCellShape})(?::(?:(?<last>{ChartCategoryCellShape})|(?<malformed>[A-Za-z0-9$:]*)))?\z");

    private static readonly Regex ChartCategoryCellPattern = new(@"\A\$?[A-Za-z]{1,3}\$?[0-9]{1,7}\z");

    private (string Key, string Formula, List<string> Labels)? PrepareChartCategoryRange(
        WorksheetPart chartSheet, Dictionary<string, string> chartProps)
    {
        var (key, value) = chartProps.FirstOrDefault(kv => kv.Key.Equals("categories", StringComparison.OrdinalIgnoreCase));
        if (key == null) return null;

        var match = ChartCategoryRangeIntent.Match(value.Trim());
        if (!match.Success) return null;

        var first = match.Groups["first"].Value;
        var hasLast = match.Groups["last"].Success;
        var last = hasLast ? match.Groups["last"].Value : first;
        var validCellShape = !match.Groups["malformed"].Success
            && ChartCategoryCellPattern.IsMatch(first) && ChartCategoryCellPattern.IsMatch(last);
        if (!match.Groups["sheet"].Success && (!hasLast || !validCellShape)) return null;

        static CliException InvalidRange(string key) => new(
            $"{key}: expected a single row or column cell range (e.g. Sheet1!A2:A5).") { Code = "invalid_value" };
        if (!validCellShape) throw InvalidRange(key);

        var (firstCol, firstRow) = ParseCellReference(first.Replace("$", ""));
        var (lastCol, lastRow) = ParseCellReference(last.Replace("$", ""));
        if ((firstCol != lastCol && firstRow != lastRow) || firstRow > lastRow || ColumnNameToIndex(firstCol) > ColumnNameToIndex(lastCol))
            throw InvalidRange(key);

        var sheet = match.Groups["sheet"].Value;
        if (sheet.StartsWith('\'')) sheet = sheet[1..^1].Replace("''", "'");
        var worksheets = GetWorksheets();
        var worksheet = sheet.Length == 0
            ? worksheets.FirstOrDefault(w => w.Part == chartSheet)
            : worksheets.FirstOrDefault(w => w.Name.Equals(sheet, StringComparison.OrdinalIgnoreCase));
        if (worksheet.Part == null)
            throw new CliException($"{key}: worksheet '{sheet}' not found.") { Code = "not_found" };

        var formula = $"{ModernFunctionQualifier.QuoteSheetNameForRef(worksheet.Name)}!${firstCol}${firstRow}:${lastCol}${lastRow}";
        var sheetContext = new Dictionary<string, (SheetData, FormulaEvaluator, Dictionary<string, Cell>)>(StringComparer.OrdinalIgnoreCase);
        var labels = ResolveChartRangeCells(formula, worksheets, sheetContext)
            ?? throw new CliException($"{key}: unable to read categories range '{value}'.") { Code = "invalid_value" };
        return (key, formula, labels);
    }

    private static bool ApplyChartCategoryRange(ChartPart chartPart, string formula, List<string> labels)
    {
        var plotArea = chartPart.ChartSpace?.GetFirstChild<C.Chart>()?.GetFirstChild<C.PlotArea>();
        if (plotArea == null) return false;

        var applied = false;
        var numericLabels = labels.All(label => label.Length == 0 ||
            (double.TryParse(label, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && double.IsFinite(number)));
        // Resolve the targets after shared setters such as data and comboTypes
        // finish. Those setters may rebuild or move series in the plot area.
        foreach (var group in plotArea.Elements<OpenXmlCompositeElement>())
        {
            var axisIds = group.Elements<C.AxisId>().Select(axis => axis.Val?.Value).ToHashSet();
            var dateAxis = plotArea.Elements<C.DateAxis>().FirstOrDefault(axis =>
                axis.GetFirstChild<C.AxisId>()?.Val?.Value is uint id && axisIds.Contains(id));
            foreach (var series in group.Elements<OpenXmlCompositeElement>().Where(e => e.LocalName == "ser"))
            {
                // Scatter and bubble use xVal, which is a different property.
                if (series is C.ScatterChartSeries or C.BubbleChartSeries) continue;
                var current = series.GetFirstChild<C.CategoryAxisData>();
                var values = series.GetFirstChild<C.Values>();
                if (current == null && values == null) continue;

                var numberRef = current?.GetFirstChild<C.NumberReference>();
                var numberLiteral = current?.GetFirstChild<C.NumberLiteral>();
                var numericFormat = numberRef?.NumberingCache?.FormatCode?.Text ?? numberLiteral?.FormatCode?.Text
                    ?? dateAxis?.GetFirstChild<C.NumberingFormat>()?.FormatCode?.Value ?? "General";
                var source = numericLabels && (numberRef != null || numberLiteral != null || dateAxis != null)
                    ? (OpenXmlElement)BuildChartNumericCategoryReference(formula, labels, numericFormat)
                    : new C.StringReference(new C.Formula(formula), ChartHelper.BuildStringCacheFromLabels(labels));

                if (current != null)
                {
                    current.RemoveAllChildren();
                    current.AppendChild(source);
                }
                else
                {
                    values!.InsertBeforeSelf(new C.CategoryAxisData(source));
                }
                applied = true;
            }
        }
        return applied;
    }

    private static C.NumberReference BuildChartNumericCategoryReference(string formula, List<string> labels, string format)
    {
        var cache = new C.NumberingCache(new C.FormatCode(format), new C.PointCount { Val = (uint)labels.Count });
        for (int i = 0; i < labels.Count; i++)
            if (labels[i].Length != 0)
                cache.AppendChild(new C.NumericPoint(new C.NumericValue(labels[i])) { Index = (uint)i });
        return new C.NumberReference(new C.Formula(formula), cache);
    }
}
