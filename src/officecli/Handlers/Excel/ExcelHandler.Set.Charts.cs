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

// Per-element-type Set helpers for chart and cell-run paths. Mechanically
// extracted from the original god-method Set(); each helper owns one
// path-pattern's full handling.
public partial class ExcelHandler
{
    private List<string> SetChartAxisByPath(Match m, WorksheetPart worksheet, Dictionary<string, string> properties)
    {
        var caChartIdx = int.Parse(m.Groups[1].Value);
        var caRole = m.Groups[2].Value;
        var caDrawingsPart = worksheet.DrawingsPart
            ?? throw new ArgumentException("No charts in this sheet");
        var caAllCharts = GetExcelCharts(caDrawingsPart);
        if (caChartIdx < 1 || caChartIdx > caAllCharts.Count)
            throw new ArgumentException($"Chart {caChartIdx} not found (total: {caAllCharts.Count})");
        var caChartInfo = caAllCharts[caChartIdx - 1];
        if (caChartInfo.IsExtended || caChartInfo.StandardPart == null)
            throw new ArgumentException("Axis Set not supported on extended charts.");
        var axUnsupported = ChartHelper.SetAxisProperties(
            caChartInfo.StandardPart, caRole, properties);
        caChartInfo.StandardPart.ChartSpace?.Save();
        return axUnsupported;
    }

    private List<string> SetChartByPath(Match m, WorksheetPart worksheet, Dictionary<string, string> properties)
    {
        var chartIdx = int.Parse(m.Groups[1].Value);
        var drawingsPart = worksheet.DrawingsPart
            ?? throw new ArgumentException("No charts in this sheet");
        var excelCharts = GetExcelCharts(drawingsPart);
        if (chartIdx < 1 || chartIdx > excelCharts.Count)
            throw new ArgumentException($"Chart {chartIdx} not found (total: {excelCharts.Count})");
        var chartInfo = excelCharts[chartIdx - 1];

        // If series sub-path, prefix all properties with series{N}. for ChartSetter
        var chartProps = properties;
        var isSeriesPath = m.Groups[2].Success;
        var seriesPrefix = "";
        if (isSeriesPath)
        {
            var seriesIdx = int.Parse(m.Groups[2].Value);
            seriesPrefix = $"series{seriesIdx}.";
            chartProps = new Dictionary<string, string>();
            foreach (var (key, value) in properties)
                chartProps[seriesPrefix + key] = value;
        }

        // Unsupported keys must be reported under the CALLER's spelling: the
        // internal series{N}. prefix made them miss the CLI's applied-props
        // subtraction, so a rejected key still showed up in the "Updated ..."
        // success line while an UNSUPPORTED warning named a key the user
        // never typed.
        List<string> UnprefixSeries(List<string> unsup) => seriesPrefix.Length == 0
            ? unsup
            : unsup.Select(u => u.StartsWith(seriesPrefix, StringComparison.OrdinalIgnoreCase)
                ? u[seriesPrefix.Length..]
                : u).ToList();

        var categoryUpdates = chartInfo.StandardPart is { } standardPart
            ? PrepareSeriesCategoryUpdates(standardPart, worksheet, chartProps)
            : [];

        // Chart-level position/size Set — TwoCellAnchor mutation. Skip for series
        // sub-paths (series don't have their own position). Accepts x/y/width/height
        // in the same units as OLE Set and chart Add.
        // CONSISTENCY(chart-position-set): mirrors PPTX path so users learn one
        // vocabulary for all three doc types. Excel mutates a TwoCellAnchor instead
        // of a GraphicFrame Transform because xlsx charts are cell-anchored.
        if (!isSeriesPath)
        {
            var positionUnsupported = ApplyChartPositionSet(
                drawingsPart, chartIdx, chartProps);
            // Forward everything EXCEPT successfully-applied position keys to the
            // property setter. Build a filtered COPY — never mutate the caller's
            // `properties` dict, or the CLI's applied-props accounting drops the
            // position change and reports "No properties applied" on a
            // position-only set. Failed position keys stay so the setter flags them.
            var posKeys = new[] { "x", "y", "width", "height", "anchor" };
            chartProps = chartProps
                .Where(kv => positionUnsupported.Contains(kv.Key)
                          || !posKeys.Any(p => p.Equals(kv.Key, StringComparison.OrdinalIgnoreCase)))
                .ToDictionary(kv => kv.Key, kv => kv.Value);
        }

        if (chartInfo.StandardPart != null)
        {
            if (categoryUpdates.Count > 0)
            {
                var categoryKeys = categoryUpdates.Select(update => update.Key).ToHashSet(StringComparer.OrdinalIgnoreCase);
                chartProps = chartProps.Where(kv => !categoryKeys.Contains(kv.Key)).ToDictionary(kv => kv.Key, kv => kv.Value);
            }
            var unsup = ChartHelper.SetChartProperties(chartInfo.StandardPart, chartProps);
            foreach (var (_, series, categories) in categoryUpdates)
            {
                if (series.GetFirstChild<C.CategoryAxisData>() is { } oldCategories)
                    series.ReplaceChild(categories, oldCategories);
                else
                    series.GetFirstChild<C.Values>()!.InsertBeforeSelf(categories);
            }
            chartInfo.StandardPart.ChartSpace?.Save();
            return UnprefixSeries(unsup);
        }
        else if (chartInfo.ExtendedPart != null)
        {
            // cx:chart — delegates to ChartExBuilder.SetChartProperties.
            return UnprefixSeries(ChartExBuilder.SetChartProperties(chartInfo.ExtendedPart, chartProps));
        }
        else
        {
            return chartProps.Keys.ToList();
        }
    }

    private static readonly Regex SeriesCategoryRangePattern = new(
        @"\A(?:(?<sheet>'(?:[^']|'')+'|[^'!]+)!)?(?<first>\$?[A-Za-z]{1,3}\$?[0-9]{1,7})(?::(?<last>\$?[A-Za-z]{1,3}\$?[0-9]{1,7}))?\z");

    private List<(string Key, OpenXmlCompositeElement Series, C.CategoryAxisData Categories)> PrepareSeriesCategoryUpdates(
        ChartPart chartPart, WorksheetPart chartSheet, Dictionary<string, string> chartProps)
    {
        var updates = new List<(string, OpenXmlCompositeElement, C.CategoryAxisData)>();
        var categoryProps = chartProps.Where(kv => kv.Key.EndsWith(".categories", StringComparison.OrdinalIgnoreCase)).ToList();
        if (categoryProps.Count == 0) return updates;

        var plotArea = chartPart.ChartSpace?.GetFirstChild<C.Chart>()?.GetFirstChild<C.PlotArea>();
        if (plotArea == null) return updates;
        var series = plotArea.Descendants<OpenXmlCompositeElement>().Where(e => e.LocalName == "ser").ToList();
        var worksheets = GetWorksheets();
        var sheetContext = new Dictionary<string, (SheetData, FormulaEvaluator, Dictionary<string, Cell>)>(StringComparer.OrdinalIgnoreCase);

        // Build every replacement before editing the chart, so an invalid range
        // cannot partially replace an earlier series in this command.
        foreach (var (key, value) in categoryProps)
        {
            if (!ChartHelper.TryParseSeriesDottedKey(key, out var index, out var prop) || prop != "categories" || index > series.Count)
                continue;
            var target = series[index - 1];
            var current = target.GetFirstChild<C.CategoryAxisData>();
            if (target is C.ScatterChartSeries or C.BubbleChartSeries || (current == null && target.GetFirstChild<C.Values>() == null))
                continue;

            var formula = ResolveSeriesCategoryFormula(key, value, chartSheet, worksheets);
            var labels = ResolveChartRangeCells(formula, worksheets, sheetContext)
                ?? throw new CliException($"{key}: unable to read categories range '{value}'.") { Code = "invalid_value" };
            updates.Add((key, target, BuildSeriesCategoryData(current, formula, labels)));
        }

        if (updates.Count > 0)
        {
            // These shared setter cases can detach a planned series or change
            // what its one-based position refers to. Refuse before any write.
            foreach (var (key, value) in chartProps)
            {
                var changesSeries = key.ToLowerInvariant() switch
                {
                    "combotypes" or "combo.types" or "referenceline" or "refline" or "targetline" => true,
                    "secondaryaxis" or "secondary" => !string.IsNullOrWhiteSpace(value)
                        && !value.Equals("false", StringComparison.OrdinalIgnoreCase)
                        && !value.Equals("none", StringComparison.OrdinalIgnoreCase),
                    "data" => ChartHelper.ParseSeriesData(new Dictionary<string, string> { ["data"] = value }).Count != series.Count,
                    _ => false,
                };
                if (changesSeries)
                    throw new CliException($"{key}: change the chart series structure first, then set the category range in a separate command.")
                    { Code = "invalid_value" };
            }
        }
        return updates;
    }

    private static string ResolveSeriesCategoryFormula(string key, string value, WorksheetPart chartSheet,
        List<(string Name, WorksheetPart Part)> worksheets)
    {
        var match = SeriesCategoryRangePattern.Match(value.Trim());
        if (!match.Success)
            throw new CliException($"{key}: expected a single row or column cell range (e.g. Sheet1!A2:A5).") { Code = "invalid_value" };

        var sheet = match.Groups["sheet"].Value;
        if (sheet.StartsWith('\'')) sheet = sheet[1..^1].Replace("''", "'");
        var worksheet = sheet.Length == 0
            ? worksheets.FirstOrDefault(w => w.Part == chartSheet)
            : worksheets.FirstOrDefault(w => string.Equals(w.Name, sheet, StringComparison.OrdinalIgnoreCase));
        if (worksheet.Part == null)
            throw new CliException($"{key}: worksheet '{sheet}' not found.") { Code = "not_found" };

        var (firstCol, firstRow) = ParseCellReference(match.Groups["first"].Value.Replace("$", ""));
        var (lastCol, lastRow) = match.Groups["last"].Success
            ? ParseCellReference(match.Groups["last"].Value.Replace("$", ""))
            : (firstCol, firstRow);
        if ((firstCol != lastCol && firstRow != lastRow) || firstRow > lastRow || ColumnNameToIndex(firstCol) > ColumnNameToIndex(lastCol))
            throw new CliException($"{key}: expected a single row or column cell range.") { Code = "invalid_value" };

        return $"{ModernFunctionQualifier.QuoteSheetNameForRef(worksheet.Name)}!${firstCol}${firstRow}:${lastCol}${lastRow}";
    }

    private static C.CategoryAxisData BuildSeriesCategoryData(C.CategoryAxisData? current, string formula, List<string> labels)
    {
        var numberRef = current?.GetFirstChild<C.NumberReference>();
        var numberLiteral = current?.GetFirstChild<C.NumberLiteral>();
        // Keep the original numeric/date axis representation and formatting
        // when the replacement range still contains numeric categories.
        if ((numberRef != null || numberLiteral != null) && labels.All(label =>
            label.Length == 0 || (double.TryParse(label, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && double.IsFinite(number))))
        {
            var format = numberRef?.NumberingCache?.FormatCode?.Text ?? numberLiteral?.FormatCode?.Text ?? "General";
            var cache = new C.NumberingCache(new C.FormatCode(format), new C.PointCount { Val = (uint)labels.Count });
            for (int i = 0; i < labels.Count; i++)
                if (labels[i].Length != 0)
                    cache.AppendChild(new C.NumericPoint(new C.NumericValue(labels[i])) { Index = (uint)i });
            return new C.CategoryAxisData(new C.NumberReference(new C.Formula(formula), cache));
        }

        var stringCache = ChartHelper.BuildStringCacheFromLabels(labels);
        return new C.CategoryAxisData(new C.StringReference(new C.Formula(formula), stringCache));
    }

    private List<string> SetCellRunByPath(Match m, WorksheetPart worksheet, Dictionary<string, string> properties)
    {
        var runCellRef = m.Groups[1].Value.ToUpperInvariant();
        var runIdx = int.Parse(m.Groups[2].Value);

        var runSheetData = GetSheet(worksheet).GetFirstChild<SheetData>()
            ?? throw new ArgumentException("Sheet data not found");
        var runCell = FindOrCreateCell(runSheetData, runCellRef);

        if (runCell.DataType?.Value != CellValues.SharedString ||
            !int.TryParse(runCell.CellValue?.Text, out var sstIdx))
            throw new ArgumentException($"Cell {runCellRef} is not a rich text cell");

        var sstPart = _doc.WorkbookPart?.GetPartsOfType<SharedStringTablePart>().FirstOrDefault();
        var ssi = SharedStringAt(sstPart?.SharedStringTable, sstIdx)
            ?? throw new ArgumentException($"SharedString entry {sstIdx} not found");

        var runs = ssi.Elements<Run>().ToList();
        if (runIdx < 1 || runIdx > runs.Count)
            throw new ArgumentException($"Run index {runIdx} out of range (1-{runs.Count})");

        var run = runs[PathIndex.ToArrayIndex(runIdx)];
        var rProps = run.RunProperties ?? run.PrependChild(new RunProperties());

        var unsupported = new List<string>();
        foreach (var (key, value) in properties)
        {
            switch (key.ToLowerInvariant())
            {
                case "text" or "value":
                    var textEl = run.GetFirstChild<Text>();
                    if (textEl != null) textEl.Text = value;
                    else run.AppendChild(new Text(value) { Space = SpaceProcessingModeValues.Preserve });
                    break;
                case "bold":
                    rProps.RemoveAllChildren<Bold>();
                    if (ParseHelpers.IsTruthy(value)) rProps.InsertAt(new Bold(), 0);
                    break;
                case "italic":
                    rProps.RemoveAllChildren<Italic>();
                    if (ParseHelpers.IsTruthy(value)) rProps.AppendChild(new Italic());
                    break;
                case "strike":
                    rProps.RemoveAllChildren<Strike>();
                    if (ParseHelpers.IsTruthy(value)) rProps.AppendChild(new Strike());
                    break;
                case "underline":
                    rProps.RemoveAllChildren<Underline>();
                    if (!string.IsNullOrEmpty(value) && value != "false" && value != "none")
                    {
                        var ul = new Underline();
                        if (value.ToLowerInvariant() == "double") ul.Val = UnderlineValues.Double;
                        rProps.AppendChild(ul);
                    }
                    break;
                case "superscript":
                    rProps.RemoveAllChildren<VerticalTextAlignment>();
                    if (ParseHelpers.IsTruthy(value))
                        rProps.AppendChild(new VerticalTextAlignment { Val = VerticalAlignmentRunValues.Superscript });
                    break;
                case "subscript":
                    rProps.RemoveAllChildren<VerticalTextAlignment>();
                    if (ParseHelpers.IsTruthy(value))
                        rProps.AppendChild(new VerticalTextAlignment { Val = VerticalAlignmentRunValues.Subscript });
                    break;
                case "size":
                    rProps.RemoveAllChildren<FontSize>();
                    rProps.AppendChild(new FontSize { Val = ParseHelpers.ParseFontSize(value) });
                    break;
                case "color":
                    rProps.RemoveAllChildren<Color>();
                    rProps.AppendChild(new Color { Rgb = ParseHelpers.NormalizeArgbColor(value) });
                    break;
                case "font":
                    rProps.RemoveAllChildren<RunFont>();
                    rProps.AppendChild(new RunFont { Val = value });
                    break;
                default:
                    unsupported.Add(key);
                    break;
            }
        }

        ReorderRunProperties(rProps);
        sstPart!.SharedStringTable!.Save();
        SaveWorksheet(worksheet);
        return unsupported;
    }
}
