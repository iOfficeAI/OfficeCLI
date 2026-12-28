// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

using DocumentFormat.OpenXml;
using Drawing = DocumentFormat.OpenXml.Drawing;

namespace OfficeCli.Core;

/// <summary>
/// Shared theme color resolution. Builds a scheme-color-name → hex dictionary
/// from an OOXML ColorScheme. Used by both PowerPoint and Word handlers.
/// </summary>
internal static class ThemeColorResolver
{
    // SpreadsheetML uses numeric indexes for the shared theme colors.
    // Non-scheme inputs fall back to RGB handling at the call site.
    public static uint? ExcelSchemeColorNameToThemeIndex(string? name) =>
        name?.Trim().ToLowerInvariant() switch
        {
            "lt1" or "bg1" or "light1" or "background1" => 0u,
            "dk1" or "tx1" or "dark1" or "text1" => 1u,
            "lt2" or "bg2" or "light2" or "background2" => 2u,
            "dk2" or "tx2" or "dark2" or "text2" => 3u,
            "accent1" => 4u,
            "accent2" => 5u,
            "accent3" => 6u,
            "accent4" => 7u,
            "accent5" => 8u,
            "accent6" => 9u,
            "hlink" or "hyperlink" => 10u,
            "folhlink" or "followedhyperlink" => 11u,
            _ => null
        };

    /// <summary>
    /// Build a map of scheme color names to hex values from a ColorScheme.
    /// </summary>
    /// <param name="colorScheme">The theme's ColorScheme element.</param>
    /// <param name="includePptAliases">
    /// If true, adds PPT-specific aliases: text1, text2, background1, background2.
    /// Word uses a smaller alias set.
    /// </param>
    // Strict hex check (3/6/8 chars) to guard the theme → CSS pipeline.
    private static bool IsHex(string? s)
    {
        if (string.IsNullOrEmpty(s)) return false;
        if (s.Length is not (3 or 6 or 8)) return false;
        foreach (var c in s)
            if (!((c >= '0' && c <= '9') || (c >= 'A' && c <= 'F') || (c >= 'a' && c <= 'f'))) return false;
        return true;
    }

    public static Dictionary<string, string> BuildColorMap(
        Drawing.ColorScheme? colorScheme, bool includePptAliases = false)
    {
        var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (colorScheme == null) return map;

        void Add(string name, OpenXmlCompositeElement? color)
        {
            if (color == null) return;
            var rgb = color.GetFirstChild<Drawing.RgbColorModelHex>()?.Val?.Value;
            var sys = color.GetFirstChild<Drawing.SystemColor>();
            var srgb = sys?.LastColor?.Value ?? sys?.Val?.InnerText;
            var hex = rgb ?? srgb;
            // Hex-gate the theme color at the source — downstream CSS
            // sinks interpolate these as `#{hex}` into inline style, so
            // an adversarial theme1.xml otherwise becomes an XSS vector.
            if (hex != null && IsHex(hex)) map[name] = hex;
        }

        Add("dk1", colorScheme.Dark1Color);
        Add("dk2", colorScheme.Dark2Color);
        Add("lt1", colorScheme.Light1Color);
        Add("lt2", colorScheme.Light2Color);
        Add("accent1", colorScheme.Accent1Color);
        Add("accent2", colorScheme.Accent2Color);
        Add("accent3", colorScheme.Accent3Color);
        Add("accent4", colorScheme.Accent4Color);
        Add("accent5", colorScheme.Accent5Color);
        Add("accent6", colorScheme.Accent6Color);
        Add("hlink", colorScheme.Hyperlink);
        Add("folHlink", colorScheme.FollowedHyperlinkColor);

        // Aliases shared by both PPT and Word
        if (map.TryGetValue("dk1", out var dk1)) { map["tx1"] = dk1; map["dark1"] = dk1; }
        if (map.TryGetValue("dk2", out var dk2)) { map["dark2"] = dk2; }
        if (map.TryGetValue("lt1", out var lt1)) { map["bg1"] = lt1; map["light1"] = lt1; }
        if (map.TryGetValue("lt2", out var lt2)) { map["bg2"] = lt2; map["light2"] = lt2; }

        // PPT-specific aliases
        if (includePptAliases)
        {
            if (dk1 != null) map["text1"] = dk1;
            if (dk2 != null) { map["text2"] = dk2; map["tx2"] = dk2; }
            if (lt1 != null) map["background1"] = lt1;
            if (lt2 != null) map["background2"] = lt2;
        }

        return map;
    }
}
