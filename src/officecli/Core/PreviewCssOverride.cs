// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

using System.Text;

namespace OfficeCli.Core;

/// <summary>
/// A user stylesheet layered over the generated preview page (<c>view html</c>,
/// <c>view screenshot</c>).
///
/// The built-in preview CSS is an embedded resource the caller cannot reach:
/// every rule in it is emitted into the page, so a deployment that wants the
/// preview to match its own theme — a dark reader, a brand palette, a different
/// scrollbar — has nowhere to put a rule. This adds one: the file named by
/// <c>--css</c> is appended as the document's last &lt;style&gt; block, so at
/// equal specificity its rules win and no <c>!important</c> is needed.
///
/// CONSISTENCY(preview-css-last-block): the block is injected into the
/// assembled HTML rather than threaded through the three renderers. The page is
/// complete at that point, all three formats close with
/// &lt;/body&gt;&lt;/html&gt;, and "built-in first, user last" is the feature
/// itself — three per-renderer hooks could not promise that order without
/// three copies of the same rule.
/// </summary>
internal static class PreviewCssOverride
{
    /// <summary>The id on the injected block, so the page says where a rule came from.</summary>
    internal const string StyleId = "officecli-user-css";

    /// <summary>
    /// Read the stylesheet the caller named. Refuses a path that is not there,
    /// a file with nothing in it, and a file carrying a <c>&lt;/style</c>
    /// sequence: CSS has no such token, so its only effect there would be to
    /// close the block and leave the rest of the file in the document as markup.
    /// </summary>
    public static string Read(string path)
    {
        var full = Path.GetFullPath(path);
        if (!File.Exists(full))
            throw new CliException($"Stylesheet not found: {full}.")
            { Code = "file_not_found", Suggestion = "Pass --css a path to a .css file that exists." };

        string css;
        try { css = File.ReadAllText(full); }
        catch (Exception ex)
        {
            throw new CliException($"Could not read stylesheet {full}: {ex.Message}")
            { Code = "file_unreadable", Suggestion = "Check the file's permissions." };
        }

        if (string.IsNullOrWhiteSpace(css))
            throw new CliException($"Stylesheet is empty: {full}.")
            { Code = "invalid_value", Suggestion = "Give the file at least one rule, or drop --css." };

        if (css.Contains("</style", StringComparison.OrdinalIgnoreCase))
            throw new CliException($"Stylesheet contains '</style': {full}.")
            {
                Code = "invalid_value",
                Suggestion = "CSS has no such token; remove it so the block cannot close early."
            };

        return css;
    }

    /// <summary>
    /// Append <paramref name="cssPath"/>'s rules as the document's last style
    /// block. A null path (or null html) comes back untouched, so a render
    /// without <c>--css</c> is byte-identical to one before the option existed.
    /// </summary>
    public static string? Apply(string? html, string? cssPath)
    {
        if (string.IsNullOrEmpty(html) || string.IsNullOrEmpty(cssPath)) return html;
        return Inject(html, Read(cssPath));
    }

    /// <summary>Insert the block immediately before the document's last &lt;/body&gt;.</summary>
    internal static string Inject(string html, string css)
    {
        var block = new StringBuilder();
        block.Append("<style id=\"").Append(StyleId).Append("\">\n");
        block.Append(css);
        if (!css.EndsWith('\n')) block.Append('\n');
        block.Append("</style>\n");

        var at = html.LastIndexOf("</body>", StringComparison.OrdinalIgnoreCase);
        if (at < 0) at = html.LastIndexOf("</html>", StringComparison.OrdinalIgnoreCase);
        if (at < 0) return html + block;
        return string.Concat(html.AsSpan(0, at), block.ToString(), html.AsSpan(at));
    }
}
