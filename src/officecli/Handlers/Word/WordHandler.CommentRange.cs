// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeCli.Core;

namespace OfficeCli.Handlers;

/// <summary>
/// Character-offset comment ranges: <c>add comment ... --prop range="S:E"</c>.
///
/// Addresses a comment anchor by CHARACTER offsets instead of run indices, so a
/// comment can begin and end inside a run (each boundary run is split there) and
/// can span paragraphs when the parent is <c>/body</c>.
///
/// Offset space (identical to <c>set --prop range=</c>, CONSISTENCY(char-range)):
///   0-based, half-open <c>[start, end)</c>;
///   relative to the concatenated <c>w:t</c> text of the resolved scope;
///   <c>/body/p[N]</c> → that paragraph, <c>/body</c> → body paragraphs in
///   document order (see the scope note on <see cref="ResolveCommentRangeScope"/>);
///   non-text run content (<c>w:tab</c>, <c>w:br</c>, drawings) contributes 0.
///
/// Why this exists: <c>runStart</c>/<c>runEnd</c> can only anchor on run
/// boundaries, and a document's run boundaries are a layout artifact rather than a
/// semantic unit — so "comment on the fee sentence" could only be approximated by
/// widening to whole runs. Character offsets remove that approximation.
///
/// Cross-paragraph support is not a special case here: only the FIRST covered run
/// and the LAST covered run carry a marker, and the paragraphs between them are
/// covered by the range's implied span. That is the same shape OnlyOffice emits
/// via its ParaComment markers, and it is why a body-wide range costs exactly two
/// markers regardless of how many paragraphs it crosses.
/// </summary>
public partial class WordHandler
{
    /// <summary>
    /// True when a <c>range</c> property value is a character-offset spec
    /// ("6:11", "6:11,20:25") rather than one of the pre-existing boolean
    /// spellings ("true" / "false" / "none" / "pointRef").
    ///
    /// Surrounding quotes are tolerated: a shell strips <c>--prop range="6:11"</c>
    /// before this handler sees it, but a batch JSON payload or a programmatic
    /// caller passes the quotes through literally. Without the strip such a value
    /// would miss this test and fall through to the whole-anchor placement —
    /// reporting success while silently widening the comment to the entire parent.
    /// </summary>
    private static bool LooksLikeCharRange(string? value)
        => !string.IsNullOrWhiteSpace(value)
           && Regex.IsMatch(NormalizeCharRangeSpec(value), @"^\d+\s*:\s*\d+");

    /// <summary>Strip surrounding whitespace and one layer of matching quotes.</summary>
    private static string NormalizeCharRangeSpec(string value)
    {
        var v = value.Trim();
        if (v.Length >= 2 && ((v[0] == '"' && v[^1] == '"') || (v[0] == '\'' && v[^1] == '\'')))
            v = v[1..^1].Trim();
        return v;
    }

    /// <summary>
    /// Spellings of <c>range</c> that are NOT character offsets and are handled by
    /// the pre-existing boolean/point logic. Anything else is a typo and must fail
    /// loudly — a silently ignored <c>range</c> produces a wrongly-anchored comment,
    /// which is far worse than a rejected command.
    /// </summary>
    private static readonly HashSet<string> NonOffsetRangeSpellings =
        new(StringComparer.OrdinalIgnoreCase)
        {
            "true", "false", "none", "pointref",
            "yes", "no", "y", "n", "on", "off", "1", "0",
        };

    /// <summary>
    /// Every property that decides WHERE a comment's anchor span lives. They are
    /// mutually exclusive: each one derives the span a different way, so accepting
    /// two would mean silently letting one win.
    /// </summary>
    private static readonly string[] CommentAnchorPropNames =
        { "range", "find", "runStart", "runEnd", "rangeOpen", "rangeEnd", "pointRef" };

    /// <summary>
    /// Reject anchor properties that contradict the active span-addressing mode.
    /// The active mode already decides the whole span, so a second one is ambiguous —
    /// fail loudly rather than let one silently win, matching this handler's
    /// find/range precedent ("'find' and 'range' are mutually exclusive addressing
    /// modes").
    /// </summary>
    private static void RejectConflictingCommentAnchorProps(
        Dictionary<string, string> properties, string activeMode)
    {
        var conflicts = properties.Keys
            .Where(k => !k.Equals(activeMode, StringComparison.OrdinalIgnoreCase)
                     && CommentAnchorPropNames.Any(a => k.Equals(a, StringComparison.OrdinalIgnoreCase)))
            .ToList();
        if (conflicts.Count > 0)
            throw new ArgumentException(
                $"'--prop {activeMode}=…' already decides the anchor span, so it cannot be "
                + $"combined with {string.Join(", ", conflicts)} — pick one anchor addressing mode.");
    }

    /// <summary>
    /// Resolve the paragraph a comment anchors to, and enforce WHERE a container
    /// parent is legal.
    ///
    /// A comment anchors to one paragraph, or to one run inside it. The exception is
    /// a SPAN-ADDRESSING mode — <c>range="S:E"</c> (explicit character offsets) or
    /// <c>find="…"</c> (offsets located by text) — which deliberately accepts a
    /// CONTAINER parent because the span may cross paragraphs. There the real
    /// paragraph scope is resolved later (<see cref="PlaceCommentRangeByCharOffsets"/>)
    /// and this method hands back a placeholder the caller never dereferences.
    ///
    /// Without a span-addressing mode, <c>/body</c> — or any other container — is a
    /// user error, not something to paper over: there is no paragraph for a
    /// single-anchor comment to attach to, and quietly picking one would anchor the
    /// comment at a location the caller never asked for. Being strict here also keeps
    /// the placeholder below honest — a span mode is the only caller that can receive
    /// a paragraph it must not touch.
    /// </summary>
    private static Paragraph ResolveCommentAnchorParagraph(
        OpenXmlElement parent, string parentPath, bool hasSpanMode)
    {
        var anchored = (parent as Run)?.Parent as Paragraph ?? parent as Paragraph;
        if (anchored != null)
            return anchored;

        if (!hasSpanMode)
            throw new ArgumentException(
                "Comments must be added to a paragraph or run: /body/p[N] or /body/p[N]/r[M]. "
                + $"'{parentPath}' resolves to <{parent.LocalName}>, which is not a valid "
                + "comment parent. A container parent is accepted only together with "
                + "--prop range=\"S:E\" or --prop find=\"…\" (span addressing; may cross paragraphs).");

        // Span-addressing mode. Require that the container actually holds paragraphs so
        // the failure is reported here, against the caller's own path, instead of
        // surfacing further down as an opaque "covers no text".
        return parent.Descendants<Paragraph>().FirstOrDefault()
            ?? throw new ArgumentException(
                $"'{parentPath}' (<{parent.LocalName}>) holds no paragraphs to anchor a "
                + "range/find comment against.");
    }

    /// <summary>
    /// Resolve the paragraph scope a character-offset comment range is measured
    /// against.
    ///
    /// Scope comes from the ALREADY-RESOLVED parent element rather than from
    /// <c>ResolveParagraphsForFind</c>: the find/replace resolver fans a "/body"
    /// scope out to headers, footers, footnotes and endnotes (R21-1), which is
    /// correct for text search but wrong here — a comment anchor must stay inside a
    /// single part, and folding header text into the body's offset space would make
    /// caller-computed offsets disagree with what actually gets annotated.
    /// </summary>
    private static List<Paragraph> ResolveCommentRangeScope(OpenXmlElement parent, string parentPath)
    {
        switch (parent)
        {
            case Paragraph p:
                return new List<Paragraph> { p };

            case Run r when r.Ancestors<Paragraph>().FirstOrDefault() is { } owner:
                return new List<Paragraph> { owner };

            case Body b:
                return b.Descendants<Paragraph>().ToList();
        }

        // Any other container that holds paragraphs (table cell, header, footer,
        // footnote body, …) scopes to its own paragraphs — offsets are then local
        // to that container, which is what a caller pointing at it expects.
        var own = parent.Descendants<Paragraph>().ToList();
        if (own.Count > 0)
            return own;

        throw new ArgumentException(
            $"'range=\"S:E\"' needs a paragraph or body parent (/body or /body/p[N]); "
            + $"'{parentPath}' resolves to <{parent.LocalName}> with no paragraphs.");
    }

    /// <summary>
    /// Locate the single span a <c>find="…"</c> comment anchors to, by scanning the
    /// scope's paragraphs with the shared find engine — same plain-text /
    /// <c>r"…"</c>-regex syntax, same <c>regex=true</c> normalization and the same
    /// catastrophic-backtracking timeout as <c>set --find</c>.
    ///
    /// A comment anchors to exactly ONE span, so an ambiguous match is an error rather
    /// than a guess. Silently commenting on the wrong occurrence of "0.25%" in a
    /// contract is worse than making the caller disambiguate, and the error lists the
    /// candidates so choosing costs one flag (<c>findIndex</c>, 1-based).
    /// </summary>
    private static (Paragraph Para, int Start, int End) LocateCommentFindMatch(
        List<Paragraph> scopeParagraphs,
        Dictionary<string, string> properties,
        string findSpec)
    {
        // CONSISTENCY(find-regex): identical normalization to the find/replace paths,
        // so `regex=true` and a literal r"…" prefix behave the same everywhere.
        var normalized = findSpec;
        if (properties.TryGetValue("regex", out var regexFlag) && ParseHelpers.IsTruthySafe(regexFlag)
            && !normalized.StartsWith("r\"") && !normalized.StartsWith("r'"))
            normalized = $"r\"{normalized}\"";
        var (pattern, isRegex) = FindHelpers.ParseFindPattern(normalized);

        if (pattern.Length == 0)
            throw new ArgumentException(
                "'find' cannot be empty — pass the text (or r\"regex\") the comment anchors to.");

        var hits = new List<(Paragraph Para, int Start, int End)>();
        foreach (var para in scopeParagraphs)
        {
            var runTexts = BuildRunTexts(para);
            if (runTexts.Count == 0)
                continue;
            var fullText = string.Concat(runTexts.Select(rt => rt.TextElement.Text));
            foreach (var (start, length) in FindHelpers.FindMatchRanges(fullText, pattern, isRegex))
                hits.Add((para, start, start + length));
        }

        if (hits.Count == 0)
            throw new ArgumentException(
                $"find=\"{pattern}\" matched no text in the resolved scope. Check the "
                + "substring, or pass --prop regex=true when it is a regex pattern.");

        if (hits.Count == 1)
            return hits[0];

        if (properties.TryGetValue("findIndex", out var rawIndex))
        {
            var ordinal = ParseHelpers.SafeParseInt(rawIndex, "findIndex");
            if (ordinal < 1 || ordinal > hits.Count)
                throw new ArgumentException(
                    $"findIndex={ordinal} out of range: find=\"{pattern}\" has {hits.Count} "
                    + "matches in the resolved scope.");
            return hits[ordinal - 1];
        }

        // Report the candidates so the caller can pick without re-running a search.
        var preview = hits.Take(5).Select((h, i) =>
        {
            var text = string.Concat(BuildRunTexts(h.Para).Select(rt => rt.TextElement.Text));
            var head = text.Length > 32 ? text[..32] + "…" : text;
            return $"    #{i + 1}  offset {h.Start} in \"{head}\"";
        });
        throw new ArgumentException(
            $"find=\"{pattern}\" matched {hits.Count} times and a comment anchors to one span.\n"
            + string.Join("\n", preview)
            + (hits.Count > 5 ? $"\n    … and {hits.Count - 5} more" : "")
            + "\n  Pass --prop findIndex=N (1-based) to choose, or narrow the parent path (/body/p[N]).");
    }

    /// <summary>
    /// Place <c>commentRangeStart</c> / <c>commentRangeEnd</c> + reference run for
    /// one contiguous character span across one or more paragraphs, splitting the
    /// boundary runs at both offsets.
    ///
    /// <paramref name="commentId"/> is the already-allocated comment id: the caller
    /// has appended the comment definition to the comments part by the time this
    /// runs, so a throw here leaves an unanchored definition (the CLI's normal
    /// failure path discards unsaved changes).
    /// </summary>
    private void PlaceCommentRangeByCharOffsets(
        List<Paragraph> scopeParagraphs,
        (int Start, int End) span,
        string commentId)
    {
        if (span.Start < 0 || span.End < 0)
            throw new ArgumentException(
                $"range offsets must be non-negative (got {span.Start}:{span.End}).");
        if (span.Start >= span.End)
            throw new ArgumentException(
                $"range start must be smaller than end (got {span.Start}:{span.End}). "
                + "For a zero-width anchor use --prop range=false (point comment).");

        // 1. Absolute span of every paragraph inside the scope's text.
        var paraSpans = new List<(Paragraph Para, int Start, int End)>(scopeParagraphs.Count);
        int textLength = 0;
        foreach (var para in scopeParagraphs)
        {
            var runTexts = BuildRunTexts(para);
            int len = runTexts.Count > 0 ? runTexts[^1].End : 0;
            paraSpans.Add((para, textLength, textLength + len));
            textLength += len;
        }

        if (span.End > textLength)
            throw new ArgumentException(
                $"range end {span.End} out of bounds (scope text has {textLength} chars).");
        if (span.Start >= textLength)
            throw new ArgumentException(
                $"range start {span.Start} out of bounds (scope text has {textLength} chars).");

        // 2. Locate the first and last COVERED paragraphs. Paragraphs between them
        //    are spanned implicitly by the range and must not be touched — splitting
        //    runs there would churn the document for no marker.
        int firstIdx = -1;
        int lastIdx = -1;
        for (int i = 0; i < paraSpans.Count; i++)
        {
            int localStart = Math.Max(span.Start, paraSpans[i].Start) - paraSpans[i].Start;
            int localEnd = Math.Min(span.End, paraSpans[i].End) - paraSpans[i].Start;
            if (localStart >= localEnd)
                continue;
            if (firstIdx < 0)
                firstIdx = i;
            lastIdx = i;
        }

        if (firstIdx < 0)
            throw new ArgumentException(
                $"range {span.Start}:{span.End} covers no text in the resolved scope.");

        bool sameParagraph = firstIdx == lastIdx;

        // 3. Start paragraph: split at the range's opening offset, then place the
        //    start marker immediately before the first covered run.
        var (startPara, startParaBegin, startParaEnd) = paraSpans[firstIdx];
        int startLocal = span.Start - startParaBegin;
        int startLocalEnd = Math.Min(span.End, startParaEnd) - startParaBegin;

        var startCovered = SplitRunsAtRange(startPara, startLocal, startLocalEnd);
        if (startCovered.Count == 0)
            throw new ArgumentException(
                $"range {span.Start}:{span.End} covers no text in the resolved scope.");
        var startRun = TrimRunStart(startPara, startLocal, startLocalEnd) ?? startCovered[0];
        startRun.InsertBeforeSelf(new CommentRangeStart { Id = commentId });
        startPara.TextId = GenerateParaId();

        // 4. End paragraph: split at the range's closing offset, then place the end
        //    marker (plus the reference run that carries the balloon anchor)
        //    immediately after the last covered run.
        Run endRun;
        if (sameParagraph)
        {
            // Re-collect against the paragraph as it now stands. SplitRunsAtRange is
            // idempotent — both cuts already exist, so this only rebuilds the list.
            var covered = SplitRunsAtRange(startPara, startLocal, startLocalEnd);
            endRun = TrimRunEnd(startPara, startLocal, startLocalEnd) ?? covered[^1];
        }
        else
        {
            var (endPara, endParaBegin, _) = paraSpans[lastIdx];
            int endLocal = Math.Max(span.Start, endParaBegin) - endParaBegin;
            int endLocalEnd = span.End - endParaBegin;

            var endCovered = SplitRunsAtRange(endPara, endLocal, endLocalEnd);
            if (endCovered.Count == 0)
                throw new ArgumentException(
                    $"range {span.Start}:{span.End} covers no text in the resolved scope.");
            endRun = TrimRunEnd(endPara, endLocal, endLocalEnd) ?? endCovered[^1];
            endPara.TextId = GenerateParaId();
        }

        var rangeEnd = new CommentRangeEnd { Id = commentId };
        endRun.InsertAfterSelf(rangeEnd);
        rangeEnd.InsertAfterSelf(new Run(new CommentReference { Id = commentId }));
    }

    /// <summary>
    /// When the run holding the range's first covered text also holds earlier
    /// content, split it so that text begins a run of its own; return that run.
    /// Null when no trim was needed (the common case — the split already landed on
    /// a <c>w:t</c> that was alone in its run).
    /// </summary>
    private static Run? TrimRunStart(Paragraph para, int localStart, int localEnd)
    {
        var first = BuildRunTexts(para)
            .FirstOrDefault(rt => rt.Start >= localStart && rt.End <= localEnd);
        if (first.Run == null || first.TextElement == null)
            return null;
        return SplitRunBeforeChild(first.Run, first.TextElement);
    }

    /// <summary>
    /// When the run holding the range's last covered text also holds later content,
    /// split it so the range ends at that text; return the run that now ends the
    /// range. Null when nothing needed trimming.
    /// </summary>
    private static Run? TrimRunEnd(Paragraph para, int localStart, int localEnd)
    {
        var last = BuildRunTexts(para)
            .LastOrDefault(rt => rt.Start >= localStart && rt.End <= localEnd);
        if (last.Run == null || last.TextElement == null)
            return null;

        // Split at the first content child after the covered text. Nothing to do
        // when the covered text is already the run's last content.
        OpenXmlElement? boundary = last.TextElement.NextSibling();
        while (boundary is RunProperties)
            boundary = boundary.NextSibling();
        if (boundary == null)
            return last.Run;

        SplitRunBeforeChild(last.Run, boundary);
        return last.Run;
    }

    /// <summary>
    /// Split <paramref name="run"/> immediately before <paramref name="boundary"/>:
    /// the boundary and every later non-<c>rPr</c> child move into a new run inserted
    /// right after, with <c>RunProperties</c> cloned so both halves keep identical
    /// formatting. Returns the new right-hand run, or null when
    /// <paramref name="boundary"/> already starts the run.
    ///
    /// Mirrors <c>SplitRunAtOffset</c>'s move-right-then-insert shape but keys off an
    /// element boundary instead of an offset inside one <c>w:t</c> — the case
    /// <c>SplitRunAtOffset</c> explicitly declines, since it no-ops whenever the
    /// offset sits at either end of its text node.
    /// </summary>
    private static Run? SplitRunBeforeChild(Run run, OpenXmlElement boundary)
    {
        var content = run.ChildElements.Where(c => c is not RunProperties).ToList();
        if (content.Count == 0 || ReferenceEquals(content[0], boundary))
            return null;

        var rightRun = new Run();
        if (run.RunProperties != null)
            rightRun.AppendChild((RunProperties)run.RunProperties.CloneNode(true));

        var toMove = new List<OpenXmlElement>();
        bool fromBoundary = false;
        foreach (var child in run.ChildElements)
        {
            if (ReferenceEquals(child, boundary))
                fromBoundary = true;
            if (fromBoundary && child is not RunProperties)
                toMove.Add(child);
        }

        foreach (var element in toMove)
        {
            element.Remove();
            rightRun.AppendChild(element);
        }

        run.InsertAfterSelf(rightRun);
        return rightRun;
    }
}
