// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

namespace OfficeCli.Core;

/// <summary>
/// <c>remove</c> and <c>move</c> take only the <c>revision.*</c> properties that
/// turn them into tracked changes. Any other key means the caller expected
/// something that will not happen, so refuse before touching the document
/// rather than delete content for good and report success.
/// </summary>
internal static class RevisionPropGuard
{
    internal static void Ensure(Dictionary<string, string>? properties, string verb)
    {
        var unknown = properties?.Keys
            .Where(k => !k.StartsWith("revision.", StringComparison.OrdinalIgnoreCase)).ToList();
        if (unknown is not { Count: > 0 }) return;
        throw new CliException(
            $"Unsupported property for {verb}: {string.Join(", ", unknown)}. Nothing was changed. "
            + "Valid: revision.author, revision.date, revision.id (Word tracked changes).")
        {
            Code = "unsupported_property",
            Suggestion = "--prop revision.author=<name>",
        };
    }
}
