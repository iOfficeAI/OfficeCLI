// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

namespace OfficeCli.Core;

/// <summary>A neutral advisory diagnostic emitted by a document operation.</summary>
internal sealed class DiagnosticWarning
{
    public string Message { get; init; } = "";
    public string? Code { get; init; }
    public string? Suggestion { get; init; }
}

/// <summary>Collects document diagnostics for a caller-owned reporting scope.</summary>
internal static class WarningContext
{
    [ThreadStatic]
    private static List<DiagnosticWarning>? _warnings;

    public static void Begin() => _warnings = new List<DiagnosticWarning>();

    public static void Add(string message, string? code = null, string? suggestion = null)
        => _warnings?.Add(new DiagnosticWarning { Message = message, Code = code, Suggestion = suggestion });

    public static List<DiagnosticWarning>? End()
    {
        var result = _warnings;
        _warnings = null;
        return result is { Count: > 0 } ? result : null;
    }

    public static bool IsActive => _warnings is not null;

    /// <summary>Reports to the active scope, or preserves standalone stderr reporting.</summary>
    public static void Report(string message, string code, string? suggestion = null)
    {
        if (IsActive) Add(message, code, suggestion);
        else Console.Error.WriteLine($"Warning: {message}");
    }
}
