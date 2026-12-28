// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

namespace OfficeCli.Core;

/// <summary>Reports a document operation failure with optional structured diagnostics.</summary>
public class DocumentException : Exception
{
    /// <summary>A machine-readable reason for the failure.</summary>
    public string? Code { get; init; }

    /// <summary>A suggested correction when available.</summary>
    public string? Suggestion { get; init; }

    /// <summary>Valid choices when the operation rejected a value.</summary>
    public string[]? ValidValues { get; init; }

    public DocumentException(string message) : base(message) { }

    public DocumentException(string message, Exception innerException) : base(message, innerException) { }
}
