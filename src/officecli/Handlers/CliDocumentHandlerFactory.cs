// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

using OfficeCli.Core;
using OfficeCli.Core.Plugins;

namespace OfficeCli.Handlers;

internal static class CliDocumentHandlerFactory
{
    public static IDocumentHandler Open(string filePath, bool editable = false)
    {
        try
        {
            var ext = Path.GetExtension(filePath)?.ToLowerInvariant() ?? "";
            if (DocumentHandlerFactory.IsNativeOoxml(ext))
                return DocumentHandlerFactory.Open(filePath, editable);

            DocumentHandlerFactory.ValidateInputFile(filePath);
            return TryOpenViaPlugin(filePath, ext, editable) ?? throw PluginRejectedOrUnsupported(ext);
        }
        catch (DocumentException ex) when (ex.Code is "file_required" or "file_not_found" or "corrupt_file")
        {
            throw new CliException(ex.Code == "file_required"
                ? ex.Message + " In MCP/batch, pass `file` as the top-level argument (it applies to every command); "
                    + "do not put `file` inside individual batch commands."
                : ex.Message, ex)
            {
                Code = ex.Code,
                Suggestion = ex.Code switch
                {
                    "file_required" => "Provide the document path as the top-level file argument.",
                    "corrupt_file" when ex.Suggestion is null => "Recreate the file with: officecli create <path>",
                    _ => ex.Suggestion
                },
                Help = ex.Code == "file_not_found" ? "officecli create <path> --type docx|xlsx|pptx" : null,
                ValidValues = ex.ValidValues
            };
        }
    }

    /// <summary>
    /// Look for an installed plugin that handles <paramref name="ext"/> and, if
    /// found, return a handler that delegates to it. Returns null when no
    /// plugin is installed — callers fall back to the unsupported-type error.
    ///
    /// dump-reader: per plugins/plugin-protocol.md §2.1, the plugin emits a batch
    /// of officecli commands describing the foreign source; main replays them
    /// into a fresh native file whose extension comes from the plugin's
    /// manifest <c>target</c> (docx/xlsx/pptx). The result is cached as a
    /// sibling file <c>&lt;source-stem&gt;.&lt;target&gt;</c> next to the
    /// source so subsequent invocations skip the plugin entirely (regenerated
    /// when the source mtime is newer than the sibling's, or when the sibling
    /// has been deleted). All edits target the sibling file, not the original
    /// source.
    ///
    /// format-handler: proxy requests to a plugin session.
    /// </summary>
    private static IDocumentHandler? TryOpenViaPlugin(string filePath, string ext, bool editable)
    {
        var dumpReader = PluginRegistry.FindFor(PluginKind.DumpReader, ext);
        if (dumpReader is not null)
        {
            var targetExt = dumpReader.Manifest.ResolveTargetExtension();
            var sibling = Path.ChangeExtension(filePath, targetExt);
            var needRegen = !File.Exists(sibling)
                || File.GetLastWriteTimeUtc(filePath) > File.GetLastWriteTimeUtc(sibling);

            if (needRegen)
            {
                var converted = DumpReaderInvoker.Run(filePath, ext);

                // Some plugins (e.g. Word interop on .doc) inherently write a
                // converted native file in the source directory as a side
                // effect of their conversion path. If the sibling now exists
                // and is current, prefer it over the batch-replayed copy:
                // it's the plugin's direct conversion, higher fidelity than
                // going through batch round-trip serialization.
                var siblingFresh = File.Exists(sibling)
                    && File.GetLastWriteTimeUtc(sibling) >= File.GetLastWriteTimeUtc(filePath);

                if (siblingFresh)
                {
                    try { File.Delete(converted.ConvertedPath); } catch { /* tmp will age out */ }
                }
                else
                {
                    try
                    {
                        var bytes = File.ReadAllBytes(converted.ConvertedPath);
                        File.WriteAllBytes(sibling, bytes);
                        try { File.Delete(converted.ConvertedPath); } catch { /* tmp will age out */ }
                    }
                    catch (Exception ex)
                    {
                        Console.Error.WriteLine(
                            $"[note] could not write sibling {Path.GetFileName(sibling)} ({ex.Message}); falling back to temp file (will reconvert next run)");
                        return OpenHandlerWithRetry(converted.ConvertedPath, editable);
                    }
                }
                Console.Error.WriteLine(
                    $"[note] generated {Path.GetFileName(sibling)} from {Path.GetFileName(filePath)}; reusing on future runs (delete or rename it to force reconversion)");
            }

            // The sibling file may be transiently locked right after a fresh
            // plugin run (Word/Excel COM server lingering, Defender scan,
            // OneDrive sync). Retry briefly before surfacing the lock to the
            // user.
            return OpenHandlerWithRetry(sibling, editable);
        }

        var formatHandler = PluginRegistry.FindFor(PluginKind.FormatHandler, ext);
        if (formatHandler is not null)
        {
            var session = new FormatHandlerSession(filePath, formatHandler);
            try
            {
                session.Start(editable);
                return new FormatHandlerProxy(session);
            }
            catch
            {
                session.Dispose();
                throw;
            }
        }

        return null;
    }

    private static IDocumentHandler OpenHandlerWithRetry(string path, bool editable)
    {
        Exception? last = null;
        for (int attempt = 0; attempt < 8; attempt++)
        {
            try { return DocumentHandlerFactory.Open(path, editable); }
            catch (IOException ex) { last = ex; Thread.Sleep(150 * (attempt + 1)); }
        }
        throw last!;
    }

    // A plugin that exists but was refused for its protocol major is a
    // different failure from "no plugin handles this extension": the user has
    // something installed and needs a matching plugin build, not an install.
    // plugins/plugin-protocol.md §6.6 names this protocol_mismatch.
    private static CliException PluginRejectedOrUnsupported(string ext)
    {
        foreach (var kind in new[] { PluginKind.DumpReader, PluginKind.FormatHandler })
        {
            if (PluginRegistry.TryGetProtocolRejection(kind, ext, out var path, out var declared))
                return new CliException(
                    $"Plugin at {path} declares protocol={declared} but this officecli supports " +
                    $"protocol={PluginRegistry.SupportedProtocolVersion}; it was not loaded, so {ext} stays unsupported. " +
                    $"Install a plugin build for protocol {PluginRegistry.SupportedProtocolVersion}.")
                { Code = "protocol_mismatch" };
        }
        return UnsupportedTypeException(ext);
    }

    private static CliException UnsupportedTypeException(string ext) =>
        new CliException(
            $"Unsupported file type: {ext}. Supported: .docx, .xlsx, .pptx " +
            $"(and macro-enabled .docm, .xlsm, .pptm for open/edit). " +
            $"Other formats may be opened via plugins — run `officecli plugins list` to see installed plugins, " +
            $"or see plugins/plugin-protocol.md for installation paths.")
        {
            Code = "unsupported_type",
            ValidValues = [".docx", ".xlsx", ".pptx", ".docm", ".xlsm", ".pptm"]
        };
}
