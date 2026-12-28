// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using OfficeCli.Core;

namespace OfficeCli.Handlers;

public static class DocumentHandlerFactory
{
    internal static void ValidateInputFile(string filePath)
    {
        if (string.IsNullOrWhiteSpace(filePath))
            throw new DocumentException("No document file specified — the file path is required.")
            {
                Code = "file_required"
            };

        if (!File.Exists(filePath))
            throw new DocumentException($"File not found: {filePath}")
            {
                Code = "file_not_found",
                Suggestion = "Check the file path. Use an absolute path or a path relative to the current directory."
            };

        // CONSISTENCY(corrupt-file-rejection): a 0-byte file is silently
        // accepted by Open XML SDK 3.x in read-write mode (it materialises an
        // empty Package), but the resulting handler returns a fake root node
        // with no parts. CLI commands that follow then report success and
        // exit 0 even though the document is unusable. Reject the file
        // up-front so the same file_not_found / corrupt_file UX applies that
        // direct-mode (read-only) Open already gave for 0-byte files.
        if (new FileInfo(filePath).Length == 0)
            throw new DocumentException($"Cannot open {Path.GetFileName(filePath)}: file is 0 bytes (not a valid Office document).")
            {
                Code = "corrupt_file"
            };
    }

    /// <summary>Opens a Word, Excel, or PowerPoint OOXML document, including macro-enabled variants.</summary>
    public static IDocumentHandler Open(string filePath, bool editable = false)
    {
        ValidateInputFile(filePath);
        var ext = Path.GetExtension(filePath).ToLowerInvariant();
        if (!IsNativeOoxml(ext))
            throw new DocumentException($"Unsupported file type: {ext}. Supported: .docx, .xlsx, .pptx, .docm, .xlsm, .pptm.")
            {
                Code = "unsupported_type",
                ValidValues = [".docx", ".xlsx", ".pptx", ".docm", ".xlsm", ".pptm"]
            };

        // CONSISTENCY(dos-hardening): reject decompression bombs before the
        // Open XML SDK / System.IO.Packaging touches the package. A few KB of
        // zip can inflate to many gigabytes and OOM the process (or, on a
        // 32-bit size-field overflow, surface only as a raw "Arithmetic
        // operation resulted in an overflow"). See DocumentLimits for the thresholds.
        GuardDecompressionBomb(filePath);

        // CONSISTENCY(dangling-rel-repair): the reactive catch below only fires
        // when the SDK throws at Open time (the docx LabelInfo case, where the
        // part graph is walked eagerly). PowerPoint slides load their typed
        // subparts (SlideLayoutPart, diagram drawing parts, …) LAZILY, so a
        // dangling internal relationship on a slide surfaces only later — during
        // `dump`/`query` traversal — where it escapes this try/catch and crashes
        // the command. Real producers ship such decks (e.g. a diagramDrawing
        // rId pointing at a diagrams/drawingN.xml that was never written) and
        // PowerPoint tolerates them.
        //
        // Repair target diverges by mode. An editable open repairs the source
        // in place — Save rewrites it anyway, so stripping a dangling rel first
        // costs nothing extra. A read-only open must stay byte-preserving, so it
        // repairs a throwaway temp COPY and opens on that; the source is never
        // touched. The temp is registered for process-exit cleanup (a one-shot
        // command exits right after the read; a resident is bound to one file).
        string openTarget = filePath;
        string? repairTemp = null;
        var strippedRels = new List<(string Part, string RelId, string Target)>();
        IDocumentHandler WithStrippedRels(IDocumentHandler h)
        {
            if (h is PowerPointHandler ppt) ppt.StrippedDanglingRels = strippedRels;
            return h;
        }
        if (HasDanglingInternalRels(filePath))
        {
            if (editable)
                strippedRels.AddRange(StripDanglingPackageRels(filePath));
            else
            {
                repairTemp = CreateReadOnlyRepairCopy(filePath);
                openTarget = repairTemp;
                strippedRels.AddRange(StripDanglingPackageRels(repairTemp));
            }
        }

        try
        {
            var handler = WithStrippedRels(OpenHandler(openTarget, ext, editable));
            if (repairTemp != null) RegisterReadOnlyRepairTemp(repairTemp);
            return handler;
        }
        catch (Exception ex) when (IsEncodingException(ex))
        {
            // Files created by python-pptx (lxml) use encoding="ascii" which Open XML SDK rejects.
            // Editable: fix the source in-place. Read-only: fix the temp copy so
            // the source stays byte-identical. Reuse the temp if one was already
            // spun up by the dangling-rel pre-strip above.
            if (editable)
            {
                FixXmlEncoding(filePath);
                return WithStrippedRels(OpenHandler(filePath, ext, editable));
            }
            repairTemp ??= CreateReadOnlyRepairCopy(filePath);
            FixXmlEncoding(repairTemp);
            var handler = WithStrippedRels(OpenHandler(repairTemp, ext, editable));
            RegisterReadOnlyRepairTemp(repairTemp);
            return handler;
        }
        catch (Exception ex) when (IsDanglingPartException(ex))
        {
            // Some producers strip a part (e.g. a sensitivity-label
            // docMetadata/LabelInfo.xml) but leave its relationship behind.
            // The SDK throws "Part: X doesn't exist in the package" on the
            // first part-graph walk, so EVERY command failed on the file even
            // though Word opens it fine (it ignores the dangling rel). Remove
            // the dangling internal relationships and retry — mirrors the
            // FixXmlEncoding repair-and-retry path above, source vs temp per mode.
            if (editable)
            {
                strippedRels.AddRange(StripDanglingPackageRels(filePath));
                return WithStrippedRels(OpenHandler(filePath, ext, editable));
            }
            repairTemp ??= CreateReadOnlyRepairCopy(filePath);
            strippedRels.AddRange(StripDanglingPackageRels(repairTemp));
            var handler = WithStrippedRels(OpenHandler(repairTemp, ext, editable));
            RegisterReadOnlyRepairTemp(repairTemp);
            return handler;
        }
        catch (DocumentFormat.OpenXml.Packaging.OpenXmlPackageException ex)
        {
            throw new DocumentException($"Cannot open {Path.GetFileName(filePath)}: {ex.Message}", ex)
            {
                Code = "corrupt_file",
                Suggestion = "Verify the file is a valid .docx/.xlsx/.pptx (e.g. unzip -t)."
            };
        }
        catch (System.IO.FileFormatException ex)
        {
            // Thrown by System.IO.Packaging when the file is not a valid OOXML zip container.
            throw new DocumentException($"Cannot open {Path.GetFileName(filePath)}: {ex.Message}", ex)
            {
                Code = "corrupt_file",
                Suggestion = "Verify the file is a valid .docx/.xlsx/.pptx (e.g. unzip -t)."
            };
        }
    }

    /// <summary>
    /// CONSISTENCY(dos-hardening): inspect the zip container's entry count and
    /// total/ratio of uncompressed bytes and reject obvious decompression
    /// bombs. Uses the central <see cref="ZipFile.OpenRead"/> directory only
    /// (no entry is actually inflated), so this is cheap. A file that is not a
    /// valid zip is left untouched — the normal open path produces the existing
    /// corrupt_file error for it.
    /// </summary>
    private static void GuardDecompressionBomb(string filePath)
    {
        ZipArchive archive;
        try
        {
            archive = ZipFile.OpenRead(filePath);
        }
        catch (InvalidDataException)
        {
            // Not a valid zip container — let OpenHandler surface corrupt_file.
            return;
        }

        using (archive)
        {
            if (archive.Entries.Count > DocumentLimits.MaxZipEntries)
                throw new DocumentException(
                    $"Cannot open {Path.GetFileName(filePath)}: package has {archive.Entries.Count} entries " +
                    $"(limit {DocumentLimits.MaxZipEntries}); rejected as a potential decompression bomb.")
                {
                    Code = "decompression_bomb",
                    Suggestion = "Verify the file is a genuine .docx/.xlsx/.pptx and not a crafted archive."
                };

            long totalUncompressed = 0;
            long totalCompressed = 0;
            foreach (var entry in archive.Entries)
            {
                totalUncompressed += entry.Length;
                totalCompressed += entry.CompressedLength;

                if (totalUncompressed > DocumentLimits.MaxUncompressedBytes)
                    throw new DocumentException(
                        $"Cannot open {Path.GetFileName(filePath)}: uncompressed size exceeds " +
                        $"{DocumentLimits.MaxUncompressedBytes / (1024 * 1024 * 1024)} GiB; " +
                        $"rejected as a potential decompression bomb.")
                    {
                        Code = "decompression_bomb",
                        Suggestion = "Verify the file is a genuine .docx/.xlsx/.pptx and not a crafted archive."
                    };
            }

            // Ratio check only once there is enough data to be meaningful (a few
            // KB of highly-compressible XML legitimately exceeds the ratio).
            if (totalCompressed > 64 * 1024 &&
                totalUncompressed / Math.Max(1, totalCompressed) > DocumentLimits.MaxCompressionRatio)
                throw new DocumentException(
                    $"Cannot open {Path.GetFileName(filePath)}: compression ratio " +
                    $"{totalUncompressed / Math.Max(1, totalCompressed)}× exceeds {DocumentLimits.MaxCompressionRatio}×; " +
                    $"rejected as a potential decompression bomb.")
                {
                    Code = "decompression_bomb",
                    Suggestion = "Verify the file is a genuine .docx/.xlsx/.pptx and not a crafted archive."
                };

            GuardElementExplosion(filePath, archive);
        }
    }

    /// <summary>
    /// CONSISTENCY(dos-hardening): the byte/ratio guards above do not bound the
    /// in-memory DOM cost. A crafted part packed with millions of tiny elements
    /// (e.g. a worksheet of &lt;c&gt;&lt;v&gt;0&lt;/v&gt;&lt;/c&gt; cells) stays well under every
    /// byte/ratio/entry limit yet materializes into multiple GiB of managed heap
    /// and OOM-kills the resident/watch server on any read that walks the tree.
    /// Stream-count elements (XmlReader, no DOM) in the large parts and reject
    /// before the SDK materializes them. Only parts over
    /// <see cref="DocumentLimits.ElementScanPartThreshold"/> are scanned, so a
    /// normal document pays nothing.
    /// </summary>
    private static void GuardElementExplosion(string filePath, ZipArchive archive)
    {
        long total = 0;
        foreach (var entry in archive.Entries)
        {
            if (entry.Length <= DocumentLimits.ElementScanPartThreshold) continue;
            if (!entry.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)) continue;

            try
            {
                using var stream = entry.Open();
                using var reader = System.Xml.XmlReader.Create(stream, new System.Xml.XmlReaderSettings
                {
                    DtdProcessing = System.Xml.DtdProcessing.Prohibit,
                    XmlResolver = null,
                    CloseInput = true,
                });
                while (reader.Read())
                {
                    if (reader.NodeType != System.Xml.XmlNodeType.Element) continue;
                    if (++total > DocumentLimits.MaxDomElements)
                        throw new DocumentException(
                            $"Cannot open {Path.GetFileName(filePath)}: document has more than " +
                            $"{DocumentLimits.MaxDomElements:N0} XML elements; rejected to avoid exhausting memory.")
                        {
                            Code = "decompression_bomb",
                            Suggestion = "Verify the file is a genuine .docx/.xlsx/.pptx and not a crafted archive; " +
                                "set OFFICECLI_MAX_DOM_ELEMENTS to raise the limit for an unusually large workbook."
                        };
                }
            }
            catch (System.Xml.XmlException)
            {
                // Malformed XML — let the normal open path surface corrupt_file.
                return;
            }
        }
    }

    // The native zip-OOXML extensions officecli opens directly. Macro-enabled
    // variants (.docm/.xlsm/.pptm) map to the SAME handler as their macro-free
    // sibling: the Open XML SDK identifies the document by content-type and
    // round-trips the vbaProject part untouched on Save, so open + in-place
    // edit preserves macros. This gate governs OPEN only — dump / create /
    // merge keep the macro-free whitelist, so no "rebuild into a new file" path
    // can drop a vbaProject (a deliberate safety boundary, not an omission).
    internal static bool IsNativeOoxml(string ext) =>
        ext is ".docx" or ".xlsx" or ".pptx" or ".docm" or ".xlsm" or ".pptm";

    private static IDocumentHandler OpenHandler(string filePath, string ext, bool editable)
    {
        return ext switch
        {
            ".docx" or ".docm" => new WordHandler(filePath, editable),
            ".xlsx" or ".xlsm" => new ExcelHandler(filePath, editable),
            ".pptx" or ".pptm" => new PowerPointHandler(filePath, editable),
            _ => throw new ArgumentOutOfRangeException(nameof(ext))
        };
    }

    private static bool IsEncodingException(Exception ex)
    {
        // The exception may be thrown directly or wrapped inside another exception
        for (var e = ex; e != null; e = e.InnerException)
        {
            if (e.Message.Contains("Encoding format is not supported", StringComparison.OrdinalIgnoreCase))
                return true;
        }
        return false;
    }

    private static bool IsDanglingPartException(Exception ex)
    {
        for (var e = ex; e != null; e = e.InnerException)
        {
            if (e.Message.Contains("doesn't exist in the package", StringComparison.OrdinalIgnoreCase)
                || e.Message.Contains("Specified part does not exist", StringComparison.OrdinalIgnoreCase))
                return true;
        }
        return false;
    }

    private static readonly System.Xml.Linq.XNamespace RelsNs =
        "http://schemas.openxmlformats.org/package/2006/relationships";

    /// <summary>
    /// Base directory a .rels file's relative targets resolve against:
    /// "x/_rels/y.xml.rels" -> "x"; the root "_rels/.rels" -> "".
    /// </summary>
    private static string RelsBaseDir(string relsEntryName)
    {
        var relsDir = (Path.GetDirectoryName(relsEntryName) ?? "").Replace('\\', '/');
        return relsDir.EndsWith("_rels", StringComparison.OrdinalIgnoreCase)
            ? relsDir.Substring(0, relsDir.Length - "_rels".Length).TrimEnd('/')
            : relsDir;
    }

    /// <summary>
    /// Resolve a relationship Target (relative or root-absolute) into a
    /// normalized package-internal part name, or null when the relationship is
    /// External or has no usable Target.
    /// </summary>
    private static string? ResolveInternalRelTarget(System.Xml.Linq.XElement rel, string baseDir)
    {
        // Hyperlink targets are URI references, not package parts. Excel can
        // store a drawing hyperlink such as "#Sheet1!A1" in drawingN.xml.rels
        // without TargetMode="External". Treating that target as an OPC part
        // makes the dangling-rel repair delete the relationship while leaving
        // <a:hlinkClick r:id="..."> behind, and Excel then repairs drawingN.xml.
        var relationshipType = (string?)rel.Attribute("Type");
        if (relationshipType?.EndsWith("/hyperlink", StringComparison.OrdinalIgnoreCase) == true)
            return null;

        if (string.Equals((string?)rel.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase))
            return null;
        var target = (string?)rel.Attribute("Target");
        if (string.IsNullOrEmpty(target)) return null;
        if (target.StartsWith("#", StringComparison.Ordinal)) return null;

        // A non-hyperlink internal relationship may legally carry a fragment;
        // only the URI path identifies the package part.
        var fragmentIndex = target.IndexOf('#');
        if (fragmentIndex >= 0)
            target = target.Substring(0, fragmentIndex);
        if (target.Length == 0) return null;

        var resolved = target.StartsWith("/")
            ? target.TrimStart('/')
            : (baseDir.Length > 0 ? baseDir + "/" + target : target);
        var segs = new List<string>();
        foreach (var seg in resolved.Split('/'))
        {
            if (seg == "..") { if (segs.Count > 0) segs.RemoveAt(segs.Count - 1); }
            else if (seg != "." && seg.Length > 0) segs.Add(seg);
        }
        return string.Join("/", segs);
    }

    /// <summary>
    /// Read-only scan: does the package contain any internal relationship whose
    /// target part is absent from the package? Used to gate the (mutating)
    /// in-place repair so clean files are never rewritten. Returns false on any
    /// read/parse error — the normal open path then surfaces the real problem.
    /// </summary>
    private static bool HasDanglingInternalRels(string filePath)
    {
        try
        {
            using var zip = ZipFile.OpenRead(filePath);
            var names = new HashSet<string>(zip.Entries.Select(e => e.FullName), StringComparer.OrdinalIgnoreCase);
            foreach (var entry in zip.Entries)
            {
                if (!entry.FullName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)) continue;
                string content;
                using (var reader = new StreamReader(entry.Open(), Encoding.UTF8))
                    content = reader.ReadToEnd();
                System.Xml.Linq.XDocument xdoc;
                try { xdoc = System.Xml.Linq.XDocument.Parse(content); }
                catch { continue; }
                if (xdoc.Root is null) continue;
                var baseDir = RelsBaseDir(entry.FullName);
                foreach (var rel in xdoc.Root.Elements(RelsNs + "Relationship"))
                {
                    var resolved = ResolveInternalRelTarget(rel, baseDir);
                    if (resolved != null && !names.Contains(resolved))
                        return true;
                }
            }
        }
        catch { return false; }
        return false;
    }

    /// <summary>
    /// Remove internal (non-External) relationships whose target part is
    /// missing from the package. Word/PowerPoint tolerate such dangling rels;
    /// the SDK refuses to open (or crashes mid-traversal on) the file. Only
    /// .rels entries are touched, and only the dangling Relationship nodes are
    /// dropped.
    /// </summary>
    /// <summary>
    /// Copy the source file to a throwaway temp with the same extension, for the
    /// read-only repair path. The in-place repair functions
    /// (<see cref="StripDanglingPackageRels"/>, <see cref="FixXmlEncoding"/>)
    /// then run on the copy so the caller's file stays byte-identical.
    /// </summary>
    private static string CreateReadOnlyRepairCopy(string filePath)
    {
        var temp = Path.Combine(
            Path.GetTempPath(),
            $"ocli_ro_{Guid.NewGuid():N}{Path.GetExtension(filePath)}");
        File.Copy(filePath, temp, overwrite: true);
        return temp;
    }

    private static readonly System.Collections.Concurrent.ConcurrentBag<string> _readOnlyRepairTemps = new();
    private static int _readOnlyRepairCleanupHooked;

    /// <summary>
    /// Track a read-only repair copy for deletion at process exit. The concrete
    /// handler keeps the temp file open for its lifetime (Word/PPT lazy-load
    /// parts) and the codebase relies on <c>handler is ExcelHandler</c>-style
    /// concrete-type checks throughout, so a disposing decorator is not viable.
    /// A one-shot CLI command exits right after the read, cleaning the temp
    /// immediately; a resident is bound to a single file (one temp at most).
    /// The source file is never touched either way.
    /// </summary>
    private static void RegisterReadOnlyRepairTemp(string tempPath)
    {
        _readOnlyRepairTemps.Add(tempPath);
        if (System.Threading.Interlocked.Exchange(ref _readOnlyRepairCleanupHooked, 1) == 0)
        {
            AppDomain.CurrentDomain.ProcessExit += (_, _) =>
            {
                foreach (var t in _readOnlyRepairTemps)
                    try { File.Delete(t); } catch { /* ages out of TEMP */ }
            };
        }
    }

    private static List<(string Part, string RelId, string Target)> StripDanglingPackageRels(string filePath)
    {
        var stripped = new List<(string, string, string)>();
        using var zip = ZipFile.Open(filePath, ZipArchiveMode.Update);
        var names = new HashSet<string>(zip.Entries.Select(e => e.FullName), StringComparer.OrdinalIgnoreCase);
        foreach (var entry in zip.Entries.ToList())
        {
            if (!entry.FullName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)) continue;
            string content;
            using (var reader = new StreamReader(entry.Open(), Encoding.UTF8))
                content = reader.ReadToEnd();

            System.Xml.Linq.XDocument xdoc;
            try { xdoc = System.Xml.Linq.XDocument.Parse(content); }
            catch { continue; }
            var baseDir = RelsBaseDir(entry.FullName);
            bool changed = false;
            foreach (var rel in xdoc.Root!.Elements(RelsNs + "Relationship").ToList())
            {
                var resolved = ResolveInternalRelTarget(rel, baseDir);
                if (resolved != null && !names.Contains(resolved))
                {
                    // "x/_rels/y.xml.rels" belongs to part "x/y.xml"
                    var owner = Path.GetFileNameWithoutExtension(entry.FullName);
                    stripped.Add((baseDir.Length > 0 ? $"{baseDir}/{owner}" : owner,
                        (string?)rel.Attribute("Id") ?? "", resolved));
                    rel.Remove();
                    changed = true;
                }
            }
            if (!changed) continue;
            entry.Delete();
            var newEntry = zip.CreateEntry(entry.FullName, CompressionLevel.Optimal);
            using var writer = new StreamWriter(newEntry.Open(), new UTF8Encoding(false));
            writer.Write(xdoc.Declaration != null
                ? xdoc.Declaration + xdoc.ToString(System.Xml.Linq.SaveOptions.DisableFormatting)
                : xdoc.ToString(System.Xml.Linq.SaveOptions.DisableFormatting));
        }
        return stripped;
    }

    /// <summary>
    /// Rewrite XML declarations inside an OOXML package that use unsupported encodings
    /// (e.g. encoding="ascii") to encoding="UTF-8".
    /// </summary>
    private static void FixXmlEncoding(string filePath)
    {
        using var zip = ZipFile.Open(filePath, ZipArchiveMode.Update);
        foreach (var entry in zip.Entries.ToList())
        {
            if (!entry.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) &&
                !entry.FullName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
                continue;

            string content;
            using (var reader = new StreamReader(entry.Open(), Encoding.UTF8))
                content = reader.ReadToEnd();

            // Match <?xml ... encoding="xxx" ?> and replace non-standard encodings
            var fixed_ = Regex.Replace(content,
                @"(<\?xml\b[^?]*?\bencoding\s*=\s*"")(?!UTF-8|utf-8|UTF-16|utf-16)[^""]*("")",
                "${1}UTF-8${2}");

            if (fixed_ == content) continue;

            // Rewrite the entry
            entry.Delete();
            var newEntry = zip.CreateEntry(entry.FullName, CompressionLevel.Optimal);
            using var writer = new StreamWriter(newEntry.Open(), new UTF8Encoding(false));
            writer.Write(fixed_);
        }
    }
}
