// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

using System.CommandLine;
using OfficeCli.Core;
using OfficeCli.Handlers;
using OfficeCli.Help;

namespace OfficeCli;

static partial class CommandBuilder
{
    private static Command BuildAddCommand(Option<bool> jsonOption)
    {
        var addFileArg = new Argument<FileInfo>("file") { Description = "Office document path (required even with open/close mode)" };
        var addParentPathArg = new Argument<string>("parent")
        {
            Description = "Parent DOM path. Conventions per handler: docx uses /body (or /body/p[N] for nested adds); xlsx uses /Sheet1 (or any sheet name); pptx slide uses '/' (slides hang off the presentation root), pptx shape uses /slide[N]. Wrap paths containing brackets in single quotes for zsh: '/slide[1]'."
        };
        var addTypeOpt = new Option<string>("--type") { Description = "Element type to add (e.g. paragraph, run, table, sheet, row, cell, slide, shape, picture, diagram/flowchart, ole, video)" };
        var addFromOpt = new Option<string?>("--from") { Description = "Copy from an existing element path (e.g. /slide[1]/shape[2])" };
        var addIndexOpt = new Option<int?>("--index")
        {
            Description = "Insert position (0-based). If omitted, appends to end",
            // Strict parser: reject trailing/leading whitespace so "3 " doesn't
            // silently succeed while "1.5"/"abc" cleanly error. Mirrors the
            // tight parse other invalid numeric inputs already get.
            CustomParser = ar =>
            {
                if (ar.Tokens.Count == 0) return null;
                var raw = ar.Tokens[0].Value;
                if (raw != raw.Trim() || !int.TryParse(raw, System.Globalization.NumberStyles.AllowLeadingSign, System.Globalization.CultureInfo.InvariantCulture, out var v))
                {
                    ar.AddError($"Cannot parse argument '{raw}' for option '--index' as expected type 'System.Nullable`1[System.Int32]'.");
                    return null;
                }
                return v;
            }
        };
        var addAfterOpt = new Option<string?>("--after") { Description = "Insert after the element at this path (e.g. p[@paraId=1A2B3C4D])" };
        var addBeforeOpt = new Option<string?>("--before") { Description = "Insert before the element at this path" };
        var addPropsOpt = new Option<string[]>("--prop") { Description = "Property to set (key=value, e.g. --prop src=image.png --prop width=6in)", AllowMultipleArgumentsPerToken = true };
        var forceOption = new Option<bool>("--force") { Description = "Force write even if document is protected" };

        var addCommand = new Command("add", "Add a new element to the document") { TreatUnmatchedTokensAsErrors = false };
        addCommand.Add(addFileArg);
        addCommand.Add(addParentPathArg);
        addCommand.Add(addTypeOpt);
        addCommand.Add(addFromOpt);
        addCommand.Add(addIndexOpt);
        addCommand.Add(addAfterOpt);
        addCommand.Add(addBeforeOpt);
        addCommand.Add(addPropsOpt);
        addCommand.Add(jsonOption);
        addCommand.Add(forceOption);

        addCommand.SetAction(result => { var json = result.GetValue(jsonOption); return SafeRun(() =>
        {
            // CONSISTENCY(numfmt-warning): see CommandBuilder.Set.cs — collect
            // Core-layer advisory warnings for the JSON envelope.
            if (json) OfficeCli.Core.WarningContext.Begin();
            var file = result.GetValue(addFileArg)!;
            var parentPath = MsysPathHint.Restore(result.GetValue(addParentPathArg)!)!;
            var type = result.GetValue(addTypeOpt);
            var from = MsysPathHint.Restore(result.GetValue(addFromOpt));
            var index = result.GetValue(addIndexOpt);
            var after = MsysPathHint.Restore(result.GetValue(addAfterOpt));
            var before = MsysPathHint.Restore(result.GetValue(addBeforeOpt));
            var props = result.GetValue(addPropsOpt);
            var force = result.GetValue(forceOption);

            // Validate mutual exclusivity of --index, --after, --before
            var posCount = (index.HasValue ? 1 : 0) + (after != null ? 1 : 0) + (before != null ? 1 : 0);
            if (posCount > 1)
                throw new OfficeCli.Core.CliException("--index, --after, and --before are mutually exclusive. Use only one.")
                {
                    Code = "invalid_argument",
                    Suggestion = "Use --index for positional insert, or --after/--before for anchor-based insert."
                };

            InsertPosition? position = index.HasValue ? InsertPosition.AtIndex(index.Value)
                : after != null ? InsertPosition.AfterElement(after)
                : before != null ? InsertPosition.BeforeElement(before)
                : null;
            bool hadWarnings = false;

            // Check document protection for .docx files
            if (!force && file.Extension.Equals(".docx", StringComparison.OrdinalIgnoreCase))
            {
                var protectionError = CheckDocxProtection(file.FullName, parentPath, json);
                if (protectionError != 0) return protectionError;
            }

            // Detect bare key=value positional arguments (missing --prop)
            var unmatchedKvWarnings = DetectUnmatchedKeyValues(result);
            if (unmatchedKvWarnings.Count > 0)
            {
                hadWarnings = true;
                if (json)
                {
                    var kvWarnings = unmatchedKvWarnings.Select(kv => new OfficeCli.Core.CliWarning
                    {
                        Message = $"Bare property '{kv}' ignored. Use --prop {kv}",
                        Code = "missing_prop_flag",
                        Suggestion = $"--prop {kv}"
                    }).ToList();
                    foreach (var w in kvWarnings)
                        OfficeCli.Core.WarningContext.Add(w.Message, w.Code, w.Suggestion);
                    Console.Error.WriteLine("WARNING: Properties specified without --prop flag.");
                }
                else
                {
                    foreach (var kv in unmatchedKvWarnings)
                        Console.Error.WriteLine($"WARNING: Bare property '{kv}' ignored. Did you mean: --prop {kv}");
                    Console.Error.WriteLine("Hint: Properties must be passed with --prop flag, e.g. officecli add <file> <parent> --type picture --prop src=image.png");
                }
            }

            // TreatUnmatchedTokensAsErrors=false exists so the bare key=value
            // warnings above can fire — but it also let a completely unknown
            // `--flag value` pair (e.g. `--at A2`) vanish silently with exit 0,
            // placing the element somewhere the caller did not intend. Any
            // remaining unmatched --option that DetectUnmatchedKeyValues did
            // not claim is a hard error, matching set/get behavior.
            RejectUnknownOptionTokens(result, unmatchedKvWarnings);

            if (string.IsNullOrEmpty(type) && string.IsNullOrEmpty(from))
            {
                throw new OfficeCli.Core.CliException("Either --type or --from must be specified.")
                {
                    Code = "missing_argument",
                    Suggestion = "Use --type to specify element type, or --from to copy an existing element.",
                    Help = "officecli add <file> <parent> --type <type> --prop src=<file>"
                };
            }

            // BUG(add-from-prop-silently-ignored): --from copies an existing
            // element verbatim and does not apply --prop overrides. Reject the
            // combination explicitly so users don't think their --prop took
            // effect. Workaround: copy first, then `set` the result path.
            if (!string.IsNullOrEmpty(from) && props != null && props.Length > 0)
            {
                throw new OfficeCli.Core.CliException("--prop cannot be combined with --from; use `set` on the copied path to modify properties.")
                {
                    Code = "invalid_argument",
                    Suggestion = "Run `add --from` first, then `set <new-path> --prop k=v` on the result."
                };
            }

            if (!string.IsNullOrEmpty(from))
            {
                // Copy from existing element
                if (TryResident(file.FullName, req =>
                {
                    req.Command = "add";
                    req.Args["parent"] = parentPath;
                    req.Args["from"] = from;
                    if (position?.Index.HasValue == true) req.Args["index"] = position.Index.Value.ToString();
                    if (position?.After != null) req.Args["after"] = position.After;
                    if (position?.Before != null) req.Args["before"] = position.Before;
                }, json) is {} rc) return rc != 0 ? rc : (hadWarnings ? 2 : 0);

                using var handler = DocumentHandlerFactory.Open(file.FullName, editable: true);
                using var deferredOut = OfficeCli.Core.DeferredStdout.Begin(handler); // #493: print only after the save lands
                var oldCount = (handler as OfficeCli.Handlers.PowerPointHandler)?.GetSlideCount() ?? 0;
                var resultPath = handler.CopyFrom(from, parentPath, position);
                var message = $"Copied to {resultPath}";
                if (json) Console.WriteLine(OutputFormatter.WrapEnvelopeText(message));
                else Console.WriteLine(message);
                if (parentPath == "/") NotifyWatchRoot(handler, file.FullName, oldCount);
                else NotifyWatch(handler, file.FullName, parentPath);
            }
            else
            {
                if (TryResident(file.FullName, req =>
                {
                    req.Command = "add";
                    req.Args["parent"] = parentPath;
                    req.Args["type"] = type!;
                    if (position?.Index.HasValue == true) req.Args["index"] = position.Index.Value.ToString();
                    if (position?.After != null) req.Args["after"] = position.After;
                    if (position?.Before != null) req.Args["before"] = position.Before;
                    req.Props = ParsePropsArray(props);
                }, json) is {} rc) return rc != 0 ? rc : (hadWarnings ? 2 : 0);

                // CONSISTENCY(prop-key-case): --prop keys are case-insensitive
                // so "SRC=x" and "src=x" both resolve to the same handler key.
                // Reuse ParsePropsArray so the inline and resident-server paths
                // stay in sync.
                var properties = ParsePropsArray(props);

                // ARCHITECTURE(handler-as-truth): the handler is the single
                // source of truth for "is this prop supported". We pass the
                // user's full prop dict through a TrackingPropertyDictionary
                // that records which keys the handler actually reads. Any
                // input key the handler never touches is reported as
                // unsupported_property afterwards. Replaces the old schema-
                // pre-filter that stripped legitimate aliases the handler
                // genuinely understood but the schema hadn't enumerated yet.
                // CONSISTENCY(schema-prop-validation): same approach mirrored
                // in ResidentServer.ExecuteAdd.
                var tracking = new OfficeCli.Core.TrackingPropertyDictionary(properties);
                using var handler = DocumentHandlerFactory.Open(file.FullName, editable: true);
                using var deferredOut = OfficeCli.Core.DeferredStdout.Begin(handler); // #493: print only after the save lands
                var oldCount = (handler as OfficeCli.Handlers.PowerPointHandler)?.GetSlideCount() ?? 0;
                var resultPath = handler.Add(parentPath, type!, position, tracking);
                var unsupported = tracking.UnusedKeys.ToList();
                // Merge handler-internal unsupported props (handlers that
                // iterate the dictionary via foreach can't surface unknowns
                // through tracking.UnusedKeys — the enumerator marks every
                // key as accessed by design, see
                // TrackingPropertyDictionary.cs:24-37. Those handlers write
                // bare unknown keys to LastAddUnsupportedProps instead, and
                // the ResidentServer path already merges this list — mirror
                // that here so the non-resident CLI path surfaces the same
                // warnings).
                if (handler is OfficeCli.Handlers.WordHandler wordAddH)
                    unsupported.AddRange(wordAddH.LastAddUnsupportedProps);
                var message = $"Added {type!.ToLowerInvariant()} at {resultPath}";
                var spatialLine = GetPptSpatialLine(handler, resultPath);
                var overlapNames = spatialLine != null ? CheckPositionOverlap(handler, resultPath) : new();
                var addWarnings = new List<OfficeCli.Core.CliWarning>();
                if (overlapNames.Count > 0)
                {
                    addWarnings.Add(new OfficeCli.Core.CliWarning
                    {
                        Message = $"Same position as {string.Join(", ", overlapNames)}",
                        Code = "position_overlap",
                        Suggestion = "Use --prop x=... y=... to set distinct positions"
                    });
                }
                var addOverflow = CheckTextOverflow(handler, resultPath);
                if (addOverflow != null)
                {
                    addWarnings.Add(new OfficeCli.Core.CliWarning
                    {
                        Message = addOverflow,
                        Code = "text_overflow",
                        Suggestion = "Increase shape height/width, reduce font size, or shorten text"
                    });
                }

                // Map suggestion scope off the handler type — same pattern as
                // CommandBuilder.Set.cs so Excel adds don't get PPT-only
                // suggestion noise.
                string? addSuggestionScope = handler switch
                {
                    OfficeCli.Handlers.ExcelHandler => "excel",
                    OfficeCli.Handlers.WordHandler => "word",
                    OfficeCli.Handlers.PowerPointHandler => "pptx",
                    _ => null,
                };
                foreach (var u in unsupported)
                {
                    var suggestion = SuggestPropertyScoped(u, addSuggestionScope);
                    addWarnings.Add(new OfficeCli.Core.CliWarning
                    {
                        Message = suggestion != null
                            ? $"Unsupported property: {u} (did you mean: {suggestion}?)"
                            : $"Unsupported property: {u}",
                        Code = "unsupported_property",
                        Suggestion = suggestion,
                    });
                }

                // Unrecognized LaTeX commands/environments from an equation
                // parse. Surfaced with the same UX as unsupported_property
                // (warning + JSON envelope + exit 2) — the equation is still
                // written (lenient accept), but the literal-text fallback is no
                // longer silent. CONSISTENCY: mirrored in ResidentServer.ExecuteAdd.
                var unrecognizedLatex = handler switch
                {
                    OfficeCli.Handlers.WordHandler wlx => wlx.LastUnrecognizedLatex,
                    OfficeCli.Handlers.PowerPointHandler plx => plx.LastUnrecognizedLatex,
                    _ => null,
                };
                if (unrecognizedLatex is { Count: > 0 })
                {
                    foreach (var tok in unrecognizedLatex)
                    {
                        addWarnings.Add(new OfficeCli.Core.CliWarning
                        {
                            Message = $"unrecognized_latex_command: {tok}",
                            Code = "unrecognized_latex_command",
                            Suggestion = "Check the command spelling; see https://katex.org/docs/supported.html for supported syntax.",
                        });
                    }
                }

                // Advisory warnings from the Word handler (e.g. unknown styleId
                // referenced as-is, unresolved styleName with spaces skipped).
                // These do NOT flip the exit code: the requested value was still
                // written (the styleId is stored as-is), so the mutation
                // succeeded — exit 0 with the warning on stderr, mirroring Set's
                // identical "style '…' not found — referenced as-is" path. Exit
                // is reserved for "the value did not get written" (unsupported
                // property below → 2; missing element → not_found).
                if (handler is OfficeCli.Handlers.WordHandler addWhWarn
                    && addWhWarn.LastAddWarnings.Count > 0)
                {
                    foreach (var w in addWhWarn.LastAddWarnings)
                    {
                        addWarnings.Add(new OfficeCli.Core.CliWarning
                        {
                            Message = w,
                            Code = "advisory",
                        });
                    }
                }

                if (json)
                {
                    Console.WriteLine(OutputFormatter.WrapEnvelopeText(
                        spatialLine != null ? $"{message}\n  {spatialLine}" : message,
                        addWarnings.Count > 0 ? addWarnings : null));
                }
                else
                {
                    Console.WriteLine(message);
                    if (spatialLine != null) Console.WriteLine($"  {spatialLine}");
                    foreach (var w in addWarnings)
                    {
                        if (w.Code == "unsupported_property") continue; // emitted as UNSUPPORTED line below
                        Console.Error.WriteLine($"  WARNING: {w.Message}");
                    }
                    if (unsupported.Count > 0)
                        Console.Error.WriteLine(FormatUnsupported(unsupported, addSuggestionScope));
                }
                if (parentPath == "/") NotifyWatchRoot(handler, file.FullName, oldCount);
                else NotifyWatch(handler, file.FullName, parentPath);

                if (unsupported.Count > 0) return 2;
                if (unrecognizedLatex is { Count: > 0 }) return 2;
            }

            return hadWarnings ? 2 : 0;
        }, json); });

        return addCommand;
    }

    private static Command BuildRemoveCommand(Option<bool> jsonOption)
    {
        var removeFileArg = new Argument<FileInfo>("file") { Description = "Office document path (required even with open/close mode)" };
        var removePathArg = new Argument<string>("path") { Description = "DOM path of the element to remove" };
        var shiftOption = new Option<string?>("--shift") {
            Description = "(Excel cell only) Shift surrounding cells to fill the gap: left | up. " +
                          "For full row/col delete with metadata adjustments, target the row/col path directly."
        };
        var removePropsOpt = new Option<string[]>("--prop") {
            Description = "Modifier property (key=value). --prop revision.author=<name> on a Word run, paragraph, table row or cell path records a tracked deletion instead of physically deleting.",
            AllowMultipleArgumentsPerToken = true,
        };

        var removeCommand = new Command("remove", "Remove an element from the document");
        removeCommand.Add(removeFileArg);
        removeCommand.Add(removePathArg);
        removeCommand.Add(shiftOption);
        removeCommand.Add(removePropsOpt);
        removeCommand.Add(jsonOption);

        removeCommand.SetAction(result => { var json = result.GetValue(jsonOption); return SafeRun(() =>
        {
            var file = result.GetValue(removeFileArg)!;
            var path = MsysPathHint.Restore(result.GetValue(removePathArg)!)!;
            var shift = result.GetValue(shiftOption);
            var props = result.GetValue(removePropsOpt);
            var parsedProps = (props != null && props.Length > 0) ? ParsePropsArray(props) : null;

            // Agent-safety: reject a bare unscoped selector (`run`, `shape[...]`) —
            // a bare `remove "run"` would delete every run. Allows `/`-scoped paths
            // and Excel `Sheet1!A1`. Runs before TryResident so the resident path
            // is guarded too.
            OfficeCli.Core.MutationSelectorGuard.EnsureScoped(path, "remove");

            if (TryResident(file.FullName, req =>
            {
                req.Command = "remove";
                req.Args["path"] = path;
                if (!string.IsNullOrEmpty(shift)) req.Args["shift"] = shift;
                if (parsedProps != null) req.Props = parsedProps;
            }, json) is {} rc) return rc;

            using var handler = DocumentHandlerFactory.Open(file.FullName, editable: true);
            using var deferredOut = OfficeCli.Core.DeferredStdout.Begin(handler); // #493: print only after the save lands
            var oldCount = (handler as OfficeCli.Handlers.PowerPointHandler)?.GetSlideCount() ?? 0;
            string? warning;
            if (!string.IsNullOrEmpty(shift))
            {
                if (handler is not OfficeCli.Handlers.ExcelHandler xlHandler)
                    throw new OfficeCli.Core.CliException(
                        "--shift is supported only for Excel cell paths (e.g. /Sheet1/B5).")
                    { Code = "invalid_argument" };
                warning = xlHandler.RemoveCellWithShift(path, shift);
            }
            else
            {
                warning = handler.Remove(path, parsedProps);
            }
            var message = $"Removed {path}";
            if (warning != null) message += $"\n{warning}";
            if (json) Console.WriteLine(OutputFormatter.WrapEnvelopeText(message));
            else Console.WriteLine(message);
            var slideNum = WatchMessage.ExtractSlideNum(path);
            if (slideNum > 0 && !path.Contains("/shape["))
                NotifyWatchRoot(handler, file.FullName, oldCount);
            else
                NotifyWatch(handler, file.FullName, path);
            return 0;
        }, json); });

        return removeCommand;
    }

    private static Command BuildMoveCommand(Option<bool> jsonOption)
    {
        var moveFileArg = new Argument<FileInfo>("file") { Description = "Office document path (required even with open/close mode)" };
        var movePathArg = new Argument<string>("path") { Description = "DOM path of the element to move" };
        var moveToOpt = new Option<string?>("--to") { Description = "Target parent path. If omitted, reorders within the current parent" };
        // Post-removal splice: the element is detached first and the index is
        // applied to what remains, so moving p[1] to index 2 in [P1,P2,P3,P4]
        // yields [P2,P3,P1,P4] — not "insert before the current p[3]". The
        // two readings only differ for backward moves; say it in the help.
        var moveIndexOpt = new Option<int?>("--index") { Description = "Insert position (0-based) among the remaining siblings after the element is detached — moving p[1] to --index 2 in [P1,P2,P3,P4] gives [P2,P3,P1,P4]. If omitted, appends to end" };
        var moveAfterOpt = new Option<string?>("--after") { Description = "Move after the element at this path" };
        var moveBeforeOpt = new Option<string?>("--before") { Description = "Move before the element at this path" };
        // --prop currently carries revision.author/date/id for the
        // run-level move-tracking branch in WordHandler. Other handlers
        // (xlsx/pptx) accept the option for parity but ignore the values.
        var movePropsOpt = new Option<string[]>("--prop") { Description = "Property to set on the move (e.g. --prop revision.author=Alice for tracked moves)", AllowMultipleArgumentsPerToken = true };

        var moveCommand = new Command("move", "Move an element to a new position or parent");
        moveCommand.Add(moveFileArg);
        moveCommand.Add(movePathArg);
        moveCommand.Add(moveToOpt);
        moveCommand.Add(moveIndexOpt);
        moveCommand.Add(moveAfterOpt);
        moveCommand.Add(moveBeforeOpt);
        moveCommand.Add(movePropsOpt);
        moveCommand.Add(jsonOption);

        moveCommand.SetAction(result => { var json = result.GetValue(jsonOption); return SafeRun(() =>
        {
            var file = result.GetValue(moveFileArg)!;
            var path = MsysPathHint.Restore(result.GetValue(movePathArg)!)!;
            var to = MsysPathHint.Restore(result.GetValue(moveToOpt));
            var index = result.GetValue(moveIndexOpt);
            var after = MsysPathHint.Restore(result.GetValue(moveAfterOpt));
            var before = MsysPathHint.Restore(result.GetValue(moveBeforeOpt));
            var props = result.GetValue(movePropsOpt);

            // Validate mutual exclusivity of --index, --after, --before
            var posCount = (index.HasValue ? 1 : 0) + (after != null ? 1 : 0) + (before != null ? 1 : 0);
            if (posCount > 1)
                throw new OfficeCli.Core.CliException("--index, --after, and --before are mutually exclusive. Use only one.")
                {
                    Code = "invalid_argument",
                    Suggestion = "Use --index for positional insert, or --after/--before for anchor-based insert."
                };

            InsertPosition? position = index.HasValue ? InsertPosition.AtIndex(index.Value)
                : after != null ? InsertPosition.AfterElement(after)
                : before != null ? InsertPosition.BeforeElement(before)
                : null;

            var moveProps = ParsePropsArray(props);

            if (TryResident(file.FullName, req =>
            {
                req.Command = "move";
                req.Args["path"] = path;
                if (to != null) req.Args["to"] = to;
                if (position?.Index.HasValue == true) req.Args["index"] = position.Index.Value.ToString();
                if (position?.After != null) req.Args["after"] = position.After;
                if (position?.Before != null) req.Args["before"] = position.Before;
                if (moveProps.Count > 0) req.Props = moveProps;
            }, json) is {} rc) return rc;

            using var handler = DocumentHandlerFactory.Open(file.FullName, editable: true);
            using var deferredOut = OfficeCli.Core.DeferredStdout.Begin(handler); // #493: print only after the save lands
            var resultPath = handler.Move(path, to, position, moveProps.Count > 0 ? moveProps : null);
            var message = $"Moved to {resultPath}";
            if (json) Console.WriteLine(OutputFormatter.WrapEnvelopeText(message));
            else Console.WriteLine(message);
            NotifyWatch(handler, file.FullName, path);
            return 0;
        }, json); });

        return moveCommand;
    }

    private static Command BuildSwapCommand(Option<bool> jsonOption)
    {
        var swapFileArg = new Argument<FileInfo>("file") { Description = "Office document path" };
        var swapPath1Arg = new Argument<string>("path1") { Description = "DOM path of the first element" };
        var swapPath2Arg = new Argument<string>("path2") { Description = "DOM path of the second element" };

        var swapCommand = new Command("swap", "Swap two elements in the document");
        swapCommand.Add(swapFileArg);
        swapCommand.Add(swapPath1Arg);
        swapCommand.Add(swapPath2Arg);
        swapCommand.Add(jsonOption);

        swapCommand.SetAction(result => { var json = result.GetValue(jsonOption); return SafeRun(() =>
        {
            var file = result.GetValue(swapFileArg)!;
            var path1 = MsysPathHint.Restore(result.GetValue(swapPath1Arg)!)!;
            var path2 = MsysPathHint.Restore(result.GetValue(swapPath2Arg)!)!;

            if (TryResident(file.FullName, req =>
            {
                req.Command = "swap";
                req.Args["path"] = path1;
                req.Args["to"] = path2;
            }, json) is {} rc) return rc;

            using var handler = DocumentHandlerFactory.Open(file.FullName, editable: true);
            using var deferredOut = OfficeCli.Core.DeferredStdout.Begin(handler); // #493: print only after the save lands
            var (p1, p2) = handler switch
            {
                OfficeCli.Handlers.PowerPointHandler ppt => ppt.Swap(path1, path2),
                OfficeCli.Handlers.WordHandler word => word.Swap(path1, path2),
                OfficeCli.Handlers.ExcelHandler excel => excel.Swap(path1, path2),
                _ => throw new InvalidOperationException("swap not supported for this document type")
            };
            var message = $"Swapped {p1} <-> {p2}";
            if (json) Console.WriteLine(OutputFormatter.WrapEnvelopeText(message));
            else Console.WriteLine(message);
            NotifyWatch(handler, file.FullName, path1);
            return 0;
        }, json); });

        return swapCommand;
    }
}
