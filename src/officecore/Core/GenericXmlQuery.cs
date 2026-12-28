// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;

namespace OfficeCli.Core;

/// <summary>
/// Generic XML-based query engine (Scheme B).
/// Traverses the OpenXML element tree matching by XML local name and attributes.
/// Used as a fallback when the element type is not recognized by handler-specific (Scheme A) logic.
/// </summary>
internal static class GenericXmlQuery
{
    /// <summary>
    /// Query an OpenXML element tree by XML local name and attribute filters.
    /// </summary>
    /// <param name="root">Root element to search within</param>
    /// <param name="elementName">XML local name to match (with optional namespace prefix like "a:ln")</param>
    /// <param name="attributes">Attribute filters: key=value pairs. Value prefixed with "!" means not-equal.</param>
    /// <param name="containsText">If set, only match elements whose InnerText contains this string</param>
    /// <returns>List of matching DocumentNode results</returns>
    public static List<DocumentNode> Query(OpenXmlElement root, string elementName,
        Dictionary<string, string> attributes, string? containsText)
    {
        var results = new List<DocumentNode>();

        // Parse namespace prefix if present (e.g., "a:ln" -> prefix="a", localName="ln")
        string? nsPrefix = null;
        string localName = elementName;
        var colonIdx = elementName.IndexOf(':');
        if (colonIdx > 0)
        {
            nsPrefix = elementName[..colonIdx];
            localName = elementName[(colonIdx + 1)..];
        }

        string? nsUri = null;
        if (nsPrefix != null)
        {
            CommonNamespaces.TryGetValue(nsPrefix, out nsUri);
        }

        Traverse(root, localName, nsUri, attributes, containsText, "", results,
            new Dictionary<string, int>(), 0);

        return results;
    }

    private static void Traverse(OpenXmlElement element, string targetLocalName,
        string? targetNsUri, Dictionary<string, string> attributes, string? containsText,
        string parentPath, List<DocumentNode> results,
        Dictionary<string, int> parentCounters, int depth)
    {
        // CONSISTENCY(dos-hardening): refuse pathologically deep nesting before
        // the recursion overflows the stack (an uncatchable crash that would
        // escape the top-level SafeRun handler). See DocumentLimits.
        DocumentLimits.EnsureDepth(depth);

        var elLocalName = element.LocalName;

        // Build counter key (namespace-qualified to avoid collisions)
        var counterKey = elLocalName;
        if (!parentCounters.ContainsKey(counterKey))
            parentCounters[counterKey] = 0;
        var idx = parentCounters[counterKey];
        parentCounters[counterKey] = idx + 1;

        // Stable-id segment for Word paragraphs (issue #259): every other
        // path emitter (Get echo, Add result, BuildParaPathSegment) prefers
        // p[@paraId=X] because positional indexes drift as soon as the
        // document is edited. Match that canonical form here so generic-
        // fallback query results compare and round-trip against Get output.
        // Sibling counters still advance positionally for all other elements;
        // pptx a:p is Drawing.Paragraph and xlsx has no w:p, so this only
        // ever fires for Word content.
        var segment = element is DocumentFormat.OpenXml.Wordprocessing.Paragraph wp
                      && !string.IsNullOrEmpty(wp.ParagraphId?.Value)
            ? $"{elLocalName}[@paraId={wp.ParagraphId.Value}]"
            : $"{elLocalName}[{idx + 1}]";
        var currentPath = $"{parentPath}/{segment}";

        // Check if this element matches
        if (MatchesElement(element, targetLocalName, targetNsUri, attributes, containsText))
        {
            results.Add(ElementToNode(element, currentPath));
        }

        // Recurse into children
        var childCounters = new Dictionary<string, int>();
        foreach (var child in element.ChildElements)
        {
            Traverse(child, targetLocalName, targetNsUri, attributes, containsText,
                currentPath, results, childCounters, depth + 1);
        }
    }

    private static bool MatchesElement(OpenXmlElement element, string targetLocalName,
        string? targetNsUri, Dictionary<string, string> attributes, string? containsText)
    {
        // Match local name
        if (!element.LocalName.Equals(targetLocalName, StringComparison.OrdinalIgnoreCase))
            return false;

        // Match namespace if specified
        if (targetNsUri != null && element.NamespaceUri != targetNsUri)
            return false;

        // Match attributes
        foreach (var (key, rawVal) in attributes)
        {
            if (key.StartsWith("__")) continue; // Skip internal pseudo-selectors

            bool negate = rawVal.StartsWith("!");
            var val = negate ? rawVal[1..] : rawVal;

            var actual = GetAttributeValue(element, key);

            bool matches = string.Equals(actual, val, StringComparison.OrdinalIgnoreCase);
            if (negate ? matches : !matches) return false;
        }

        // Match :contains
        if (containsText != null)
        {
            if (!element.InnerText.Contains(containsText, StringComparison.OrdinalIgnoreCase))
                return false;
        }

        return true;
    }

    /// <summary>
    /// Get attribute value from an element.
    /// First checks direct XML attributes, then checks child elements with a "val" attribute
    /// (common OpenXML pattern: e.g., w:jc w:val="center").
    /// </summary>
    public static string? GetAttributeValue(OpenXmlElement element, string attrName)
    {
        // 1. Check direct XML attributes (by local name)
        foreach (var attr in element.GetAttributes())
        {
            if (attr.LocalName.Equals(attrName, StringComparison.OrdinalIgnoreCase))
                return attr.Value;
        }

        // 2. Check child element val pattern: <child val="..."/>
        foreach (var child in element.ChildElements)
        {
            if (child.LocalName.Equals(attrName, StringComparison.OrdinalIgnoreCase))
            {
                // Look for "val" attribute on this child
                foreach (var attr in child.GetAttributes())
                {
                    if (attr.LocalName.Equals("val", StringComparison.OrdinalIgnoreCase))
                        return attr.Value;
                }
                // If child exists but has no val, return its InnerText
                if (!string.IsNullOrEmpty(child.InnerText))
                    return child.InnerText;
                return ""; // Child exists but empty
            }
        }

        return null;
    }

    /// <summary>
    /// Convert any OpenXmlElement to a DocumentNode with attributes, text, and optional child recursion.
    /// </summary>
    public static DocumentNode ElementToNode(OpenXmlElement element, string path, int depth = 0)
    {
        var node = new DocumentNode
        {
            Path = path,
            Type = element.LocalName,
            ChildCount = element.ChildElements.Count
        };

        // Set text
        var innerText = element.InnerText;
        if (!string.IsNullOrEmpty(innerText))
        {
            node.Text = innerText.Length > 200 ? innerText[..200] + "..." : innerText;
        }

        // Preview: show XML snippet if no meaningful text
        if (string.IsNullOrEmpty(innerText))
        {
            var outerXml = element.OuterXml;
            node.Preview = outerXml.Length > 200 ? outerXml[..200] + "..." : outerXml;
        }

        // Populate Format with all direct XML attributes
        foreach (var attr in element.GetAttributes())
        {
            node.Format[attr.LocalName] = attr.Value;
        }

        // Also include child element val attributes (common OpenXML pattern)
        foreach (var child in element.ChildElements)
        {
            if (child.ChildElements.Count == 0)
            {
                foreach (var attr in child.GetAttributes())
                {
                    if (attr.LocalName.Equals("val", StringComparison.OrdinalIgnoreCase))
                    {
                        node.Format[$"{child.LocalName}"] = attr.Value;
                        break;
                    }
                }
            }
        }

        // Recurse children if depth > 0
        if (depth > 0)
        {
            var typeCounters = new Dictionary<string, int>();
            foreach (var child in element.ChildElements)
            {
                var name = child.LocalName;
                typeCounters.TryGetValue(name, out int idx);
                node.Children.Add(ElementToNode(child, $"{path}/{name}[{idx + 1}]", depth - 1));
                typeCounters[name] = idx + 1;
            }
        }

        return node;
    }

    /// <summary>
    /// Parse a path string like "a/b[1]/c[2]" into segments of (Name, Index).
    /// Index is 1-based. If no index specified, Index is null.
    /// </summary>
    public static List<(string Name, int? Index)> ParsePathSegments(string path)
    {
        var segments = new List<(string Name, int? Index)>();
        foreach (var part in path.Trim('/').Split('/'))
        {
            if (string.IsNullOrEmpty(part)) continue;
            var bracketIdx = part.IndexOf('[');
            if (bracketIdx >= 0)
            {
                // BUG-R36-01 fix: when ']' is missing (e.g. "slide[") the expression
                // part[(bracketIdx+1)..^1] produces a negative-length range crash.
                // Detect and reject unclosed brackets with a clean ArgumentException.
                var closingIdx = part.IndexOf(']', bracketIdx + 1);
                if (closingIdx < 0)
                    throw new ArgumentException($"Malformed path segment '{part}'. Bracket '[' is not closed. Expected format: name[index] or name[@attr=value].");
                var name = PathAliases.Resolve(part[..bracketIdx]);
                var indexStr = part[(bracketIdx + 1)..^1];
                if (!int.TryParse(indexStr, out var idx))
                    // A predicate in the index slot (row[Score>0], row[not(V)])
                    // means the caller reached the single-node path navigator
                    // with a FILTER. get is one-node-by-path by contract;
                    // point at the verbs that run the selector engine.
                    throw new ArgumentException(AttributeFilter.IsContentFilterPath($"[{indexStr}]")
                        ? $"'{part}' is a predicate, but this verb navigates by position and expects a numeric index (e.g. {part[..part.IndexOf('[')]}[2]). Predicates work on 'query' (read) and 'set'/'remove' (mutate matched elements)."
                        : $"Invalid path index '{indexStr}' in segment '{part}'. Expected a numeric index.");
                if (idx < 1)
                    throw new ArgumentException($"Invalid path index '{idx}' in segment '{part}'. Index must be >= 1.");
                segments.Add((name, idx));
            }
            else
            {
                segments.Add((PathAliases.Resolve(part), null));
            }
        }
        return segments;
    }

    /// <summary>
    /// Navigate an OpenXML element tree by path segments (localName + optional 1-based index).
    /// Returns null if any segment cannot be resolved.
    /// </summary>
    public static OpenXmlElement? NavigateByPath(OpenXmlElement root, IReadOnlyList<(string Name, int? Index)> segments)
    {
        OpenXmlElement? current = root;
        foreach (var seg in segments)
        {
            if (current == null) return null;
            var children = current.ChildElements
                .Where(e => e.LocalName.Equals(seg.Name, StringComparison.OrdinalIgnoreCase));
            current = seg.Index.HasValue
                ? children.ElementAtOrDefault(seg.Index.Value - 1)
                : children.FirstOrDefault();
        }
        return current;
    }

    /// <summary>
    /// Generic attribute/property setting on an OpenXML element.
    /// Tries: 1) direct XML attribute, 2) existing child element with val attribute,
    /// 3) create new typed child element via SDK (validates against OpenXML schema).
    /// Returns true if the property was set, false if unsupported.
    /// </summary>
    public static bool SetGenericAttribute(OpenXmlElement element, string key, string value)
    {
        // 1. Check direct XML attributes
        foreach (var attr in element.GetAttributes())
        {
            if (attr.LocalName.Equals(key, StringComparison.OrdinalIgnoreCase))
            {
                element.SetAttribute(new OpenXmlAttribute(attr.Prefix, attr.LocalName, attr.NamespaceUri, value));
                return true;
            }
        }

        // 2. Check existing child element with val pattern
        foreach (var child in element.ChildElements)
        {
            if (child.LocalName.Equals(key, StringComparison.OrdinalIgnoreCase))
            {
                foreach (var attr in child.GetAttributes())
                {
                    if (attr.LocalName.Equals("val", StringComparison.OrdinalIgnoreCase))
                    {
                        child.SetAttribute(new OpenXmlAttribute(attr.Prefix, "val", attr.NamespaceUri, value));
                        return true;
                    }
                }
                if (child.ChildElements.Count == 0)
                {
                    child.InnerXml = System.Security.SecurityElement.Escape(value);
                    return true;
                }
                return false;
            }
        }

        // 3. Try creating a new typed child via SDK's type system.
        //    Clone parent (empty), set InnerXml with the new child — SDK will parse it
        //    as a typed element if valid, or OpenXmlUnknownElement if not.
        return TryCreateTypedChild(element, key, value);
    }

    /// <summary>
    /// Try to create and append a typed child element to a parent element.
    /// Uses the SDK's XML parsing to validate: clones the parent (empty), injects
    /// a child XML fragment, checks if the SDK recognizes it as a typed element with Val property.
    /// </summary>
    [System.Diagnostics.CodeAnalysis.UnconditionalSuppressMessage("Trimming", "IL2075",
        Justification = "Probing for a SDK-generated 'Val' property by name. OpenXml typed-element classes are referenced elsewhere and preserved by the trimmer; if trimmed away, the probe simply returns null and the caller falls through.")]
    public static bool TryCreateTypedChild(OpenXmlElement parent, string key, string value)
    {
        var nsUri = parent.NamespaceUri;
        var prefix = parent.Prefix;
        if (string.IsNullOrEmpty(nsUri) || string.IsNullOrEmpty(prefix))
            return false;

        // An on/off element (w:b, w:i, w:cs, w:kinsoku, …) takes a boolean and
        // nothing else. The SDK's typed binding is lenient and would carry any
        // string into w:val, giving a document the schema rejects; refuse the
        // value here with the message the curated boolean properties use.
        if (IsOnOffTyped(parent, key) && !IsBooleanToken(value))
            throw new ArgumentException(
                $"Invalid boolean value: '{value}'. Expected true/false, yes/no, 1/0, or on/off.");

        try
        {
            // Normalize boolean inputs to OOXML canonical "1"/"0" for typed
            // ST_OnOff elements (w:kinsoku, w:snapToGrid, w:wordWrap,
            // w:autoSpaceDE, w:bidi, etc.). The SDK parses "true"/"false"
            // correctly and Word renders either way, but strict
            // schema validators expect "1"/"0" and most reference docs emit
            // that canonical form. Detect by probing if the typed element's
            // Val property is OnOffValue / TrueFalseValue / similar.
            value = NormalizeOnOffIfTyped(parent, key, value);
            var escapedVal = System.Security.SecurityElement.Escape(value);
            // OOXML attribute namespace handling differs by schema:
            //   - WordprocessingML: attributeFormDefault="qualified" → w:val
            //   - SpreadsheetML / DrawingML / PresentationML:
            //     attributeFormDefault="unqualified" → plain val (no prefix)
            // Writing prefix:val to an unqualified-attribute schema produces a
            // foreign extension attribute that schema validation rejects
            // ("attribute 'x:val' is not declared", "required attribute 'val'
            // is missing"). Probe unqualified first; if the SDK didn't bind it
            // to the typed Val property (Word case), retry with the prefix.
            var newChild = ProbeTypedValChild(parent, prefix, nsUri, key, escapedVal, qualifiedVal: false)
                ?? ProbeTypedValChild(parent, prefix, nsUri, key, escapedVal, qualifiedVal: true);
            if (newChild == null)
                return false;

            // Schema-aware AddChild rejects elements that don't belong in this
            // parent (e.g. w:snapToGrid in rPr — it's pPr-only). On rejection,
            // return false so the caller can try a different container; do NOT
            // fall back to AppendChild, which bypasses schema and produces
            // invalid XML in the wrong parent.
            if (parent is OpenXmlCompositeElement composite)
            {
                if (!composite.AddChild(newChild, throwOnError: false))
                    return false;
            }
            else
            {
                parent.AppendChild(newChild);
            }

            // Only after AddChild succeeded: remove any older instance the
            // curated reader didn't notice. Doing this earlier would damage
            // existing data on a probe that ultimately fails.
            var existing = parent.ChildElements.FirstOrDefault(e =>
                e.LocalName == key && !ReferenceEquals(e, newChild));
            existing?.Remove();
            // AddChild/AppendChild append; hoist the new child to its
            // schema-correct slot so strict consumers don't reject e.g.
            // <w:kern> after <w:sz> in rPr. Existing children are untouched.
            SchemaOrder.Place(parent, newChild);
            return true;
        }
        catch
        {
            return false;
        }
    }

    // OOXML boolean (ST_OnOff) values: canonical is "1"/"0". SDK accepts
    // "true"/"false"/"on"/"off"/"yes"/"no" but emits whatever was input.
    // Normalize so the typed-child writer emits canonical "1"/"0" instead
    // of leaking the user's input form to disk.
    [System.Diagnostics.CodeAnalysis.UnconditionalSuppressMessage("Trimming", "IL2075",
        Justification = "Probing for SDK-generated 'Val' property type. Same justification as TryCreateTypedChild.")]
    private static string NormalizeOnOffIfTyped(OpenXmlElement parent, string key, string value)
    {
        // Cheap guard: only normalize when value is one of the boolean spellings
        // we know about. Anything else (numbers, enums, strings) passes through.
        var v = value.Trim();
        bool? truthy = v.ToLowerInvariant() switch
        {
            "1" or "true" or "on" or "yes" => true,
            "0" or "false" or "off" or "no" => false,
            _ => null,
        };
        if (truthy == null) return value;

        // Probe the typed Val property type. Bail out cheaply on anything
        // that doesn't smell like an SDK OnOff wrapper (StringValue / Int32Value
        // / enum types stay as-is).
        var nsUri  = parent.NamespaceUri;
        var prefix = parent.Prefix;
        if (string.IsNullOrEmpty(nsUri) || string.IsNullOrEmpty(prefix)) return value;
        try
        {
            var tempElement = parent.CloneNode(false);
            tempElement.InnerXml = $"<{prefix}:{key} xmlns:{prefix}=\"{nsUri}\" {prefix}:val=\"1\"/>";
            var newChild = tempElement.FirstChild;
            if (newChild is null or OpenXmlUnknownElement) return value;
            var valProp = newChild.GetType().GetProperty("Val");
            if (valProp == null) return value;
            // OnOffValue / TrueFalseValue / TrueFalseBlankValue all live in
            // DocumentFormat.OpenXml namespace. Match by name to avoid hard
            // dependency on a single nullable wrapper.
            var typeName = (Nullable.GetUnderlyingType(valProp.PropertyType) ?? valProp.PropertyType).Name;
            if (typeName is "OnOffValue" or "TrueFalseValue" or "TrueFalseBlankValue")
                return truthy.Value ? "1" : "0";
        }
        catch
        {
            // Probe failure → preserve original (best-effort normalization).
        }
        return value;
    }

    private static bool IsBooleanToken(string value) => value.Trim().ToLowerInvariant()
        is "1" or "true" or "on" or "yes" or "0" or "false" or "off" or "no";

    [System.Diagnostics.CodeAnalysis.UnconditionalSuppressMessage("Trimming", "IL2075",
        Justification = "Probing for SDK-generated 'Val' property type. Same justification as TryCreateTypedChild.")]
    private static bool IsOnOffTyped(OpenXmlElement parent, string key)
    {
        var nsUri = parent.NamespaceUri;
        var prefix = parent.Prefix;
        if (string.IsNullOrEmpty(nsUri) || string.IsNullOrEmpty(prefix)) return false;
        // The key becomes an element name below; anything that is not a plain
        // name cannot be an on/off element.
        if (key.Length == 0 || !key.All(c => char.IsLetterOrDigit(c) || c == '_')) return false;
        try
        {
            var tempElement = parent.CloneNode(false);
            tempElement.InnerXml = $"<{prefix}:{key} xmlns:{prefix}=\"{nsUri}\" {prefix}:val=\"1\"/>";
            var newChild = tempElement.FirstChild;
            if (newChild is null or OpenXmlUnknownElement) return false;
            var valProp = newChild.GetType().GetProperty("Val");
            if (valProp == null) return false;
            return (Nullable.GetUnderlyingType(valProp.PropertyType) ?? valProp.PropertyType).Name == "OnOffValue";
        }
        catch { return false; }
    }

    // Build a candidate child via SDK InnerXml parse, return it only if the
    // SDK recognized the element AND populated its typed Val property (i.e.
    // bound the val attribute to the schema). A non-null Val proves the
    // attribute namespace matched the schema; null means SDK kept val as a
    // foreign extension attribute, which would later fail schema validation.
    [System.Diagnostics.CodeAnalysis.UnconditionalSuppressMessage("Trimming", "IL2075",
        Justification = "Probing for SDK-generated 'Val' property by name. Same justification as TryCreateTypedChild.")]
    private static OpenXmlElement? ProbeTypedValChild(OpenXmlElement parent, string prefix, string nsUri,
        string key, string escapedVal, bool qualifiedVal)
    {
        var valAttr = qualifiedVal ? $"{prefix}:val" : "val";
        var tempElement = parent.CloneNode(false);
        tempElement.InnerXml = $"<{prefix}:{key} xmlns:{prefix}=\"{nsUri}\" {valAttr}=\"{escapedVal}\"/>";
        var newChild = tempElement.FirstChild?.CloneNode(true);
        if (newChild == null || newChild is OpenXmlUnknownElement)
            return null;
        // Schema check: only accept "scalar val" typed elements — those that
        // expose a typed Val property. Composite types (w:tabs, w:rFonts,
        // w:ind, w:spacing, w:numPr, ...) have no Val property; they'd
        // otherwise accept the fabricated val= as an unknown extension
        // attribute and silently produce invalid XML.
        var valProp = newChild.GetType().GetProperty("Val");
        if (valProp == null)
            return null;
        // Reject if SDK did not bind val to the typed property — either the
        // attribute landed in the wrong namespace for this schema, or the
        // value failed enum/format parsing. Either way, the caller's retry
        // (or fall-through) is preferable to writing a child whose val will
        // be serialized as a foreign attribute and rejected by validation.
        if (valProp.GetValue(newChild) == null)
            return null;

        // BUG-R9A(BUG2): the SDK's typed-val binding is LENIENT — a numeric
        // Val (UInt32Value, e.g. w:fitText/@w:val which is ST_DecimalNumber)
        // happily holds the raw string "true", so valProp.GetValue is non-null
        // even though the attribute is schema-invalid (validation later rejects
        // "'true' is not a valid 'UInt32'"). Boolean tokens are only legitimate
        // on boolean wrapper Val types, and those have already been normalized
        // to "1"/"0" upstream (NormalizeOnOffIfTyped) before reaching this
        // probe — so a "true"/"false" token still present here against a
        // non-boolean Val type is exactly the bad bool→non-bool coercion.
        // Reject it so the caller surfaces an UNSUPPORTED/invalid-value message
        // instead of silently writing schema-invalid XML. Numeric values
        // (fitText=2000) and real boolean toggles are unaffected.
        var trimmedVal = escapedVal.Trim();
        if ((trimmedVal.Equals("true", StringComparison.OrdinalIgnoreCase)
             || trimmedVal.Equals("false", StringComparison.OrdinalIgnoreCase)))
        {
            var valTypeName = (Nullable.GetUnderlyingType(valProp.PropertyType)
                ?? valProp.PropertyType).Name;
            if (valTypeName is not ("OnOffValue" or "TrueFalseValue" or "TrueFalseBlankValue"))
                return null;
        }
        return newChild;
    }

    /// <summary>
    /// Try to create a new typed child element under a parent, then set multiple properties on it.
    /// Used as the generic fallback for the "add" command when the element type is not recognized
    /// by handler-specific logic. The element is created via SDK's XML parsing (same technique as
    /// TryCreateTypedChild) but without requiring a "val" attribute — properties are set individually
    /// via SetGenericAttribute after creation.
    /// Returns the created element, or null if the SDK does not recognize the type.
    /// </summary>
    public static OpenXmlElement? TryCreateTypedElement(OpenXmlElement parent, string elementName,
        Dictionary<string, string> properties, int? index = null)
    {
        // Support namespace prefix (e.g., "a:solidFill" → prefix="a", localName="solidFill")
        string prefix;
        string localName;
        string nsUri;
        var colonIdx = elementName.IndexOf(':');
        if (colonIdx > 0)
        {
            var nsPrefix = elementName[..colonIdx];
            localName = elementName[(colonIdx + 1)..];
            if (!CommonNamespaces.TryGetValue(nsPrefix, out var resolvedUri))
                return null;
            prefix = nsPrefix;
            nsUri = resolvedUri;
        }
        else
        {
            // Default: use parent's namespace
            nsUri = parent.NamespaceUri;
            prefix = parent.Prefix;
            localName = elementName;
        }

        if (string.IsNullOrEmpty(nsUri) || string.IsNullOrEmpty(prefix))
            return null;

        try
        {
            // Build XML fragment with properties as attributes, so SDK parses them together
            var attrXml = new System.Text.StringBuilder();
            var declaredPrefixes = new HashSet<string> { prefix }; // element prefix already declared
            foreach (var (key, value) in properties)
            {
                var escapedVal = System.Security.SecurityElement.Escape(value);
                // Support namespace-prefixed attributes (e.g., "r:embed", "w:val")
                if (key.Contains(':'))
                {
                    var kColonIdx = key.IndexOf(':');
                    var attrPrefix = key[..kColonIdx];
                    var attrLocal = key[(kColonIdx + 1)..];
                    if (CommonNamespaces.TryGetValue(attrPrefix, out var attrNsUri))
                    {
                        attrXml.Append($" {attrPrefix}:{attrLocal}=\"{escapedVal}\"");
                        if (declaredPrefixes.Add(attrPrefix))
                            attrXml.Append($" xmlns:{attrPrefix}=\"{attrNsUri}\"");
                    }
                }
                else
                {
                    attrXml.Append($" {key}=\"{escapedVal}\"");
                }
            }

            var tempParent = parent.CloneNode(false);
            tempParent.InnerXml = $"<{prefix}:{localName} xmlns:{prefix}=\"{nsUri}\"{attrXml}/>";

            var newChild = tempParent.FirstChild?.CloneNode(true);
            if (newChild == null || newChild is OpenXmlUnknownElement)
                return null;

            // For any properties that weren't set as XML attributes (e.g., child-element val patterns),
            // try SetGenericAttribute as fallback
            foreach (var (key, value) in properties)
            {
                // Skip if already set as XML attribute
                var attrLocal = key.Contains(':') ? key[(key.IndexOf(':') + 1)..] : key;
                if (newChild.GetAttributes().Any(a => a.LocalName.Equals(attrLocal, StringComparison.OrdinalIgnoreCase)))
                    continue;
                SetGenericAttribute(newChild, key, value);
            }

            // Insert. Explicit index → manual positional insertion.
            //
            // No index: the placement depends on the child's schema cardinality
            // and whether a same-name sibling already exists.
            //
            // OpenXmlCompositeElement.AddChild places by particle slot and
            // REPLACES a same-name child. That is correct for a SINGLETON
            // (maxOccurs == 1, e.g. <w:tblInd> in tblPr) — re-adding it should
            // overwrite — but WRONG for a REPEATABLE member (e.g. a second
            // <w:tblStylePr> in a table style, or <w:lvl>/<w:abstractNum>),
            // which it silently collapses onto the first. The collapse is the
            // latent bug the dump→batch recursive decomposition exposes; a batch
            // replay of repeated same-name adds would drop them identically.
            //
            // So, with no index:
            //   • No same-name sibling yet → AddChild: positions the element in
            //     its correct CT_ slot and cannot collapse (nothing to merge
            //     onto). Preserves AddChild's ordering for particles the
            //     reflection-based SchemaOrder comparator can't order (e.g.
            //     DrawingML/Chart, where the first <c:dPt> must precede
            //     <c:cat>/<c:val>).
            //   • Same-name sibling exists AND the child is a singleton
            //     (maxOccurs == 1) → AddChild again: it overwrites the existing
            //     one (the intended replace).
            //   • Same-name sibling exists AND the child is repeatable (or its
            //     cardinality can't be resolved) → insert right AFTER the last
            //     same-name sibling. Repeatable members are contiguous in a CT_
            //     sequence, so this keeps the group together and in its correct
            //     slot, and never collapses.
            if (index.HasValue)
            {
                var children = parent.ChildElements.ToList();
                if (index.Value >= 0 && index.Value < children.Count)
                    children[index.Value].InsertBeforeSelf(newChild);
                else
                    parent.AppendChild(newChild);
            }
            else
            {
                var sameName = parent.ChildElements.Where(e =>
                    e.LocalName == newChild.LocalName
                    && e.NamespaceUri == newChild.NamespaceUri).ToList();
                bool isSingleton = sameName.Count > 0
                    && SchemaOrder.GetMaxOccurs(parent, newChild) == 1;
                if (sameName.Count > 0 && !isSingleton)
                {
                    // Repeatable (or unknown cardinality) with an existing
                    // sibling → append a distinct sibling; never collapse.
                    sameName[^1].InsertAfterSelf(newChild);
                }
                else if (parent is OpenXmlCompositeElement composite)
                {
                    // Singleton re-add → drop the existing one first (true
                    // replace; AddChild alone refuses an already-filled
                    // single-occurrence slot and falls through to append).
                    if (isSingleton)
                        foreach (var ex in sameName) ex.Remove();
                    // First occurrence or post-removal: AddChild positions in the
                    // correct CT_ slot.
                    if (!composite.AddChild(newChild, throwOnError: false))
                    {
                        parent.AppendChild(newChild); // schema doesn't define this child
                        SchemaOrder.Place(parent, newChild);
                    }
                }
                else
                {
                    parent.AppendChild(newChild);
                }
            }

            return newChild;
        }
        catch
        {
            return null;
        }
    }

    /// <summary>
    /// Parse a CSS-like selector into element name, attributes, and containsText.
    /// Reusable by all handlers for Scheme B fallback.
    /// </summary>
    public static (string element, Dictionary<string, string> attrs, string? containsText) ParseSelector(string selector)
    {
        var attrs = new Dictionary<string, string>();
        string? containsText = null;

        // Extract element name (before any [ or : modifier)
        // Support namespace prefix with colon (e.g., "a:ln"), so find '[' or ':' that starts a pseudo-selector
        var firstBracket = selector.IndexOf('[');
        var pseudoIdx = selector.IndexOf(":contains(", StringComparison.Ordinal);
        var emptyIdx = selector.IndexOf(":empty", StringComparison.Ordinal);
        var noAltIdx = selector.IndexOf(":no-alt", StringComparison.Ordinal);

        var firstMod = selector.Length;
        if (firstBracket >= 0 && firstBracket < firstMod) firstMod = firstBracket;
        if (pseudoIdx >= 0 && pseudoIdx < firstMod) firstMod = pseudoIdx;
        if (emptyIdx >= 0 && emptyIdx < firstMod) firstMod = emptyIdx;
        if (noAltIdx >= 0 && noAltIdx < firstMod) firstMod = noAltIdx;

        var element = selector[..firstMod].Trim();

        // Parse [attr=value] attributes (\\?! handles zsh escaping \! as !)
        foreach (Match m in Regex.Matches(selector, @"\[([\w:]+)(\\?!?=)([^\]]+)\]"))
        {
            var key = m.Groups[1].Value;
            var op = m.Groups[2].Value.Replace("\\", "");
            var val = m.Groups[3].Value.Trim('\'', '"');
            attrs[key] = (op == "!=" ? "!" : "") + val;
        }

        // Parse :contains("text")
        var containsMatch = Regex.Match(selector, @":contains\(['""]?(.+?)['""]?\)");
        if (containsMatch.Success) containsText = containsMatch.Groups[1].Value;

        return (element, attrs, containsText);
    }

    private static readonly Dictionary<string, string> CommonNamespaces = new()
    {
        ["w"] = "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        ["r"] = "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        ["a"] = "http://schemas.openxmlformats.org/drawingml/2006/main",
        ["p"] = "http://schemas.openxmlformats.org/presentationml/2006/main",
        ["x"] = "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        ["wp"] = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
        ["mc"] = "http://schemas.openxmlformats.org/markup-compatibility/2006",
        ["c"] = "http://schemas.openxmlformats.org/drawingml/2006/chart",
        ["xdr"] = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
        ["wps"] = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
        ["wp14"] = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing",
        ["v"] = "urn:schemas-microsoft-com:vml",
    };
}
