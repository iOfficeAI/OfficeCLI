// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

namespace OfficeCli;

internal static class BatchItemResidentExtensions
{
    public static ResidentRequest ToResidentRequest(this BatchItem item)
    {
        var req = new ResidentRequest { Command = item.Command };

        if (item.Path != null) req.Args["path"] = item.Path;
        if (item.Parent != null) req.Args["parent"] = item.Parent;
        if (item.Type != null) req.Args["type"] = item.Type;
        if (item.From != null) req.Args["from"] = item.From;
        if (item.Index.HasValue) req.Args["index"] = item.Index.Value.ToString();
        if (item.After != null) req.Args["after"] = item.After;
        if (item.Before != null) req.Args["before"] = item.Before;
        if (item.To != null) req.Args["to"] = item.To;
        if (item.Path2 != null) req.Args["path2"] = item.Path2;
        if (item.Selector != null) req.Args["selector"] = item.Selector;
        if (item.Text != null) req.Args["text"] = item.Text;
        if (item.Mode != null) req.Args["mode"] = item.Mode;
        if (item.Compact == true) req.Args["compact"] = "true";
        if (item.Fields != null) req.Args["fields"] = item.Fields;
        if (item.Depth.HasValue) req.Args["depth"] = item.Depth.Value.ToString();
        if (item.Part != null) req.Args["part"] = item.Part;
        if (item.Xpath != null) req.Args["xpath"] = item.Xpath;
        if (item.Action != null) req.Args["action"] = item.Action;
        if (item.Xml != null) req.Args["xml"] = item.Xml;

        if (item.Props != null)
            req.Props = item.Props;

        return req;
    }
}
