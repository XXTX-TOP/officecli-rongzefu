// SPDX-License-Identifier: Apache-2.0

using System.CommandLine;
using OfficeCli.Core;

namespace OfficeCli;

static partial class CommandBuilder
{
    private static Command BuildDiffCommand(Option<bool> jsonOption)
    {
        var before = new Argument<FileInfo>("before");
        var after = new Argument<FileInfo>("after");
        var sheet = new Option<string?>("--sheet") { Description = "Compare one named sheet" };
        var header = new Option<int>("--header-row") { DefaultValueFactory = _ => 1, Description = "Header row (1-based); 0 compares positional columns" };
        var key = new Option<string?>("--key") { Description = "Unique record identifier column heading" };
        var html = new Option<string?>("--html") { Description = "Write a searchable side-by-side HTML report" };
        var cmd = new Command("diff", "Compare Excel workbooks or UTF-8 CSV/TSV tables") { before, after, sheet, header, key, html, jsonOption };
        cmd.SetAction(r => SafeRun(() =>
        {
            List<string> args = [r.GetValue(before)!.FullName, r.GetValue(after)!.FullName,
                "--header-row", r.GetValue(header).ToString(System.Globalization.CultureInfo.InvariantCulture)];
            if (r.GetValue(sheet) is {} s) args.AddRange(["--sheet", s]);
            if (r.GetValue(key) is {} k) args.AddRange(["--key", k]);
            if (r.GetValue(html) is {} h) args.AddRange(["--html", h]);
            if (r.GetValue(jsonOption)) args.Add("--json");
            return OfficeIntegrationTools.RunScript("integration.sheet_diff.py", args);
        }, r.GetValue(jsonOption)));
        return cmd;
    }

    private static Command BuildDeckCommand(Option<bool> jsonOption)
    {
        var outline = new Argument<string>("outline");
        var output = new Option<FileInfo>("--out") { Required = true, Description = "Editable .pptx output" };
        var cmd = new Command("deck", "Build a deck from a JSON outline or a Codex PPT image project directory") { outline, output, jsonOption };
        cmd.SetAction(r => SafeRun(() =>
        {
            List<string> args = [Path.GetFullPath(r.GetValue(outline)!), "--out", r.GetValue(output)!.FullName];
            if (r.GetValue(jsonOption)) args.Add("--json");
            return OfficeIntegrationTools.RunScript("integration.deck.py", args);
        }, r.GetValue(jsonOption)));
        return cmd;
    }
}
