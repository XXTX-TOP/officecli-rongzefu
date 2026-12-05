// SPDX-License-Identifier: Apache-2.0

using System.CommandLine;
using System.Text.Json;
using System.Text.Json.Nodes;
using OfficeCli.Core;

namespace OfficeCli;

static partial class CommandBuilder
{
    private static Command BuildProjectCommand(Option<bool> json)
    {
        var directory = new Option<DirectoryInfo?>("--dir") { Description = "Project folder or one of its subfolders" };
        var name = new Option<string>("--name") { Required = true, Description = "Project name to use on documents" };
        var aliases = new Option<string[]>("--alias") { Description = "Alternative project name (repeatable)" };
        var init = new Command("init", "Create a project profile in an existing folder") {directory, name, aliases, json};
        init.SetAction(r => SafeRun(() =>
        {
            var project = OfficeProject.Create(r.GetValue(directory)?.FullName ?? Directory.GetCurrentDirectory(),
                r.GetValue(name)!, r.GetValue(aliases) ?? []);
            return WriteProjectResult(project.Describe(), r.GetValue(json));
        }, r.GetValue(json)));

        var show = new Command("show", "Read the nearest project settings; an unconfigured folder uses general workflows") {directory, json};
        show.SetAction(r => SafeRun(() =>
        {
            var project = OfficeProject.Find(r.GetValue(directory)?.FullName ?? Directory.GetCurrentDirectory());
            return WriteProjectResult(project?.Describe() ?? new JsonObject { ["profile"] = null }, r.GetValue(json));
        }, r.GetValue(json)));

        var key = new Argument<string>("template") { Description = "Name in the profile templates map" };
        var data = new Option<FileInfo>("--data") { Required = true, Description = "JSON object containing document-specific fields" };
        var output = new Option<FileInfo>("--out") { Required = true, Description = "New document path" };
        var render = new Command("render", "Fill a named project template and validate the saved result") {key, data, output, directory, json};
        render.SetAction(r => SafeRun(() =>
        {
            var input = r.GetValue(data)!;
            var project = OfficeProject.Find(r.GetValue(directory)?.FullName ?? input.DirectoryName!)
                ?? throw new InvalidDataException("No project profile found. Use project init or supply --dir.");
            return WriteProjectResult(project.Render(r.GetValue(key)!, input.FullName, r.GetValue(output)!.FullName), r.GetValue(json));
        }, r.GetValue(json)));

        var file = new Argument<FileInfo>("file");
        var check = new Command("check", "Review a saved Office file, including template fields, formula results and evidence locations") {file, directory, json};
        check.SetAction(r => SafeRun(() =>
        {
            var input = r.GetValue(file)!;
            var project = OfficeProject.Find(r.GetValue(directory)?.FullName ?? input.DirectoryName!);
            var review = OfficeProjectReview.Inspect(input.FullName);
            var result = new JsonObject { ["file"] = input.FullName, ["project"] = project?.Name,
                ["profile"] = project?.FilePath, ["details"] = review.Details, ["issues"] = review.Issues };
            return WriteProjectResult(result, r.GetValue(json), review.Passed);
        }, r.GetValue(json)));
        return new Command("project", "Project settings, Office templates and delivery checks") {init, show, render, check, BuildLedgerCommand(directory, json)};
    }

    private static Command BuildLedgerCommand(Option<DirectoryInfo?> directory, Option<bool> json)
    {
        var source = new Argument<FileInfo>("source") { Description = "UTF-8 CSV or TSV with a header" };
        var output = new Option<FileInfo>("--out") { Required = true, Description = "New XLSX workbook" };
        var group = new Option<string?>("--group") { Description = "Create a worksheet for each value in this column" };
        var photo = new Option<string?>("--photo-column") { Description = "Column containing local image paths relative to the source file" };
        var cmd = new Command("ledger", "Build a filterable source-indexed Excel ledger with optional groups and photos") {source, output, group, photo, directory, json};
        cmd.SetAction(r => SafeRun(() =>
        {
            var input = r.GetValue(source)!;
            var dest = r.GetValue(output)!;
            if (!dest.Extension.Equals(".xlsx", StringComparison.OrdinalIgnoreCase) || dest.Exists)
                throw new ArgumentException("Choose a new .xlsx output file.");
            var project = OfficeProject.Find(r.GetValue(directory)?.FullName ?? input.DirectoryName!);
            var stage = Path.Combine(dest.DirectoryName!, $".officecli-{Guid.NewGuid():N}.xlsx");
            try
            {
                List<string> args = [input.FullName, "--out", stage];
                if (project != null) args.AddRange(["--project", project.Name]);
                if (r.GetValue(group) is {} column) args.AddRange(["--group", column]);
                if (r.GetValue(photo) is {} images) args.AddRange(["--photo-column", images]);
                string diagnostic = "";
                if (OfficeIntegrationTools.RunScript("integration.project_ledger.py", args, s => diagnostic = s.Trim()) != 0)
                    throw new InvalidDataException($"Workbook generation failed: {diagnostic}");
                if (diagnostic.Length > 0) Console.Error.WriteLine(diagnostic);
                var review = OfficeProjectReview.Inspect(stage);
                if (!review.Passed) throw new InvalidDataException(review.Issues.ToJsonString());
                File.Move(stage, dest.FullName);
                return WriteProjectResult(new JsonObject { ["output"] = dest.FullName, ["project"] = project?.Name,
                    ["details"] = review.Details }, r.GetValue(json));
            }
            finally { if (File.Exists(stage)) File.Delete(stage); }
        }, r.GetValue(json)));
        return cmd;
    }

    private static int WriteProjectResult(JsonObject result, bool json, bool passed = true)
    {
        var content = result.ToJsonString(new JsonSerializerOptions { WriteIndented = !json,
            Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping });
        Console.WriteLine(json ? OutputFormatter.WrapEnvelope(content, success: passed) : content);
        return passed ? 0 : 1;
    }
}
