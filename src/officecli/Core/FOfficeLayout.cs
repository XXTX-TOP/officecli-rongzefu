// SPDX-License-Identifier: Apache-2.0

using System.ComponentModel;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using OfficeCli.Core.Plugins;

namespace OfficeCli.Core;

/// <summary>Read the saved DOCX with the local F-Office word-win layout engine.</summary>
internal static class FOfficeLayout
{
    internal sealed record Report(string Output, List<CliWarning> Warnings)
    {
        public string Envelope() => OutputFormatter.WrapEnvelope(Output, Warnings);
    }

    internal static Report Inspect(string file, string? compare, string? at, string? pages,
        string? fonts, string? imageDir, bool json)
    {
        var source = DocxPath(file);
        var comparing = !string.IsNullOrEmpty(compare);
        List<string> args;
        if (comparing)
        {
            if (!string.IsNullOrEmpty(at))
                throw new ArgumentException("--at selects one block and cannot be used with --compare.");
            var after = DocxPath(compare!);
            args = ["diff", source, after];
            // Graphic display-list IDs can differ even when both inputs are byte-identical.
            // Still let the engine validate the files, page selection and font options.
            if (SameContents(source, after))
            {
                args.AddRange(["--max-regions", "0"]);
                if (!string.IsNullOrEmpty(pages)) args.AddRange(["--pages", pages]);
                var report = Run(args, fonts, true, true);
                var result = JsonNode.Parse(report.Output)!.AsObject();
                result["changed"] = new JsonArray();
                result["regions"] = new JsonArray();
                result["regions_without_image"] = 0;
                var summary = $"pages: {result["pages_before"]} before, {result["pages_after"]} after; no changes";
                return report with { Output = json ? result.ToJsonString() : summary };
            }
            if (string.IsNullOrEmpty(imageDir)) args.AddRange(["--max-regions", "0"]);
            else args.AddRange(["--outdir", Path.GetFullPath(imageDir)]);
        }
        else
        {
            if (!string.IsNullOrEmpty(imageDir))
                throw new ArgumentException("Layout images require --compare and an output directory.");
            args = ["read", source];
            if (!string.IsNullOrEmpty(at)) args.AddRange(["--at", at]);
        }
        if (!string.IsNullOrEmpty(pages)) args.AddRange(["--pages", pages]);
        return Run(args, fonts, json, comparing);
    }

    internal static List<CliWarning> ExportPdf(string file, string output, string? fonts)
    {
        var source = DocxPath(file);
        var destination = Path.GetFullPath(output);
        if (!string.Equals(Path.GetExtension(destination), ".pdf", StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("F-Office PDF export requires a .pdf output path.");
        if (File.Exists(destination)) throw new IOException($"Output already exists: {destination}");
        var staged = Path.Combine(Path.GetDirectoryName(destination)!, $".officecli-{Guid.NewGuid():N}.pdf");
        try
        {
            var report = Run(["convert", source, "--to", "pdf", "--out", staged], fonts, true, false);
            File.Move(staged, destination);
            return report.Warnings;
        }
        finally { if (File.Exists(staged)) File.Delete(staged); }
    }

    private static bool SameContents(string before, string after)
    {
        if (string.Equals(before, after, StringComparison.Ordinal)) return true;
        using var first = File.OpenRead(before);
        using var second = File.OpenRead(after);
        return first.Length == second.Length && SHA256.HashData(first).AsSpan().SequenceEqual(SHA256.HashData(second));
    }

    private static string DocxPath(string path)
    {
        if (!string.Equals(Path.GetExtension(path), ".docx", StringComparison.OrdinalIgnoreCase))
            throw new CliException("F-Office layout requires a saved .docx file.") { Code = "unsupported_type" };
        var full = Path.GetFullPath(path);
        if (!File.Exists(full)) throw new FileNotFoundException("DOCX file not found.", full);
        return full;
    }

    private static Report Run(List<string> args, string? fonts, bool json, bool comparing)
    {
        args.AddRange(["--target", "word-win", "--format", json ? "json" : "human"]);
        if (string.IsNullOrEmpty(fonts)) fonts = Environment.GetEnvironmentVariable("OFFICECLI_FONTS");
        const string macWordFonts = "/Applications/Microsoft Word.app/Contents/Resources/DFonts";
        if (string.IsNullOrEmpty(fonts) && OperatingSystem.IsMacOS() && Directory.Exists(macWordFonts))
            fonts = macWordFonts;
        if (!string.IsNullOrEmpty(fonts)) args.AddRange(["--fonts", Path.GetFullPath(fonts)]);
        var output = new StringBuilder();
        var executable = Environment.GetEnvironmentVariable("OFFICECLI_FOFFICE") ?? OfficeIntegrationTools.Executable("foffice");
        PluginProcess.RunResult run;
        try
        {
            run = PluginProcess.Run(new PluginProcess.RunOptions
            {
                ExecutablePath = executable,
                Arguments = args,
                ExtraEnv = new() { ["FOFFICE_NO_AUTO_UPDATE"] = "1" },
                IdleTimeoutSeconds = 300,
                OnStdoutLine = line => output.AppendLine(line)
            });
        }
        catch (Win32Exception e) when (e.NativeErrorCode is 2 or 3)
        {
            throw new CliException("F-Office was not found. Install foffice v0.4.2 on PATH or set OFFICECLI_FOFFICE to its executable.")
                { Code = "foffice_not_found" };
        }
        if (run.IdleTimedOut)
            throw new CliException("F-Office produced no progress for 300 seconds.") { Code = "layout_timeout" };
        // diff returns 1 for a completed comparison with changed pages.
        if (run.ExitCode != 0 && !(comparing && run.ExitCode == 1))
            throw new CliException($"F-Office exited {run.ExitCode}: {run.Stderr.Trim()}") { Code = "layout_failed" };

        var content = output.ToString().TrimEnd();
        if (json && JsonNode.Parse(content) is not JsonObject)
            throw new InvalidDataException("Expected a JSON object from F-Office.");
        var warnings = new List<CliWarning>();
        foreach (var line in run.Stderr.Split('\n', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries))
        {
            JsonObject? note = null;
            if (json)
            {
                try { note = JsonNode.Parse(line) as JsonObject; }
                catch (JsonException) { /* Keep plain diagnostics from the process. */ }
            }
            warnings.Add(new CliWarning { Code = note?["warning"]?.ToString(), Message = note?["message"]?.ToString() ?? line });
        }
        return new Report(content, warnings);
    }
}
