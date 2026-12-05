// SPDX-License-Identifier: Apache-2.0

using System.Text.Json;
using System.Text.Json.Nodes;

namespace OfficeCli.Core;

internal sealed class OfficeProject
{
    private const string ProfileName = ".office-project.json";
    public string FilePath { get; }
    public JsonObject Profile { get; }
    public string Name => Profile["name"]!.GetValue<string>();

    private OfficeProject(string path, JsonObject profile)
    {
        if (profile["version"]?.GetValue<int>() != 1 ||
            string.IsNullOrWhiteSpace(profile["name"]?.GetValue<string>()))
            throw new InvalidDataException($"{path} needs version 1 and a project name.");
        if (profile["aliases"] is not null && (profile["aliases"] is not JsonArray aliases ||
            aliases.Any(a => string.IsNullOrWhiteSpace(a?.GetValue<string>()))))
            throw new InvalidDataException("aliases must be an array of project names.");
        if (profile["templates"] is not null && (profile["templates"] is not JsonObject templates ||
            templates.Any(t => string.IsNullOrWhiteSpace(t.Value?.GetValue<string>()))))
            throw new InvalidDataException("templates must map names to template paths.");
        if (profile["defaults"] is not null and not JsonObject)
            throw new InvalidDataException("defaults must be an object of template values.");
        FilePath = path;
        Profile = profile;
    }

    public static OfficeProject? Find(string directory)
    {
        var dir = new DirectoryInfo(directory);
        if (!dir.Exists) throw new DirectoryNotFoundException(dir.FullName);
        for (; dir != null; dir = dir.Parent)
        {
            var path = Path.Combine(dir.FullName, ProfileName);
            if (File.Exists(path))
                return new OfficeProject(path, ReadObject(path));
        }
        return null;
    }

    public static OfficeProject Create(string directory, string name, string[] aliases)
    {
        var path = Path.GetFullPath(Path.Combine(directory, ProfileName));
        var profile = new JsonObject
        {
            ["version"] = 1, ["name"] = name.Trim(),
            ["aliases"] = new JsonArray(aliases.Distinct().Select(a => (JsonNode?)a.Trim()).ToArray()),
            ["defaults"] = new JsonObject(), ["templates"] = new JsonObject()
        };
        var project = new OfficeProject(path, profile);
        var staging = path + "." + Guid.NewGuid().ToString("N");
        try
        {
            File.WriteAllText(staging, profile.ToJsonString(new JsonSerializerOptions { WriteIndented = true,
                Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping }) + Environment.NewLine);
            File.Move(staging, path);
        }
        finally { if (File.Exists(staging)) File.Delete(staging); }
        return project;
    }

    public JsonObject Describe() => new() { ["profile"] = FilePath, ["settings"] = Profile.DeepClone() };

    private static JsonObject ReadObject(string file) => JsonNode.Parse(File.ReadAllText(file)) as JsonObject
        ?? throw new InvalidDataException($"Expected a JSON object in {file}.");

    public JsonObject Render(string key, string dataPath, string output)
    {
        var relative = Profile["templates"]?[key]?.GetValue<string>()
            ?? throw new InvalidDataException($"Unknown template '{key}' in {FilePath}.");
        var template = Path.GetFullPath(relative, Path.GetDirectoryName(FilePath)!);
        var extension = Path.GetExtension(template).ToLowerInvariant();
        if (extension is not (".docx" or ".xlsx" or ".pptx") ||
            !string.Equals(extension, Path.GetExtension(output), StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("Output must use the template's .docx, .xlsx or .pptx extension.");
        if (File.Exists(output)) throw new IOException($"Output already exists: {output}");
        var fields = Profile["defaults"]?.DeepClone().AsObject() ?? new JsonObject();
        foreach (var kv in ReadObject(dataPath)) fields[kv.Key] = kv.Value?.DeepClone();
        if (fields.Any(k => k.Key == "project" || k.Key.StartsWith("project.", StringComparison.Ordinal) ||
                k.Key.StartsWith("project[", StringComparison.Ordinal)))
            throw new InvalidDataException("project.name is supplied by the selected profile. Use a separate field for a document-specific title.");
        fields["project"] = new JsonObject { ["name"] = Name };
        var stage = Path.Combine(Path.GetDirectoryName(output)!, $".officecli-{Guid.NewGuid():N}{extension}");
        try
        {
            var merged = TemplateMerger.Merge(template, stage, TemplateMerger.ParseMergeData(fields.ToJsonString()));
            var review = OfficeProjectReview.Inspect(stage);
            if (merged.UnresolvedPlaceholders.Count > 0 || !review.Passed)
                throw new InvalidDataException("Template output needs review: " +
                    string.Join(", ", merged.UnresolvedPlaceholders.Concat(review.Issues.Select(i => i!.ToString())).Distinct()));
            File.Move(stage, output);
            return new JsonObject { ["project"] = Name, ["template"] = template, ["output"] = output,
                ["replacements"] = merged.ReplacedCount };
        }
        finally { if (File.Exists(stage)) File.Delete(stage); }
    }
}
