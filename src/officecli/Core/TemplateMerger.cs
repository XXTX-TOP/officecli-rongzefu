// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Presentation;
using S = DocumentFormat.OpenXml.Spreadsheet;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Drawing = DocumentFormat.OpenXml.Drawing;

namespace OfficeCli.Core;

/// <summary>
/// Merges a template Office document with JSON data by replacing {{key}} placeholders.
/// Supports DOCX, XLSX, and PPTX formats.
/// </summary>
internal static class TemplateMerger
{
    // Allow optional outer whitespace ({{ name }}), hyphenated keys
    // ({{user-id}}), inner spaces ({{ first name }}), and array indexing
    // ({{items[0]}}). Outer \s* is stripped; inner spaces are preserved as
    // part of the key. The captured group is also Trim()'d at the use site
    // so a placeholder like "{{  name  }}" resolves the same as "{{name}}".
    // Match is non-greedy on the inner segment so trailing whitespace
    // followed by }} is not absorbed into the key.
    private static readonly Regex PlaceholderPattern = new(@"\{\{\s*(\w[\w.\-\[\] ]*?)\s*\}\}", RegexOptions.Compiled);

    /// <summary>
    /// Result of a merge operation.
    /// </summary>
    public record MergeResult(int ReplacedCount, List<string> UnresolvedPlaceholders, List<string> UsedKeys);

    /// <summary>
    /// Parse merge data from a string argument. If the value ends with .json and the file exists,
    /// read from file; otherwise parse as inline JSON.
    /// </summary>
    public static Dictionary<string, string> ParseMergeData(string dataArg)
    {
        string jsonText;

        if (dataArg.EndsWith(".json", StringComparison.OrdinalIgnoreCase) && File.Exists(dataArg))
        {
            jsonText = File.ReadAllText(dataArg);
        }
        else
        {
            jsonText = dataArg;
        }

        var jsonNode = JsonNode.Parse(jsonText)
            ?? throw new CliException("Invalid JSON data: parsed to null")
            {
                Code = "invalid_json",
                Suggestion = "Provide valid JSON object, e.g. '{\"name\":\"Alice\"}'"
            };

        if (jsonNode is not JsonObject jsonObj)
            throw new CliException("JSON data must be an object (not array or primitive)")
            {
                Code = "invalid_json",
                Suggestion = "Provide a JSON object, e.g. '{\"name\":\"Alice\"}'"
            };

        var data = new Dictionary<string, string>();
        // Pass 1: literal top-level keys win. {{a.b}} with data {"a.b":"X"}
        // resolves to "X" regardless of whether {"a":{"b":...}} also exists.
        // CONSISTENCY(merge-literal-key-precedence): mirrors the hyphen-key
        // contract (R21) — literal lookup is the canonical path; nested
        // dot-path flattening is a convenience layered on top, not a
        // replacement.
        foreach (var kvp in jsonObj)
        {
            data[kvp.Key] = kvp.Value?.ToString() ?? "";
        }
        // Pass 2: flatten nested objects into dot paths ("a"→{"b":"v"} →
        // "a.b":"v") and arrays into bracket paths ("items"→[v0,v1] →
        // "items[0]":"v0", "items[1]":"v1"). Only fill keys that pass 1 did
        // NOT already write, so a literal "a.b" or "items[0]" sibling at the
        // root stays authoritative.
        foreach (var kvp in jsonObj)
        {
            if (kvp.Value is JsonObject nested)
                FlattenNested(nested, kvp.Key, data);
            else if (kvp.Value is JsonArray arr)
                FlattenArray(arr, kvp.Key, data);
        }
        return data;
    }

    /// <summary>
    /// Walk a JsonArray and emit <c>prefix[i]</c> entries for each element.
    /// Nested objects/arrays recurse so e.g. <c>users[0].name</c> and
    /// <c>matrix[0][1]</c> resolve. Existing literal sibling keys win, same
    /// precedence rule as <see cref="FlattenNested"/>.
    /// </summary>
    private static void FlattenArray(JsonArray arr, string prefix, Dictionary<string, string> data)
    {
        for (int i = 0; i < arr.Count; i++)
        {
            var path = $"{prefix}[{i}]";
            var item = arr[i];
            if (item is JsonObject childObj)
            {
                FlattenNested(childObj, path, data);
                if (!data.ContainsKey(path))
                    data[path] = item.ToString();
            }
            else if (item is JsonArray childArr)
            {
                FlattenArray(childArr, path, data);
            }
            else if (!data.ContainsKey(path))
            {
                data[path] = item?.ToString() ?? "";
            }
        }
    }

    /// <summary>
    /// Recursively walk a JsonObject and write <c>prefix.child</c> entries into
    /// <paramref name="data"/>, skipping any path a literal sibling already
    /// populated. Nested arrays are skipped (no canonical placeholder index
    /// syntax). Primitive leaves use the same <c>ToString()</c> projection as
    /// the top-level pass for output parity.
    /// </summary>
    private static void FlattenNested(JsonObject obj, string prefix, Dictionary<string, string> data)
    {
        foreach (var kvp in obj)
        {
            var path = $"{prefix}.{kvp.Key}";
            if (kvp.Value is JsonObject child)
            {
                // Recurse first, then write the object's own ToString only
                // as a last resort (matches how Pass 1 stores top-level
                // objects: stringified JSON when no deeper match exists).
                FlattenNested(child, path, data);
                if (!data.ContainsKey(path))
                    data[path] = kvp.Value?.ToString() ?? "";
            }
            else if (kvp.Value is JsonArray nestedArr)
            {
                FlattenArray(nestedArr, path, data);
            }
            else if (!data.ContainsKey(path))
            {
                data[path] = kvp.Value?.ToString() ?? "";
            }
        }
    }

    /// <summary>
    /// Merge a template document with data. Copies template to output, then replaces placeholders.
    /// Refuses to overwrite an existing output unless <paramref name="force"/> is set.
    /// </summary>
    public static MergeResult Merge(string templatePath, string outputPath, Dictionary<string, string> data, bool force = false)
    {
        if (!File.Exists(templatePath))
            throw new CliException($"Template file not found: {templatePath}")
            {
                Code = "file_not_found",
                Suggestion = "Check the template file path."
            };

        // Refuse to silently overwrite an existing output unless force is set,
        // mirroring the `create` command's guard (CommandBuilder.Import.cs:185).
        if (File.Exists(outputPath) && !force)
            throw new CliException($"Output file already exists: {outputPath}. Use --force to overwrite.")
            {
                Code = "file_exists",
                Suggestion = "Add --force flag or remove the file first."
            };

        File.Copy(templatePath, outputPath, overwrite: force);
        var attributes = File.GetAttributes(outputPath);
        if ((attributes & FileAttributes.ReadOnly) != 0)
            File.SetAttributes(outputPath, attributes & ~FileAttributes.ReadOnly);

        var ext = Path.GetExtension(outputPath).ToLowerInvariant();
        return ext switch
        {
            ".docx" => MergeDocx(outputPath, data),
            ".xlsx" => MergeXlsx(outputPath, data),
            ".pptx" => MergePptx(outputPath, data),
            _ => throw new CliException($"Unsupported file type for merge: {ext}")
            {
                Code = "unsupported_type",
                ValidValues = [".docx", ".xlsx", ".pptx"]
            }
        };
    }

    private static MergeResult MergeDocx(string filePath, Dictionary<string, string> data)
    {
        var usedKeys = new HashSet<string>();
        int totalReplacements = 0;

        // CONSISTENCY(merge-single-pass): walk every <w:t> in body + aux parts
        // in one pass with a single-pass regex substitute. The earlier
        // per-key handler.Set(find/replace) loop fed each substituted value
        // back through the next iteration, so a value like "{{name}}" inside
        // data["greeting"] would itself be replaced — and only keys whose
        // placeholder still survived the cascade counted as "used".
        ReplacePlaceholdersInDocx(filePath, data, usedKeys, count => totalReplacements += count);

        // Scan for unresolved placeholders
        var unresolved = ScanUnresolvedDocx(filePath);

        return new MergeResult(totalReplacements, unresolved, usedKeys.ToList());
    }

    private static void ReplacePlaceholdersInDocx(string filePath, Dictionary<string, string> data, HashSet<string> usedKeys, Action<int> bumpReplacements)
    {
        using var doc = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(filePath, true);
        var mainPart = doc.MainDocumentPart;
        if (mainPart == null) return;

        IEnumerable<(DocumentFormat.OpenXml.Packaging.OpenXmlPart Part, DocumentFormat.OpenXml.OpenXmlPartRootElement? Root)> allParts()
        {
            if (mainPart.Document != null)
                yield return (mainPart, mainPart.Document);
            foreach (var hp in mainPart.HeaderParts)
                yield return (hp, hp.Header);
            foreach (var fp in mainPart.FooterParts)
                yield return (fp, fp.Footer);
            if (mainPart.FootnotesPart?.Footnotes != null)
                yield return (mainPart.FootnotesPart, mainPart.FootnotesPart.Footnotes);
            if (mainPart.EndnotesPart?.Endnotes != null)
                yield return (mainPart.EndnotesPart, mainPart.EndnotesPart.Endnotes);
            if (mainPart.WordprocessingCommentsPart?.Comments != null)
                yield return (mainPart.WordprocessingCommentsPart, mainPart.WordprocessingCommentsPart.Comments);
        }

        foreach (var (part, root) in allParts())
        {
            if (root == null) continue;
            int changes = 0;
            foreach (var parent in root.Descendants<W.Run>().Select(r => r.Parent!).Distinct())
            {
                var group = new List<OpenXmlLeafTextElement>();
                foreach (var child in parent.ChildElements)
                {
                    if (child is not W.Run run)
                    {
                        changes += ReplaceTextGroup(group, data, usedKeys);
                        continue;
                    }
                    foreach (var element in run.ChildElements)
                    {
                        if (element is W.Text text) group.Add(text);
                        else if (element is not W.RunProperties) changes += ReplaceTextGroup(group, data, usedKeys);
                    }
                }
                changes += ReplaceTextGroup(group, data, usedKeys);
            }
            if (changes != 0)
            {
                bumpReplacements(changes);
                root.Save();
            }
        }
    }

    /// <summary>
    /// Replace every <c>{{key}}</c> in <paramref name="input"/> in a single
    /// left-to-right scan. The substituted value is never re-fed through
    /// the next iteration, so a kvp value containing <c>{{other}}</c> stays
    /// literal. Tracks which keys actually appeared in the template
    /// (<paramref name="usedKeys"/>) and the total number of substitutions
    /// (<paramref name="bumpReplacements"/>). Placeholders whose name is
    /// not in <paramref name="data"/> are left intact so
    /// <c>ScanUnresolved*</c> can report them.
    /// </summary>
    private static string SinglePassReplace(string input, Dictionary<string, string> data, out bool matched, HashSet<string>? usedKeys = null, Action<int>? bumpReplacements = null)
    {
        matched = false;
        if (string.IsNullOrEmpty(input) || !input.Contains("{{"))
            return input;

        int localCount = 0;
        var result = PlaceholderPattern.Replace(input, m =>
        {
            var key = m.Groups[1].Value;
            if (data.TryGetValue(key, out var replacement))
            {
                usedKeys?.Add(key);
                localCount++;
                return replacement;
            }
            return m.Value;
        });
        if (localCount > 0) bumpReplacements?.Invoke(localCount);
        matched = localCount > 0;
        return result;
    }

    // Replace from the end so original offsets stay valid. Keep other runs and their
    // formatting, including hyperlinks; callers split groups at non-text boundaries.
    private static int ReplaceTextGroup(List<OpenXmlLeafTextElement> nodes, Dictionary<string, string> data, HashSet<string> used)
    {
        if (nodes.Count == 0) return 0;
        var text = string.Concat(nodes.Select(n => n.Text));
        int count = 0;
        if (text.Contains("{{", StringComparison.Ordinal))
        {
            var starts = new int[nodes.Count + 1];
            for (int i = 0; i < nodes.Count; i++) starts[i + 1] = starts[i] + nodes[i].Text.Length;
            foreach (Match m in PlaceholderPattern.Matches(text).Reverse())
            {
                var key = m.Groups[1].Value;
                if (!data.TryGetValue(key, out var value)) continue;
                var first = Array.FindLastIndex(starts, offset => offset <= m.Index);
                var last = Array.FindLastIndex(starts, offset => offset < m.Index + m.Length);
                var tail = nodes[last].Text[(m.Index + m.Length - starts[last])..];
                if (first != last) nodes[last].Text = tail;
                for (int i = first + 1; i < last; i++) nodes[i].Text = "";
                nodes[first].Text = nodes[first].Text[..(m.Index - starts[first])] + value + (first == last ? tail : "");
                if (nodes[first] is W.Text firstText) firstText.Space = SpaceProcessingModeValues.Preserve;
                if (nodes[last] is W.Text lastText) lastText.Space = SpaceProcessingModeValues.Preserve;
                if (nodes[first] is S.Text firstCell) firstCell.Space = SpaceProcessingModeValues.Preserve;
                if (nodes[last] is S.Text lastCell) lastCell.Space = SpaceProcessingModeValues.Preserve;
                used.Add(key);
                count++;
            }
        }
        nodes.Clear();
        return count;
    }

    private static List<string> ScanUnresolvedDocx(string filePath)
    {
        var unresolved = new HashSet<string>();
        using var doc = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(filePath, false);
        var body = doc.MainDocumentPart?.Document?.Body;
        if (body == null) return unresolved.ToList();

        foreach (var para in body.Descendants<DocumentFormat.OpenXml.Wordprocessing.Paragraph>())
        {
            var text = string.Concat(para.Descendants<DocumentFormat.OpenXml.Wordprocessing.Text>().Select(t => t.Text));
            foreach (Match match in PlaceholderPattern.Matches(text))
            {
                unresolved.Add(match.Groups[1].Value);
            }
        }

        // Also scan headers and footers
        var mainPart = doc.MainDocumentPart;
        if (mainPart != null)
        {
            foreach (var headerPart in mainPart.HeaderParts)
            {
                foreach (var para in headerPart.Header?.Descendants<DocumentFormat.OpenXml.Wordprocessing.Paragraph>() ?? Enumerable.Empty<DocumentFormat.OpenXml.Wordprocessing.Paragraph>())
                {
                    var text = string.Concat(para.Descendants<DocumentFormat.OpenXml.Wordprocessing.Text>().Select(t => t.Text));
                    foreach (Match match in PlaceholderPattern.Matches(text))
                        unresolved.Add(match.Groups[1].Value);
                }
            }
            foreach (var footerPart in mainPart.FooterParts)
            {
                foreach (var para in footerPart.Footer?.Descendants<DocumentFormat.OpenXml.Wordprocessing.Paragraph>() ?? Enumerable.Empty<DocumentFormat.OpenXml.Wordprocessing.Paragraph>())
                {
                    var text = string.Concat(para.Descendants<DocumentFormat.OpenXml.Wordprocessing.Text>().Select(t => t.Text));
                    foreach (Match match in PlaceholderPattern.Matches(text))
                        unresolved.Add(match.Groups[1].Value);
                }
            }
        }

        return unresolved.OrderBy(x => x).ToList();
    }

    private static MergeResult MergeXlsx(string filePath, Dictionary<string, string> data)
    {
        var usedKeys = new HashSet<string>();
        int totalReplacements = 0;

        using var doc = SpreadsheetDocument.Open(filePath, true);
        var workbookPart = doc.WorkbookPart;
        if (workbookPart == null)
            return new MergeResult(0, new List<string>(), new List<string>());

        // Get shared string table
        var sstPart = workbookPart.GetPartsOfType<SharedStringTablePart>().FirstOrDefault();
        var sst = sstPart?.SharedStringTable;

        foreach (var worksheetPart in workbookPart.WorksheetParts)
        {
            var sheetData = worksheetPart.Worksheet?.GetFirstChild<SheetData>();
            if (sheetData == null) continue;

            foreach (var row in sheetData.Elements<Row>())
            {
                foreach (var cell in row.Elements<Cell>())
                {
                    if (cell.CellFormula != null) continue;
                    var cellText = GetCellText(cell, sst);
                    if (string.IsNullOrEmpty(cellText) || !cellText.Contains("{{")) continue;

                    OpenXmlElement? rich = cell.InlineString;
                    if (cell.DataType?.Value == CellValues.SharedString && int.TryParse(cell.CellValue?.Text, out var index))
                        rich = sst?.Elements<SharedStringItem>().ElementAtOrDefault(index);
                    if (rich?.Elements<S.Run>().Any() == true)
                    {
                        // A shared string can serve other cells. Edit a local formatted copy.
                        var inline = new InlineString(rich.ChildElements.Select(e => e.CloneNode(true)));
                        var runs = inline.Elements<S.Run>().Select(r => r.Text).OfType<OpenXmlLeafTextElement>().ToList();
                        int n = ReplaceTextGroup(runs, data, usedKeys);
                        if (n != 0)
                        {
                            cell.CellValue = null;
                            cell.DataType = CellValues.InlineString;
                            cell.InlineString = inline;
                            totalReplacements += n;
                        }
                        continue;
                    }

                    var newText = SinglePassReplace(cellText, data, out _, usedKeys, count => totalReplacements += count);

                    if (newText != cellText)
                    {
                        SetCellText(cell, newText);
                    }
                }
            }
            worksheetPart.Worksheet?.Save();
        }

        // Scan for unresolved
        var unresolved = ScanUnresolvedXlsx(doc);

        return new MergeResult(totalReplacements, unresolved, usedKeys.ToList());
    }

    private static string GetCellText(Cell cell, SharedStringTable? sst)
    {
        if (cell.DataType?.Value == CellValues.InlineString)
            return cell.InlineString?.InnerText ?? "";

        var value = cell.CellValue?.Text ?? "";

        if (cell.DataType?.Value == CellValues.SharedString && sst != null)
        {
            if (int.TryParse(value, out int idx))
            {
                var item = sst.Elements<SharedStringItem>().ElementAtOrDefault(idx);
                return item?.InnerText ?? value;
            }
        }

        if (cell.DataType?.Value == CellValues.String)
            return value;

        return value;
    }

    private static void SetCellText(Cell cell, string text)
    {
        // Set as inline string to avoid shared string table complexity
        cell.DataType = CellValues.InlineString;
        cell.CellValue = null;
        cell.InlineString = new InlineString(new DocumentFormat.OpenXml.Spreadsheet.Text(text));
    }

    private static List<string> ScanUnresolvedXlsx(SpreadsheetDocument doc)
    {
        var unresolved = new HashSet<string>();
        var workbookPart = doc.WorkbookPart;
        if (workbookPart == null) return unresolved.ToList();

        var sstPart = workbookPart.GetPartsOfType<SharedStringTablePart>().FirstOrDefault();
        var sst = sstPart?.SharedStringTable;

        foreach (var worksheetPart in workbookPart.WorksheetParts)
        {
            var sheetData = worksheetPart.Worksheet?.GetFirstChild<SheetData>();
            if (sheetData == null) continue;

            foreach (var row in sheetData.Elements<Row>())
            {
                foreach (var cell in row.Elements<Cell>())
                {
                    var text = GetCellText(cell, sst);
                    foreach (Match match in PlaceholderPattern.Matches(text))
                        unresolved.Add(match.Groups[1].Value);
                }
            }
        }

        return unresolved.OrderBy(x => x).ToList();
    }

    private static MergeResult MergePptx(string filePath, Dictionary<string, string> data)
    {
        var usedKeys = new HashSet<string>();
        int totalReplacements = 0;

        using var doc = PresentationDocument.Open(filePath, true);
        var presentationPart = doc.PresentationPart;
        if (presentationPart == null)
            return new MergeResult(0, new List<string>(), new List<string>());

        foreach (var slidePart in presentationPart.SlideParts)
        {
            foreach (var paragraph in slidePart.Slide?.Descendants<Drawing.Paragraph>() ?? [])
                totalReplacements += ReplaceInParagraph(paragraph, data, usedKeys);
            if (slidePart.NotesSlidePart?.NotesSlide is {} notes)
            {
                foreach (var paragraph in notes.Descendants<Drawing.Paragraph>())
                    totalReplacements += ReplaceInParagraph(paragraph, data, usedKeys);
                notes.Save();
            }
            slidePart.Slide?.Save();
        }

        // Scan for unresolved
        var unresolved = ScanUnresolvedPptx(doc);

        return new MergeResult(totalReplacements, unresolved, usedKeys.ToList());
    }

    private static int ReplaceInParagraph(Drawing.Paragraph para, Dictionary<string, string> data, HashSet<string> usedKeys)
    {
        int count = 0;
        var group = new List<OpenXmlLeafTextElement>();
        foreach (var child in para.ChildElements)
        {
            if (child is Drawing.Run { Text: {} text }) group.Add(text);
            else count += ReplaceTextGroup(group, data, usedKeys);
        }
        return count + ReplaceTextGroup(group, data, usedKeys);
    }

    private static List<string> ScanUnresolvedPptx(PresentationDocument doc)
    {
        var unresolved = new HashSet<string>();
        foreach (var slide in doc.PresentationPart!.SlideParts)
        {
            foreach (var root in new OpenXmlElement?[] { slide.Slide, slide.NotesSlidePart?.NotesSlide })
            {
                if (root == null) continue;
                foreach (var para in root.Descendants<Drawing.Paragraph>())
                    foreach (Match m in PlaceholderPattern.Matches(para.InnerText))
                        unresolved.Add(m.Groups[1].Value);
            }
        }
        return unresolved.OrderBy(x => x).ToList();
    }
}
