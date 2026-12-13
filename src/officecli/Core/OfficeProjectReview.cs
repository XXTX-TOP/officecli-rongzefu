// SPDX-License-Identifier: Apache-2.0

using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeCli.Handlers;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;
using S = DocumentFormat.OpenXml.Spreadsheet;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace OfficeCli.Core;

internal sealed class OfficeProjectReview
{
    public JsonObject Details { get; } = new();
    public JsonArray Issues { get; } = new();
    public bool Passed => Issues.Count == 0;

    public static OfficeProjectReview Inspect(string path)
    {
        var result = new OfficeProjectReview();
        using (var handler = DocumentHandlerFactory.OpenForReview(path))
            foreach (var error in handler.Validate())
                result.Issues.Add((JsonNode?)$"Schema {error.Part} {error.Path}: {error.Description}");
        switch (Path.GetExtension(path).ToLowerInvariant())
        {
            case ".docx": result.Word(path); break;
            case ".xlsx": result.Workbook(path); break;
            case ".pptx": result.Slides(path); break;
            default: throw new ArgumentException("Project review supports .docx, .xlsx and .pptx.");
        }
        return result;
    }

    private void Fields(string text, string location)
    {
        if (!text.Contains("{{", StringComparison.Ordinal)) return;
        foreach (Match m in Regex.Matches(text, @"\{\{[^{}\r\n]+\}\}"))
            Issues.Add((JsonNode?)$"{location}: {m.Value}");
    }

    private void Word(string path)
    {
        using var doc = WordprocessingDocument.Open(path, false);
        var main = doc.MainDocumentPart ?? throw new InvalidDataException("Word document has no main part.");
        var body = main.Document?.Body ?? throw new InvalidDataException("Word document has no body.");
        Details["bodyParagraphs"] = body.Descendants<W.Paragraph>().Count();
        Details["bodyTables"] = body.Descendants<W.Table>().Count();
        Details["bodyDrawings"] = body.Descendants<W.Drawing>().Count();
        var parts = new List<OpenXmlPart> { main };
        parts.AddRange(main.HeaderParts);
        parts.AddRange(main.FooterParts);
        foreach (var part in new OpenXmlPart?[] {main.FootnotesPart, main.EndnotesPart, main.WordprocessingCommentsPart})
            if (part != null) parts.Add(part);
        foreach (var part in parts)
        {
            int index = 0;
            foreach (var p in part.RootElement!.Descendants<W.Paragraph>())
                Fields(string.Concat(p.Descendants<W.Text>().Select(t => t.Text)), $"{part.Uri} ¶{++index}");
        }
    }

    private void Workbook(string path)
    {
        using var doc = SpreadsheetDocument.Open(path, false);
        var book = doc.WorkbookPart ?? throw new InvalidDataException("Missing workbook.");
        var strings = book.SharedStringTablePart?.SharedStringTable?.Elements<S.SharedStringItem>().ToArray() ?? [];
        var sheets = new JsonArray();
        foreach (var sheet in book.Workbook?.Sheets?.Elements<S.Sheet>() ?? [])
        {
            var name = sheet.Name!.Value!;
            if (book.GetPartById(sheet.Id!) is not WorksheetPart part) continue;
            var worksheet = part.Worksheet ?? throw new InvalidDataException($"Missing worksheet {name}.");
            var missing = new JsonArray();
            var pictures = new JsonArray();
            int formulas = 0;
            foreach (var c in worksheet.Descendants<S.Cell>())
            {
                var text = c.CellValue?.Text ?? "";
                if (c.CellFormula != null)
                {
                    formulas++;
                    if (c.CellValue == null || (text.Length == 0 && c.DataType?.Value != S.CellValues.String))
                        missing.Add((JsonNode?)c.CellReference?.Value);
                }
                if (c.DataType?.Value == S.CellValues.Error) Issues.Add((JsonNode?)$"{name}!{c.CellReference}: {text}");
                if (c.DataType?.Value == S.CellValues.SharedString && int.TryParse(text, out var i) && i >= 0 && i < strings.Length)
                    text = strings[i].InnerText;
                Fields(c.InlineString?.InnerText ?? text, $"{name}!{c.CellReference}");
            }
            if (part.DrawingsPart?.WorksheetDrawing is {} drawing)
            {
                foreach (var anchor in drawing.ChildElements)
                {
                    var from = anchor.GetFirstChild<Xdr.FromMarker>();
                    foreach (var picture in anchor.Descendants<Xdr.Picture>())
                    {
                        // Excel stores zero-based anchors. Absolute-positioned pictures have no row or column.
                        pictures.Add((JsonNode)new JsonObject {
                            ["name"] = picture.NonVisualPictureProperties?.NonVisualDrawingProperties?.Name?.Value,
                            ["row"] = int.TryParse(from?.RowId?.Text, out var row) ? row + 1 : (int?)null,
                            ["column"] = int.TryParse(from?.ColumnId?.Text, out var col) ? col + 1 : (int?)null });
                    }
                }
            }
            sheets.Add((JsonNode)new JsonObject { ["name"] = name, ["formulas"] = formulas,
                ["missingCachedResult"] = missing, ["pictures"] = pictures,
                ["tables"] = part.TableDefinitionParts.Count(),
                ["hasFilter"] = worksheet.Elements<S.AutoFilter>().Any() || part.TableDefinitionParts.Any(t => t.Table?.AutoFilter != null) });
        }
        Details["worksheets"] = sheets;
    }

    private void Slides(string path)
    {
        using var doc = PresentationDocument.Open(path, false);
        var deck = doc.PresentationPart ?? throw new InvalidDataException("Missing presentation.");
        var slides = new JsonArray();
        foreach (var id in deck.Presentation?.SlideIdList?.Elements<P.SlideId>() ?? [])
        {
            var part = (SlidePart)deck.GetPartById(id.RelationshipId!);
            var page = slides.Count + 1;
            var slide = part.Slide ?? throw new InvalidDataException($"Missing slide {page}.");
            foreach (var p in slide.Descendants<A.Paragraph>())
                Fields(p.InnerText, $"Slide {page}");
            var noteShapes = part.NotesSlidePart?.NotesSlide?.Descendants<P.Shape>() ?? [];
            bool hasNotes = false;
            foreach (var shape in noteShapes)
            {
                var text = shape.TextBody?.InnerText ?? "";
                Fields(text, $"Slide {page} notes");
                if (shape.Descendants<P.PlaceholderShape>().Any(s => s.Type?.Value == P.PlaceholderValues.Body) &&
                    !string.IsNullOrWhiteSpace(text)) hasNotes = true;
            }
            slides.Add((JsonNode)new JsonObject { ["page"] = page, ["hasNotes"] = hasNotes,
                ["pictures"] = slide.Descendants<P.Picture>().Count(), ["tables"] = slide.Descendants<A.Table>().Count(),
                ["charts"] = part.ChartParts.Count() });
        }
        Details["slides"] = slides;
    }
}
