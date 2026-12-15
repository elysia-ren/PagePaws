using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace DocBatchMaster.Tests.Support;

internal static class OpenXmlTestDocs
{
    public static void Create(string path, Action<WordprocessingDocument>? build = null)
    {
        using var document = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document);
        var main = document.AddMainDocumentPart();
        main.Document = new Document(new Body());
        build?.Invoke(document);
        main.Document.Save();
        document.Save();
    }

    public static Paragraph AddParagraph(WordprocessingDocument document, params string[] runTexts)
    {
        var body = document.MainDocumentPart!.Document!.Body!;
        var paragraph = new Paragraph();
        foreach (var runText in runTexts)
        {
            paragraph.Append(new Run(new Text(runText) { Space = SpaceProcessingModeValues.Preserve }));
        }
        body.Append(paragraph);
        return paragraph;
    }

    public static string BodyText(string path)
    {
        using var document = WordprocessingDocument.Open(path, false);
        return document.MainDocumentPart!.Document!.Body!.InnerText;
    }

    public static List<string> ParagraphTexts(string path)
    {
        using var document = WordprocessingDocument.Open(path, false);
        return document.MainDocumentPart!.Document!.Body!.Descendants<Paragraph>()
            .Select(p => p.InnerText)
            .ToList();
    }

    public static List<string> RunTexts(string path, int paragraphIndex = 0)
    {
        using var document = WordprocessingDocument.Open(path, false);
        var paragraph = document.MainDocumentPart!.Document!.Body!.Descendants<Paragraph>().ElementAt(paragraphIndex);
        return paragraph.Descendants<Run>().Select(r => r.InnerText).ToList();
    }
}
