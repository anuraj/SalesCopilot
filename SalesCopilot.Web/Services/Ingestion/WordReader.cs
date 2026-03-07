using DocumentFormat.OpenXml.Packaging;
using Microsoft.Extensions.DataIngestion;
using DocumentFormat.OpenXml.Wordprocessing;

internal sealed class WordReader : IngestionDocumentReader
{
    public override Task<IngestionDocument> ReadAsync(Stream source, string identifier, string mediaType, 
        CancellationToken cancellationToken = default)
    {
        using WordprocessingDocument wordDoc = WordprocessingDocument.Open(source, false);
        var body = wordDoc.MainDocumentPart!.Document!.Body;
        var document = new IngestionDocument(identifier);
        if (body == null)
        {
            return Task.FromResult(document);
        }

        var paragraphs = body.Descendants<Paragraph>();

        if (paragraphs != null)
        {
            foreach (var paragraph in paragraphs)
            {
                if (!string.IsNullOrWhiteSpace(paragraph.InnerText))
                {
                    document.Sections.Add(new IngestionDocumentSection
                    {
                        Elements =
                        {
                            new IngestionDocumentParagraph(paragraph.InnerText)
                            {
                                Text = paragraph.InnerText
                            }
                        }
                    });
                }
            }
        }

        return Task.FromResult(document);
    }
}