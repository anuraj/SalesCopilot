using DocumentFormat.OpenXml.Packaging;
using Microsoft.Extensions.DataIngestion;
using DocumentFormat.OpenXml.Drawing;

internal sealed class PowerPointReader : IngestionDocumentReader
{
    public override Task<IngestionDocument> ReadAsync(Stream source, string identifier, 
        string mediaType, CancellationToken cancellationToken = default)
    {
        using PresentationDocument pptDoc = PresentationDocument.Open(source, false);
        var presentationPart = pptDoc.PresentationPart;
        var document = new IngestionDocument(identifier);

        if (presentationPart == null)
        {
            return Task.FromResult(document);
        }

        var slideParts = presentationPart.SlideParts;

        foreach (var slidePart in slideParts)
        {
            var slide = slidePart.Slide;
            if(slide == null)
            {
                continue;
            }
            
            var paragraphs = slide.Descendants<Paragraph>();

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