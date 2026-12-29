using Dazzle.Pdf;
using PdfSharp.Drawing;
using PdfSharp.Pdf.IO;

PdfResult result = DssslProcessor.GeneratePdfWithLocations("library-letter.xml", "library-letter.dsl");

foreach (var (id, place) in result.Locations)
    Console.WriteLine(FormattableString.Invariant($"{id}: page {place.Page}, {place.X:0.0} from the left, {place.Y:0.0} from the top"));

// a bar in the margin beside the paragraph "offer"
var offer = result.Locations["offer"];
using var pdf = PdfReader.Open(new MemoryStream(result.Pdf), PdfDocumentOpenMode.Modify);
using (var page = XGraphics.FromPdfPage(pdf.Pages[offer.Page - 1]))
    page.DrawRectangle(XBrushes.Firebrick, offer.X - 10, offer.Y, 3, 14);
pdf.Save("library-marked.pdf");
