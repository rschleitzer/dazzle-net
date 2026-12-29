using System.Text;
using Dazzle.Pdf;

// to a file
DssslProcessor.GeneratePdf("library-letter.xml", "library-letter.dsl", "library-first.pdf");

// to a stream
using (var stream = File.Create("library-stream.pdf"))
    DssslProcessor.GeneratePdf("library-letter.xml", "library-letter.dsl", stream);

// to memory
byte[] pdf = DssslProcessor.GeneratePdfBytes("library-letter.xml", "library-letter.dsl");

Console.WriteLine(Encoding.ASCII.GetString(pdf, 0, 5));
Console.WriteLine(pdf.Length == new FileInfo("library-first.pdf").Length);
