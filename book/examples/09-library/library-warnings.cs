using Dazzle.Pdf;

// each warning to a function of the program, when the PDF is written
DssslProcessor.GeneratePdf("library-warnings.xml", "library-warnings.dsl",
    "library-warnings.pdf", null, warning => Console.WriteLine($"log: {warning}"));

// or all of them with the result
PdfResult result = DssslProcessor.GeneratePdfWithLocations(
    "library-warnings.xml", "library-warnings.dsl");
Console.WriteLine($"{result.Pdf.Length > 0}, {result.Warnings.Count} warnings");
