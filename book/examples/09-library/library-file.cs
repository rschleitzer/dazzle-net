using Dazzle.Pdf;

File.WriteAllText("library-file.pdf", "yesterday's letter");
try
{
    DssslProcessor.GeneratePdf("library-letter.xml", "library-gone.dsl", "library-file.pdf");
}
catch (DssslProcessingException)
{
    Console.WriteLine($"library-file.pdf has {new FileInfo("library-file.pdf").Length} bytes");
}

// the bytes first, the file only when there are any
File.WriteAllText("library-file.pdf", "yesterday's letter");
try
{
    var pdf = DssslProcessor.GeneratePdfBytes("library-letter.xml", "library-gone.dsl");
    if (pdf.Length > 0)
        File.WriteAllBytes("library-file.pdf", pdf);
}
catch (DssslProcessingException e)
{
    Console.WriteLine(e.Message);
}
Console.WriteLine($"library-file.pdf holds: {File.ReadAllText("library-file.pdf")}");
File.Delete("library-file.pdf");
