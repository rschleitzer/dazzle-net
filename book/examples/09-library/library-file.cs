using Dazzle.Pdf;

File.WriteAllText("library-file.pdf", "yesterday's letter");
try
{
    DssslProcessor.GeneratePdf("library-letter.xml", "library-gone.dsl", "library-file.pdf");
}
catch (DssslProcessingException e)
{
    Console.WriteLine(e.Message);
}
Console.WriteLine($"library-file.pdf holds: {File.ReadAllText("library-file.pdf")}");
File.Delete("library-file.pdf");
