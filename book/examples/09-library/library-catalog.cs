using Dazzle.Pdf;

try
{
    DssslProcessor.GeneratePdfBytes("library-letter.xml", "library-letter.dsl", "gone/catalog");
    Console.WriteLine("a PDF");
}
catch (DssslProcessingException e)
{
    Console.WriteLine(e.Message);
}
