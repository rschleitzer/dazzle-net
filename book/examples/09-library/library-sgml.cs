using Dazzle.Pdf;

// a directory with the files of the package, and an xml.dcl that is empty:
// no declaration for XML is read before the document, and it is SGML
var bundled = Path.GetDirectoryName(DssslProcessor.BundledCatalogPath())!;
Directory.CreateDirectory("library-dtds");
foreach (var file in Directory.GetFiles(bundled))
    File.Copy(file, Path.Combine("library-dtds", Path.GetFileName(file)), true);
File.WriteAllText("library-dtds/xml.dcl", "");

Try(null);
Try("library-dtds/catalog");

void Try(string? catalog)
{
    try
    {
        DssslProcessor.GeneratePdf("library-letter.sgml", "library-letter.dsl", "library-sgml.pdf", catalog);
        Console.WriteLine("library-sgml.pdf");
    }
    catch (DssslProcessingException e)
    {
        Console.WriteLine(e.Message);
    }
}
