using Dazzle.Pdf;

// a program whose directory sgml was left behind asks for a catalog that is not there
string catalog = Path.Combine("elsewhere", "catalog");
try
{
    DssslProcessor.GeneratePdf("install-letter.xml", "install-letter.dsl", "install-missing.out", catalog);
}
catch (DssslProcessingException e)
{
    Console.WriteLine(e.Message);
}
Console.WriteLine($"the file is there: {File.Exists("install-missing.out")}");
Console.WriteLine($"the catalog is there: {File.Exists(DssslProcessor.BundledCatalogPath())}");
