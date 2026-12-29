using Dazzle.Pdf;

// a program whose directory sgml was left behind asks for a catalog that is not there
string catalog = Path.Combine(AppContext.BaseDirectory, "elsewhere", "catalog");
DssslProcessor.GeneratePdf("install-letter.xml", "install-letter.dsl", "install-missing.out", catalog);
Console.WriteLine($"install-missing.out: {new FileInfo("install-missing.out").Length} bytes");
Console.WriteLine($"the catalog is there: {File.Exists(DssslProcessor.BundledCatalogPath())}");
