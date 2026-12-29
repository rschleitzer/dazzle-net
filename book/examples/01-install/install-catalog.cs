using Dazzle.Pdf;

string catalog = Path.Combine(AppContext.BaseDirectory, "sgml", "catalog");
DssslProcessor.GeneratePdf("install-letter.xml", "install-letter.dsl", "install-catalog.pdf", catalog);
Console.WriteLine($"install-catalog.pdf: {new FileInfo("install-catalog.pdf").Length > 0}");
