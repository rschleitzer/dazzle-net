using Dazzle.Pdf;

DssslProcessor.GeneratePdf("install-letter.xml", "install-letter.dsl", "install-program.pdf");
Console.WriteLine($"install-program.pdf: {new FileInfo("install-program.pdf").Length > 0}");
