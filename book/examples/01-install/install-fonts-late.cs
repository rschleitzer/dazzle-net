using Dazzle.Pdf;
using PdfSharp.Fonts;

DssslProcessor.GeneratePdf("install-letter.xml", "install-letter.dsl", "install-fonts-late.pdf");
try
{
    GlobalFontSettings.FontResolver = new Late();
}
catch (InvalidOperationException e)
{
    Console.WriteLine(e.Message);
}

class Late : IFontResolver
{
    public FontResolverInfo? ResolveTypeface(string familyName, bool isBold, bool isItalic) => null;
    public byte[]? GetFont(string faceName) => null;
}
