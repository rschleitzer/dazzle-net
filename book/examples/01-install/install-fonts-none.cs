using Dazzle.Pdf;
using PdfSharp.Fonts;

// a machine without any font: the resolver has none
GlobalFontSettings.FontResolver = new NoFonts();
try
{
    DssslProcessor.GeneratePdf("install-letter.xml", "install-letter.dsl", "install-fonts-none.out");
}
catch (Exception e)
{
    Console.WriteLine($"{e.GetType().Name}: {e.Message}");
}

class NoFonts : IFontResolver
{
    public FontResolverInfo? ResolveTypeface(string familyName, bool isBold, bool isItalic)
    {
        Console.WriteLine($"asked for {familyName}");
        return null;
    }

    public byte[]? GetFont(string faceName) => null;
}
