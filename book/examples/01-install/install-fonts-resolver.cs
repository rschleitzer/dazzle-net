using Dazzle.Pdf;
using PdfSharp.Fonts;

// before the first PDF of the program
const string fonts = "/System/Library/Fonts/Supplemental";
GlobalFontSettings.FontResolver = new FileFonts(new()
{
    { ("House Serif", false, false), Path.Combine(fonts, "Georgia.ttf") },
    { ("House Serif", true, false), Path.Combine(fonts, "Georgia Bold.ttf") },
    { ("Liberation Sans", false, false), Path.Combine(fonts, "Verdana.ttf") },
});

DssslProcessor.GeneratePdf("install-fonts-resolver.xml", "install-fonts.dsl", "install-fonts-resolver.pdf");

// families, each with the files of its faces
class FileFonts(Dictionary<(string Family, bool Bold, bool Italic), string> files) : IFontResolver
{
    public FontResolverInfo? ResolveTypeface(string familyName, bool isBold, bool isItalic)
    {
        // the face itself; else the upright one, made bold or slanted by PDFsharp
        if (files.TryGetValue((familyName, isBold, isItalic), out var face))
            return new FontResolverInfo(face);
        if (files.TryGetValue((familyName, false, false), out face))
            return new FontResolverInfo(face, isBold, isItalic);
        Console.WriteLine($"no font for {familyName}");
        return null;
    }

    public byte[]? GetFont(string faceName) => File.ReadAllBytes(faceName);
}
