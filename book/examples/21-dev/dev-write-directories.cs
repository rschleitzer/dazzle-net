using System.Reflection;
using Dazzle.Pdf;
using PdfSharp.Fonts;

// The resolver of a Linux system, over a directory laid like one: the class is internal, so it is made by reflection.
var type = typeof(DssslProcessor).Assembly.GetType("Dazzle.Pdf.DirectoryFontResolver")!;
IFontResolver Over(string directory) => (IFontResolver)Activator.CreateInstance(type,
    BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic, null,
    new object?[] { new[] { directory }, null, true }, null)!;

const string mac = "/System/Library/Fonts/Supplemental/";
Directory.CreateDirectory("dev-fonts/truetype/a");
Directory.CreateDirectory("dev-fonts/opentype");
Directory.CreateDirectory("dev-fonts-none");
File.Copy(mac + "Arial.ttf", "dev-fonts/truetype/a/one.ttf", true);
File.Copy(mac + "Arial Bold.ttf", "dev-fonts/truetype/a/two.ttf", true);
File.Copy(mac + "Times New Roman.ttf", "dev-fonts/opentype/three.TTF", true);
File.WriteAllText("dev-fonts/truetype/a/none.ttf", "not a font");
if (!Directory.Exists("dev-fonts/back")) Directory.CreateSymbolicLink("dev-fonts/back", ".");
if (!Directory.Exists("dev-fonts/again")) Directory.CreateSymbolicLink("dev-fonts/again", ".");

var fonts = Over("dev-fonts");
foreach (var (family, bold, italic) in new[] { ("Arial", true, false), ("arial", false, true), ("Garamond", false, false), ("Courier", true, false) })
{
    var face = fonts.ResolveTypeface(family, bold, italic)!;
    Console.WriteLine($"{family}{(bold ? " bold" : "")}{(italic ? " italic" : "")}: {Path.GetFileName(face.FaceName)}"
        + (face.MustSimulateBold ? ", made bold" : "") + (face.MustSimulateItalic ? ", made italic" : ""));
}
try
{
    type.GetMethod("Require")!.Invoke(Over("dev-fonts-none"), null);
}
catch (TargetInvocationException e)
{
    Console.WriteLine($"{e.InnerException!.GetType().Name}: {e.InnerException.Message}");
}
