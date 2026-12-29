using System.Text;
using Dazzle.Pdf;

var letter = File.ReadAllText("library-letter.xml");
var sheet = File.ReadAllText("library-letter.dsl").Replace("(process-children)))\n</", "(literal \"» \") (process-children)))\n</");
File.WriteAllText("library-coded.dsl", sheet, new UTF8Encoding(false));

Set("UTF-8", new UTF8Encoding(false));
Set("ISO-8859-1", Encoding.Latin1);
Set("UTF-16", Encoding.Unicode);

// the declaration says one encoding, the file is in another
Set("UTF-8", Encoding.Latin1);

void Set(string declared, Encoding encoding)
{
    var text = letter.Replace("UTF-8", declared).Replace("—", "-");
    File.WriteAllText("library-coded.xml", text, encoding);
    Console.WriteLine($"-- it says {declared}, it is {encoding.WebName}");
    try
    {
        var pdf = DssslProcessor.GeneratePdfBytes("library-coded.xml", "library-coded.dsl");
        File.WriteAllBytes($"library-{declared}-{encoding.WebName}.pdf", pdf);
    }
    catch (DssslProcessingException e)
    {
        Console.WriteLine(string.Join("\n", e.Message.Split('\n').Take(2)));
    }
}
