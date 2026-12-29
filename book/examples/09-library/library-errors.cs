using Dazzle.Pdf;

Directory.CreateDirectory("library-wrong");
var sheet = File.ReadAllText("library-letter.dsl");
var letter = File.ReadAllText("library-letter.xml");

// a document that is not valid, stylesheets with a mistake each, stylesheets that make no page
Write("tags.xml", letter.Replace("<para id=\"end\">", "<par id=\"end\">"));
Write("value.dsl", sheet.Replace("space-after: 8pt", "space-after: 'wide"));
Write("bare.dsl", "(element letter (process-children))\n");
Write("string.dsl", sheet.Replace("(process-children)))\n</style", "(literal 7)))\n</style"));
Write("nothing.dsl", sheet.Replace("(process-children)))\n\n(element para", "(empty-sosofo)))\n\n(element para"));
Write("nopage.dsl", sheet.Replace("(element letter\n", "(element memo\n"));

Try("tags.xml", "../library-letter.dsl");
Try("gone.xml", "../library-letter.dsl");
Try("../library-letter.xml", "gone.dsl");
Try("../library-letter.xml", "bare.dsl");
Try("../library-letter.xml", "value.dsl");
Try("../library-letter.xml", "string.dsl");
Try("../library-letter.xml", "nothing.dsl");
Try("../library-letter.xml", "nopage.dsl");

void Write(string name, string text) => File.WriteAllText(Path.Combine("library-wrong", name), text);

void Try(string document, string stylesheet)
{
    Console.WriteLine($"-- {document}, {stylesheet}");
    try
    {
        DssslProcessor.GeneratePdfBytes("library-wrong/" + document, "library-wrong/" + stylesheet);
        Console.WriteLine("a PDF");
    }
    catch (DssslProcessingException e)
    {
        Console.WriteLine(e.Message);
    }
}
