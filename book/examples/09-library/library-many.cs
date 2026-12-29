using System.Collections.Concurrent;
using Dazzle.Pdf;

var letter = File.ReadAllText("library-letter.xml");
Directory.CreateDirectory("library-letters");
for (int i = 1; i <= 40; i++)
    File.WriteAllText($"library-letters/{i}.xml", letter.Replace("reader", $"reader {i}"));

// the first one alone: it finds the fonts for all that follow
DssslProcessor.GeneratePdfBytes("library-letters/1.xml", "library-letter.dsl");

var failed = new ConcurrentBag<string>();
var done = new ConcurrentBag<int>();
Parallel.For(1, 41, i =>
{
    try
    {
        byte[] pdf = DssslProcessor.GeneratePdfBytes($"library-letters/{i}.xml", "library-letter.dsl");
        if (pdf.Length > 0)
            done.Add(i);
    }
    catch (DssslProcessingException e)
    {
        failed.Add($"{i}: {e.Message}");
    }
});
Console.WriteLine($"{done.Count} set, {failed.Count} failed");
