using Dazzle.Pdf;

foreach (var sheet in new[] { "dev-engine-tool", "dev-engine-map" })
{
    try
    {
        var pdf = DssslProcessor.GeneratePdfBytes("dev-engine.xml", sheet + ".dsl");
        Console.WriteLine($"{sheet}: {pdf.Length} bytes");
    }
    catch (DssslProcessingException e)
    {
        Console.WriteLine($"{sheet}: {e.Message}");
    }
}
