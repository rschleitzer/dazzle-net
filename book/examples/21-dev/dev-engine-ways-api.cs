using Dazzle.Pdf;

foreach (var sheet in new[] { "dev-engine-tool", "dev-engine-map" })
{
    try
    {
        DssslProcessor.GeneratePdf("dev-engine.xml", sheet + ".dsl", sheet + "-api.pdf");
        Console.WriteLine($"{sheet}: {sheet}-api.pdf");
    }
    catch (DssslProcessingException e)
    {
        Console.WriteLine($"{sheet}: {e.Message}");
    }
}
