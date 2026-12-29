// A stream that cannot go back, and one that can.
using System.IO.Compression;
using Dazzle.Pdf;

using var file = new MemoryStream();
using (var packed = new GZipStream(file, CompressionMode.Compress, leaveOpen: true))
{
    try
    {
        DssslProcessor.GeneratePdf("dev-layout.xml", "dev-layout-places.dsl", packed);
        Console.WriteLine("written");
    }
    catch (NotSupportedException)
    {
        Console.WriteLine("not supported");
    }
}
DssslProcessor.GeneratePdf("dev-layout.xml", "dev-layout-places.dsl", file);
Console.WriteLine($"written, and still open: {file.CanWrite}");
