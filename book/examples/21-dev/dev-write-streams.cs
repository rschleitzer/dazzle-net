// A stream that only goes forward, and one that can go back.
using System.IO.Compression;
using System.Text;
using Dazzle.Pdf;

using var file = new MemoryStream();
using (var packed = new GZipStream(file, CompressionMode.Compress, leaveOpen: true))
{
    DssslProcessor.GeneratePdf("dev-layout.xml", "dev-layout-places.dsl", packed);
    Console.WriteLine($"packed, and still open: {packed.CanWrite}");
}
file.Position = 0;
var head = new byte[5];
using (var unpacked = new GZipStream(file, CompressionMode.Decompress, leaveOpen: true))
    unpacked.ReadExactly(head);
Console.WriteLine($"it holds {Encoding.ASCII.GetString(head)}...");

file.SetLength(0);
DssslProcessor.GeneratePdf("dev-layout.xml", "dev-layout-places.dsl", file);
Console.WriteLine($"written, and still open: {file.CanWrite}");
