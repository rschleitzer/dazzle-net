// Where the elements with an ID begin, as the library says it.
using Dazzle.Pdf;

var result = DssslProcessor.GeneratePdfWithLocations("dev-layout.xml", "dev-layout-places.dsl");
foreach (var id in new[] { "one", "heading", "text", "r1", "r2", "r3", "r4", "end" })
    Console.WriteLine(result.Locations.TryGetValue(id, out var at)
        ? $"{id}: page {at.Page}, {at.X} {at.Y}" : $"{id}: none");
File.WriteAllBytes("dev-layout-places.pdf", result.Pdf);
