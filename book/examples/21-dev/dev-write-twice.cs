// The same document written twice: how far the bytes are the same.
using System.Text;
using System.Text.RegularExpressions;
using Dazzle.Pdf;

string Write() => Encoding.Latin1.GetString(
    DssslProcessor.GeneratePdfBytes("dev-layout.xml", "dev-layout-places.dsl"));
string Without(string pdf, string pattern) => Regex.Replace(pdf, pattern, "");

var first = Write();
Thread.Sleep(1100);
var second = Write();
Console.WriteLine($"as long: {first.Length == second.Length}, the same: {first == second}");
foreach (var (what, pattern) in new[]
{
    ("the date", @"D:\d{14}|\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d"),
    ("the number of the file", @"/ID\[.*?\]"),
    ("the prefix of a font", @"[A-Z]{6}\+"),
    ("the numbers in the metadata", @"uuid:[-0-9a-fA-F]+"),
})
{
    first = Without(first, pattern);
    second = Without(second, pattern);
    Console.WriteLine($"without {what}: {(first == second ? "the same" : "not the same")}");
}
