using Dazzle;
using Dazzle.Pdf;
using OpenJade.Style;
using OpenSP;

System.Environment.SetEnvironmentVariable("SP_ENCODING", "utf-8");

var catalog = DssslProcessor.BundledCatalogPath();
var declaration = Path.Combine(Path.GetDirectoryName(catalog)!, "xml.dcl");

int status = new Writer().run(["-c", catalog, "-d", "library-files.dsl", declaration, "library-letter.xml"]);

Console.WriteLine($"status {status}");
Console.Write(File.ReadAllText("library-out/letter.txt"));

// the application the backend asks for: the engine's own, with this backend in it
class Writer : DssslApp
{
    public Writer() : base(72000) { }

    public override FOTBuilder? makeFOTBuilder(out FOTBuilder.ExtensionTableEntry[]? extensions)
    {
        extensions = TransformFOTBuilder.GetExtensions();
        return new TransformFOTBuilder(this, false, []);
    }
}
