using Dazzle;
using Dazzle.Pdf;
using OpenJade.Style;
using OpenSP;

System.Environment.SetEnvironmentVariable("SP_ENCODING", "utf-8");

var catalog = DssslProcessor.BundledCatalogPath();
var declaration = Path.Combine(Path.GetDirectoryName(catalog)!, "xml.dcl");

var writer = new Writer();
int status = writer.run(["-c", catalog, "-d", "library-files.dsl", declaration, "library-letter.xml"]);
writer.Backend?.Finish();

Console.WriteLine($"status {status}");
Console.Write(File.ReadAllText("library-out/letter.txt"));

// the application the backend asks for: the engine's own, with this backend in it
class Writer : DssslApp
{
    public Writer() : base(72000) { }

    public TransformFOTBuilder? Backend { get; private set; }

    public override FOTBuilder? makeFOTBuilder(out FOTBuilder.ExtensionTableEntry[]? extensions)
    {
        extensions = TransformFOTBuilder.GetExtensions();
        return Backend = new TransformFOTBuilder(this, false, []);
    }
}
