namespace Dazzle.Pdf;

using OpenSP;
using OpenJade.Grove;
using OpenJade.SPGrove;
using OpenJade.Style;
using Char = System.UInt32;

/// <summary>
/// Drives the OpenJade DSSSL engine to produce PDF output.
/// No CLI app hierarchy, no environment variables — just .NET objects.
/// </summary>
/// <remarks>
/// Every method throws a <see cref="DssslProcessingException"/> where the document or the stylesheet has an error the
/// engine reports, and where there would be no page: never an empty PDF.
/// </remarks>
public static class DssslProcessor
{
    /// <summary>
    /// Process an XML document with a DSSSL stylesheet and write PDF to a stream.
    /// </summary>
    /// <param name="xmlPath">Path to the XML document</param>
    /// <param name="dssslPath">Path to the DSSSL stylesheet (.dsl)</param>
    /// <param name="output">Stream to write the PDF to</param>
    /// <param name="catalogPath">Optional path to an SGML catalog file (defaults to bundled catalog)</param>
    /// <exception cref="DssslProcessingException">An error in the document or the stylesheet, or no page at all.</exception>
    public static void GeneratePdf(string xmlPath, string dssslPath, Stream output,
        string? catalogPath = null)
    {
        Generate(xmlPath, dssslPath, output, catalogPath);
    }

    /// <summary>
    /// Process an XML document with a DSSSL stylesheet and return the PDF together with where the
    /// elements that have an ID (an attribute declared <c>ID</c> in the document's DTD) begin.
    /// </summary>
    public static PdfResult GeneratePdfWithLocations(string xmlPath, string dssslPath,
        string? catalogPath = null)
    {
        using var ms = new MemoryStream();
        var locations = Generate(xmlPath, dssslPath, ms, catalogPath);
        return new PdfResult(ms.ToArray(), locations);
    }

    // Before 0.15.0 the library did not read builtins.dsl: a call of one of its procedures gave its first argument, and
    // that can have been right (string-ci=? of an attribute that is not there, in a condition). So that every document
    // that was set before is set now, a run that ends in an error is made again as it was; the error counts where that
    // one ends in one too.
    private static IReadOnlyDictionary<string, PdfElementLocation> Generate(string xmlPath, string dssslPath,
        Stream output, string? catalogPath)
    {
        catalogPath ??= BundledCatalogPath();
        try
        {
            return Generate(xmlPath, dssslPath, output, catalogPath, true);
        }
        catch (StylesheetException e)
        {
            try
            {
                return Generate(xmlPath, dssslPath, output, catalogPath, false);
            }
            catch (Exception)
            {
                System.Runtime.ExceptionServices.ExceptionDispatchInfo.Throw(e.InnerException!);
                throw;
            }
        }
    }

    // Marks an exception a second run cannot be without
    internal const string Final = "Dazzle.Pdf.Final";

    // An exception while the stylesheet was read or run, after the document was read
    private sealed class StylesheetException(Exception inner) : Exception(inner.Message, inner);

    private static IReadOnlyDictionary<string, PdfElementLocation> Generate(string xmlPath, string dssslPath,
        Stream output, string catalogPath, bool builtins)
    {

        // Coding system: XMLCodingSystem takes the encoding from the XML declaration (UTF-8 without one).
        // No SP_CHARSET_FIXED or SP_ENCODING env vars needed.
        var codingSystemKit = CodingSystemKit.make(null)!;
        var inputCodingSystemKit = new ConstPtr<InputCodingSystemKit>(codingSystemKit);
        var systemCharset = codingSystemKit.systemCharset();
        var xmlCodingSystem = new XMLCodingSystem(inputCodingSystemKit.pointer()!);

        // Entity manager with file system storage, using XML coding system for UTF-8 support
        var storageMgr = new PosixStorageManager("OSFILE", systemCharset, xmlCodingSystem, 5);
        var entityManager = ExtendEntityManager.make(storageMgr, xmlCodingSystem, inputCodingSystemKit, true);

        // SGML catalog (resolves PUBLIC identifiers for DSSSL DTD, document DTD, etc.)
        if (File.Exists(catalogPath))
        {
            var catalogs = new Vector<StringC>();
            catalogs.push_back(new StringC(catalogPath));
            var catalogManager = SOCatalogManager.make(catalogs, 0, systemCharset, systemCharset, true);
            entityManager.setCatalogManager(catalogManager);
        }

        // Messenger: captures errors with file:line:column location
        var messageStream = new StrOutputCharStream();
        var messenger = new MessageReporter(messageStream);

        // Merge xml.dcl + document path into one sysid (xml.dcl tells OpenSP this is XML)
        var xmlDclPath = Path.Combine(
            Path.GetDirectoryName(catalogPath!) ?? "", "xml.dcl");
        var docSysid = new StringC();
        var sysids = new Vector<StringC>(2);
        sysids[0] = new StringC(xmlDclPath);
        sysids[1] = new StringC(xmlPath);
        entityManager.mergeSystemIds(sysids, false, systemCharset, messenger, docSysid);

        // Parse the XML document into a grove
        var docParams = new SgmlParser.Params();
        docParams.sysid = docSysid;
        docParams.entityManager = new Ptr<EntityManager>(entityManager);
        docParams.options = new ParserOptions();

        var docParser = new SgmlParser(docParams);
        docParser.allLinkTypesActivated();

        var rootNode = new NodePtr();
        var groveBuilder = GroveBuilder.make(0, messenger, null, false, ref rootNode);
        docParser.parseAll(groveBuilder, 0);
        if (groveBuilder is GroveBuilderMessageEventHandler gbeh)
            gbeh.markComplete();

        // Check for XML parsing errors
        ThrowOnErrors(messageStream, "XML document parsing failed");

        try
        {
            return Set(rootNode, dssslPath, output, catalogPath, builtins, entityManager, systemCharset, messageStream, messenger);
        }
        // (not where the caller's stream fails, which may have a part of the PDF, nor where no font is found)
        catch (Exception e) when (builtins && !e.Data.Contains(Final) && e is not (IOException or ObjectDisposedException or OperationCanceledException))
        {
            throw new StylesheetException(e);
        }
    }

    private static IReadOnlyDictionary<string, PdfElementLocation> Set(NodePtr rootNode, string dssslPath, Stream output,
        string catalogPath, bool builtins, ExtendEntityManager entityManager, CharsetInfo systemCharset,
        StrOutputCharStream messageStream, MessageReporter messenger)
    {
        // Parse the DSSSL specification
        var specParams = new SgmlParser.Params();
        specParams.sysid = new StringC(dssslPath);
        specParams.entityManager = new Ptr<EntityManager>(entityManager);
        specParams.options = new ParserOptions();

        var specParser = new SgmlParser(specParams);
        specParser.allLinkTypesActivated();

        // Create FOT builder and style engine
        var extensions = PdfFOTBuilder.GetExtensions();
        var groveManager = new SimpleGroveManager(Path.GetDirectoryName(catalogPath), builtins);
        var stylesheet = new StylesheetRun(messenger, groveManager, false, false, extensions);

        stylesheet.Parse(specParser, systemCharset, new StringC());
        ThrowOnErrors(messageStream, "DSSSL stylesheet parsing failed");

        // Process document → FOT builder → PDF
        var fotBuilder = new PdfFOTBuilder(messenger, "");
        stylesheet.Process(rootNode, fotBuilder);
        ThrowOnErrors(messageStream, "DSSSL processing failed");
        if (fotBuilder.Errors.Count > 0)
            throw new DssslProcessingException("DSSSL processing failed:\n" + string.Join("\n", fotBuilder.Errors.Distinct()));
        try
        {
            fotBuilder.Finish(output);
        }
        catch (DssslProcessingException e) when (!File.Exists(catalogPath))
        {
            // without it no stylesheet is found to be one, and nothing else says so
            throw new DssslProcessingException($"{e.Message} (the SGML catalog \"{catalogPath}\" is not there)");
        }
        return fotBuilder.ElementLocations;
    }

    /// <summary>
    /// Process an XML document with a DSSSL stylesheet and write PDF to a file. The file is written when the PDF is
    /// there: after an error there is none, and one that was there before is untouched.
    /// </summary>
    /// <exception cref="DssslProcessingException">An error in the document or the stylesheet, or no page at all.</exception>
    public static void GeneratePdf(string xmlPath, string dssslPath, string outputPath,
        string? catalogPath = null)
    {
        File.WriteAllBytes(outputPath, GeneratePdfBytes(xmlPath, dssslPath, catalogPath));
    }

    /// <summary>
    /// Process an XML document with a DSSSL stylesheet and return PDF as byte array.
    /// </summary>
    /// <exception cref="DssslProcessingException">An error in the document or the stylesheet, or no page at all.</exception>
    public static byte[] GeneratePdfBytes(string xmlPath, string dssslPath,
        string? catalogPath = null)
    {
        using var ms = new MemoryStream();
        GeneratePdf(xmlPath, dssslPath, ms, catalogPath);
        return ms.ToArray();
    }

    /// <summary>
    /// Returns the path to the SGML catalog bundled with Dazzle.Pdf.
    /// </summary>
    public static string BundledCatalogPath() => Path.Combine(SgmlFiles.Directory, "catalog");

    private static void ThrowOnErrors(StrOutputCharStream messageStream, string context)
    {
        var str = new StringC();
        messageStream.extractString(str);
        var messages = str.ToString().Trim();
        if (!string.IsNullOrEmpty(messages))
            throw new DssslProcessingException($"{context}:\n{messages}");
    }

    // What the engine asks for by name: builtins.dsl when it starts, and the files of read-entity
    private sealed class SimpleGroveManager(string? catalogDirectory, bool builtins) : GroveManager
    {
        // (the engine never asks for another document)
        public override bool load(StringC sysid, System.Collections.Generic.List<StringC> active,
            NodePtr parent, ref NodePtr rootNode, System.Collections.Generic.List<StringC> architecture) => false;

        public override bool readEntity(StringC name, out StringC content)
        {
            content = new StringC();
            return (builtins || name.ToString() != "builtins.dsl") && SgmlFiles.Read(catalogDirectory, name.ToString(), out content);
        }

        public override void mapSysid(ref StringC sysid) { }
    }
}

/// <summary>A PDF and where the elements with an ID begin in it, by their ID.</summary>
public sealed record PdfResult(byte[] Pdf, IReadOnlyDictionary<string, PdfElementLocation> Locations);

/// <summary>
/// Thrown where a document cannot be set: an error in it or in the stylesheet, as the engine reports it (with file, line
/// and column), something the PDF backend does not do, or no page at all.
/// </summary>
public class DssslProcessingException : Exception
{
    public DssslProcessingException(string message) : base(message) { }
}
