// The driver of the engine: as OpenJade.Style.StyleEngine and DssslApp.processGrove do it (openjade-net,
// from OpenJade, Copyright (c) 1996, 1997 James Clark), with what those leave out.

namespace Dazzle.Pdf;

using OpenSP;
using OpenJade.Grove;
using OpenJade.Style;

/// <summary>
/// One stylesheet, read and run over a document: the tool and <see cref="DssslProcessor"/> drive the engine
/// through it, so that a stylesheet means the same to both. It does what the engine's StyleEngine does, and in
/// addition it reads the definitions of the command line, which StyleEngine collects and never reads.
/// </summary>
internal sealed class StylesheetRun
{
    private readonly Interpreter interpreter_;
    private readonly Messenger messenger_;
    private readonly System.Collections.Generic.List<string> definitions_ = new();

    public StylesheetRun(Messenger messenger, GroveManager groveManager, bool dsssl2, bool strictMode,
        FOTBuilder.ExtensionTableEntry[] extensions)
    {
        messenger_ = messenger;
        interpreter_ = new Interpreter(groveManager, messenger, extensions);
        interpreter_.setUnitsPerInch(72000);
        interpreter_.setDebugMode(false);
        interpreter_.setDsssl2(dsssl2);
        interpreter_.setStrictMode(strictMode);
    }

    /// <summary>
    /// A definition from the command line, as Jade has it: <c>name</c> is #t, <c>name=value</c> a string, and what
    /// begins with a parenthesis is taken as it stands.
    /// </summary>
    public void Define(string definition)
    {
        int equals = definition.IndexOf('=');
        if (definition.StartsWith('('))
            definitions_.Add(definition);
        else if (equals <= 0)
            definitions_.Add($"(define {definition} #t)");
        else
            definitions_.Add($"(define {definition[..equals]} \""
                + definition[(equals + 1)..].Replace("\\", "\\\\").Replace("\"", "\\\"") + "\")");
    }

    public void Parse(SgmlParser specParser, CharsetInfo charset, StringC id)
    {
        var handler = new DssslSpecEventHandler(messenger_);
        var parts = new System.Collections.Generic.List<DssslSpecEventHandler.Part>();
        handler.load(specParser, charset, id, parts);

        // from the last part to the first: a definition read later replaces an earlier one
        for (int k = parts.Count - 1; k >= 0; k--)
            for (var iter = parts[k].iter(); iter.done() == 0; iter.next())
            {
                iter.cur()!.makeInputSource(handler, out var source);
                if (source != null) new SchemeParser(interpreter_, source).parse();
            }
        // the command line comes last, and so before what the stylesheet defines
        foreach (var definition in definitions_)
            new SchemeParser(interpreter_, new InternalInputSource(new StringC(definition), InputSourceOrigin.make())).parse();
        interpreter_.compile();
    }

    public void Process(NodePtr node, FOTBuilder builder) => new ProcessContextImpl(interpreter_, builder).process(node);
}

/// <summary>The files the stylesheets of the engine read by name: builtins.dsl, and those of read-entity.</summary>
internal static class SgmlFiles
{
    /// <summary>
    /// The directory of the files that come with Dazzle.Pdf: sgml/ beside the assembly or, where it has no place of
    /// its own (a single file, a native program), beside the program.
    /// </summary>
    [System.Diagnostics.CodeAnalysis.UnconditionalSuppressMessage("SingleFile", "IL3000",
        Justification = "empty in a single file: what follows is for that")]
    public static string Directory
    {
        get
        {
            var assembly = Path.GetDirectoryName(typeof(SgmlFiles).Assembly.Location);
            if (!string.IsNullOrEmpty(assembly) && System.IO.Directory.Exists(Path.Combine(assembly, "sgml")))
                return Path.Combine(assembly, "sgml");
            return Path.Combine(AppContext.BaseDirectory, "sgml");
        }
    }

    /// <summary>The text of a file: beside the catalog, among the files that come with Dazzle.Pdf, or as it is named.</summary>
    public static bool Read(string? catalogDirectory, string name, out StringC content)
    {
        content = new StringC();
        foreach (var path in new[]
                 {
                     string.IsNullOrEmpty(catalogDirectory) ? null : Path.Combine(catalogDirectory, name),
                     Path.Combine(Directory, name), name, Path.Combine("sgml", name)
                 })
        {
            if (string.IsNullOrEmpty(path) || !File.Exists(path)) continue;
            try
            {
                content = new StringC(File.ReadAllText(path));
                return true;
            }
            catch (Exception e) when (e is IOException or UnauthorizedAccessException)
            {
                // the next place
            }
        }
        return false;
    }
}
