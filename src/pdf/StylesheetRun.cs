// The driver of the engine: as OpenJade.Style.StyleEngine and DssslApp.processGrove do it (openjade-net,
// from OpenJade, Copyright (c) 1996, 1997 James Clark), with what those leave out.

namespace Dazzle.Pdf;

using OpenSP;
using OpenJade.Grove;
using OpenJade.Style;

/// <summary>
/// One stylesheet, read and run over a document: the tool and <see cref="DssslProcessor"/> drive the engine
/// through it, so that a stylesheet means the same to both. It does what the engine's StyleEngine does, and in
/// addition it reads the definitions of the command line (StyleEngine collects them and never reads them),
/// looks through the stylesheet for what the engine passes over in silence (<see cref="StylesheetCheck"/>) and
/// notes a procedure that ends in an error the engine does not report.
/// </summary>
internal sealed class StylesheetRun
{
    /// <summary>Defined as #t in a stylesheet (or with -V): the layout is set right where it is wrong otherwise.</summary>
    public const string CorrectedLayoutName = "%corrected-layout%";

    private readonly Interpreter interpreter_;
    private readonly Messenger messenger_;
    private readonly System.Collections.Generic.List<string> definitions_ = new();
    private readonly System.Collections.Generic.List<string> warnings_ = new();
    private readonly System.Collections.Generic.List<string> lost_ = new();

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

    /// <summary>What the stylesheet says and the engine does not do, without a word of its own.</summary>
    public System.Collections.Generic.IReadOnlyList<string> Warnings => warnings_;

    /// <summary>Forms the engine cannot read and passes over: a parenthesis is missing, or there is one too many.</summary>
    public System.Collections.Generic.IReadOnlyList<string> LostForms => lost_;

    /// <summary>Whether the stylesheet is looked through for what the engine does not report.</summary>
    public bool Check { get; init; } = true;

    /// <summary>Whether the stylesheet asks for the corrected layout.</summary>
    public bool CorrectedLayout { get; private set; }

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

        var check = Check ? new StylesheetCheck(interpreter_, messenger_) : null;
        // from the last part to the first: a definition read later replaces an earlier one
        for (int k = parts.Count - 1; k >= 0; k--)
            for (var iter = parts[k].iter(); iter.done() == 0; iter.next())
            {
                var body = iter.cur()!;
                body.makeInputSource(handler, out var source);
                if (source != null && check != null)
                {
                    // the text is read twice, for the check first; what is a file of its own is opened again for that
                    Looking(() => check.Read(source));
                    if (source.asInternalInputSource() != null)
                        source.rewind(messenger_);
                    else
                        body.makeInputSource(handler, out source);
                }
                if (source != null) new SchemeParser(interpreter_, source).parse();
            }
        // the command line comes last, and so before what the stylesheet defines
        foreach (var definition in definitions_)
        {
            if (check != null)
                Looking(() => check.Read(new InternalInputSource(new StringC(definition), InputSourceOrigin.make())));
            new SchemeParser(interpreter_, new InternalInputSource(new StringC(definition), InputSourceOrigin.make())).parse();
        }

        var asked = interpreter_.lookup(new StringC(CorrectedLayoutName));
        CorrectedLayout = asked.defined(out _, out _) && asked.computeValue(true, interpreter_) is TrueObj;
        if (check != null)
        {
            Looking(() => check.Finish(lost_, warnings_));
            foreach (var name in check.Names)
                Watch(interpreter_.lookup(new StringC(name)));
        }
        interpreter_.compile();
    }

    // What only looks must not end a run that would do without it
    private static void Looking(Action look)
    {
        try
        {
            look();
        }
        catch (Exception e) when (e is not OutOfMemoryException)
        {
        }
    }

    public void Process(NodePtr node, FOTBuilder builder) => new ProcessContextImpl(interpreter_, builder).process(node);

    // ==================== Errors the engine does not report ====================

    private readonly System.Collections.Generic.HashSet<string> told_ = new();

    // A procedure of the engine that is given what it does not take ends the expression it stands in, and most say
    // nothing: it is called through a procedure that does
    private void Watch(Identifier name)
    {
        if (name.defined(out _, out _) && name.expression() == null
            && name.computeValue(false, interpreter_) is PrimitiveObj primitive and not Watched)
        {
            var watched = new Watched(this, name.name().ToString(), primitive);
            watched.setIdentifier(name);
            interpreter_.makePermanent(watched);
            name.setDefinition(0, new Location(), watched);
        }
    }

    // Counts what the messenger was given, to tell an error that was reported from one that was not
    public System.Func<int>? MessageCount { get; set; }

    private sealed class Watched : PrimitiveObj
    {
        private readonly StylesheetRun run_;
        private readonly string name_;
        private readonly PrimitiveObj primitive_;
        private readonly bool arithmetic_;

        public Watched(StylesheetRun run, string name, PrimitiveObj primitive) : base(primitive.signature())
        {
            run_ = run;
            name_ = name;
            primitive_ = primitive;
            arithmetic_ = name is "+" or "-" or "*" or "/" or "<" or ">" or "<=" or ">=" or "=" or "abs";
        }

        public override ELObj? primitiveCall(int nArgs, ELObj?[] args, EvalContext ctx, Interpreter interp, Location loc)
        {
            // the engine cannot compute with a length it hands out as a length specification, which it does with
            // inherited-start-indent and its kin where the characteristic was given as a bare length
            bool inherited = false;
            if (arithmetic_)
                for (int i = 0; i < nArgs; i++)
                    if (args[i] is LengthSpecObj spec && spec.lengthSpecFOT().displaySizeFactor == 0
                        && spec.lengthSpec() is { } parts && parts.val()[1] == 0 && parts.val()[2] == 0)
                    {
                        inherited = true;
                        if (run_.CorrectedLayout)
                            args[i] = interp.makeLength(spec.lengthSpecFOT().length);
                    }
            int before = run_.MessageCount?.Invoke() ?? 0;
            var result = primitive_.primitiveCall(nArgs, args, ctx, interp, loc);
            if (interp.isError(result) && (run_.MessageCount?.Invoke() ?? 0) == before)
                run_.Tell(name_, inherited, ctx);
            return result;
        }
    }

    private void Tell(string name, bool inherited, EvalContext context)
    {
        if (!told_.Add(inherited ? "" : name)) return;
        var gi = new GroveString();
        var at = context.currentNode is { } node && !node.isNull() && node.getGi(ref gi) == AccessResult.accessOK
            ? $" (first at an element \"{gi}\")" : "";
        warnings_.Add(inherited
            ? $"W: ({name} ...) is given an inherited length that was specified as a bare length, and the engine cannot compute "
              + $"with it: the characteristic it stands in is lost{at}; (define {CorrectedLayoutName} #t) mends it"
            : $"W: ({name} ...) is given an argument it does not take: the expression it stands in is lost{at}");
    }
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
