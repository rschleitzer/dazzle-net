// Dazzle Application - DSSSL processor with custom backends

namespace Dazzle.Cli;

using OpenSP;
using OpenJade.Grove;
using OpenJade.Style;
using Dazzle.Pdf;

public class DazzleApp : DssslApp
{
    public enum OutputType
    {
        sgmlType,
        xmlType,
        pdfType
    }

    private static readonly string[] outputTypeNames = {
        "sgml",
        "xml",
        "pdf"
    };

    private OutputType outputType_ = OutputType.sgmlType;
    private string outputFilename_ = "";
    private readonly System.Collections.Generic.List<StringC> outputOptions_ = new();
    private PdfFOTBuilder? pdfBuilder_;
    private TransformFOTBuilder? transformBuilder_;

    // What DssslApp keeps to itself of the options, for processGrove
    private StringC? stylesheet_;
    private readonly StringC stylesheetPart_ = new();
    private readonly System.Collections.Generic.List<string> definitions_ = new();
    private bool dsssl2_;
    private bool strictMode_;
    private string catalog_ = "";

    private bool failed_;
    private bool usage_;
    private int messages_;
    private string? messagesTo_;
    private Stream? messageFile_;

    public DazzleApp() : base(72000)
    {
        registerOption('t', "(sgml|xml|pdf)");
        registerOption('o', "output_file");
    }

    /// <summary>
    /// Runs the tool. The status is 0 only where nothing was reported as an error and what was asked for is written.
    /// </summary>
    public int Run(string[] args)
    {
        // the bundled SGML catalog comes first
        catalog_ = DssslProcessor.BundledCatalogPath();
        try
        {
            int status = run(["-c", catalog_, .. args]);
            return status == 0 && failed_ ? 1 : status;
        }
        catch (DssslProcessingException e)
        {
            Error(e.Message);
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            Error(e.Message);
        }
        catch (Exception e)
        {
            Error($"the engine stopped at something it does not take: {e.GetType().Name}: {e.Message}");
        }
        finally
        {
            // (the engine's own -f never writes the last block)
            os_?.flush();
            messageFile_?.Dispose();
        }
        return 1;
    }

    private void Error(string what)
    {
        failed_ = true;
        foreach (var line in what.Split('\n'))
            Say($"E: {line}");
    }

    private void Say(string line)
    {
        if (os_ == null) return;
        os_.operatorOutput(new StringC($"dazzle:{line}\n"));
        os_.flush();
    }

    // The messages about the stylesheet go through this: the parser counts only the errors of the document
    private sealed class Counting(DazzleApp app) : ForwardingMessenger(app)
    {
        public override void dispatchMessage(Message message)
        {
            app.messages_++;
            if (message.isError()) app.failed_ = true;
            base.dispatchMessage(message);
        }
    }

    public override int processOptions(string[] args, out int nextArg)
    {
        int status = base.processOptions(args, out nextArg);
        if (usage_)
        {
            printUsage();
            // (the engine's own usage is not written: it does not flush it)
            action_ = Action.usageAction;
            return status;
        }
        if (messagesTo_ != null)
        {
            messageFile_ = File.Create(messagesTo_);
            setMessageStream(new EncodeOutputCharStream(new FileOutputByteStream(messageFile_, false), codingSystem()!));
        }
        // (the engine takes an option it does not know for the end of the options, without a word)
        if (nextArg > 0 && args[nextArg - 1] is { Length: > 1 } last && last[0] == '-' && last != "--" && !Known(last)
            && !(nextArg > 1 && args[nextArg - 2] is { Length: 2 } before && before[0] == '-' && TakesArgument(before[1]) == true))
            Error($"unknown option \"{last}\" (dazzle -h lists them)");
        // a wrong option ends the run before anything is read
        return status == 0 && failed_ ? 1 : status;
    }

    // Whether an argument is an option by its long form, or by its letters up to one that takes what is behind it
    private bool Known(string option)
    {
        if (option[1] == '-')
        {
            for (nuint i = 0; i < opts_.size(); i++)
                if (opts_[i].name is { } name && string.Concat(name.Select(c => (char)c)) == option[2..].Split('=')[0]) return true;
            return false;
        }
        foreach (char letter in option[1..])
            if (TakesArgument(letter) is not { } takes) return false;
            else if (takes) break;
        return true;
    }

    // null for a letter that is no option
    private bool? TakesArgument(char option)
    {
        for (nuint i = 0; i < opts_.size(); i++)
            if (opts_[i].key == option) return opts_[i].hasArgument;
        return null;
    }

    public override void processOption(char opt, string? arg)
    {
        if (arg == null) arg = "";
        switch (opt)
        {
            case 't':
                {
                    int dashPos = arg.IndexOf('-');
                    string typeName = dashPos >= 0 ? arg.Substring(0, dashPos) : arg;
                    int type = Array.IndexOf(outputTypeNames, typeName);
                    if (type < 0)
                        Error($"unknown output type \"{arg}\": it is sgml, xml or pdf");
                    else
                        outputType_ = (OutputType)type;
                    if (dashPos >= 0)
                        foreach (var option in arg.Substring(dashPos).Split('-', StringSplitOptions.RemoveEmptyEntries))
                            outputOptions_.Add(new StringC(option));
                }
                break;
            case 'o':
                if (arg.Length == 0)
                    Error("-o without the name of a file");
                else
                    outputFilename_ = arg;
                break;
            case 'f':
                messagesTo_ = arg;
                break;
            case 'h':
                usage_ = true;
                break;
            case 'd':
                {
                    int hash = arg.LastIndexOf('#');
                    stylesheet_ = new StringC(hash >= 0 ? arg.Substring(0, hash) : arg);
                    stylesheetPart_.assign(hash >= 0 ? arg.Substring(hash + 1) : "");
                }
                break;
            case 'V':
                definitions_.Add(arg);
                break;
            case 'E':
                if (!uint.TryParse(arg, out _))
                    Error($"invalid error limit \"{arg}\": it is a number");
                else
                    base.processOption(opt, arg);
                break;
            case 'w':
                // (as the parser has it, but told as an error of the tool: it would not count)
                if (!enableWarning(arg))
                    Error($"unknown warning type \"{arg}\"");
                break;
            case '2':
                dsssl2_ = true;
                break;
            case 's':
                strictMode_ = true;
                break;
            default:
                base.processOption(opt, arg);
                break;
        }
    }

    // Without -d the stylesheet is the document's name with .dsl
    public override int processSysid(StringC sysid)
    {
        if (stylesheet_ == null)
        {
            var parts = new ParsedSystemId();
            if (entityManager().pointer()!.parseSystemId(sysid, systemCharset(), false, null, this, parts))
                for (int i = (int)parts.size() - 1; i >= 0; i--)
                    if (parts[i].storageManager?.inheritable() == true)
                    {
                        var spec = new ParsedSystemId();
                        spec.resize(1);
                        spec[0] = parts[i];
                        var name = spec[0].specId.ToString();
                        // (an extension has up to five characters with its point)
                        int point = name.LastIndexOf('.');
                        spec[0].specId = new StringC((point >= 0 && name.Length - point <= 5 ? name.Substring(0, point) : name) + ".dsl");
                        stylesheet_ = new StringC();
                        spec.unparse(systemCharset(), false, stylesheet_);
                        break;
                    }
        }
        return base.processSysid(sysid);
    }

    public override FOTBuilder? makeFOTBuilder(out FOTBuilder.ExtensionTableEntry[]? ext)
    {
        if (outputType_ == OutputType.pdfType)
        {
            ext = PdfFOTBuilder.GetExtensions();
            return pdfBuilder_ = new PdfFOTBuilder(this, outputFilename_.Length > 0 ? outputFilename_ : "output.pdf");
        }
        ext = TransformFOTBuilder.GetExtensions();
        return transformBuilder_ = new TransformFOTBuilder(this, outputType_ == OutputType.xmlType, outputOptions_) { Report = Error };
    }

    // As DssslApp.processGrove, but driven through StylesheetRun, as DssslProcessor does it
    public override void processGrove()
    {
        if (stylesheet_ == null)
        {
            Error("no stylesheet: name one with -d (the document comes from the standard input)");
            return;
        }
        var parms = new SgmlParser.Params { sysid = stylesheet_, options = options_ };
        parms.entityManager.operatorAssign(entityManager().pointer());
        var parser = new SgmlParser(parms);
        parser.allLinkTypesActivated();

        var builder = makeFOTBuilder(out var extensions)!;
        var stylesheet = new StylesheetRun(new Counting(this), new Files(), dsssl2_, strictMode_, extensions!) { MessageCount = () => messages_ };
        foreach (var definition in definitions_)
            stylesheet.Define(definition);
        stylesheet.Parse(parser, systemCharset(), stylesheetPart_);
        foreach (var lost in stylesheet.LostForms)
            Say(lost);
        if (stylesheet.LostForms.Count > 0) failed_ = true;
        int told = Tell(stylesheet.Warnings, 0);
        if (pdfBuilder_ != null) pdfBuilder_.CorrectedLayout = stylesheet.CorrectedLayout;

        try
        {
            stylesheet.Process(rootNode_, builder);
        }
        finally
        {
            Tell(stylesheet.Warnings, told);
            transformBuilder_?.Finish();
        }

        if (pdfBuilder_ == null) return;
        foreach (var error in pdfBuilder_.Errors.Distinct())
            Error(error);
        try
        {
            pdfBuilder_.Finish();
            Tell(pdfBuilder_.Warnings, 0);
        }
        catch (DssslProcessingException e)
        {
            throw new DssslProcessingException($"{e.Message}: {(outputFilename_.Length > 0 ? outputFilename_ : "output.pdf")} is not written");
        }
    }

    private int Tell(System.Collections.Generic.IReadOnlyList<string> warnings, int from)
    {
        for (int k = from; k < warnings.Count; k++) Say(warnings[k]);
        return warnings.Count;
    }

    // What the engine asks for by name
    private sealed class Files : GroveManager
    {
        public override bool load(StringC sysid, System.Collections.Generic.List<StringC> active, NodePtr parent,
            ref NodePtr rootNode, System.Collections.Generic.List<StringC> architecture) => false;

        public override bool readEntity(StringC name, out StringC content) => SgmlFiles.Read(null, name.ToString(), out content);

        public override void mapSysid(ref StringC sysid) { }
    }

    public string programName()
    {
        return "dazzle";
    }

    public void printUsage()
    {
        var version = typeof(DazzleApp).Assembly.GetName().Version;
        Console.WriteLine($"""
            dazzle {version?.ToString(3)}: runs a DSSSL stylesheet over an SGML or XML document

            Usage: dazzle [options] document ...
              -d file        the stylesheet; without it the document's name with .dsl
                             (file#id: the part of it with that ID)
              -t type        what is written: sgml (without the option), xml or pdf
              -o file        the PDF, output.pdf without it; sgml and xml go to the
                             standard output and to the files the stylesheet names
              -V name        defines name as #t, over the stylesheet's own definition
              -V name=text   defines it as a string
              -V '(define ...)'  any form of a stylesheet, read after it
              -c catalog     an SGML catalog, after the one that comes with dazzle
              -D directory   where files are looked for as well
              -i name        the parameter entity name is INCLUDE
              -w type        a warning of the parser (-wall: most)
              -E number      after so many errors a line says so; 0: never
              -f file        the messages go to a file
              -b encoding    the encoding of what is written
              -e -g -n -x    more in the messages: entities, elements, numbers, clauses
              -R             no files but those in the directories of -D
              -2 -s          DSSSL2, strict mode
              -v             the version of the parser
              -h             this

            An XML document wants the SGML declaration for XML before it:
              dazzle -t pdf -d letter.dsl {Path.Combine(SgmlFiles.Directory, "xml.dcl")} letter.xml
            The environment: SP_ENCODING (utf-8, xml; else ISO 8859-1), DAZZLE_FONTS (the
            directories of fonts looked in first), SGML_CATALOG_FILES, SGML_SEARCH_PATH.
            The status is 1 where an error was reported or nothing could be written.
            """);
    }
}
