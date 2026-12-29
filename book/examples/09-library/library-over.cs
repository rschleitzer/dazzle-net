using Dazzle.Pdf;

// the stylesheet by itself: cadr and map are not known here, and the rule is lost
Console.WriteLine($"{DssslProcessor.GeneratePdfBytes("library-letter.xml", "library-list.dsl").Length} bytes");

// a stylesheet over it, written by the program: definitions of its own before
// it, and behind it the procedures the command has by itself
File.WriteAllText("library-over.dsl", Over("library-list.dsl", ("heading", "To the baker")));
DssslProcessor.GeneratePdf("library-letter.xml", "library-over.dsl", "library-over.pdf");

static string Over(string stylesheet, params (string Name, string Value)[] definitions)
{
    var sgml = Path.GetDirectoryName(DssslProcessor.BundledCatalogPath());
    var defines = definitions.Select(d =>
        $"(define {d.Name} \"{string.Concat(d.Value.Select(c => $"\\U-{(int)c:X4};"))}\")");
    return $"""
        <!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN" [
        <!ENTITY sheet    SYSTEM "{Path.GetFullPath(stylesheet)}" CDATA DSSSL>
        <!ENTITY builtins SYSTEM "{Path.Combine(sgml!, "builtins.dsl")}" CDATA DSSSL>
        ]>
        <style-sheet>
        <style-specification use="sheet builtins">
        <style-specification-body>
        {string.Join("\n", defines)}
        </style-specification-body>
        </style-specification>
        <external-specification id="sheet" document="sheet">
        <style-specification id="builtins">
        <style-specification-body content="builtins">
        </style-specification>
        </style-sheet>
        """;
}
