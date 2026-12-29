using Dazzle.Pdf;

// the stylesheet by itself
DssslProcessor.GeneratePdf("library-letter.xml", "library-list.dsl", "library-list.pdf");

// a stylesheet over it, written by the program, with definitions of its own
File.WriteAllText("library-over.dsl", Over("library-list.dsl", ("heading", "To the baker")));
DssslProcessor.GeneratePdf("library-letter.xml", "library-over.dsl", "library-over.pdf");

static string Over(string stylesheet, params (string Name, string Value)[] definitions)
{
    var defines = definitions.Select(d =>
        $"(define {d.Name} \"{string.Concat(d.Value.Select(c => $"\\U-{(int)c:X4};"))}\")");
    return $"""
        <!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN" [
        <!ENTITY sheet SYSTEM "{Path.GetFullPath(stylesheet)}" CDATA DSSSL>
        ]>
        <style-sheet>
        <style-specification use="sheet">
        <style-specification-body>
        {string.Join("\n", defines)}
        </style-specification-body>
        </style-specification>
        <external-specification id="sheet" document="sheet">
        </style-sheet>
        """;
}
