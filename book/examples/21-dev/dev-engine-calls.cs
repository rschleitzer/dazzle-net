// A backend that sets nothing: it says what the engine calls, and in
// which order. The document and the stylesheet are read by the engine's
// own command line application, as the tool dazzle does it.
using OpenJade.Grove;
using OpenJade.Style;
using OpenSP;
using Symbol = OpenJade.Style.FOTBuilder.Symbol;

string sgml = Path.Combine(AppContext.BaseDirectory, "sgml");
return new Calls().run(["-c", $"{sgml}/catalog", "-d", "dev-engine-calls.dsl",
    $"{sgml}/xml.dcl", "dev-engine.xml"]);

class Calls : DssslApp
{
    public Calls() : base(72000) { }                // units an inch

    public override FOTBuilder makeFOTBuilder(out FOTBuilder.ExtensionTableEntry[] extensions)
    {
        extensions = [];                            // no class, no characteristic of its own
        return new Trace();
    }
}

class Trace : FOTBuilder
{
    private int depth_;

    private void Say(string call) => Console.WriteLine(new string(' ', 2 * depth_) + call);
    private void Open(string call) { Say(call); depth_++; }
    private void Shut(string call) { depth_--; Say(call); }

    public override void startNode(NodePtr node, StringC mode)
    {
        var name = new GroveString();
        Open("startNode " + (node.getGi(ref name) == AccessResult.accessOK ? Text(name.data(), name.size()) : "(root)"));
    }
    public override void endNode() => Shut("endNode");

    public override void startSimplePageSequence(FOTBuilder[] headerFooter)
    {
        Array.Fill(headerFooter, this);
        Open("startSimplePageSequence");
    }
    // 24 pairs, one for each slot: said are those that hold something
    private uint slot_;
    private bool said_;
    public override void startSimplePageSequenceHeaderFooter(uint flags) { slot_ = flags; said_ = false; }
    public override void pageNumber() { said_ = true; Say($"pageNumber, in slot {slot_}"); }
    public override void endAllSimplePageSequenceHeaderFooter() => Say("endAllSimplePageSequenceHeaderFooter");
    public override void endSimplePageSequence() => Shut("endSimplePageSequence");

    public override void startSequence() => Open("startSequence");
    public override void endSequence() => Shut("endSequence");
    public override void startParagraph(ParagraphNIC nic) =>
        Open($"startParagraph, spaceBefore {nic.spaceBefore.nominal.length}");
    public override void endParagraph() => Shut("endParagraph");

    public override void startTable(TableNIC nic) => Open("startTable");
    public override void tableBeforeRowBorder() => Say("tableBeforeRowBorder (and three more)");
    public override void endTable() => Shut("endTable");
    public override void startTableRow() => Open("startTableRow");
    public override void endTableRow() => Shut("endTableRow");
    public override void startTableCell(TableCellNIC nic) =>
        Open($"startTableCell, column {nic.columnIndex}{(nic.missing ? ", missing" : "")}");
    public override void tableCellBeforeRowBorder() => Say("tableCellBeforeRowBorder");
    public override void tableCellAfterRowBorder() => Say("tableCellAfterRowBorder");
    public override void tableCellBeforeColumnBorder() => Say("tableCellBeforeColumnBorder");
    public override void tableCellAfterColumnBorder() => Say("tableCellAfterColumnBorder");
    public override void endTableCell() => Shut("endTableCell");

    public override void characters(uint[] data, nuint size) => Say($"characters \"{Text(data, size)}\"");

    public override void setFontSize(long size) => Say($"setFontSize {size}");
    public override void setStartIndent(LengthSpec indent) => Say($"setStartIndent {indent.length}");
    public override void setColor(DeviceRGBColor c) => Say($"setColor {c.red} {c.green} {c.blue}");
    public override void setBorderPresent(bool present) => Say($"setBorderPresent {present}");

    private static string Text(uint[] data, nuint size) =>
        string.Concat(data.Take((int)size).Select(c => char.ConvertFromUtf32((int)c)));
}
