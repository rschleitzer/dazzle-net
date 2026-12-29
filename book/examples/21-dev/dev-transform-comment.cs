// The transformation backend with two flow object classes more.
using Dazzle;
using OpenJade.Grove;
using OpenJade.Jade;
using OpenJade.Style;
using OpenSP;

var status = new CommentApp().run([
    "-c", Path.Combine(AppContext.BaseDirectory, "sgml", "catalog"),
    "-d", "dev-transform-comment.dsl", "generate-memo.sgml"]);
Console.Write(File.ReadAllText("dev-transform-comment.txt"));
return status;

class CommentApp : DssslApp
{
    public CommentApp() : base(72000) { }

    public override FOTBuilder makeFOTBuilder(
        out FOTBuilder.ExtensionTableEntry[] ext)
    {
        ext = [.. Dazzle.TransformFOTBuilder.GetExtensions(),
            new() {
                pubid = "UNREGISTERED::Example//Flow Object Class::comment",
                flowObj = new CommentFlowObj() },
            new() {
                pubid = "UNREGISTERED::Example//Flow Object Class::element",
                flowObj = new FullElementFlowObj() }];
        return new Dazzle.TransformFOTBuilder(this, true, []);
    }
}

// (make comment data: "..."): one characteristic, no content
class CommentFlowObj : Dazzle.TransformExtensionFlowObj
{
    private StringC data_ = new StringC();

    public override void atomic(Dazzle.TransformFOTBuilder fotb, NodePtr nd)
    {
        var text = new StringC();
        text.assign("<!-- " + data_ + " -->\r");
        fotb.formattingInstruction(text);
    }

    public override bool hasNIC(StringC name) => name.ToString() == "data";

    public override void setNIC(StringC name, IExtensionFlowObjValue value)
    {
        if (name.ToString() == "data")
            value.convertString(out data_);
    }

    public override FOTBuilder.ExtensionFlowObj copy() =>
        new CommentFlowObj { data_ = new StringC(data_) };
}

// an element whose attributes: are taken, and copied
class FullElementFlowObj : Dazzle.TransformCompoundExtensionFlowObj
{
    private Dazzle.TransformFOTBuilder.ElementNIC nic_ = new();

    public override void start(Dazzle.TransformFOTBuilder fotb, NodePtr nd) =>
        fotb.startElement(nic_);

    public override void end(Dazzle.TransformFOTBuilder fotb) =>
        fotb.endElement();

    public override bool hasNIC(StringC name) =>
        name.ToString() is "gi" or "attributes";

    public override void setNIC(StringC name, IExtensionFlowObjValue value)
    {
        if (name.ToString() == "gi")
            value.convertString(out nic_.gi);
        else if (value.convertStringPairList(out var pairs))
            nic_.attributes = pairs;
    }

    public override FOTBuilder.ExtensionFlowObj copy() =>
        new FullElementFlowObj
        {
            nic_ = new() { gi = new StringC(nic_.gi),
                           attributes = [.. nic_.attributes] }
        };
}
