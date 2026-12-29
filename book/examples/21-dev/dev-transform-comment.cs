// The transformation backend with one flow object class more.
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
    private Dazzle.TransformFOTBuilder builder_ = null!;

    public CommentApp() : base(72000) { }

    public override FOTBuilder makeFOTBuilder(
        out FOTBuilder.ExtensionTableEntry[] ext)
    {
        ext = [.. Dazzle.TransformFOTBuilder.GetExtensions(),
            new() {
                pubid = "UNREGISTERED::Example//Flow Object Class::comment",
                flowObj = new CommentFlowObj() }];
        return builder_ = new Dazzle.TransformFOTBuilder(this, true, []);
    }

    public override void processGrove()
    {
        base.processGrove();
        builder_.Finish();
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
