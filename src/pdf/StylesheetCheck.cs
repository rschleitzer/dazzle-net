namespace Dazzle.Pdf;

using OpenSP;
using OpenJade.Style;

/// <summary>
/// Looks through the text of a stylesheet for the mistakes the engine passes over without a message: a parenthesis
/// that is missing or one too many, a name nobody defines, a characteristic or a flow object class it does not
/// know, a definition it could not read. It reads the same text as the engine and changes nothing; the engine is
/// asked what it knows, after it has read the stylesheet itself.
/// </summary>
internal sealed class StylesheetCheck
{
    private enum Kind { List, Symbol, Keyword, String, Other, Quote, Quasiquote, Unquote }

    private sealed class Node
    {
        public Kind Kind;
        public string Text = "";
        public int At;
        public Source Source = null!;
        public System.Collections.Generic.List<Node> Children = new();
        public bool Head(string name) => Kind == Kind.List && Children.Count > 0 && Children[0].Kind == Kind.Symbol && Children[0].Text == name;
        public Node? Child(int k) => k < Children.Count ? Children[k] : null;
    }

    // The text of one body of the stylesheet; its characters lie side by side behind one origin
    private sealed class Source
    {
        public string Text = "";
        public Location Begin = new();
    }

    private readonly Interpreter interpreter_;
    private readonly Messenger messenger_;
    private readonly Places places_ = new();
    private readonly System.Collections.Generic.List<Node> forms_ = new();
    private readonly System.Collections.Generic.List<string> lost_ = new();

    public StylesheetCheck(Interpreter interpreter, Messenger messenger)
    {
        interpreter_ = interpreter;
        messenger_ = messenger;
    }

    /// <summary>The names the stylesheet uses.</summary>
    public System.Collections.Generic.HashSet<string> Names { get; } = new();

    // ==================== Reading ====================

    /// <summary>Reads a body to its end; the caller winds it back for the engine.</summary>
    public void Read(InputSource input)
    {
        var source = new Source();
        var text = new System.Text.StringBuilder();
        for (;;)
        {
            var c = input.get(messenger_);
            if (c == InputSource.eE) break;
            // (the source hands out the one location it moves along)
            if (text.Length == 0) source.Begin = new Location(input.currentLocation());
            // one place a character: those beyond U+FFFF matter to nothing here
            text.Append(c is >= 0 and <= 0xFFFF ? (char)c : '\uFFFD');
        }
        source.Text = text.ToString();
        // a parenthesis is missing or one too many only where they do not balance; where, the lines that begin a form tell
        var plain = new Reader(source, this, false);
        var forms = plain.Forms();
        forms_.AddRange(plain.Balanced ? forms : new Reader(source, this, true).Forms());
    }

    private static readonly System.Collections.Generic.HashSet<string> TopLevel = new()
    {
        "define", "define-unit", "element", "or-element", "default", "root", "id", "mode", "declare-initial-value",
        "declare-characteristic", "declare-flow-object-class", "declare-default-language", "define-language",
        "define-page-model", "define-column-set-model"
    };

    // The forms of a text. With tell, what does not balance is told, and a form of the top level at the start of a line
    // within another ends that one
    private sealed class Reader(Source source, StylesheetCheck check, bool tell)
    {
        public bool Balanced { get; private set; } = true;

        private void Lost(int at, string what)
        {
            Balanced = false;
            if (tell) check.Lost(source, at, what);
        }

        private readonly string text_ = source.Text;
        private int at_;

        public System.Collections.Generic.List<Node> Forms()
        {
            var forms = new System.Collections.Generic.List<Node>();
            var open = new System.Collections.Generic.Stack<Node>();
            for (;;)
            {
                Skip();
                if (at_ >= text_.Length) break;
                int begin = at_;
                char c = text_[at_];
                if (c == ')')
                {
                    at_++;
                    if (open.Count == 0)
                        Lost(begin, "a \")\" closes nothing: a form before it has one too many");
                    else
                        Shut(open, forms);
                    continue;
                }
                if (c == '(')
                {
                    // a form of the top level at the start of a line within another: that one was not closed
                    if (tell && open.Count > 0 && AtLineStart(begin) && HeadAt(begin + 1) is { } head && TopLevel.Contains(head)
                        && !Within(open, head))
                    {
                        var outer = open.ToArray()[^1];
                        Lost(outer.At, $"\"({Beginning(outer)}\" is not closed before the \"({head}\" that follows: "
                            + "a parenthesis is missing, and what it holds is lost");
                        while (open.Count > 0) Shut(open, forms);
                    }
                    at_++;
                    open.Push(new Node { Kind = Kind.List, At = begin, Source = source });
                    continue;
                }
                var atom = Atom();
                if (open.Count > 0) open.Peek().Children.Add(atom);
                if (atom.Kind is Kind.Quote or Kind.Quasiquote or Kind.Unquote) open.Push(atom);
                else ShutPrefixes(open);
            }
            if (open.Count > 0)
            {
                var outer = open.ToArray()[^1];
                if (outer.Kind == Kind.List)
                    Lost(outer.At, $"\"({Beginning(outer)}\" is not closed at the end of the text: a parenthesis is missing, and it is lost");
                while (open.Count > 0) Shut(open, forms);
            }
            return forms;
        }

        private static bool Within(System.Collections.Generic.Stack<Node> open, string head) =>
            // the rules of a mode, and definitions in the body of a definition
            open.Count == 1 && open.Peek().Head("mode")
            || head == "define" && open.Peek().Children.Count > 0 && open.Peek().Head("define");

        private void Shut(System.Collections.Generic.Stack<Node> open, System.Collections.Generic.List<Node> forms)
        {
            // (a ' or , directly before the parenthesis has nothing to stand before)
            while (open.Count > 1 && open.Peek().Kind != Kind.List) open.Pop();
            var node = open.Pop();
            if (open.Count == 0) forms.Add(node);
            else
            {
                open.Peek().Children.Add(node);
                ShutPrefixes(open);
            }
        }

        private static void ShutPrefixes(System.Collections.Generic.Stack<Node> open)
        {
            while (open.Count > 1 && open.Peek().Kind != Kind.List) open.Pop();
        }

        private bool AtLineStart(int at) => at == 0 || text_[at - 1] is '\r' or '\n';

        private string? HeadAt(int at)
        {
            int end = at;
            while (end < text_.Length && !Ends(text_[end])) end++;
            return end > at ? text_[at..end] : null;
        }

        private static string Beginning(Node form) =>
            string.Join(" ", form.Children.TakeWhile(n => n.Kind is Kind.Symbol or Kind.List).Take(2)
                .Select(n => n.Kind == Kind.List ? "(" + string.Join(" ", n.Children.Where(m => m.Text.Length > 0).Take(2).Select(m => m.Text)) : n.Text));

        private static bool Ends(char c) => c is ' ' or '\t' or '\r' or '\n' or '\f' or '(' or ')' or '"' or ';' or '\'';

        private void Skip()
        {
            while (at_ < text_.Length)
            {
                if (text_[at_] is ' ' or '\t' or '\r' or '\n' or '\f' or '\uFEFF') at_++;
                else if (text_[at_] == ';')
                    while (at_ < text_.Length && text_[at_] is not ('\r' or '\n')) at_++;
                else break;
            }
        }

        private Node Atom()
        {
            int begin = at_;
            char c = text_[at_++];
            Node Made(Kind kind) => new() { Kind = kind, At = begin, Source = source, Text = text_[begin..at_] };
            switch (c)
            {
                case '\'': return Made(Kind.Quote);
                case '`': return Made(Kind.Quasiquote);
                case ',':
                    if (at_ < text_.Length && text_[at_] == '@') at_++;
                    return Made(Kind.Unquote);
                case '"':
                    while (at_ < text_.Length && text_[at_] != '"')
                        at_ += text_[at_] == '\\' ? 2 : 1;
                    if (at_ >= text_.Length)
                    {
                        at_ = text_.Length;
                        Lost(begin, "a string is not closed: a quotation mark is missing, and what follows is lost");
                    }
                    else at_++;
                    return Made(Kind.String);
                case '#' when at_ < text_.Length && text_[at_] == '\\':
                    at_ = Math.Min(at_ + 2, text_.Length);
                    while (at_ < text_.Length && char.IsLetter(text_[at_ - 1]) && !Ends(text_[at_])) at_++;
                    return Made(Kind.Other);
                case '#' when at_ < text_.Length && text_[at_] == '(':
                    return Made(Kind.Quote);      // a vector: data
            }
            while (at_ < text_.Length && !Ends(text_[at_])) at_++;
            var word = text_[begin..at_];
            return Made(c == '#' || char.IsDigit(c) || c is '+' or '-' or '.' && word.Length > 1 && (char.IsDigit(word[1]) || word[1] == '.') ? Kind.Other
                : word.Length > 1 && word[^1] == ':' ? Kind.Keyword : Kind.Symbol);
        }
    }

    // ==================== Looking ====================

    private readonly System.Collections.Generic.HashSet<string> declared_ = new();
    // what is wrong, the first place it is at and how often it is there
    private readonly System.Collections.Generic.Dictionary<string, (Node First, int Count)> found_ = new();
    private System.Collections.Generic.HashSet<string> bound_ = new();

    /// <summary>After the engine has read the stylesheet: the lost forms and the rest of what was found.</summary>
    public void Finish(System.Collections.Generic.List<string> lost, System.Collections.Generic.List<string> warnings)
    {
        foreach (var form in forms_)
            if (form.Head("declare-characteristic") && form.Child(1) is { Kind: Kind.Symbol } name)
                declared_.Add(name.Text);
        foreach (var form in forms_)
        {
            bound_ = new();
            Bind(form);
            Form(form);
        }
        lost.AddRange(lost_);
        foreach (var (what, (first, count)) in found_)
            warnings.Add($"{places_.Of(first.Source.Begin, first.At, first.Text)}W: {what}{(count > 1 ? $" ({count} times)" : "")}");
    }

    private void Lost(Source source, int at, string what) => lost_.Add($"{places_.Of(source.Begin, at, source.Text[at].ToString())}E: {what}");

    private void Found(Node node, string what) =>
        found_[what] = found_.TryGetValue(what, out var known) ? (known.First, known.Count + 1) : (node, 1);

    // Every name the form binds, wherever: a name is taken for undefined only where nothing could mean it
    private void Bind(Node node)
    {
        if (node.Kind == Kind.List && node.Child(0) is { Kind: Kind.Symbol } head)
            switch (head.Text)
            {
                case "lambda":
                    Formals(node.Child(1), 0);
                    break;
                case "define" when node.Child(1) is { Kind: Kind.List } signature:
                    Formals(signature, 0);
                    break;
                case "define" when node.Child(1) is { Kind: Kind.Symbol } name:
                    bound_.Add(name.Text);
                    break;
                case "let" or "let*" or "letrec":
                    int k = 1;
                    if (node.Child(1) is { Kind: Kind.Symbol } loop) { bound_.Add(loop.Text); k = 2; }
                    foreach (var binding in node.Child(k)?.Children ?? new())
                        if (binding.Child(0) is { Kind: Kind.Symbol } local) bound_.Add(local.Text);
                    break;
                case "there-exists?" or "for-all?" or "select-each" or "union-for-each":
                    if (node.Child(1) is { Kind: Kind.Symbol } each) bound_.Add(each.Text);
                    break;
            }
        foreach (var child in node.Children) Bind(child);
    }

    private void Formals(Node? formals, int from)
    {
        if (formals is { Kind: Kind.Symbol }) bound_.Add(formals.Text);
        foreach (var formal in formals?.Children.Skip(from) ?? [])
            if (formal.Kind == Kind.Symbol) bound_.Add(formal.Text);
            else if (formal.Child(0) is { Kind: Kind.Symbol } withDefault) bound_.Add(withDefault.Text);
    }

    private void Form(Node form)
    {
        if (form.Kind != Kind.List || form.Child(0) is not { Kind: Kind.Symbol } head) return;
        switch (head.Text)
        {
            case "define":
                var name = form.Child(1)?.Kind == Kind.List ? form.Child(1)!.Child(0) : form.Child(1);
                if (name is { Kind: Kind.Symbol } && !Defined(name.Text))
                    Found(name, $"the definition of \"{name.Text}\" is lost: the engine cannot read it");
                if (form.Child(1) is { Kind: Kind.List } signature)
                    foreach (var formal in signature.Children)
                        if (formal.Kind == Kind.List) Rest(formal, 1);
                Rest(form, 2);
                break;
            case "define-unit" or "element" or "or-element" or "id":
                Rest(form, 2);
                break;
            case "default" or "root":
                Rest(form, 1);
                break;
            case "mode":
                foreach (var rule in form.Children.Skip(2)) Form(rule);
                break;
            case "declare-initial-value":
                if (form.Child(1) is { Kind: Kind.Symbol } characteristic) Characteristic(characteristic, characteristic.Text, null);
                Rest(form, 2);
                break;
            case "declare-characteristic":
                if (form.Children.Count < 4)
                    Found(form, "\"declare-characteristic\" without an initial value: the engine reads on behind it and loses the forms that follow");
                Rest(form, 3);
                break;
        }
    }

    private void Rest(Node node, int from)
    {
        for (int k = from; k < node.Children.Count; k++) Expression(node.Children[k]);
    }

    private bool Defined(string name) => interpreter_.lookup(new StringC(name)).defined(out _, out _);

    private void Name(Node symbol)
    {
        var name = symbol.Text;
        Names.Add(name);
        // (a call of "debug" gives back its argument by the engine's design)
        if (bound_.Contains(name) || name is "debug" or "..." || Defined(name)
            || interpreter_.lookup(new StringC(name)).syntacticKey(out _)) return;
        Found(symbol, $"\"{name}\" is not defined: a call of it gives its first argument, and in a condition it is true");
    }

    private void Expression(Node node)
    {
        switch (node.Kind)
        {
            case Kind.Symbol:
                Name(node);
                return;
            case Kind.Quasiquote:
                Unquoted(node);
                return;
            case Kind.List:
                break;
            default:
                return;
        }
        if (node.Child(0) is not { } head) return;
        if (head.Kind == Kind.Symbol && !bound_.Contains(head.Text))
            switch (head.Text)
            {
                case "quote":
                    return;
                case "quasiquote":
                    Unquoted(node);
                    return;
                case "lambda":
                    foreach (var formal in node.Child(1)?.Children ?? new())
                        if (formal.Kind == Kind.List) Rest(formal, 1);
                    Rest(node, 2);
                    return;
                case "define":
                    Rest(node, 2);
                    return;
                case "let" or "let*" or "letrec":
                    int k = node.Child(1)?.Kind == Kind.Symbol ? 2 : 1;
                    foreach (var binding in node.Child(k)?.Children ?? new()) Rest(binding, 1);
                    Rest(node, k + 1);
                    return;
                case "cond":
                    foreach (var clause in node.Children.Skip(1)) Rest(clause, 0);
                    return;
                case "case":
                    if (node.Child(1) is { } key) Expression(key);
                    foreach (var clause in node.Children.Skip(2)) Rest(clause, 1);
                    return;
                case "there-exists?" or "for-all?" or "select-each" or "union-for-each":
                    Rest(node, 2);
                    return;
                case "with-mode":
                    if (node.Child(1) is { Kind: not Kind.Symbol })
                        Found(node, "\"with-mode\" takes the name of a mode: with anything else the engine loses the form it stands in");
                    Rest(node, 2);
                    return;
                case "make":
                    var flowObject = node.Child(1) is { Kind: Kind.Symbol } name ? interpreter_.lookup(new StringC(name.Text)).flowObj() : null;
                    if (node.Child(1) is { Kind: Kind.Symbol } unknown && flowObject == null)
                        Found(unknown, $"there is no flow object class \"{unknown.Text}\": its content is set as that of a sequence");
                    class_ = node.Child(1)?.Text ?? "";
                    Characteristics(node, 2, flowObject, flowObject == null || flowObject is UnknownFlowObj);
                    return;
                case "style":
                    Characteristics(node, 1, null, false);
                    return;
            }
        Rest(node, 0);
    }

    private void Unquoted(Node node)
    {
        foreach (var child in node.Children)
            if (child.Kind == Kind.Unquote) Rest(child, 0);
            else Unquoted(child);
    }

    private string class_ = "";

    private void Characteristics(Node node, int from, FlowObj? flowObject, bool any)
    {
        var name = class_;
        for (int k = from; k < node.Children.Count; k++)
        {
            var child = node.Children[k];
            class_ = name;
            if (child.Kind != Kind.Keyword) Expression(child);
            else if (!any) Characteristic(child, child.Text[..^1], flowObject);
        }
    }

    private void Characteristic(Node node, string name, FlowObj? flowObject)
    {
        if (name.StartsWith("force!")) name = name["force!".Length..];
        if (name is "use" or "label" or "content-map" || declared_.Contains(name)) return;
        var identifier = interpreter_.lookup(new StringC(name));
        if (identifier.inheritedC() is { } inherited && !inherited.isNull()) return;
        if (flowObject != null && (flowObject.hasNonInheritedC(identifier) || flowObject.hasPseudoNonInheritedC(identifier))) return;
        Found(node, node.Kind == Kind.Keyword && flowObject != null
            ? $"\"{name}:\" is no characteristic of \"{class_}\", and it is ignored"
            : $"\"{name}\" is no inherited characteristic, and it is ignored");
    }

    // ==================== Places ====================

    // Where a character of a stylesheet stands, as the messages of the engine begin: "file:line:column:"
    private sealed class Places : MessageReporter
    {
        private readonly System.Collections.Generic.Dictionary<string, string[]> files_ = new();

        public Places() : base(null) { }

        public string Of(Location begin, int at, string text)
        {
            uint offset = 0;
            var place = new Location(begin);
            place.operatorPlusAssign((uint)at);
            var info = locationHeader(place, ref offset);
            var found = new StorageObjectLocation();
            if (info == null || !ExtendEntityManager.externalize(info, offset, found)) return "";
            var file = found.actualStorageId.ToString();
            ulong line = found.lineNumber, column = found.columnNumber - 1;
            // the engine counts the lines of a first or only file from two: the line is taken that has the text there
            if (line > 1 && Line(file, line - 1) is { } before && Stands(before, column, text))
                line--;
            return $"{file}:{line}:{column}:";
        }

        private static bool Stands(string line, ulong column, string text) =>
            column <= (ulong)line.Length && string.CompareOrdinal(line, (int)column, text, 0, text.Length) == 0;

        private string? Line(string file, ulong number)
        {
            if (!files_.TryGetValue(file, out var lines))
            {
                try { lines = File.Exists(file) ? File.ReadAllLines(file) : []; }
                catch (Exception e) when (e is IOException or UnauthorizedAccessException) { lines = []; }
                files_[file] = lines;
            }
            return number >= 1 && number <= (ulong)lines.Length ? lines[number - 1] : null;
        }
    }
}
