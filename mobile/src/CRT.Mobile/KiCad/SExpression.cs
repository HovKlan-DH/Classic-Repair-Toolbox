using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Text;
using Avalonia;

namespace CRT.Mobile.KiCad;

// ###########################################################################################
// A KiCad FILE AS A TREE (.kicad_pcb, .kicad_sch) - read as the desktop CRT reads it: its
// CRT.Data/KiCadSExpressionTokens.cs and KiCadRawProjectLoader's SExpressionParser, whose rules
// this mirrors.
//
// A token is a parenthesis, a bare atom, or a quoted string with its quotes removed and its
// backslash escapes resolved ("\x" reads as x); ';' starts a comment to the end of the line. A
// quoted "(" or ")" is the same token as a real one - the desktop reads it so, and the two must
// not disagree about what a file says.
//
// Read as it goes, and a list headed "data" is passed over unread: an embedded picture's base64
// is most of some boards' PCB file (38 of Open128's 44.5 MB) and nothing here reads it. Lists
// may nest MaximumDepth deep - past that the file is refused rather than the app ending on a
// stack overflow, since a published file is anybody's.
// ###########################################################################################
internal sealed class SNode
{
    // An atom's items: one empty list shared by every atom.
    public static readonly List<SNode> NoItems = new(0);

    public string? Atom { get; init; }

    public List<SNode> Items { get; init; } = SNode.NoItems;
}

// What the readers ask of a node - each a copy of the desktop loader's helper of that name.
internal static class SNodes
{
    public static string? Head(this SNode? node) => node?.Items.Count > 0 ? node.Items[0].Atom : null;

    public static IEnumerable<SNode> Children(this SNode node, string head) =>
        node.Items.Where(item => item.Items.Count > 0 && string.Equals(item.Items[0].Atom, head, StringComparison.OrdinalIgnoreCase));

    public static SNode? Child(this SNode? node, string head) => node?.Children(head).FirstOrDefault();

    // A positional argument, the head not counted.
    public static string? Arg(this SNode? node, int index) =>
        node is not null && index + 1 < node.Items.Count ? node.Items[index + 1].Atom : null;

    public static IEnumerable<string> Args(this SNode? node)
    {
        if (node is null)
            yield break;

        for (int i = 1; i < node.Items.Count; i++)
        {
            if (!string.IsNullOrWhiteSpace(node.Items[i].Atom))
                yield return node.Items[i].Atom!;
        }
    }

    public static string? ChildValue(this SNode node, string head) => node.Child(head).Arg(0);

    public static double? ToDouble(string? text) =>
        !string.IsNullOrWhiteSpace(text) && double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double value)
            ? value
            : null;

    // (start x y), (xy x y) - null unless both are numbers.
    public static Point? PointOf(SNode? node) =>
        node is not null && SNodes.ToDouble(node.Arg(0)) is { } x && SNodes.ToDouble(node.Arg(1)) is { } y ? new Point(x, y) : null;

    // (at x y [angle]) - the angle 0 when it is not given.
    public static (Point At, double Angle)? AtOf(SNode? node) =>
        SNodes.PointOf(node) is { } at ? (at, SNodes.ToDouble(node.Arg(2)) ?? 0.0) : null;

    // Every (xy x y) of a node's (pts ...) lists.
    public static List<Point> PointsOf(SNode node)
    {
        var result = new List<Point>();

        foreach (SNode pts in node.Children("pts"))
        {
            foreach (SNode xy in pts.Children("xy"))
            {
                if (SNodes.PointOf(xy) is { } point)
                    result.Add(point);
            }
        }

        return result;
    }
}

internal static class SExpression
{
    public const int MaximumDepth = 1000;

    // The file's first list headed `head` ("kicad_pcb", "kicad_sch"), or null.
    public static SNode? ReadRoot(string path, string head, CancellationToken cancel = default)
    {
        using var text = new StreamReader(path, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
        return SExpression.Parse(text, cancel).FirstOrDefault(node => string.Equals(node.Head(), head, StringComparison.OrdinalIgnoreCase));
    }

    public static List<SNode> Parse(TextReader text, CancellationToken cancel = default)
    {
        var reader = new Tokens(text);
        var result = new List<SNode>();

        while (reader.TryRead(out string? token))
            result.Add(SExpression.ParseNode(reader, token, cancel, depth: 0));

        return result;
    }

    private static SNode ParseNode(Tokens reader, string token, CancellationToken cancel, int depth)
    {
        if (token != Tokens.Open)
            return new SNode { Atom = token };

        cancel.ThrowIfCancellationRequested();

        if (depth >= SExpression.MaximumDepth)
            throw new InvalidDataException($"KiCad lists nested more than [{SExpression.MaximumDepth}] deep");

        var items = new List<SNode>();

        while (reader.TryRead(out string? next))
        {
            if (next == Tokens.Close)
                break;

            SNode item = SExpression.ParseNode(reader, next, cancel, depth + 1);
            items.Add(item);

            if (items.Count == 1 && item.Atom == "data")
            {
                reader.SkipRestOfList();
                break;
            }
        }

        return new SNode { Items = items };
    }

    // The desktop's KiCadSExpressionTokens, every token whole.
    private sealed class Tokens(TextReader text)
    {
        public const string Open = "(";
        public const string Close = ")";

        private readonly char[] buffer = new char[16 * 1024];
        private readonly StringBuilder token = new();
        private int position;
        private int length;

        public bool TryRead([NotNullWhen(true)] out string? read)
        {
            while (this.TryPeek(out char ch))
            {
                if (char.IsWhiteSpace(ch))
                {
                    this.position++;
                    continue;
                }

                if (ch == ';')
                {
                    while (this.TryPeek(out char inComment) && inComment != '\n')
                        this.position++;

                    continue;
                }

                if (ch is '(' or ')')
                {
                    this.position++;
                    read = ch == '(' ? Tokens.Open : Tokens.Close;
                    return true;
                }

                if (ch == '"')
                {
                    this.position++;
                    read = this.ReadQuoted();
                    return true;
                }

                read = this.ReadAtom();
                return true;
            }

            read = null;
            return false;
        }

        // The rest of a list - its "(" and head read - passed over without making a string of it,
        // counted as TryRead would read it: a quoted "(" or ")" opens or closes a list too.
        public void SkipRestOfList()
        {
            int depth = 1;

            while (this.TryPeek(out char ch))
            {
                this.position++;

                if (ch == '(')
                {
                    depth++;
                }
                else if (ch == ')')
                {
                    if (--depth == 0)
                        return;
                }
                else if (ch == ';')
                {
                    while (this.TryPeek(out char inComment) && inComment != '\n')
                        this.position++;
                }
                else if (ch == '"')
                {
                    int count = 0;
                    char only = default;

                    while (this.TryPeek(out char inQuote))
                    {
                        this.position++;

                        if (inQuote == '"')
                            break;

                        if (inQuote == '\\' && this.TryPeek(out char escaped))
                        {
                            this.position++;
                            inQuote = escaped;
                        }

                        only = count == 0 ? inQuote : only;
                        count++;
                    }

                    if (count == 1 && only == '(')
                        depth++;
                    else if (count == 1 && only == ')' && --depth == 0)
                        return;
                }
                else if (!char.IsWhiteSpace(ch))
                {
                    while (this.TryPeek(out char inAtom) && !Tokens.EndsAtom(inAtom))
                        this.position++;
                }
            }
        }

        private string ReadQuoted()
        {
            this.token.Clear();

            while (this.TryPeek(out char ch))
            {
                this.position++;

                if (ch == '"')
                    break;

                if (ch == '\\' && this.TryPeek(out char escaped))
                {
                    this.position++;
                    ch = escaped;
                }

                this.token.Append(ch);
            }

            return this.token.ToString();
        }

        private string ReadAtom()
        {
            this.token.Clear();

            while (true)
            {
                int start = this.position;

                while (this.position < this.length && !Tokens.EndsAtom(this.buffer[this.position]))
                    this.position++;

                bool ended = this.position < this.length;

                // The usual case: the whole atom inside the buffer.
                if (ended && this.token.Length == 0)
                    return new string(this.buffer, start, this.position - start);

                this.token.Append(this.buffer, start, this.position - start);

                if (ended || !this.Fill())
                    return this.token.ToString();
            }
        }

        private static bool EndsAtom(char ch) => char.IsWhiteSpace(ch) || ch == '(' || ch == ')';

        private bool TryPeek(out char ch)
        {
            if (this.position >= this.length && !this.Fill())
            {
                ch = default;
                return false;
            }

            ch = this.buffer[this.position];
            return true;
        }

        private bool Fill()
        {
            this.position = 0;
            this.length = text.Read(this.buffer, 0, this.buffer.Length);
            return this.length > 0;
        }
    }
}
