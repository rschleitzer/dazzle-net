namespace Dazzle.Pdf;

using System.Buffers.Binary;
using PdfSharp.Fonts;

/// <summary>
/// Finds the fonts in directories by the family and the style the font files themselves say: on Linux in those
/// fontconfig reads, on every system first in those DAZZLE_FONTS names (separated as the directories of PATH).
/// </summary>
/// <remarks>The directories are read once, when the first font is asked for. A .ttf file is taken, and an .otf file with
/// TrueType outlines; a collection (.ttc) and PostScript outlines PDFsharp cannot read.</remarks>
internal sealed class DirectoryFontResolver : IFontResolver
{
    private readonly IReadOnlyList<string> directories_;
    private readonly IFontResolver? next_;
    private readonly bool anyFont_;
    private readonly Lazy<Dictionary<(string Family, bool Bold, bool Italic), string>> faces_;

    // What is taken for a family that is not there: what is made to its widths first, then what is like it
    private static readonly string[] Sans = { "Arial", "Liberation Sans", "Arimo", "Helvetica", "Nimbus Sans", "FreeSans", "DejaVu Sans", "Noto Sans", "Open Sans" };
    private static readonly string[] Serif = { "Times New Roman", "Liberation Serif", "Tinos", "Nimbus Roman", "FreeSerif", "DejaVu Serif", "Noto Serif" };
    private static readonly string[] Mono = { "Courier New", "Liberation Mono", "Cousine", "Nimbus Mono PS", "FreeMono", "DejaVu Sans Mono", "Noto Sans Mono" };

    /// <param name="directories">Where the fonts are, with what lies under them.</param>
    /// <param name="next">Asked for a family that is not in the directories; without one a like family is taken.</param>
    public DirectoryFontResolver(IReadOnlyList<string> directories, IFontResolver? next, bool anyFont)
    {
        directories_ = directories;
        next_ = next;
        anyFont_ = anyFont;
        faces_ = new(Read);
    }

    /// <summary>The directories DAZZLE_FONTS names.</summary>
    public static IReadOnlyList<string> Named =>
        (Environment.GetEnvironmentVariable("DAZZLE_FONTS") ?? "").Split(Path.PathSeparator, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);

    /// <summary>The directories a Linux system keeps its fonts in, the user's first.</summary>
    public static IReadOnlyList<string> OfLinux
    {
        get
        {
            var home = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
            var directories = new List<string>();
            void Add(params string?[] parts)
            {
                if (parts.Any(string.IsNullOrEmpty)) return;
                var path = Path.Combine(parts!);
                if (!directories.Contains(path)) directories.Add(path);
            }
            Add(Environment.GetEnvironmentVariable("XDG_DATA_HOME"), "fonts");
            Add(home, ".local/share/fonts");
            Add(home, ".fonts");
            foreach (var data in (Environment.GetEnvironmentVariable("XDG_DATA_DIRS") ?? "").Split(':'))
                Add(data, "fonts");
            Add("/usr/local/share/fonts");
            Add("/usr/share/fonts");
            Add("/usr/share/X11/fonts");
            return directories;
        }
    }

    public FontResolverInfo? ResolveTypeface(string familyName, bool bold, bool italic)
    {
        if (Face(familyName, bold, italic) is { } own) return own;
        if (next_?.ResolveTypeface(familyName, bold, italic) is { } next) return next;
        if (!anyFont_) return null;
        var name = familyName.ToLowerInvariant();
        var like = name.Contains("mono") || name.Contains("courier") || name.Contains("typewriter") || name.Contains("console") || name.Contains("consolas") ? Mono
            : name.Contains("sans") || name.Contains("arial") || name.Contains("helvetica") ? Sans
            : name.Contains("times") || name.Contains("serif") || name.Contains("roman") || name.Contains("garamond") || name.Contains("palatino")
              || name.Contains("georgia") || name.Contains("cambria") || name.Contains("schoolbook") ? Serif : Sans;
        // at last whatever there is
        foreach (var family in like.Concat(Sans).Concat(Serif).Concat(Mono).Concat(faces_.Value.Keys.Select(k => k.Family).Order(StringComparer.Ordinal)))
            if (Face(family, bold, italic) is { } other)
            {
                taken_[name] = family;
                return other;
            }
        return null;
    }

    /// <summary>Ends the run where there is no font at all, with what to do about it.</summary>
    public void Require()
    {
        if (faces_.Value.Count > 0) return;
        throw new DssslProcessingException("there is no font to set text in. A TrueType font (.ttf) is looked for in "
            + string.Join(", ", directories_) + ": install one (on Debian or Ubuntu the package fonts-liberation, on Fedora or "
            + "AlmaLinux liberation-fonts), or name the directory yours is in with DAZZLE_FONTS")
            { Data = { [DssslProcessor.Final] = true } };
    }

    /// <summary>The family that was taken for one that is not there; null for one that is.</summary>
    public string? Taken(string family) => taken_.GetValueOrDefault(family.ToLowerInvariant());
    private readonly System.Collections.Concurrent.ConcurrentDictionary<string, string> taken_ = new();

    // The face of a family, a missing bold or italic made of what there is
    private FontResolverInfo? Face(string familyName, bool bold, bool italic)
    {
        var family = familyName.ToLowerInvariant();
        foreach (var (b, i) in new[] { (bold, italic), (bold, false), (false, italic), (false, false), (true, false), (false, true), (true, true) })
            if (faces_.Value.TryGetValue((family, b, i), out var path))
                return new FontResolverInfo(path, bold && !b, italic && !i);
        return null;
    }

    public byte[]? GetFont(string faceName) =>
        Path.IsPathRooted(faceName) && File.Exists(faceName) ? File.ReadAllBytes(faceName) : next_?.GetFont(faceName);

    // ==================== Reading ====================

    private Dictionary<(string, bool, bool), string> Read()
    {
        var faces = new Dictionary<(string, bool, bool), string>();
        var seen = new HashSet<string>();
        foreach (var directory in directories_)
        {
            foreach (var path in Files(directory, seen).Order(StringComparer.Ordinal))
            {
                try
                {
                    // (a pipe has no length, and reading it would wait)
                    if (new FileInfo(path).Length == 0) continue;
                    foreach (var (family, bold, italic) in Names(path))
                        faces.TryAdd((family.ToLowerInvariant(), bold, italic), path);
                }
                catch (Exception e) when (e is IOException or UnauthorizedAccessException or ArgumentException or IndexOutOfRangeException or OverflowException)
                {
                    // not a font
                }
            }
        }
        return faces;
    }

    // The font files of a directory and those under it, each directory once: a link can lead back to where it is
    private static IEnumerable<string> Files(string directory, HashSet<string> seen)
    {
        var found = new List<string>();
        var waiting = new Stack<string>();
        waiting.Push(directory);
        while (waiting.Count > 0)
        {
            try
            {
                var here = new DirectoryInfo(waiting.Pop());
                if (!here.Exists) continue;
                var real = (here.ResolveLinkTarget(true)?.FullName ?? here.FullName).TrimEnd(Path.DirectorySeparatorChar);
                if (real.Length == 0) real = "/";
                if (!seen.Add(real)) continue;
                found.AddRange(System.IO.Directory.EnumerateFiles(real)
                    .Where(path => Path.GetExtension(path).ToLowerInvariant() is ".ttf" or ".otf"));
                foreach (var below in System.IO.Directory.EnumerateDirectories(real)) waiting.Push(below);
            }
            catch (Exception e) when (e is IOException or UnauthorizedAccessException or ArgumentException)
            {
                // not to be read: the next one
            }
        }
        return found;
    }

    // The families a font file says it is of (name table, 1), and whether it is bold or italic (head, macStyle)
    private static List<(string Family, bool Bold, bool Italic)> Names(string path)
    {
        var found = new List<(string, bool, bool)>();
        using var file = File.OpenRead(path);
        byte[] At(long offset, int length)
        {
            var bytes = new byte[length];
            file.Position = offset;
            file.ReadExactly(bytes);
            return bytes;
        }
        static int U16(byte[] b, int at) => BinaryPrimitives.ReadUInt16BigEndian(b.AsSpan(at));
        static uint U32(byte[] b, int at) => BinaryPrimitives.ReadUInt32BigEndian(b.AsSpan(at));
        var head = At(0, 12);
        if (U32(head, 0) is not (0x00010000 or 0x74727565)) return found;     // TrueType outlines only
        int tables = U16(head, 4);
        var directory = At(12, tables * 16);
        (uint Offset, uint Length)? Table(string tag)
        {
            for (int k = 0; k < tables; k++)
                if (System.Text.Encoding.ASCII.GetString(directory, k * 16, 4) == tag)
                    return (U32(directory, k * 16 + 8), U32(directory, k * 16 + 12));
            return null;
        }
        if (Table("head") is not { } metrics || Table("name") is not { } name) return found;
        int style = U16(At(metrics.Offset, 54), 44);
        var names = At(name.Offset, (int)Math.Min(name.Length, 1 << 20));
        int count = U16(names, 2), strings = U16(names, 4);
        for (int k = 0; k < count; k++)
        {
            int record = 6 + k * 12;
            if (U16(names, record + 6) != 1) continue;
            int platform = U16(names, record), length = U16(names, record + 8), at = strings + U16(names, record + 10);
            if (at + length > names.Length) continue;
            var family = platform == 1 ? System.Text.Encoding.Latin1.GetString(names, at, length)
                : System.Text.Encoding.BigEndianUnicode.GetString(names, at, length);
            var entry = (family.Trim(), (style & 1) != 0, (style & 2) != 0);
            if (entry.Item1.Length > 0 && !found.Contains(entry)) found.Add(entry);
        }
        return found;
    }
}
