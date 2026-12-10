using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace OutlookPst.Pim;

/// <summary>
/// One unfolded content line of a vCard/iCalendar stream: NAME(;PARAM=VALUE…):VALUE.
/// Shared by the vCard and iCalendar parsers (both use RFC 5545/6350 line syntax).
/// </summary>
internal sealed class ContentLine
{
    public string Name { get; }
    private readonly Dictionary<string, string> _params;

    // The value as the line has it: its escapes, and quoted-printable or the bytes of a codepage when the line
    // is in one, not yet undone. A list is split here, so that an encoded separator ("=3B") stays text.
    private readonly string _encoded;
    private readonly Encoding? _charset;
    private readonly bool _quotedPrintable;
    private readonly bool _bytesAsCharacters;

    /// <summary>
    /// The value decoded (quoted-printable, codepage) but with its escapes: needed to split a list on
    /// unescaped commas, and what a vCard 2.1 value is, which has no escapes.
    /// </summary>
    public string RawValue { get; }

    /// <summary>The value with the escapes of iCalendar and vCard 3.0 and 4.0 undone: \n, \, and \; and \\.</summary>
    public string Value { get; }

    private ContentLine(string name, string encoded, Dictionary<string, string> parameters, Encoding? charset, bool quotedPrintable, bool bytesAsCharacters)
    {
        Name = name;
        _params = parameters;
        _encoded = encoded;
        _charset = charset;
        _quotedPrintable = quotedPrintable;
        _bytesAsCharacters = bytesAsCharacters;
        RawValue = Decode(encoded);
        Value = Unescape(RawValue);
    }

    /// <summary>
    /// The value of a line of a vCard 2.1 (<paramref name="legacy"/>), which knows no escapes but the one
    /// for a semicolon in a list, or of any other version.
    /// </summary>
    public string Text(bool legacy) => legacy ? RawValue : Value;

    /// <summary>
    /// The items of a list value: split on the separators that are not escaped, each item then decoded
    /// and unescaped. In a vCard 2.1 (<paramref name="legacy"/>) a backslash only escapes the separator;
    /// "C:\new" stays as it is.
    /// </summary>
    public List<string> ListValues(char separator, bool legacy = false)
    {
        var items = new List<string>();
        var sb = new StringBuilder();
        for (int i = 0; i < _encoded.Length; i++)
        {
            char c = _encoded[i];
            if (c == '\\' && i + 1 < _encoded.Length && (!legacy || _encoded[i + 1] == separator)) { sb.Append(c).Append(_encoded[++i]); }
            else if (c == separator) { items.Add(Item(sb.ToString())); sb.Clear(); }
            else sb.Append(c);
        }
        items.Add(Item(sb.ToString()));
        return items;

        string Item(string encoded)
        {
            string text = Decode(encoded);
            return (legacy ? text.Replace("\\" + separator, separator.ToString()) : Unescape(text)).Trim();
        }
    }

    private string Decode(string encoded) =>
        _quotedPrintable ? DecodeQuotedPrintable(encoded, _charset, _bytesAsCharacters)
        : _bytesAsCharacters ? FromBytes(encoded, _charset)
        : encoded;

    /// <summary>
    /// Gets a parameter value (case-insensitive), or null: without its quotes, and with the escapes of
    /// RFC 6868 undone (^' is a quote, ^n a line break, ^^ a caret).
    /// </summary>
    public string? Param(string key) => _params.TryGetValue(key, out var v) ? DecodeParameter(v.Trim('"')) : null;

    private static string DecodeParameter(string value)
    {
        if (value.IndexOf('^') < 0) return value;
        var sb = new StringBuilder(value.Length);
        for (int i = 0; i < value.Length; i++)
        {
            char c = value[i];
            if (c == '^' && i + 1 < value.Length)
            {
                char next = value[i + 1];
                string? decoded = next == 'n' || next == 'N' ? "\n" : next == '\'' ? "\"" : next == '^' ? "^" : null;
                if (decoded != null) { sb.Append(decoded); i++; continue; }
            }
            sb.Append(c); // a caret before anything else is a caret
        }
        return sb.ToString();
    }

    /// <summary>True when a parameter contains the given token (e.g. TYPE contains "CELL").</summary>
    public bool TypeContains(string token)
    {
        var t = Param("TYPE");
        if (t == null) return false;
        foreach (var part in t.Split(','))
            if (part.Trim().Equals(token, StringComparison.OrdinalIgnoreCase)) return true;
        return false;
    }

    private static readonly Encoding StrictUtf8 = new UTF8Encoding(false, true);
    private static readonly Encoding Windows1252 = CodePagesEncodingProvider.Instance.GetEncoding(1252) ?? Encoding.Latin1;

    /// <summary>
    /// Parses the bytes of a file into unfolded content lines. The formats ask for UTF-8, and that is
    /// what a file is read as when it is UTF-8. A file that is not was written in the codepage of
    /// its writer, as Outlook writes its vCards: each line is then read in the codepage its CHARSET
    /// parameter names, and in Windows-1252 when it names none.
    /// </summary>
    public static IEnumerable<ContentLine> Parse(byte[] bytes)
    {
        if (bytes == null) throw new ArgumentNullException(nameof(bytes));
        if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
            return Parse(Encoding.UTF8.GetString(bytes, 3, bytes.Length - 3), false);
        if (bytes.Length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE)
            return Parse(Encoding.Unicode.GetString(bytes, 2, bytes.Length - 2), false);
        if (bytes.Length >= 2 && bytes[0] == 0xFE && bytes[1] == 0xFF)
            return Parse(Encoding.BigEndianUnicode.GetString(bytes, 2, bytes.Length - 2), false);
        try
        {
            return Parse(StrictUtf8.GetString(bytes), false);
        }
        catch (DecoderFallbackException)
        {
            // One character for each byte, so a line can be turned back into its bytes once its
            // CHARSET is known.
            return Parse(Encoding.Latin1.GetString(bytes), true);
        }
    }

    /// <summary>Parses text into unfolded content lines.</summary>
    public static IEnumerable<ContentLine> Parse(string text) => Parse(text, false);

    // bytesAsCharacters: each character of the text stands for the byte of the file with its value.
    private static IEnumerable<ContentLine> Parse(string text, bool bytesAsCharacters)
    {
        foreach (var raw in Unfold(text))
        {
            int colon = IndexOfValueColon(raw);
            if (colon < 0) continue;
            string head = raw.Substring(0, colon);
            string value = raw.Substring(colon + 1);

            var pieces = SplitParameters(head);
            string name = pieces[0].Trim().ToUpperInvariant();
            // "item1.EMAIL" is a grouped property; the group name is not part of the property name.
            int dot = name.IndexOf('.');
            if (dot >= 0) name = name.Substring(dot + 1);
            // Most lines have no parameters; they share one empty set, which nothing adds to.
            var parameters = pieces.Count > 1 ? new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) : NoParameters;
            Dictionary<string, StringBuilder>? repeated = null;
            for (int i = 1; i < pieces.Count; i++)
            {
                int eq = pieces[i].IndexOf('=');
                string key = eq > 0 ? pieces[i].Substring(0, eq).Trim() : "TYPE"; // "TEL;WORK:" is the old way to write TYPE=WORK
                string val = eq > 0 ? pieces[i].Substring(eq + 1).Trim() : pieces[i].Trim();
                if (!parameters.TryGetValue(key, out var earlier)) { parameters[key] = val; continue; }
                // A parameter given twice ("TYPE=WORK;TYPE=VOICE") is the same as one with a list. The
                // list is put together once at the end, not copied again for each further value.
                repeated ??= new Dictionary<string, StringBuilder>(StringComparer.OrdinalIgnoreCase);
                if (!repeated.TryGetValue(key, out var list)) repeated[key] = list = new StringBuilder(earlier);
                list.Append(',').Append(val);
            }
            if (repeated != null)
                foreach (var pair in repeated) parameters[pair.Key] = pair.Value.ToString();

            Encoding? charset = parameters.TryGetValue("CHARSET", out var charsetName) ? FindEncoding(charsetName) : null;
            if (bytesAsCharacters && parameters.Count > 0 && !IsAscii(head))
                foreach (var key in new List<string>(parameters.Keys))
                    parameters[key] = FromBytes(parameters[key], charset);
            yield return new ContentLine(name, value, parameters, charset, IsQuotedPrintable(parameters), bytesAsCharacters);
        }
    }

    // The name and the parameters of a line, split on the semicolons that are not inside a quoted value:
    // CN="Doe; John" is one parameter.
    private static List<string> SplitParameters(string head)
    {
        var pieces = new List<string>();
        bool inQuotes = false;
        int start = 0;
        for (int i = 0; i < head.Length; i++)
        {
            char c = head[i];
            if (c == '"') inQuotes = !inQuotes;
            else if (c == ';' && !inQuotes) { pieces.Add(head.Substring(start, i - start)); start = i + 1; }
        }
        pieces.Add(head.Substring(start));
        return pieces;
    }

    private static readonly Dictionary<string, string> NoParameters = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

    // Lines folded per RFC: a CRLF followed by a space or tab continues the previous line. A value in
    // quoted-printable (vCard 2.1, vCalendar 1.0) is continued the way that encoding does it instead:
    // a line that ends in "=" goes on in the next line, whatever that starts with. The lines are read one
    // after the other (CRLF, CR or LF ends one), not split all at once: a file of millions of short lines
    // would otherwise be held twice more, and once more as an array of strings.
    private static IEnumerable<string> Unfold(string text)
    {
        var sb = new StringBuilder();
        bool quotedPrintable = false;
        using var reader = new StringReader(text);
        while (reader.ReadLine() is { } line)
        {
            if (quotedPrintable && sb.Length > 0 && sb[sb.Length - 1] == '=')
            {
                sb.Length--;
                sb.Append(line);
            }
            else if (line.Length > 0 && (line[0] == ' ' || line[0] == '\t'))
            {
                sb.Append(line, 1, line.Length - 1);
            }
            else
            {
                if (sb.Length > 0) yield return sb.ToString();
                sb.Clear();
                sb.Append(line);
                // Decided once, where the line starts: its parameters are in front of its value.
                int colon = IndexOfValueColon(line);
                quotedPrintable = colon > 0 && line.AsSpan(0, colon).Contains("QUOTED-PRINTABLE".AsSpan(), StringComparison.OrdinalIgnoreCase);
            }
        }
        if (sb.Length > 0) yield return sb.ToString();
    }

    // "ENCODING=QUOTED-PRINTABLE", or the bare word, which vCard 2.1 allows and which is kept under TYPE.
    private static bool IsQuotedPrintable(Dictionary<string, string> parameters)
    {
        if (parameters.TryGetValue("ENCODING", out var encoding) && encoding.Trim('"').Equals("QUOTED-PRINTABLE", StringComparison.OrdinalIgnoreCase))
            return true;
        if (!parameters.TryGetValue("TYPE", out var types) || types.IndexOf("QUOTED-PRINTABLE", StringComparison.OrdinalIgnoreCase) < 0)
            return false;
        foreach (var type in types.Split(','))
            if (type.Trim().Equals("QUOTED-PRINTABLE", StringComparison.OrdinalIgnoreCase)) return true;
        return false;
    }

    // "=C3=BC" is the two bytes C3 BC, which are one character in the charset of the line. Without a
    // charset the bytes are UTF-8 if they can be, and Windows-1252 otherwise.
    private static string DecodeQuotedPrintable(string value, Encoding? charset, bool bytesAsCharacters)
    {
        var bytes = new byte[value.Length];
        int count = 0;
        var sb = new StringBuilder(value.Length);
        for (int i = 0; i < value.Length; i++)
        {
            char c = value[i];
            if (c == '=')
            {
                if (i + 2 < value.Length && Uri.IsHexDigit(value[i + 1]) && Uri.IsHexDigit(value[i + 2]))
                {
                    bytes[count++] = (byte)(Uri.FromHex(value[i + 1]) * 16 + Uri.FromHex(value[i + 2]));
                    i += 2;
                }
                else if (i + 1 < value.Length)
                {
                    bytes[count++] = (byte)'='; // not an encoded byte: an equals sign
                }
                // an "=" at the very end continues a line that never came
            }
            else if (c < 0x80 || (bytesAsCharacters && c <= 0xFF))
            {
                bytes[count++] = (byte)c;
            }
            else
            {
                // a character written as itself among the encoded ones
                sb.Append(DecodeBytes(bytes, count, charset));
                count = 0;
                sb.Append(c);
            }
        }
        sb.Append(DecodeBytes(bytes, count, charset));
        return sb.ToString();
    }

    private static string DecodeBytes(byte[] bytes, int count, Encoding? charset)
    {
        if (count == 0) return string.Empty;
        if (charset != null) return charset.GetString(bytes, 0, count);
        try
        {
            return StrictUtf8.GetString(bytes, 0, count);
        }
        catch (DecoderFallbackException)
        {
            return Windows1252.GetString(bytes, 0, count);
        }
    }

    // Text whose characters stand for the bytes of the file, read in the charset of its line.
    private static string FromBytes(string text, Encoding? charset)
    {
        if (IsAscii(text)) return text;
        return (charset ?? Windows1252).GetString(Encoding.Latin1.GetBytes(text));
    }

    private static bool IsAscii(string text)
    {
        foreach (char c in text)
            if (c >= 0x80) return false;
        return true;
    }

    private static Encoding? FindEncoding(string name)
    {
        name = name.Trim().Trim('"');
        if (name.Length == 0) return null;
        try
        {
            return CodePagesEncodingProvider.Instance.GetEncoding(name) ?? Encoding.GetEncoding(name);
        }
        catch (Exception ex) when (ex is ArgumentException || ex is NotSupportedException)
        {
            return null; // a name no charset has, or one that is no longer read (UTF-7)
        }
    }

    // The ':' that starts the value is the first ':' not inside a quoted parameter value.
    private static int IndexOfValueColon(string line)
    {
        bool inQuotes = false;
        for (int i = 0; i < line.Length; i++)
        {
            char c = line[i];
            if (c == '"') inQuotes = !inQuotes;
            else if (c == ':' && !inQuotes) return i;
        }
        return -1;
    }

    private static string Unescape(string s)
    {
        if (s.IndexOf('\\') < 0) return s;
        var sb = new StringBuilder(s.Length);
        for (int i = 0; i < s.Length; i++)
        {
            if (s[i] == '\\' && i + 1 < s.Length)
            {
                char n = s[++i];
                sb.Append(n == 'n' || n == 'N' ? '\n' : n);
            }
            else sb.Append(s[i]);
        }
        return sb.ToString();
    }
}
