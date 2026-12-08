using System;
using System.Collections.Generic;
using System.Text;

namespace OutlookPst.Pim;

/// <summary>
/// One unfolded content line of a vCard/iCalendar stream: NAME(;PARAM=VALUE…):VALUE.
/// Shared by the vCard and iCalendar parsers (both use RFC 5545/6350 line syntax).
/// </summary>
internal sealed class ContentLine
{
    public string Name { get; }
    public string Value { get; }
    private readonly Dictionary<string, string> _params;

    /// <summary>The value as written, with its escapes; needed to split a list on unescaped commas.</summary>
    public string RawValue { get; }

    private ContentLine(string name, string rawValue, Dictionary<string, string> parameters)
    {
        Name = name;
        RawValue = rawValue;
        Value = Unescape(rawValue);
        _params = parameters;
    }

    /// <summary>The items of a list value: split on the commas (or semicolons) that are not escaped.</summary>
    public List<string> ListValues(char separator)
    {
        var items = new List<string>();
        var sb = new StringBuilder();
        for (int i = 0; i < RawValue.Length; i++)
        {
            char c = RawValue[i];
            if (c == '\\' && i + 1 < RawValue.Length) { sb.Append(c).Append(RawValue[++i]); }
            else if (c == separator) { items.Add(Unescape(sb.ToString()).Trim()); sb.Clear(); }
            else sb.Append(c);
        }
        items.Add(Unescape(sb.ToString()).Trim());
        return items;
    }

    /// <summary>Gets a parameter value (case-insensitive), or null.</summary>
    public string? Param(string key) => _params.TryGetValue(key, out var v) ? v.Trim('"') : null;

    /// <summary>True when a parameter contains the given token (e.g. TYPE contains "CELL").</summary>
    public bool TypeContains(string token)
    {
        var t = Param("TYPE");
        if (t == null) return false;
        foreach (var part in t.Split(','))
            if (part.Trim().Equals(token, StringComparison.OrdinalIgnoreCase)) return true;
        return false;
    }

    /// <summary>Parses text into unfolded content lines.</summary>
    public static IEnumerable<ContentLine> Parse(string text)
    {
        foreach (var raw in Unfold(text))
        {
            int colon = IndexOfValueColon(raw);
            if (colon < 0) continue;
            string head = raw.Substring(0, colon);
            string value = raw.Substring(colon + 1);

            var pieces = head.Split(';');
            string name = pieces[0].Trim().ToUpperInvariant();
            // "item1.EMAIL" is a grouped property; the group name is not part of the property name.
            int dot = name.IndexOf('.');
            if (dot >= 0) name = name.Substring(dot + 1);
            var parameters = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            Dictionary<string, StringBuilder>? repeated = null;
            for (int i = 1; i < pieces.Length; i++)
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
            yield return new ContentLine(name, value, parameters);
        }
    }

    // Lines folded per RFC: a CRLF followed by a space or tab continues the previous line.
    private static IEnumerable<string> Unfold(string text)
    {
        var sb = new StringBuilder();
        foreach (var line in text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n'))
        {
            if (line.Length > 0 && (line[0] == ' ' || line[0] == '\t'))
            {
                sb.Append(line.Substring(1));
            }
            else
            {
                if (sb.Length > 0) yield return sb.ToString();
                sb.Clear();
                sb.Append(line);
            }
        }
        if (sb.Length > 0) yield return sb.ToString();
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
