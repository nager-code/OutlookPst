using System;
using System.Text;
using OutlookPst.Foundation;
using OutlookPst.Ltp;

namespace OutlookPst.Inspection;

/// <summary>Names from the file, cut to a length a report can carry.</summary>
internal static class ReportText
{
    // The most of a folder's name and of its path that the report keeps. A name comes from the file, and with blocks
    // that folders share it can be as long as a value may be (MaxValueLength) in each of them; a path joins up to 256
    // names. A longer name is cut at its end, a longer path at its start, each marked with an ellipsis.
    private const int MaxNameLength = 256;
    private const int MaxPathLength = 1024;

    /// <summary>The text of a property that names something; empty when it is none.</summary>
    public static string NameOf(PropertyValue? value, Encoding encoding)
    {
        if (value == null || value.Type is not (PropertyType.String or PropertyType.String8)) return string.Empty;
        string name = value.GetString(encoding, MaxNameLength, out bool cut);
        if (!cut) return name;
        int keep = Math.Min(name.Length, MaxNameLength - 1);
        if (char.IsHighSurrogate(name[keep - 1])) keep--;
        return string.Concat(name.AsSpan(0, keep), "\u2026");
    }

    /// <summary>The path of a folder below another.</summary>
    public static string PathOf(string above, string name)
    {
        string path = above.Length == 0 ? name : above + "/" + name;
        if (path.Length <= MaxPathLength) return path;
        int start = path.Length - (MaxPathLength - 1);
        if (char.IsLowSurrogate(path[start])) start++;
        return string.Concat("\u2026", path.AsSpan(start));
    }
}
