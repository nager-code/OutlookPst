using System;
using System.Collections.Generic;
using System.Globalization;

namespace OutlookPst.Messaging;

/// <summary>
/// A folder path is normally a string whose levels are separated by '/' or '\', which leaves no way
/// to name a folder that has one of those characters in its name. <see cref="FromNames"/> builds a
/// path from the exact folder names instead; the result is passed wherever a folder path is taken.
/// </summary>
public static class FolderPath
{
    // A control character that cannot be typed into a folder name marks, and separates the levels
    // of, a path built from exact names.
    private const char ExactSeparator = '\u001F';

    /// <summary>
    /// Builds a folder path from the exact names of its levels, outermost first. The names are used
    /// as they are, slashes included; empty names are left out.
    /// </summary>
    public static string FromNames(params string[] names)
    {
        if (names == null) throw new ArgumentNullException(nameof(names));
        var parts = new List<string>();
        foreach (var name in names)
        {
            if (string.IsNullOrEmpty(name)) continue;
            if (name.IndexOf(ExactSeparator) >= 0) throw new ArgumentException("A folder name cannot contain the unit separator character.", nameof(names));
            parts.Add(name);
        }
        return ExactSeparator + string.Join(ExactSeparator.ToString(), parts);
    }

    /// <summary>Splits a folder path into the names of its levels, outermost first.</summary>
    public static string[] Split(string path)
    {
        if (string.IsNullOrEmpty(path)) return Array.Empty<string>();
        return path[0] == ExactSeparator
            ? path.Split(new[] { ExactSeparator }, StringSplitOptions.RemoveEmptyEntries)
            : path.Split(new[] { '/', '\\' }, StringSplitOptions.RemoveEmptyEntries);
    }

    /// <summary>Whether a path built with <see cref="FromNames"/> can name a folder of this name.</summary>
    internal static bool CanName(string name) => name.Length > 0 && name.IndexOf(ExactSeparator) < 0;

    // The key a folder is remembered under: its names, each after its length, so that no name can run into the
    // next. A name of a file can hold the separator of paths: "A" and "B\u001FC" are not "A", "B" and "C".
    internal static string Key(string parentKey, string name) =>
        parentKey + name.Length.ToString(CultureInfo.InvariantCulture) + ":" + name;
}
