using System;
using System.Collections.Generic;
using System.Globalization;
using OutlookPst.Foundation;

namespace OutlookPst.Messaging;

/// <summary>
/// A folder path is normally a string whose levels are separated by '/' or '\', from the top of the folders. Such a
/// path leaves no way to name a folder that has one of those characters in its name, and it names a folder by what it
/// is called, which differs from file to file: the Inbox of a German file is called "Posteingang". The methods here
/// build paths that do not depend on that: <see cref="FromNames"/> from the exact folder names,
/// <see cref="FromSpecialFolder"/> from the folder that has a role, <see cref="FromNid"/> from a folder of the file
/// changed or copied. The result is passed wherever a folder path is taken.
/// </summary>
public static class FolderPath
{
    // Control characters that cannot be typed into a folder name: the first marks, and separates the levels of, a
    // path built from exact names; the second marks a path that starts at a folder given by its role or node ID.
    private const char ExactSeparator = '\u001F';
    private const char StartMarker = '\u001E';
    private static readonly char[] Separators = { '/', '\\' };
    private const string RolePrefix = "role:";
    private const string NidPrefix = "nid:";

    /// <summary>
    /// Builds a folder path from the exact names of its levels, outermost first. The names are used
    /// as they are, slashes included; empty names are left out.
    /// </summary>
    public static string FromNames(params string[] names) => ExactSeparator + Join(names);

    /// <summary>
    /// Builds a folder path that starts at the folder with the role <paramref name="kind"/>, whatever that folder is
    /// called, and goes down through <paramref name="names"/> (exact names, as with <see cref="FromNames"/>).
    /// <c>FromSpecialFolder(SpecialFolder.Inbox)</c> is the Inbox of a German file too, which is called
    /// "Posteingang", where the path "Inbox" would add a folder of that name next to it.
    /// </summary>
    /// <remarks>
    /// A store always has its deleted items folder. Where no folder has another role, a folder of the English name
    /// ("Inbox", "Sent Items", "Calendar" …) is made at the top of the folders, or taken if there is one, and given the
    /// role, as <see cref="PstExportSession.SetSpecialFolder"/> would; a file changed with
    /// <see cref="PstUpdateOptions.CreateMissingFolders"/> off gets no such folder for an item.
    /// </remarks>
    public static string FromSpecialFolder(SpecialFolder kind, params string[] names)
    {
        if (!Enum.IsDefined(kind)) throw new ArgumentOutOfRangeException(nameof(kind), kind, "There is no such folder role.");
        return StartMarker + RolePrefix + kind.ToString() + Below(names);
    }

    /// <summary>
    /// Builds a folder path that starts at the folder <paramref name="folder"/> of the file a session copies or
    /// changes (<see cref="PstFolder.Nid"/>), whatever it is called and wherever it is, and goes down through
    /// <paramref name="names"/> (exact names, as with <see cref="FromNames"/>). The folder has to be the top of the
    /// folders or a folder below it, and not a search folder; a session that is given another throws an
    /// <see cref="ArgumentException"/> where the path is passed to it. A new file has no such folders.
    /// </summary>
    public static string FromNid(Nid folder, params string[] names) =>
        StartMarker + NidPrefix + folder.Value.ToString("X", CultureInfo.InvariantCulture) + Below(names);

    /// <summary>Splits a folder path into the names of its levels, outermost first.</summary>
    /// <exception cref="ArgumentException">
    /// The path starts at a folder given by its role or node ID (<see cref="FromSpecialFolder"/>,
    /// <see cref="FromNid"/>): which names lead there depends on the file.
    /// </exception>
    public static string[] Split(string path)
    {
        var names = Parse(path, out var start);
        if (start.Kind != StartKind.Top)
            throw new ArgumentException("The path starts at a folder given by its role or node ID, whose names depend on the file.", nameof(path));
        return names;
    }

    // ----- inside the library -----

    internal enum StartKind { Top, Role, Nid }

    // Where a path starts: the top of the folders, the folder with a role, or a folder of the file by its node ID.
    internal readonly record struct Start(StartKind Kind, SpecialFolder Role = default, Nid Nid = default);

    // Whether the path starts at a folder given by its role or node ID.
    internal static bool HasStart(string? path) => !string.IsNullOrEmpty(path) && path[0] == StartMarker;

    // The names of a path below where it starts.
    internal static string[] Parse(string? path, out Start start)
    {
        start = new Start(StartKind.Top);
        if (string.IsNullOrEmpty(path)) return Array.Empty<string>();
        if (path[0] == ExactSeparator) return path.Split(ExactSeparator, StringSplitOptions.RemoveEmptyEntries);
        if (path[0] != StartMarker) return path.Split(Separators, StringSplitOptions.RemoveEmptyEntries);

        int end = path.IndexOf(ExactSeparator);
        var token = path.AsSpan(1, (end < 0 ? path.Length : end) - 1);
        if (token.StartsWith(RolePrefix, StringComparison.Ordinal)
            && Enum.TryParse<SpecialFolder>(token.Slice(RolePrefix.Length), ignoreCase: false, out var role)
            && Enum.IsDefined(role))
            start = new Start(StartKind.Role, Role: role);
        else if (token.StartsWith(NidPrefix, StringComparison.Ordinal)
                 && uint.TryParse(token.Slice(NidPrefix.Length), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out uint nid))
            start = new Start(StartKind.Nid, Nid: new Nid(nid));
        else
            throw new ArgumentException("The folder path starts with a mark that only FolderPath writes, and is not one it wrote.", nameof(path));

        return end < 0 ? Array.Empty<string>() : path.Substring(end).Split(ExactSeparator, StringSplitOptions.RemoveEmptyEntries);
    }

    // The path that goes from the folder at path `at` (as FromNames gives it) down through the names of `path`.
    internal static string Rebase(string at, string path) =>
        Combine(at, Parse(path, out _));

    // The path `at` (as FromNames gives it) and the names below it.
    internal static string Combine(string at, string[] names) =>
        names.Length == 0 ? at : at + ExactSeparator + Join(names);

    // How a path is shown in a message: the names, and where it starts if not at the top.
    internal static string Describe(string? path)
    {
        string[] names;
        Start start;
        try { names = Parse(path, out start); }
        catch (ArgumentException) { return path ?? string.Empty; }
        string from = start.Kind switch
        {
            StartKind.Role => "<" + start.Role + ">",
            StartKind.Nid => "<folder 0x" + start.Nid.Value.ToString("X", CultureInfo.InvariantCulture) + ">",
            _ => string.Empty,
        };
        string below = string.Join("/", names);
        return from.Length == 0 ? below : below.Length == 0 ? from : from + "/" + below;
    }

    /// <summary>Whether a path built with <see cref="FromNames"/> can name a folder of this name.</summary>
    internal static bool CanName(string name) => name.Length > 0 && name.IndexOf(ExactSeparator) < 0;

    // The key a folder is remembered under: its names, each after its length, so that no name can run into the
    // next. A name of a file can hold the separator of paths: "A" and "B\u001FC" are not "A", "B" and "C".
    internal static string Key(string parentKey, string name) =>
        parentKey + name.Length.ToString(CultureInfo.InvariantCulture) + ":" + name;

    // The path FromNames gives for the folder remembered under `key`; null when a name on the way is one that path
    // cannot give (see CanName).
    internal static string? FromKey(string key)
    {
        var names = new List<string>();
        int at = 0;
        while (at < key.Length)
        {
            int colon = key.IndexOf(':', at);
            int length = int.Parse(key.AsSpan(at, colon - at), NumberStyles.None, CultureInfo.InvariantCulture);
            string name = key.Substring(colon + 1, length);
            if (!CanName(name)) return null;
            names.Add(name);
            at = colon + 1 + length;
        }
        return FromNames(names.ToArray());
    }

    private static string Below(string[] names)
    {
        string joined = Join(names);
        return joined.Length == 0 ? string.Empty : ExactSeparator + joined;
    }

    private static string Join(string[] names)
    {
        if (names == null) throw new ArgumentNullException(nameof(names));
        var parts = new List<string>();
        foreach (var name in names)
        {
            if (string.IsNullOrEmpty(name)) continue;
            if (name.Contains(ExactSeparator)) throw new ArgumentException("A folder name cannot contain the unit separator character.", nameof(names));
            parts.Add(name);
        }
        return string.Join(ExactSeparator.ToString(), parts);
    }
}
