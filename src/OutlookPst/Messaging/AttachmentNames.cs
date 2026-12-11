using System;
using System.Text;

namespace OutlookPst.Messaging;

/// <summary>
/// The names of attachments. They come from mails and files that someone else wrote, so a name can hold a path
/// ("../../.ssh/authorized_keys"), control characters ("report.pdf\0.exe") or characters that turn the direction text
/// is shown in ("Rechnung", U+202E, "fdp.exe" shows as "Rechnungexe.pdf"). A program that saves an attachment under
/// its name, or shows the name, is misled by these.
/// </summary>
internal static class AttachmentNames
{
    /// <summary>The longest name <see cref="ForSaving"/> gives: the limit of most file systems.</summary>
    internal const int MaxLength = 255;

    /// <summary>The name <see cref="ForSaving"/> gives when nothing is left of the name.</summary>
    internal const string Fallback = "attachment";

    // The longest extension that ForSaving keeps when it shortens a name.
    private const int MaxExtension = 16;

    /// <summary>
    /// Whether the character is a control character (C0, DEL, C1), a line or paragraph separator (U+2028, U+2029) or
    /// one that sets the direction text is shown in: the marks (U+200E, U+200F, U+061C), the embeddings and overrides
    /// (U+202A to U+202E) and the isolates (U+2066 to U+2069). The report writes the same characters as \uXXXX.
    /// </summary>
    internal static bool IsHidden(char c) =>
        char.IsControl(c) || c is '\u2028' or '\u2029' or '\u061C' or '\u200E' or '\u200F' or (>= '\u202A' and <= '\u202E') or (>= '\u2066' and <= '\u2069');

    /// <summary>The name without control characters and characters that set the direction text is shown in.</summary>
    internal static string StripHidden(string? name)
    {
        if (string.IsNullOrEmpty(name)) return string.Empty;
        int first = IndexOfHidden(name);
        if (first < 0) return name;
        var result = new StringBuilder(name.Length);
        result.Append(name, 0, first);
        for (int i = first + 1; i < name.Length; i++)
            if (!IsHidden(name[i])) result.Append(name[i]);
        return result.ToString();
    }

    /// <summary>
    /// The name of a file as a PST keeps it: without hidden characters (<see cref="StripHidden"/>), and of a path only
    /// its last part, as RFC 2183 (2.3) asks of a mail program; empty when nothing is left, or only "." or "..".
    /// </summary>
    internal static string Clean(string? name)
    {
        string result = StripHidden(name);
        int cut = result.LastIndexOfAny(['/', '\\']);
        if (cut >= 0) result = result.Substring(cut + 1);
        result = result.Trim();
        return result is "." or ".." ? string.Empty : result;
    }

    /// <summary>
    /// Whether the name holds a path, a control character or a character that sets the direction text is shown in.
    /// </summary>
    internal static bool IsSuspicious(string? name) =>
        !string.IsNullOrEmpty(name) && (name.IndexOfAny(['/', '\\']) >= 0 || IndexOfHidden(name) >= 0);

    /// <summary>
    /// A name to save the attachment under in a folder of one's choice: <see cref="StripHidden"/>, with "_" in
    /// place of what Windows does not take in a file name (<c>/ \ : * ? " &lt; &gt; |</c>), without spaces and dots at
    /// its end, with "_" before a name Windows keeps for a device (CON, NUL, COM1 and the like), at most
    /// <see cref="MaxLength"/> characters with its extension kept, and <see cref="Fallback"/> when nothing is left.
    /// </summary>
    internal static string ForSaving(string? name)
    {
        string stripped = StripHidden(name);
        var result = new StringBuilder(stripped.Length);
        foreach (char c in stripped)
            result.Append(c is '/' or '\\' or ':' or '*' or '?' or '"' or '<' or '>' or '|' ? '_' : c);
        string saved = result.ToString().Trim().TrimEnd('.', ' ');
        if (saved.Length == 0) return Fallback;
        if (IsDeviceName(saved)) saved = "_" + saved;
        return Shorten(saved);
    }

    private static int IndexOfHidden(string name)
    {
        for (int i = 0; i < name.Length; i++)
            if (IsHidden(name[i])) return i;
        return -1;
    }

    // Windows takes CON, PRN, AUX, NUL, COM0 to COM9 and LPT0 to LPT9 (also with a superscript 1, 2 or 3) for
    // devices, with any extension and spaces before it.
    private static bool IsDeviceName(string name)
    {
        int dot = name.IndexOf('.');
        var stem = (dot < 0 ? name.AsSpan() : name.AsSpan(0, dot)).TrimEnd(' ');
        if (stem.Length == 3)
            return stem.Equals("CON", StringComparison.OrdinalIgnoreCase) || stem.Equals("PRN", StringComparison.OrdinalIgnoreCase)
                || stem.Equals("AUX", StringComparison.OrdinalIgnoreCase) || stem.Equals("NUL", StringComparison.OrdinalIgnoreCase);
        return stem.Length == 4 && stem[3] is (>= '0' and <= '9') or '\u00B9' or '\u00B2' or '\u00B3'
            && (stem[..3].Equals("COM", StringComparison.OrdinalIgnoreCase) || stem[..3].Equals("LPT", StringComparison.OrdinalIgnoreCase));
    }

    private static string Shorten(string name)
    {
        if (name.Length <= MaxLength) return name;
        int dot = name.LastIndexOf('.');
        string extension = dot > 0 && name.Length - dot <= MaxExtension ? name.Substring(dot) : string.Empty;
        int keep = MaxLength - extension.Length;
        // Not between the two halves of a surrogate pair.
        if (char.IsHighSurrogate(name[keep - 1])) keep--;
        return string.Concat(name.AsSpan(0, keep), extension);
    }
}
