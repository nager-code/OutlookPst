using System;
using System.Collections.Concurrent;
using System.Text;

namespace OutlookPst.Foundation;

/// <summary>Encodings by Windows code page, as messages and RTF name them.</summary>
internal static class CodePages
{
    private static readonly ConcurrentDictionary<int, Encoding?> Cache = new ConcurrentDictionary<int, Encoding?>();

    /// <summary>
    /// The encoding of <paramref name="codePage"/>, or null for a code page .NET does not know. Characters that do
    /// not fit decode to the replacement character; nothing throws.
    /// </summary>
    public static Encoding? Find(int codePage) => codePage <= 0 ? null : Cache.GetOrAdd(codePage, Load);

    private static Encoding? Load(int codePage)
    {
        // The provider knows the Windows code pages; the encodings built into .NET (UTF-8, UTF-16, ASCII, Latin-1)
        // it leaves to Encoding.GetEncoding.
        var encoding = CodePagesEncodingProvider.Instance.GetEncoding(codePage);
        if (encoding != null) return encoding;
        try
        {
            return Encoding.GetEncoding(codePage);
        }
        catch (Exception ex) when (ex is ArgumentException or NotSupportedException)
        {
            return null;
        }
    }
}
