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
    /// <remarks>
    /// Code pages are numbered from 1 to 65535 (a code page is a WORD in Windows). Only those are looked up and
    /// remembered, the ones .NET does not know too, so that asking again costs nothing. A number outside comes from a
    /// damaged or made-up message, or from an RTF with a font for every number: remembering those would let the cache
    /// grow with every such value for as long as the process runs.
    /// </remarks>
    public static Encoding? Find(int codePage) => codePage is <= 0 or > MaxCodePage ? null : Cache.GetOrAdd(codePage, Load);

    private const int MaxCodePage = ushort.MaxValue;

    /// <summary>How many code pages are remembered.</summary>
    internal static int CachedCount => Cache.Count;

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
