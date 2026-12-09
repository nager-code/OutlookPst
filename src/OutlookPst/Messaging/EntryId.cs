using System;
using System.Collections.Generic;
using OutlookPst.Foundation;

namespace OutlookPst.Messaging;

/// <summary>
/// Builds PST EntryIDs (MS-PST 2.4.3.2). An EntryID is 24 bytes: 4 zero flag bytes, the 16-byte
/// store provider UID (= PidTagRecordKey), then the 4-byte NID of the referenced object.
/// </summary>
internal static class EntryId
{
    // The provider id that marks an entry id as a "one-off": an address that stands on its own
    // instead of pointing into an address book (MS-OXCDATA 2.2.5.1).
    private static readonly byte[] OneOffProvider =
    {
        0x81, 0x2B, 0x1F, 0xA4, 0xBE, 0xA3, 0x10, 0x19, 0x9D, 0x6E, 0x00, 0xDD, 0x01, 0x0F, 0x54, 0x02,
    };

    /// <summary>
    /// Builds a one-off EntryID for an address: what Outlook uses to reply to, or look up, someone who
    /// is not in an address book.
    /// </summary>
    public static byte[] OneOff(string displayName, string addressType, string emailAddress)
    {
        using var ms = new System.IO.MemoryStream();
        using var w = new System.IO.BinaryWriter(ms);
        w.Write(0);                 // flags
        w.Write(OneOffProvider);
        w.Write((ushort)0);         // version
        w.Write((ushort)0x9001);    // Unicode strings, no rich text, do not look the address up
        foreach (var text in new[] { displayName, addressType, emailAddress })
        {
            // A U+0000 inside a part would end its string early, since 0x0000 is the terminator, so the parts after
            // it would be read as this one: a crafted display name could set its own address type and address, and
            // the reply-to and address-book address would differ from the SMTP address that is shown. Drop any
            // embedded NUL so each part stays itself and the terminators mark the real boundaries.
            var clean = (text ?? string.Empty).Replace("\0", string.Empty);
            w.Write(System.Text.Encoding.Unicode.GetBytes(clean));
            w.Write((ushort)0);
        }
        w.Flush();
        return ms.ToArray();
    }

    /// <summary>
    /// Builds a list of EntryIDs in the form the reply-to property takes (a FLATENTRYLIST): a count,
    /// the size of what follows, then each id with its length, padded to four bytes.
    /// </summary>
    public static byte[] FlatList(IReadOnlyList<byte[]> entryIds)
    {
        using var body = new System.IO.MemoryStream();
        using (var w = new System.IO.BinaryWriter(body, System.Text.Encoding.Unicode, leaveOpen: true))
        {
            foreach (var id in entryIds)
            {
                w.Write(id.Length);
                w.Write(id);
                w.Write(new byte[(4 - id.Length % 4) % 4]);
            }
        }

        using var ms = new System.IO.MemoryStream();
        using var all = new System.IO.BinaryWriter(ms);
        all.Write(entryIds.Count);
        all.Write((int)body.Length);
        all.Write(body.ToArray());
        all.Flush();
        return ms.ToArray();
    }

    /// <summary>
    /// The search key of an address: its type and the address in upper case, in UTF-8, so that addresses
    /// that differ in a letter outside ASCII do not get the same key.
    /// </summary>
    public static byte[] SearchKey(string addressType, string emailAddress) =>
        System.Text.Encoding.UTF8.GetBytes(((addressType ?? string.Empty) + ":" + (emailAddress ?? string.Empty)).ToUpperInvariant() + "\0");

    /// <summary>Size of an EntryID in bytes.</summary>
    public const int Size = 24;

    /// <summary>Builds an EntryID referencing the node <paramref name="nid"/> in the store identified by <paramref name="storeUid"/>.</summary>
    public static byte[] ForNode(byte[] storeUid, Nid nid)
    {
        if (storeUid == null || storeUid.Length != 16)
            throw new ArgumentException("Store UID must be 16 bytes.", nameof(storeUid));
        var b = new byte[Size];
        // bytes [0,4) are flags = 0
        Array.Copy(storeUid, 0, b, 4, 16);
        BitConverter.GetBytes(nid.Value).CopyTo(b, 20);
        return b;
    }
}
