using System;
using System.Collections.Generic;
using PstBuilder.Foundation;

namespace PstBuilder.Messaging
{
    /// <summary>
    /// In plain words: makes the little "address label" that points the store at a specific folder.
    /// Builds PST EntryIDs (MS-PST 2.4.3.2). An EntryID is 24 bytes: 4 zero flag bytes, the 16-byte
    /// store provider UID (= PidTagRecordKey), then the 4-byte NID of the referenced object.
    /// </summary>
    public static class EntryId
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
                w.Write(System.Text.Encoding.Unicode.GetBytes(text ?? string.Empty));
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

        /// <summary>The search key of an address: its type and the address in upper case, as bytes.</summary>
        public static byte[] SearchKey(string addressType, string emailAddress) =>
            System.Text.Encoding.ASCII.GetBytes(((addressType ?? string.Empty) + ":" + (emailAddress ?? string.Empty)).ToUpperInvariant() + "\0");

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
}
